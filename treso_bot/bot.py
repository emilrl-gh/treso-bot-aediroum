from __future__ import annotations

import asyncio
import datetime as dt
import time
from decimal import Decimal, InvalidOperation

import discord
from discord import app_commands

from .config import Settings
from .excel import JournalWorkbook, NewTransaction

TYPE_CHOICES = [
    app_commands.Choice(name="Comptant", value="Comptant"),
    app_commands.Choice(name="Chèque", value="Chèque"),
    app_commands.Choice(name="Virement direct", value="Virement direct"),
]

STATUS_CHOICES = [
    app_commands.Choice(name="À déposer", value="À déposer"),
    app_commands.Choice(name="En cours", value="En cours"),
    app_commands.Choice(name="Complétée", value="Complétée"),
]


class TresoBot(discord.Client):
    def __init__(self, settings: Settings):
        super().__init__(intents=discord.Intents.none())
        self.settings = settings
        self.tree = app_commands.CommandTree(self)
        self.workbook = JournalWorkbook(settings.workbook_path)
        self._lock = asyncio.Lock()
        self._account_cache: tuple[dict[str, str], float] | None = None
        self._account_cache_ttl = 300  # seconds
        self._register_commands()

    async def setup_hook(self):
        if self.settings.guild_id:
            guild = discord.Object(id=self.settings.guild_id)
            self.tree.copy_global_to(guild=guild)
            await self.tree.sync(guild=guild)
        else:
            await self.tree.sync()
        asyncio.create_task(self._warm_caches())

    def _register_commands(self) -> None:
        async def account_autocomplete(
            interaction: discord.Interaction, current: str
        ):
            return await self._account_autocomplete(interaction, current)

        @self.tree.command(
            name="add_transaction", description="Ajouter une ligne dans l'onglet JOURNAL"
        )
        @app_commands.describe(
            compte_comptable="COMPTE COMPTABLE (colonne A du PLAN COMPTABLE)",
            montant="MONTANT (exemple: 42.50)",
            type_de_transaction="TYPE DE TRANSACTION (ex: Depot, Virement direct)",
            statut_de_la_transaction="STATUT DE LA TRANSACTION",
            nom_du_client_ou_fournisseur="NOM DU CLIENT OU FOURNISSEUR",
            description="DESCRIPTION",
            date="Date au format YYYY-MM-DD (vide = aujourd'hui)",
            numero_du_cheque="NUMÉRO DU CHÈQUE (optionnel)",
        )
        @app_commands.autocomplete(
            compte_comptable=account_autocomplete,
        )
        @app_commands.choices(
            type_de_transaction=TYPE_CHOICES,
            statut_de_la_transaction=STATUS_CHOICES,
        )
        async def add_transaction(
            interaction: discord.Interaction,
            compte_comptable: str,
            montant: str,
            type_de_transaction: str,
            statut_de_la_transaction: str,
            nom_du_client_ou_fournisseur: str,
            description: str,
            date: str | None = None,
            numero_du_cheque: str | None = None,
        ):
            await interaction.response.defer(thinking=True, ephemeral=False)

            if date:
                try:
                    tx_date = dt.date.fromisoformat(date)
                except ValueError:
                    await interaction.followup.send(
                        "Format de date invalide. Utilise YYYY-MM-DD.", ephemeral=False
                    )
                    return
            else:
                tx_date = dt.date.today()

            try:
                normalized_amount = montant.replace(" ", "").replace(",", ".").strip()
                tx_amount = Decimal(normalized_amount)
            except InvalidOperation:
                await interaction.followup.send(
                    "Montant invalide. Donne un nombre comme 42.50.",
                    ephemeral=False,
                )
                return

            transaction_type_value = type_de_transaction.strip()
            status_value = statut_de_la_transaction.strip() or self.settings.default_status
            description_value = description.strip()

            tx = NewTransaction(
                date=tx_date,
                account_number=compte_comptable.strip(),
                amount=tx_amount,
                transaction_type=transaction_type_value,
                cheque_number=numero_du_cheque.strip() if numero_du_cheque else None,
                description=description_value,
                counterparty=nom_du_client_ou_fournisseur.strip(),
                status=status_value,
            )

            try:
                async with self._lock:
                    tx_id, row_number = await asyncio.to_thread(
                        self.workbook.append_transaction, tx
                    )
            except FileNotFoundError as exc:
                await interaction.followup.send(str(exc), ephemeral=True)
                return
            except ValueError as exc:
                await interaction.followup.send(str(exc), ephemeral=True)
                return
            except Exception as exc:  # noqa: BLE001
                await interaction.followup.send(
                    f"Impossible d'ajouter la transaction: {exc}", ephemeral=False
                )
                return

            amount_display = tx_amount.quantize(Decimal("0.01"))
            embed = discord.Embed(
                title="Transaction ajoutée", color=0x2ecc71  # green
            )
            embed.add_field(name="Id", value=str(tx_id), inline=True)
            embed.add_field(name="Ligne Excel", value=str(row_number), inline=True)
            embed.add_field(name="Date", value=tx_date.isoformat(), inline=True)
            embed.add_field(
                name="Compte comptable", value=compte_comptable.strip(), inline=True
            )
            embed.add_field(name="Montant", value=f"{amount_display}", inline=True)
            embed.add_field(name="Type", value=transaction_type_value, inline=True)
            embed.add_field(name="Statut", value=status_value, inline=True)
            embed.add_field(
                name="Contrepartie",
                value=nom_du_client_ou_fournisseur.strip(),
                inline=True,
            )
            if numero_du_cheque:
                embed.add_field(
                    name="Numéro du chèque", value=numero_du_cheque.strip(), inline=True
                )
            embed.add_field(name="Description", value=description_value, inline=False)

            await interaction.followup.send(
                (
                    f"Ligne ajoutée (id {tx_id}) sur la ligne Excel {row_number} "
                    f"avec le statut \"{status_value}\"."
                ),
                embed=embed,
                ephemeral=False,
            )

        @self.tree.command(
            name="list_accounts",
            description="Afficher les numéros de comptes disponibles (PLAN COMPTABLE)",
        )
        async def list_accounts(interaction: discord.Interaction):
            await interaction.response.defer(thinking=True, ephemeral=False)
            try:
                async with self._lock:
                    lookup = await asyncio.to_thread(self.workbook.list_accounts)
            except Exception as exc:  # noqa: BLE001
                await interaction.followup.send(
                    f"Impossible de lire PLAN COMPTABLE: {exc}", ephemeral=False
                )
                return

            if not lookup:
                await interaction.followup.send(
                    "Aucun compte trouvé dans PLAN COMPTABLE.", ephemeral=False
                )
                return

            lines = [f"{num}: {label}" for num, label in sorted(lookup.items())]
            preview = "\n".join(lines[:25])
            extra = f"... et {len(lines) - 25} autres" if len(lines) > 25 else ""
            await interaction.followup.send(
                f"Comptes disponibles:\n{preview}\n{extra}", ephemeral=False
            )

    async def on_ready(self):
        print(f"Treso bot connecté en tant que {self.user}")

    async def _get_account_lookup(self) -> dict[str, str]:
        now = time.time()
        if self._account_cache:
            cached_lookup, ts = self._account_cache
            if now - ts < self._account_cache_ttl:
                return cached_lookup

        lock_acquired = False
        try:
            # Avoid blocking autocomplete too long; fall back to empty if busy.
            lock_acquired = await asyncio.wait_for(self._lock.acquire(), timeout=1)
        except asyncio.TimeoutError:
            return self._account_cache[0] if self._account_cache else {}

        try:
            lookup = await asyncio.to_thread(self.workbook.list_accounts)
            self._account_cache = (lookup, now)
            return lookup
        finally:
            if lock_acquired:
                self._lock.release()

    async def _account_autocomplete(
        self, interaction: discord.Interaction, current: str
    ):
        try:
            lookup = await self._get_account_lookup()
        except Exception:
            return []

        needle = current.strip().lower()
        items = sorted(lookup.items())
        if needle:
            items = [
                (num, label)
                for num, label in items
                if needle in num.lower() or needle in label.lower()
            ]
        return [
            app_commands.Choice(name=label, value=num) for num, label in items[:25]
        ]

    async def _warm_caches(self) -> None:
        """
        Preload cache to avoid timeouts during first autocomplete interactions.
        """
        try:
            await self._get_account_lookup()
        except Exception:
            # Fail silently; autocomplete will retry on demand.
            return


def run_bot(settings: Settings) -> None:
    bot = TresoBot(settings)
    bot.run(settings.token)
