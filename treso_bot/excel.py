from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
import logging
from pathlib import Path
from typing import Dict, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

logger = logging.getLogger(__name__)


JOURNAL_SHEET = "JOURNAL"
PLAN_SHEET = "PLAN COMPTABLE"


@dataclass
class NewTransaction:
    date: dt.date
    account_number: str
    amount: Decimal
    transaction_type: str = "Depot"
    cheque_number: Optional[str] = None
    description: Optional[str] = None
    counterparty: Optional[str] = None
    status: str = "À déposer"


class JournalWorkbook:
    """
    Helper to append rows to the JOURNAL tab without disturbing formulas/layout.
    """

    def __init__(self, path: Path):
        self.path = path

    def list_accounts(self) -> Dict[str, str]:
        """
        Return a mapping of account numbers to the combined "<num> - <name>" label.
        """
        wb = self._load_workbook(read_only=True, data_only=True)
        try:
            return self._build_account_lookup(wb)
        finally:
            wb.close()

    def list_transaction_types(self, limit: int = 50) -> list[str]:
        wb = self._load_workbook(read_only=True, data_only=True)
        try:
            return self._collect_unique_from_column(
                wb[JOURNAL_SHEET], column=7, limit=limit
            )
        finally:
            wb.close()

    def list_statuses(self, limit: int = 50) -> list[str]:
        wb = self._load_workbook(read_only=True, data_only=True)
        try:
            return self._collect_unique_from_column(
                wb[JOURNAL_SHEET], column=9, limit=limit
            )
        finally:
            wb.close()

    def append_transaction(self, tx: NewTransaction) -> Tuple[int, int]:
        """
        Append a transaction to the next empty row of JOURNAL.

        Returns:
            (transaction_id, row_number)
        """
        wb = self._load_workbook()

        account_lookup = self._build_account_lookup(wb)
        account_label = account_lookup.get(tx.account_number)
        if not account_label:
            available = ", ".join(sorted(account_lookup.keys()))
            raise ValueError(
                f"Unknown account number '{tx.account_number}'. "
                f"Known numbers: {available or 'none found in PLAN COMPTABLE'}"
            )

        sheet = wb[JOURNAL_SHEET]
        target_row = self._next_empty_row(sheet)
        existing_id = sheet.cell(row=target_row, column=1).value
        if existing_id not in (None, "") and not self._row_has_user_values(
            sheet, target_row
        ):
            transaction_id = int(existing_id)
        else:
            transaction_id = self._next_transaction_id(sheet)

        self._copy_row_style(sheet, source_row=target_row - 1, target_row=target_row)
        self._write_transaction_row(
            sheet, target_row, transaction_id, account_label, tx
        )
        self._expand_table(sheet, target_row)

        wb.save(self.path)
        wb.close()

        logged_amount = tx.amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        logger.info(
            "Appended transaction id=%s row=%s account=%s amount=%s status=%s file=%s",
            transaction_id,
            target_row,
            tx.account_number,
            logged_amount,
            tx.status,
            self.path,
        )
        return transaction_id, target_row

    def _load_workbook(self, read_only: bool = False, data_only: bool = False):
        if not self.path.exists():
            raise FileNotFoundError(f"Workbook not found at {self.path}")
        return load_workbook(self.path, read_only=read_only, data_only=data_only)

    def _build_account_lookup(self, wb) -> Dict[str, str]:
        """
        The JOURNAL expects column D to contain the combined number/name string
        (column C in PLAN COMPTABLE).
        """
        sheet = wb[PLAN_SHEET]
        lookup: Dict[str, str] = {}
        for number_cell, name_cell in sheet.iter_rows(
            min_row=5, min_col=1, max_col=2, values_only=True
        ):
            if number_cell is None or name_cell is None:
                continue
            number = str(number_cell).strip()
            lookup[number] = f"{number} - {name_cell}"
        return lookup

    def _next_empty_row(self, sheet: Worksheet) -> int:
        """
        Find the first row available for writing (data starts at row 5).

        Rules:
        - If a row has only an id in col A and other cells are empty (ignoring template formulas), reuse that row.
        - Else, use the first row where all cells are empty.
        - Otherwise append after the last row.
        """
        for row_idx in range(5, sheet.max_row + 1):
            if not self._row_has_user_values(sheet, row_idx):
                return row_idx
        return sheet.max_row + 1

    def _row_has_user_values(self, sheet: Worksheet, row_idx: int) -> bool:
        """
        Return True if the row contains user-entered data outside of column A.
        Template formulas (strings starting with '=') are ignored.
        """
        for col in range(2, 12):  # columns B-K
            val = sheet.cell(row=row_idx, column=col).value
            if val in (None, ""):
                continue
            if isinstance(val, str) and val.startswith("="):
                continue
            return True
        return False

    def _next_transaction_id(self, sheet: Worksheet) -> int:
        last_id = 0
        for cell in sheet["A"]:
            if cell.row < 5:
                continue
            value = cell.value
            if isinstance(value, (int, float)):
                last_id = max(last_id, int(value))
        return last_id + 1

    def _copy_row_style(self, sheet: Worksheet, source_row: int, target_row: int) -> None:
        """
        Copy styles from the previous data row so new rows inherit formatting.
        """
        if source_row < 5:
            return
        for col_idx in range(1, 12):  # columns A through K
            source = sheet.cell(row=source_row, column=col_idx)
            target = sheet.cell(row=target_row, column=col_idx)
            target._style = source._style

    def _collect_unique_from_column(
        self, sheet: Worksheet, column: int, limit: int
    ) -> list[str]:
        values = set()
        for row in sheet.iter_rows(
            min_row=5, min_col=column, max_col=column, values_only=True
        ):
            val = row[0]
            if isinstance(val, str):
                stripped = val.strip()
                if stripped:
                    values.add(stripped)
            elif val:
                values.add(str(val))
            if len(values) >= limit:
                break
        return sorted(values)

    def _expand_table(self, sheet: Worksheet, target_row: int) -> None:
        """
        If the sheet has an Excel table, extend its ref to include the new row.
        """
        if not sheet._tables:
            return
        table = list(sheet._tables.values())[0]
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        if target_row <= max_row:
            return
        new_ref = (
            f"{get_column_letter(min_col)}{min_row}:"
            f"{get_column_letter(max_col)}{target_row}"
        )
        table.ref = new_ref
        if table.autoFilter:
            table.autoFilter.ref = new_ref

    def _write_transaction_row(
        self,
        sheet: Worksheet,
        row: int,
        transaction_id: int,
        account_label: str,
        tx: NewTransaction,
    ) -> None:
        # Ensure currency is kept to two decimals.
        amount = tx.amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        sheet.cell(row=row, column=1, value=transaction_id)
        sheet.cell(row=row, column=2, value=tx.date)
        sheet.cell(
            row=row,
            column=3,
            value=f"=LOOKUP(B{row},'HIDDEN DATA'!$A:$B,'HIDDEN DATA'!$C:$C)",
        )
        sheet.cell(row=row, column=4, value=account_label)
        sheet.cell(
            row=row,
            column=5,
            value=f"=VLOOKUP(D{row},'PLAN COMPTABLE'!$C:$D,2,0)",
        )
        sheet.cell(row=row, column=6, value=float(amount))
        sheet.cell(row=row, column=7, value=tx.transaction_type)
        sheet.cell(row=row, column=8, value=tx.cheque_number or None)
        sheet.cell(row=row, column=9, value=tx.status)
        sheet.cell(row=row, column=10, value=tx.description or None)
        sheet.cell(row=row, column=11, value=tx.counterparty or None)
