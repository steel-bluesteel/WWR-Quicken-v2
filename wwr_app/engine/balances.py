"""
Balance File Parser
Reads the BALANCES AT MONTH END file and extracts month-end balances by account.
"""
import openpyxl
import re


MONTH_COL_MAP = {1:'C',2:'D',3:'E',4:'F',5:'G',6:'H',7:'I',8:'J',9:'K',10:'L',11:'M',12:'N'}


class BalanceParser:
    def __init__(self, file_path):
        self.file_path = file_path
        self.wb = openpyxl.load_workbook(file_path, data_only=True)
        self.ws = self.wb.active

    def get_balances(self, month):
        """Return dict of {account_name: balance} for a given month (1-12)."""
        col = MONTH_COL_MAP.get(month)
        if not col:
            return {}

        balances = {}
        for row in range(4, 12):
            acct_name = self.ws[f'A{row}'].value or self.ws[f'B{row}'].value
            balance = self.ws[f'{col}{row}'].value
            if acct_name and balance is not None:
                balances[str(acct_name).strip()] = float(balance)

        return balances

    def get_available_months(self):
        """Return list of months that have balance data."""
        months = []
        for m, col in MONTH_COL_MAP.items():
            has_data = False
            for row in range(4, 12):
                val = self.ws[f'{col}{row}'].value
                if val is not None:
                    has_data = True
                    break
            if has_data:
                months.append(m)
        return months

    def close(self):
        self.wb.close()
