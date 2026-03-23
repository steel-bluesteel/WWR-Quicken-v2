"""
Quicken Export Parser
Reads raw Quicken .xlsx exports and extracts structured transaction data.
"""
import re
import pandas as pd
from datetime import datetime


class QuickenParser:
    def __init__(self, file_path):
        self.file_path = file_path
        self.transactions = []
        self.opening_balance = 0
        self.closing_balance = 0
        self.total_inflows = 0
        self.total_outflows = 0
        self.net_total = 0
        self.month = None
        self.year = None
        self.month_name = None
        self._parse()

    def _parse(self):
        df = pd.read_excel(self.file_path, header=None)

        # Detect month/year from title row (row 0 or row 2)
        for idx in [0, 2]:
            val = str(df.iloc[idx, 0] if pd.notna(df.iloc[idx, 0]) else '')
            match = re.search(r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+(\d{4})', val, re.IGNORECASE)
            if match:
                month_abbr = match.group(1)[:3]
                self.year = int(match.group(2))
                month_map = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,
                             'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}
                self.month = month_map.get(month_abbr, None)
                month_names = {1:'January',2:'February',3:'March',4:'April',5:'May',6:'June',
                               7:'July',8:'August',9:'September',10:'October',11:'November',12:'December'}
                self.month_name = month_names.get(self.month, '')
                break

        # Find header row
        header_row = None
        for i in range(min(10, len(df))):
            row_vals = [str(v).strip() for v in df.iloc[i] if pd.notna(v)]
            if 'Date' in row_vals and 'Description' in row_vals:
                header_row = i
                break

        if header_row is None:
            raise ValueError(f"Could not find header row in {self.file_path}")

        # Re-read with proper header
        df = pd.read_excel(self.file_path, header=header_row)

        # Clean column names
        df.columns = [str(c).strip() for c in df.columns]

        # Find the BALANCE, TOTAL INFLOWS, TOTAL OUTFLOWS rows
        for idx, row in df.iterrows():
            desc = str(row.get('Description', '') or '')
            date_val = row.get('Date', '')
            date_str = str(date_val).strip() if pd.notna(date_val) else ''

            if 'BALANCE' in date_str and 'BALANCE' not in desc:
                # Opening or closing balance
                amt = row.get('Amount', 0)
                if pd.notna(amt):
                    if not self.transactions:
                        self.opening_balance = float(amt)
                    else:
                        self.closing_balance = float(amt)
                continue

            if 'TOTAL INFLOWS' in date_str or 'TOTAL INFLOWS' in desc:
                amt = row.get('Amount', 0)
                if pd.notna(amt):
                    self.total_inflows = float(amt)
                continue

            if 'TOTAL OUTFLOWS' in date_str or 'TOTAL OUTFLOWS' in desc:
                amt = row.get('Amount', 0)
                if pd.notna(amt):
                    self.total_outflows = float(amt)
                continue

            if 'NET TOTAL' in date_str or 'NET TOTAL' in desc:
                amt = row.get('Amount', 0)
                if pd.notna(amt):
                    self.net_total = float(amt)
                continue

            # Skip blank rows or date-range rows
            if not date_val or not pd.notna(date_val):
                continue
            if isinstance(date_val, str) and ('through' in date_val.lower() or '-' in date_val):
                continue

            # Parse transaction
            txn = {
                'date': date_val if isinstance(date_val, datetime) else None,
                'account': str(row.get('Account', '') or '').strip(),
                'num': str(row.get('Num', '') or '').strip(),
                'description': str(row.get('Description', '') or '').strip(),
                'memo': str(row.get('Memo', '') or '').strip(),
                'category': str(row.get('Category', '') or '').strip(),
                'cleared': str(row.get('Clr', '') or '').strip(),
                'amount': float(row.get('Amount', 0)) if pd.notna(row.get('Amount')) else 0,
            }

            # Extract property ID from description
            pid_match = re.search(r'\((\d{4})\)', txn['description'])
            txn['property_id'] = pid_match.group(1) if pid_match else None

            if txn['category'] and txn['category'] != 'nan':
                self.transactions.append(txn)

    def get_transactions(self):
        return self.transactions

    def get_summary(self):
        return {
            'month': self.month,
            'year': self.year,
            'month_name': self.month_name,
            'transaction_count': len(self.transactions),
            'opening_balance': self.opening_balance,
            'closing_balance': self.closing_balance,
            'total_inflows': self.total_inflows,
            'total_outflows': self.total_outflows,
            'net_total': self.net_total,
        }
