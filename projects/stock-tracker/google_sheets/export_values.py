"""Writes the values of Stock_Tracker.xlsx to JSON for test_code.js.   python export_values.py <xlsx> <out.json>"""
import json, sys, warnings
from openpyxl import load_workbook
warnings.filterwarnings("ignore")
wb = load_workbook(sys.argv[1], data_only=True)
json.dump({w.title: [[v.isoformat() if hasattr(v, "isoformat") else v for v in r] for r in w.iter_rows(values_only=True)] for w in wb}, open(sys.argv[2], "w", encoding="utf-8"))
