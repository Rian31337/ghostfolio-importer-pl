"""All data is made up. The sheets have the layout of an XTB export."""
import zipfile
from datetime import datetime

import openpyxl
import pytest

import xtb

D = datetime


def export(tmp_path, name="PLN_11111111_2006-01-01_2026-12-31.xlsx", date_from=D(2006, 1, 1), trades=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Closed Positions"
    ws.append(["Date from (UTC)", date_from])
    ws.append(["Instrument", "Ticker", "Category", "Type", "Volume", "Open Price", "Open Time (UTC)", "Close Price",
               "Close Time (UTC)", "Commission", "Position ID"])
    if trades:
        for volume in (2, 3):  # one position, split by XTB into two rows
            ws.append(["Example", "AAA.PL", "STOCK", "BUY", volume, 10, D(2026, 1, 2, 9), 12, D(2026, 2, 2, 9), 0, 1])
    ws = wb.create_sheet("Open Positions")
    ws.append(["Product", "Instrument/Position", "Ticker", "Type", "Volume", "Open price", "Open time (UTC)",
               "Open Commission"])
    if trades:
        ws.append(["", "Example US", "BBB.US", "", 4, 20, None, 0])
        ws.append(["", 2, "BBB.US", "BUY", 4, 20, D(2026, 3, 2, 15), 0])
    ws = wb.create_sheet("Cash Operations")
    ws.append(["Date from (UTC)", date_from])
    ws.append(["Date to (UTC)", D(2026, 12, 31)])
    ws.append(["Type", "Instrument", "Ticker", "Category", "Time", "Amount", "Comment"])
    if trades:
        ws.append(["Dividend", "Example", "AAA.PL", "", D(2026, 1, 20), 7.5, "dividend"])
    ws.append(["Total", "", "", "", None, 99.5, ""])
    path = tmp_path / name
    wb.save(path)
    target = tmp_path / "export.zip"
    with zipfile.ZipFile(target, "w") as z:
        z.write(path, f"11111111/{name}")
    return str(target)


class Ghostfolio:
    def __init__(self, currency="PLN", oldest="2026-01-02T09:00:00.000Z"):
        self.currency, self.oldest = currency, oldest

    def accounts(self):
        return [{"id": "1", "name": "XTB", "currency": self.currency}]

    def activities(self, account_id):
        return [{"date": self.oldest}]


def test_parse(tmp_path):
    account, = xtb.parse_export(export(tmp_path))
    assert (account["account_name"], account["currency"]) == ("XTB", "PLN")
    assert (account["balance"], account["balance_date"]) == (99.5, "2026-12-31")
    assert [(a["type"], a["symbol"], a["quantity"], a["unitPrice"], a["currency"]) for a in account["activities"]] == [
        ("BUY", "AAA.WA", 5, 10, "PLN"), ("SELL", "AAA.WA", 5, 12, "PLN"),
        ("BUY", "BBB", 4, 20, "USD"), ("DIVIDEND", "AAA.WA", 1, 7.5, "PLN")]


@pytest.mark.parametrize("prefix, name, currency", [
    ("IKE", "XTB IKE", "PLN"), ("IKZE", "XTB IKZE", "PLN"), ("OKI", "XTB OKI", "PLN"), ("USD", "XTB USD", "USD")])
def test_account_from_file_name(tmp_path, prefix, name, currency):
    account, = xtb.parse_export(export(tmp_path, f"{prefix}_22222222_2006-01-01_2026-12-31.xlsx"))
    assert (account["account_name"], account["currency"]) == (name, currency)


def test_new_account_without_trades(tmp_path):
    parsed = xtb.parse_export(export(tmp_path, "OKI_22222222_2006-01-01_2026-12-31.xlsx", trades=False))
    assert (parsed[0]["activities"], parsed[0]["balance"]) == ([], 99.5)
    assert xtb.check(Ghostfolio(), parsed) == []


def test_refuses_unknown_file(tmp_path):
    with pytest.raises(xtb.ImportRefused):
        xtb.parse_export(export(tmp_path, "other.xlsx"))


@pytest.mark.parametrize("export_args, ghostfolio_args, expected", [
    ({}, {}, []),
    ({"date_from": D(2026, 6, 1)}, {}, ["partial"]),
    ({"trades": False}, {}, ["empty"]),
    ({}, {"currency": "EUR"}, ["currency"]),
])
def test_safety_checks(tmp_path, export_args, ghostfolio_args, expected):
    parsed = xtb.parse_export(export(tmp_path, **export_args))
    assert [code for code, _, _ in xtb.check(Ghostfolio(**ghostfolio_args), parsed)] == expected
