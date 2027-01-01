"""All data is made up."""
import pytest

import app

ROWS = ("PL0000111111 EDO0535 4 0 0 412,44 12.05.2035 PLN "
        "PL0000222222 COI0928 20 0 0 2 000,60 21.09.2028 PLN")


def statement(rows=ROWS, total="2 413,04"):
    return (f"WYCIĄG ZE STANU RACHUNKU NA DZIEŃ 01.01.2027 w walucie PLN\n"
            f"OBLIGACJE SKARBOWE {rows}\nSuma {total}")


def test_parse():
    result = app.parse_statement(statement())
    assert result["date"] == "2027-01-01"
    assert result["total"] == 2413.04
    assert [(b["name"], b["quantity"], b["value"], b["date"]) for b in result["bonds"]] == [
        ("EDO053512", 4, 412.44, "2025-05-12"), ("COI092821", 20, 2000.60, "2024-09-21")]


@pytest.mark.parametrize("text", [
    "cokolwiek",
    statement(total="2 413,05"),                                  # does not add up
    statement(rows=ROWS + " PL0000333333 nieczytelny wiersz"),    # an ISIN was not read
    statement(rows=ROWS.replace("12.05.2035", "12.06.2035")),     # series and maturity differ
])
def test_refuses_uncertain_statement(text):
    with pytest.raises(app.InputError):
        app.parse_statement(text)


def test_only_missing_bonds_are_added():
    result = app.compare(app.parse_statement(statement()), {"EDO053512": 4, "COI092821": 5, "COI010115": 2})
    assert [(b["status"], b["add"]) for b in result["bonds"]] == [("same", 0), ("more", 15)]
    assert result["missing"] == [{"label": "COI0101/15", "have": 2}]


def test_existing_asset_is_updated(monkeypatch):
    calls = []

    class Admin:
        def call(self, method, path, body=None):
            calls.append((method, path.split("/")[3]))
            if method == "POST" and path.startswith("/api/v1/admin/profile-data"):
                raise app.UpstreamError("HTTP 409", 409)

    monkeypatch.setattr(app, "admin", Admin())
    monkeypatch.setattr(app, "bond_history", lambda *a: [])
    assert app.ensure_asset("EDO053512", "EDO0535/12", app.today()) == ("GF_EDO053512", False)
    assert calls == [("POST", "admin"), ("PATCH", "admin"), ("POST", "market-data")]
