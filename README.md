# ghostfolio-importer-pl

[![test](https://github.com/Rian31337/ghostfolio-importer-pl/actions/workflows/test.yml/badge.svg)](https://github.com/Rian31337/ghostfolio-importer-pl/actions/workflows/test.yml)

A small web page that imports Polish investments into [Ghostfolio](https://github.com/ghostfolio/ghostfolio):

- **XTB**: the full history export, including IKE, IKZE and OKI accounts
- **Polish treasury bonds** (obligacje skarbowe): the PDF account statement from Pekao

Upload a file, check the preview, click once. Everyone imports into their own portfolio. The page itself is in Polish.

```mermaid
flowchart LR
    A[XTB .zip or Pekao .pdf] --> B[Parse] --> C{Safety checks}
    C -- fail --> D[Refused, nothing changed]
    C -- pass --> E[Preview] -- confirm --> F[Ghostfolio]
    G[obligacje: bond prices] --> F
```

> [!WARNING]
> An XTB import **replaces all activities** of each account found in the file, including ones you added by hand.
> Accounts are matched by name. Back up Ghostfolio first.

## What it imports

### XTB

- Closed positions, as BUY + SELL
- Open positions, as BUY per lot
- Dividends, in the account currency
- Free cash, as the account balance

| File prefix | Ghostfolio account | Currency |
|---|---|---|
| `PLN_` | XTB | PLN |
| `IKE_` | XTB IKE | PLN |
| `IKZE_` | XTB IKZE | PLN |
| `OKI_` | XTB OKI | PLN |
| `USD_` | XTB USD | USD |
| `EUR_` | XTB EUR | EUR |
| `GBP_` | XTB GBP | GBP |

### Treasury bonds

- Bonds go to the account `Obligacje skarbowe`, one asset per series and purchase day (`EDO0535` bought on the 12th → `GF_EDO053512`).
- Only missing bonds are added, so the same statement can be uploaded again. Nothing is deleted: bonds that are no longer
  on the statement are listed, and you add the sale yourself.
- The purchase date is the maturity date minus the term of the bond. The purchase price is not on the statement: it defaults to
  100 zł and can be changed in the preview (for example 99.90 zł after a swap).
- Each asset gets its price history, and Ghostfolio then reads the current price from
  [maciekmm/obligacje](https://github.com/maciekmm/obligacje), which runs next to the importer. Prices are gross: without the
  19% tax and the early redemption fee.
- Supported: EDO, COI, TOS, DOR, ROR, ROS, ROD.

Missing accounts are created automatically.

## Quick start

You need Ghostfolio in Docker, behind a reverse proxy.

1. Configure and start:

   ```bash
   git clone https://github.com/Rian31337/ghostfolio-importer-pl.git
   cd ghostfolio-importer-pl
   cp .env.example .env      # fill in all values
   docker compose up -d --build
   ```

2. Serve it under the **same address as Ghostfolio**, at `/dodaj/`. See [`Caddyfile.example`](Caddyfile.example).
3. Sign in to Ghostfolio, then open `https://<your Ghostfolio>/dodaj/`.
   With OIDC enabled, the page starts the sign-in itself; afterwards open it again.
4. Upload a file:
   - **XTB:** export the **full history** (date from 2006-01-01) and upload the zip as it is.
   - **Pekao:** the PDF "Wyciąg ze stanu rachunku".

| Setting | Meaning |
|---|---|
| `GHOSTFOLIO_SECURITY_TOKEN` | Security token of an admin user |
| `GHOSTFOLIO_NETWORK` | Docker network Ghostfolio runs in |
| `GHOSTFOLIO_URL` | Ghostfolio's address inside that network |
| `ALLOWED_CLIENTS` | IP address the reverse proxy connects from. All others get a 403 |
| `BONDS_AS_EMERGENCY_FUND` | `true` tags a **new** bond account with Ghostfolio's "Exclude from Analysis" and "Emergency Fund" |

With `BONDS_AS_EMERGENCY_FUND=true` bonds stay out of the portfolio performance. The official Ghostfolio only
excludes the account; it does not add it to the emergency fund amount. (My private fork does.)

## Safety checks

An XTB file is refused before anything is deleted if:

- the file names or sheet layout are not recognised,
- an account that has activities would end up empty,
- the export starts later than the oldest activity already in Ghostfolio,
- the account currency does not match.

A statement is refused if a bond row cannot be read, the rows do not add up to the printed total, or a series does not match its
maturity date.

## Security and privacy

- The page uses the session of the person signed in to Ghostfolio, which is why it must share the address with it.
- The admin token is used only for shared data that regular users cannot create: bond assets, their prices and the XTB platform.
- Uploaded files are not stored. `.env` and exports are git-ignored; keep them private.

## Development

```bash
pip install openpyxl requests pytest
pytest
```

`app.py` is the web page and the bond import, `xtb.py` is the XTB import. All test data is made up.

## Status and limitations

This is the version I run in my homelab.

**Tested:**
- Parsing and the safety checks, by automated tests. CI also builds and starts the image.
- The setup above with the official Ghostfolio 3.112.0 and Caddy: both imports, each of them twice, with made-up files.
- In my own setup: this XTB parser with real exports (PLN, IKE, IKZE and USD accounts), and a real Pekao statement with EDO bonds.

**Not tested:** trades on an OKI account (only a new one with a deposit), EUR and GBP accounts, and other bond types than EDO and COI.

**Limitations:**
- Only `.PL`, `.US`, `.DE` and `.UK` tickers are mapped. Others are assumed to be in PLN; extend `SUFFIX_MAP` in `xtb.py`.
- XTB deposits, withdrawals, interest and taxes are not imported as separate entries.
- An XTB import is not atomic: if it fails midway, upload the file again. Activities Ghostfolio rejects are skipped and listed.
- Dependencies are not pinned.

**Used the old command line version?** It was replaced by this page, including `--dry-run` (now the preview). It is still in the
[history](https://github.com/Rian31337/ghostfolio-importer-pl/tree/76c5ae4f14f512c476c12e7804f77bac8aa7d09e). Account names did not change.

Not affiliated with XTB, Pekao or Ghostfolio.

## License

No license has been chosen yet, so all rights are reserved for now.
