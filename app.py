"""Import plikow do Ghostfolio: wyciag PDF z Biura Maklerskiego Pekao (obligacje skarbowe) i eksport z XTB (zip/xlsx).

Strona dziala w domenie Ghostfolio (/dodaj/), wiec uzywa sesji zalogowanej osoby: kazdy importuje tylko do swojego
portfela. Token admina (GHOSTFOLIO_SECURITY_TOKEN) sluzy wylacznie do wspolnych danych: aktywow obligacji i platformy XTB.

PDF to stan rachunku na dzien - dodawane jest tylko to, czego brakuje na koncie ACCOUNT_NAME, nic nie jest usuwane.
Eksport XTB zastepuje transakcje kont, ktore zawiera (xtb.py).
Pliki nie sa zapisywane.
"""
import base64
import binascii
import json
import os
import re
import subprocess
import tempfile
import threading
import urllib.error
import urllib.request
import zipfile
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import quote, urlencode
from zoneinfo import ZoneInfo

import requests

import xtb

GHOSTFOLIO_URL = os.environ.get("GHOSTFOLIO_URL", "http://ghostfolio:3333").rstrip("/")
TOKEN = os.environ.get("GHOSTFOLIO_SECURITY_TOKEN", "")
BONDS_URL = os.environ.get("BONDS_URL", "http://obligacje.internal:8080").rstrip("/")
ALLOWED_CLIENTS = set(os.environ.get("ALLOWED_CLIENTS", "").split(",")) | {"127.0.0.1"}
PORT = int(os.environ.get("PORT", "8080"))
ACCOUNT_NAME = "Obligacje skarbowe"
# Opcja: obligacje poza wynikiem portfela i w Emergency Fund (stale tagi systemowe Ghostfolio).
ACCOUNT_TAGS = [] if os.environ.get("BONDS_AS_EMERGENCY_FUND", "").lower() != "true" else [
                "f2e868af-8333-459f-b161-cbc6544c24bd",  # EXCLUDE_FROM_ANALYSIS
                "4452656d-9fa4-4bd0-ba38-70492e31d180"]  # EMERGENCY_FUND
TZ = ZoneInfo("Europe/Warsaw")

# typ -> okres w latach
TYPES = {"EDO": 10, "COI": 4, "TOS": 3, "DOR": 2, "ROR": 1, "ROS": 6, "ROD": 12}
SYMBOL_RE = re.compile(r"GF_([A-Z]{3}\d{4}\d{2})")
MAX_FILE = 5_000_000

NUM = r"(0|[1-9]\d{0,2}(?: \d{3})*)"
DATE = r"(\d{2}\.\d{2}\.\d{4})"
ISIN_RE = re.compile(r"\bPL\d{10}\b")
ROW_RE = re.compile(rf"\bPL\d{{10}} ([A-Z]{{3}}\d{{4}}) {NUM} {NUM} {NUM} {NUM},(\d{{2}}) {DATE} PLN\b")
HEADER_RE = re.compile(rf"WYCIĄG ZE STANU RACHUNKU NA DZIEŃ {DATE} w walucie PLN")

lock = threading.Lock()


class InputError(ValueError):
    pass


class AuthError(RuntimeError):
    pass


class UpstreamError(RuntimeError):
    def __init__(self, message, status=None):
        super().__init__(message)
        self.status = status


def request(method, url, body=None, headers=None):
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Accept": "application/json", "Content-Type": "application/json", **(headers or {})})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            text = r.read().decode()
    except urllib.error.HTTPError as e:
        raise UpstreamError(f"HTTP {e.code}: {e.read().decode(errors='replace')[:300]}", e.code)
    except OSError as e:
        raise UpstreamError(f"brak polaczenia: {e}")
    try:
        return json.loads(text) if text else None
    except ValueError:
        raise UpstreamError("nieprawidlowa odpowiedz (nie JSON)")


class Ghostfolio:
    """jwt = sesja uzytkownika; bez jwt = admin."""
    def __init__(self, jwt=None):
        self.user = bool(jwt)
        self.jwt = jwt

    def call(self, method, path, body=None):
        for attempt in (1, 2):
            if not self.jwt:
                self.jwt = request("POST", f"{GHOSTFOLIO_URL}/api/v1/auth/anonymous", {"accessToken": TOKEN})["authToken"]
            try:
                return request(method, f"{GHOSTFOLIO_URL}{path}", body, {"Authorization": f"Bearer {self.jwt}"})
            except UpstreamError as e:
                if e.status != 401:
                    raise
                if self.user:
                    raise AuthError
                if attempt == 2:
                    raise
                self.jwt = None

    def check_access(self):
        if "createActivity" not in self.call("GET", "/api/v1/user").get("permissions", []):
            raise AuthError

    def account_id(self, create=False):
        for a in self.call("GET", "/api/v1/account")["accounts"]:
            if a["name"] == ACCOUNT_NAME:
                return a["id"]
        if not create:
            return None
        return self.call("POST", "/api/v1/account",
                         {"name": ACCOUNT_NAME, "currency": "PLN", "balance": 0, "platformId": None,
                          "tags": ACCOUNT_TAGS})["id"]

    def holdings(self):
        """{seria + dzien zakupu: liczba sztuk} na koncie z obligacjami."""
        account = self.account_id()
        result = {}
        if not account:
            return result
        query = urlencode({"accounts": account})
        for a in self.call("GET", f"/api/v1/activities?{query}")["activities"]:
            match = SYMBOL_RE.fullmatch((a.get("assetProfile") or a.get("SymbolProfile") or {}).get("symbol", ""))
            if match and a["type"] in ("BUY", "SELL"):
                sign = 1 if a["type"] == "BUY" else -1
                result[match[1]] = result.get(match[1], 0) + sign * a["quantity"]
        return {k: v for k, v in result.items() if v > 0}


admin = Ghostfolio()


def today():
    return datetime.now(TZ).date()


def to_date(text):
    return datetime.strptime(text, "%d.%m.%Y").date()


def to_int(text):
    return int(text.replace(" ", ""))


def pdf_text(pdf):
    if not pdf.startswith(b"%PDF-"):
        raise InputError("To nie jest plik PDF.")
    try:
        r = subprocess.run(["pdftotext", "-raw", "-enc", "UTF-8", "-", "-"], input=pdf, capture_output=True, timeout=20)
    except subprocess.TimeoutExpired:
        raise InputError("Nie udało się odczytać tego PDF-a.")
    if r.returncode != 0:
        raise InputError("Nie udało się odczytać tego PDF-a. Może być uszkodzony albo zabezpieczony hasłem.")
    return r.stdout.decode(errors="replace")


def parse_statement(text):
    text = " ".join(text.split())
    header = HEADER_RE.search(text)
    section = re.search(r"OBLIGACJE SKARBOWE (.*?) Suma " + NUM + r",(\d{2})\b", text)
    if not header or not section:
        raise InputError("To nie wygląda na wyciąg ze stanu rachunku z Biura Maklerskiego Pekao z obligacjami w PLN.")
    bonds, total = {}, 0
    rows = ROW_RE.findall(section[1])
    for series, quantity, blocked, unconfirmed, zl, gr, maturity in rows:
        quantity, value, maturity = to_int(quantity), to_int(zl) * 100 + int(gr), to_date(maturity)
        if quantity < 1 or max(to_int(blocked), to_int(unconfirmed)) > quantity or series[3:] != f"{maturity:%m%y}":
            raise InputError(f"Nie udało się pewnie odczytać pozycji {series}. Nic nie dodano.")
        total += value
        years = TYPES.get(series[:3])
        name = f"{series}{maturity.day:02d}"
        bond = bonds.setdefault(name, {
            "name": name, "label": f"{series}/{maturity.day}", "quantity": 0, "value": 0,
            "date": maturity.replace(year=maturity.year - years).isoformat() if years else None})
        bond["quantity"] += quantity
        bond["value"] = round(bond["value"] + value / 100, 2)
    # Kontrola: kazdy ISIN odczytany, a wartosci sumuja sie do kwoty z wyciagu.
    if not rows or len(rows) != len(ISIN_RE.findall(section[1])) or total != to_int(section[2]) * 100 + int(section[3]):
        raise InputError("Odczytane pozycje nie zgadzają się z sumą na wyciągu. Nic nie dodano.")
    return {"date": to_date(header[1]).isoformat(), "total": total / 100, "bonds": list(bonds.values())}


def compare(statement, held):
    for b in statement["bonds"]:
        have = held.get(b["name"], 0)
        b["have"] = have
        b["add"] = max(b["quantity"] - have, 0) if b["date"] else 0
        b["status"] = ("unsupported" if not b["date"] else "new" if not have else "more" if b["add"]
                       else "same" if have == b["quantity"] else "less")
    names = {b["name"] for b in statement["bonds"]}
    statement["missing"] = [{"label": f"{n[:7]}/{int(n[7:])}", "have": q} for n, q in held.items() if n not in names]
    return statement


def bond_history(name, start, end):
    result = []
    while start <= end:
        stop = min(start + timedelta(days=364), end)
        query = urlencode({"from": start.isoformat(), "to": stop.isoformat()})
        result += request("GET", f"{BONDS_URL}/v1/bond/{name}/historical?{query}")["valuations"]
        start = stop + timedelta(days=1)
    return [{"date": v["date"], "marketPrice": v["price"]} for v in result]


def preview_pdf(gf, pdf):
    return {"kind": "bonds", **compare(parse_statement(pdf_text(pdf)), gf.holdings())}


def ensure_asset(name, label, day):
    """Tworzy albo odswieza aktywo (nazwa, scraper, historia cen). Zwraca (symbol, czy_utworzone)."""
    symbol = f"GF_{name}"
    try:
        history = bond_history(name, day, today())
    except UpstreamError as e:
        if e.status in (400, 404):
            raise InputError(f"Brak danych do wyceny obligacji {label}.")
        raise
    path = f"MANUAL/{quote(symbol)}"
    created = True
    try:
        admin.call("POST", f"/api/v1/admin/profile-data/{path}")
    except UpstreamError as e:
        # Ghostfolio zwraca 409 (starsze wersje 500), gdy aktywo juz istnieje.
        # Przy innym bledzie nie uda sie tez PATCH ponizej.
        if e.status not in (400, 409, 500):
            raise
        created = False
    try:
        admin.call("PATCH", f"/api/v1/admin/profile-data/{path}", {
            "name": label, "currency": "PLN", "assetClass": "FIXED_INCOME", "assetSubClass": "BOND",
            "scraperConfiguration": {
                "url": f"{BONDS_URL}/v1/bond/{name}/valuation", "selector": "$.price", "locale": "en-US",
                "mode": "instant", "headers": {"Accept": "application/json"}},
        })
        admin.call("POST", f"/api/v1/market-data/{path}", {"marketData": history})
    except UpstreamError:
        if created:
            remove_asset(symbol)
        raise
    return symbol, created


def remove_asset(symbol):
    try:
        admin.call("DELETE", f"/api/v1/admin/profile-data/MANUAL/{quote(symbol)}")
    except UpstreamError as e:
        print(f"nie usunieto pustego aktywa {symbol}: {e}", flush=True)


def add(gf, account, bond, price):
    symbol, created = ensure_asset(bond["name"], bond["label"], date.fromisoformat(bond["date"]))
    try:
        gf.call("POST", "/api/v1/activities", {
            "accountId": account, "currency": "PLN", "dataSource": "MANUAL", "symbol": symbol, "type": "BUY",
            "assetClass": "FIXED_INCOME", "assetSubClass": "BOND", "date": f"{bond['date']}T00:00:00.000Z",
            "quantity": bond["add"], "unitPrice": price, "fee": 0, "updateAccountBalance": False})
    except UpstreamError:
        if created:
            remove_asset(symbol)
        raise


def import_pdf(gf, pdf, prices):
    statement = preview_pdf(gf, pdf)
    todo = [b for b in statement["bonds"] if b["add"]]
    for b in todo:
        price = prices.get(b["name"], 100) if isinstance(prices, dict) else None
        if type(price) not in (int, float) or not 0 < price <= 100:
            raise InputError(f"Cena zakupu {b['label']} musi być większa od 0 i nie wyższa niż 100 zł.")
        b["price"] = price
    if todo:
        account = gf.account_id(create=True)
        for b in todo:
            add(gf, account, b, b["price"])
    return {"added": [f"{b['label']} ({b['add']} szt.)" for b in todo], "skipped": []}


XTB_PROBLEMS = {
    "currency": "waluta konta w Ghostfolio jest inna niż w eksporcie.",
    "empty": "eksport nie zawiera żadnych transakcji, a w Ghostfolio już jakieś są.",
    "partial": "eksport nie obejmuje całej historii. Wyeksportuj dane z XTB od 01.01.2006.",
}


def read_xtb(gf, data, name):
    """Parsuje eksport i sprawdza go z portfelem uzytkownika. Niczego nie zapisuje."""
    client = xtb.Ghostfolio(gf.jwt)
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, name)
        with open(path, "wb") as f:
            f.write(data)
        try:
            parsed = xtb.parse_export(path)
        except xtb.ImportRefused as e:
            raise InputError(f"Nie rozpoznano eksportu z XTB. Nic nie zmieniono. Szczegóły: {e}")
        except (zipfile.BadZipFile, KeyError, ValueError, TypeError, AttributeError) as e:
            print(f"blad odczytu eksportu XTB: {e!r}", flush=True)
            raise InputError("Nie udało się odczytać pliku z XTB. Nic nie zmieniono.")
    problems = [f"{account}: {XTB_PROBLEMS[code]}" for code, account, _ in xtb.check(client, parsed)]
    return client, parsed, problems


def preview_xtb(gf, data, name):
    _, parsed, problems = read_xtb(gf, data, name)
    return {"kind": "xtb", "problems": problems, "accounts": [
        {"name": p["account_name"], "currency": p["currency"], "count": len(p["activities"]),
         "existing": p["existing_count"], "balance": p["balance"], "date": p["balance_date"]} for p in parsed]}


def import_xtb(gf, data, name):
    client, parsed, problems = read_xtb(gf, data, name)
    if problems:
        raise InputError(" ".join(problems))
    platform = xtb.Ghostfolio().platform_id() if any(p["account_id"] is None for p in parsed) else None
    skipped = xtb.write(client, parsed, platform)
    return {"added": [f"{p['account_name']} ({len(p['activities'])} transakcji)" for p in parsed],
            "skipped": [f"{a['type']} {a['symbol']} {a['date'][:10]}" for a in skipped]}


def handle_file(gf, body, save):
    try:
        data = base64.b64decode(body.get("file") or "", validate=True)
    except (TypeError, ValueError, binascii.Error):
        raise InputError("Nieprawidłowy plik.")
    name = os.path.basename(str(body.get("name") or "").replace("\\", "/"))
    if data.startswith(b"%PDF-"):
        return import_pdf(gf, data, body.get("prices") or {}) if save else preview_pdf(gf, data)
    if data.startswith(b"PK") and re.fullmatch(r"[^\x00]{1,200}\.(zip|xlsx)", name, re.IGNORECASE):
        return import_xtb(gf, data, name) if save else preview_xtb(gf, data, name)
    raise InputError("Ten plik nie jest obsługiwany. Wgraj wyciąg PDF z Pekao albo eksport z XTB (ZIP lub XLSX).")


PAGE = """<!doctype html><html lang="pl"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Dodaj dane do Ghostfolio</title>
<style>
body{font-family:system-ui,sans-serif;background:#1c1b1a;color:#e8e6e3;margin:0;padding:2rem 1rem}
main{max-width:760px;margin:auto}h1{font-weight:600}a{color:#93c5fd}
[hidden]{display:none!important}#drop{display:block;border:2px dashed #555;border-radius:12px;padding:2rem 1rem;text-align:center;cursor:pointer}
#drop.over,#drop:focus-within{border-color:#3b82f6}#drop input{display:block;margin:1rem auto 0;font:inherit;color:inherit;max-width:100%}
button{background:#3b82f6;color:#fff;border:0;border-radius:8px;padding:.8rem 1.4rem;font:inherit;cursor:pointer}
button:disabled{opacity:.5;cursor:default}
.bond{background:#292826;border-radius:8px;padding:.8rem 1rem;margin:.6rem 0;display:flex;flex-wrap:wrap;gap:.8rem;align-items:center;justify-content:space-between}
.bond small,.hint{color:#9a9792}.bond input{width:6rem;background:#1c1b1a;color:inherit;border:1px solid #444;border-radius:8px;padding:.5rem;font:inherit}
.ok,.bond .new,.bond .more{color:#4ade80}.bond .less,.bond .missing,.bond .unsupported{color:#fbbf24}.err{color:#f87171}#msg{min-height:1.4rem;margin:1rem 0}
</style></head><body><main>
<h1>Dodaj dane do Ghostfolio</h1>
<label id="drop">Wybierz lub upuść plik: wyciąg PDF z Pekao albo eksport z XTB (ZIP)<input id="file" type="file" accept=".pdf,.zip,.xlsx"></label>
<div id="msg" role="status"></div><div id="preview"></div>
<button id="add" hidden>Dodaj do Ghostfolio</button>
<div class="hint"><p><b>Pekao:</b> dodawane są tylko brakujące obligacje, więc ten sam wyciąg można wgrać ponownie.</p>
<p><b>XTB:</b> wyeksportuj całą historię (od 01.01.2006). Import zastępuje transakcje na kontach z pliku.</p>
<p>Dane trafiają do portfela osoby zalogowanej w Ghostfolio. Pliki nie są zapisywane. <a href="/">Otwórz Ghostfolio</a></p></div>
<script>
const $=id=>document.getElementById(id);let file=null;
const zl=v=>v.toLocaleString('pl-PL',{style:'currency',currency:'PLN'}),day=d=>d.split('-').reverse().join('.');
function msg(t,c){$('msg').textContent=t;$('msg').className=c||''}
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
let jwt=null;const token=()=>jwt;
// Sesja moze byc w pamieci karty albo przegladarki, a jedna z nich moze byc juz niewazna.
async function findToken(){
 for(const t of new Set([sessionStorage.getItem('auth-token'),localStorage.getItem('auth-token')])){
  if(t&&(await fetch('/api/v1/user',{headers:{Authorization:'Bearer '+t}})).ok)return t}
 return null}
// Bez waznej sesji: logowanie OIDC, najwyzej raz na minute (bez petli). Strona logowania forka wraca potem tutaj.
async function start(){
 $('drop').hidden=true;msg('Sprawdzanie logowania…');
 try{jwt=await findToken();
  if(jwt){sessionStorage.removeItem('importerLoginAt');$('drop').hidden=false;return msg('')}
  const info=await(await fetch('/api/v1/info')).json();
  if(info.globalPermissions?.includes('enableAuthOidc')&&Date.now()-(sessionStorage.getItem('importerLoginAt')||0)>60000){
   sessionStorage.setItem('importerLoginAt',Date.now());msg('Logowanie…');location.href='/api/auth/oidc';return}
  login()}
 catch{msg('Ghostfolio nie odpowiada. Odśwież stronę za chwilę.','err')}}
function login(){$('drop').hidden=$('add').hidden=true;$('preview').innerHTML='<p><a href="/">Zaloguj się do Ghostfolio</a>, a potem wróć na tę stronę.</p>';msg('Nie jesteś zalogowany w Ghostfolio albo nie masz do niego dostępu.','err')}
async function api(path,body){
 const r=await fetch(path,{method:'POST',headers:{'Content-Type':'application/json',Authorization:'Bearer '+token()},body:JSON.stringify(body)});
 let d;try{d=await r.json()}catch{throw Error('Serwer nie odpowiada. Spróbuj ponownie za chwilę.')}
 if(r.status==401){login();throw null}
 if(!r.ok)throw Error(d.error);return d}
const status={new:b=>`do dodania: ${b.add} szt.`,more:b=>`do dodania: ${b.add} szt. (w Ghostfolio jest ${b.have})`,same:()=>'już jest w Ghostfolio',
 less:b=>`w Ghostfolio jest więcej: ${b.have} szt. – dodaj tam sprzedaż`,unsupported:()=>'nieobsługiwany rodzaj, pominięto'};
function showXtb(d){
 $('preview').innerHTML=d.accounts.map(a=>`<div class="bond"><div><b>${esc(a.name)}</b> · ${a.count} transakcji<br>
 <small>${a.existing?`zastąpi ${a.existing} obecnych transakcji`:'nowe dane'}${a.balance==null?'':` · gotówka ${a.balance.toLocaleString('pl-PL',{style:'currency',currency:a.currency})}`} · stan na ${day(a.date||'')}</small></div></div>`).join('');
 $('add').hidden=!!d.problems.length;
 if(d.problems.length)return msg('Nie można zaimportować. '+d.problems.join(' '),'err');
 msg(d.accounts.some(a=>a.existing)?'Sprawdź dane. Transakcje na tych kontach zostaną usunięte i wczytane od nowa z pliku, także te poprawione ręcznie.':'Sprawdź dane przed dodaniem.')}
function show(d){if(d.kind=='xtb')return showXtb(d);
 $('preview').innerHTML=`<p>Stan na ${day(d.date)}, wartość <b>${zl(d.total)}</b></p>`+d.bonds.map(b=>`<div class="bond"><div><b>${b.label}</b> · ${b.quantity} szt. · ${zl(b.value)}<br>
 <small>${b.date?'zakup '+day(b.date):''}</small> <small class="${b.status}">${status[b.status](b)}</small></div>
 ${b.add?`<label><small>Cena zakupu (zł/szt.)</small><br><input type="number" min="0.01" max="100" step="0.01" value="100" data-name="${b.name}"></label>`:''}</div>`).join('')
 +d.missing.map(b=>`<div class="bond"><div><b>${b.label}</b> · ${b.have} szt.<br><small class="missing">brak na wyciągu – jeśli to wykup, dodaj sprzedaż w Ghostfolio</small></div></div>`).join('');
 const n=d.bonds.some(b=>b.add);$('add').hidden=!n;
 msg(n?'Sprawdź dane. Przy zamianie obligacji popraw cenę, np. na 99,90 zł.':'Nie ma nic nowego do dodania.')}
async function load(f){file=null;$('add').hidden=true;$('preview').innerHTML='';if(!f)return msg('');
 if(f.size>__MAX__)return msg('Plik jest za duży (maks. 5 MB).','err');msg('Odczytywanie…');
 try{const data=await new Promise((ok,no)=>{const r=new FileReader();r.onload=()=>ok(r.result.split(',')[1]||'');r.onerror=()=>no(Error('Nie udało się odczytać pliku.'));r.readAsDataURL(f)});
  const d=await api('api/preview',{file:data,name:f.name});file={file:data,name:f.name};show(d)}catch(e){if(e)msg(e.message,'err')}}
$('file').onchange=e=>load(e.target.files[0]);
$('drop').ondragover=e=>{e.preventDefault();$('drop').classList.add('over')};
$('drop').ondragleave=()=>$('drop').classList.remove('over');
$('drop').ondrop=e=>{e.preventDefault();$('drop').classList.remove('over');load(e.dataTransfer.files[0])};
$('add').onclick=async()=>{const prices={};for(const i of document.querySelectorAll('[data-name]')){if(!i.reportValidity())return;prices[i.dataset.name]=i.valueAsNumber}
 $('add').disabled=$('file').disabled=true;msg('Dodawanie do Ghostfolio…');
 try{const d=await api('api/import',{...file,prices});$('add').hidden=true;$('preview').innerHTML='';$('file').value='';
  msg((d.added.length?'Dodano: '+d.added.join(', ')+'.':'Nie było nic nowego do dodania.')+(d.skipped.length?' Ghostfolio odrzuciło: '+d.skipped.join(', ')+'. Dodaj je ręcznie.':''),d.skipped.length?'err':'ok')}
 catch(e){if(e)msg(e.message+' Możesz wgrać ten sam plik ponownie, nic się nie zdubluje.','err')}
 $('add').disabled=$('file').disabled=false};
start();
</script></main></body></html>""".replace("__MAX__", str(MAX_FILE))


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def send(self, code, body, ctype="application/json"):
        data = (body if isinstance(body, str) else json.dumps(body, ensure_ascii=False)).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def allowed(self):
        # Aplikacja pisze do Ghostfolio jako admin, a port jest widoczny w LAN: wpuszczamy tylko reverse proxy.
        if self.client_address[0] in ALLOWED_CLIENTS:
            return True
        print(f"odrzucono polaczenie z {self.client_address[0]}", flush=True)
        self.send(403, {"error": "Wejdź przez adres Ghostfolio, ścieżka /dodaj/."})
        return False

    def handle_api(self, body, save):
        auth = self.headers.get("Authorization", "")
        try:
            if not re.fullmatch(r"Bearer [\w-]+\.[\w-]+\.[\w-]+", auth):
                raise AuthError
            gf = Ghostfolio(auth.removeprefix("Bearer "))
            gf.check_access()
            with lock:
                result = handle_file(gf, body, save)
            self.send(200, result)
        except AuthError:
            self.send(401, {"error": "Zaloguj się do Ghostfolio."})
        except InputError as e:
            self.send(400, {"error": str(e)})
        except (UpstreamError, requests.RequestException) as e:
            print(f"{self.path}: {e}", flush=True)
            self.send(502, {"error": f"Błąd Ghostfolio lub wyceny: {e}"})

    def do_GET(self):
        if not self.allowed():
            return
        if self.path == "/healthz":
            self.send(200, "ok", "text/plain")
        elif self.path == "/":
            self.send(200, PAGE, "text/html")
        else:
            self.send(404, {"error": "Nie ma takiej strony."})

    def do_POST(self):
        if not self.allowed():
            return
        if self.path not in ("/api/preview", "/api/import"):
            return self.send(404, {"error": "Nie ma takiej strony."})
        # Wymog JSON blokuje formularze z obcych stron (CSRF).
        if self.headers.get_content_type() != "application/json":
            return self.send(415, {"error": "Wymagany JSON."})
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length > MAX_FILE * 1.4:
                self.close_connection = True
                return self.send(413, {"error": "Plik jest za duży (maks. 5 MB)."})
            body = json.loads(self.rfile.read(length))
        except ValueError:
            body = None
        if not isinstance(body, dict):
            return self.send(400, {"error": "Nieprawidłowe dane."})
        self.handle_api(body, save=self.path == "/api/import")


if __name__ == "__main__":
    ThreadingHTTPServer(("0.0.0.0", PORT), Handler).serve_forever()
