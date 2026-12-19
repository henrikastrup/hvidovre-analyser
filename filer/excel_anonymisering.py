# -*- coding: utf-8 -*-
"""
Excel-anonymisering
===================
Tre faner:

1. Anonymisér   Laver anonymiserede kopier af alle Excel-filer i en mappe i
                "<mappe> anonymiseret". Følsomme værdier erstattes med faste koder
                (fx Person_0017). Nøglefilen kan beskyttes med adgangskode.
2. Gendan       Sætter de oprindelige værdier tilbage i en anonymiseret fil - også
                efter den er bearbejdet (nye kolonner, ændrede tal, sorteret osv.).
3. Kontrol-scan Scanner vilkårlige Excel-/CSV-filer for CPR-numre, e-mails og
                telefonnumre - også i skjulte ark, kommentarer, formler,
                pivot-cache og filegenskaber.

Kræver:  python -m pip install openpyxl
Adgangskode på nøglefilen bruger Excel selv (skal være installeret) - intet ekstra.
"""

import csv
import datetime
import glob
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import traceback
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    import openpyxl
    from openpyxl.packaging.custom import StringProperty
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
except ImportError:
    _r = tk.Tk()
    _r.withdraw()
    messagebox.showerror(
        "Mangler openpyxl",
        "Pakken openpyxl mangler.\n\nKør denne kommando i PowerShell:\n\npython -m pip install openpyxl",
    )
    sys.exit(1)


# ---------------------------------------------------------------------------
# Indstillinger - ret gerne her
# ---------------------------------------------------------------------------

OUT_SUFFIX = " anonymiseret"     # tilføjes til mappe- og filnavne
RESTORE_SUFFIX = " gendannet"    # tilføjes til gendannede filer
INFO_SHEET = "_anonymisering"    # info-ark i de anonymiserede filer
KEY_PROP = "Anonymisering-noegle-id"
MAX_HEADER_ROW = 15              # overskriftsrækken skal ligge blandt de øverste N rækker
CONTENT_THRESHOLD = 0.8          # andel af værdier der skal ligne CPR/e-mail/tlf.
MAX_FINDINGS = 10000             # kontrol-scan stopper efter så mange fund

# Kategori -> (visningsnavn, kode-præfiks)
CATEGORIES = {
    "CPR": ("CPR-nummer", "CPR"),
    "NAVN": ("Navn", "Person"),
    "MEDARB": ("Medarbejder-id", "Medarb"),
    "FODSEL": ("Fødselsdato", "Fødsel"),
    "ADRESSE": ("Adresse", "Adresse"),
    "ARBEJDSSTED": ("Arbejdssted", "Arbejdssted"),
    "AFDELING": ("Afdeling", "Afdeling"),
    "EMAIL": ("E-mail", "Email"),
    "TELEFON": ("Telefon", "Tlf"),
    "ANDET": ("Andet følsomt", "Skjult"),
}
LABEL_TO_CAT = {v[0]: k for k, v in CATEGORIES.items()}

# Nøgleord i overskrifter. Små bogstaver. Ord på 3 tegn eller derunder skal stå
# som selvstændigt ord (fx "by", "afd", "tlf"); længere ord må indgå i sammensatte ord.
KEYWORDS = {
    "CPR": ["cpr", "personnummer", "personnr", "fødselsnummer", "cpr-nr"],
    "FODSEL": ["fødselsdato", "fødselsdag", "født"],
    "EMAIL": ["email", "e-mail", "mail"],
    "TELEFON": ["telefon", "tlf", "mobil", "phone", "mobilnr"],
    "MEDARB": ["medarbejdernummer", "medarbejdernr", "medarbnr", "mednr", "medarb.nr",
               "medarbejder id", "medarbejderid", "medarbejder-id", "ansatnr", "ansættelsesnr",
               "lønnummer", "lønnr", "tjenestenummer", "tjenestenr", "initialer",
               "brugernavn", "bruger-id", "brugerid", "az-ident", "ad-bruger", "ident"],
    "AFDELING": ["afdeling", "afd", "team", "sektion", "omkostningssted", "organisation",
                 "orgenhed", "org.enhed", "org enhed"],
    "ARBEJDSSTED": ["arbejdssted", "arbejdsplads", "institution", "tjenestested",
                    "driftssted", "lokation", "matrikel"],
    "ADRESSE": ["adresse", "vejnavn", "gade", "postnummer", "postnr", "bopæl", "by",
                "husnr", "postdistrikt", "bynavn"],
    "NAVN": ["navn", "fornavn", "efternavn", "mellemnavn", "name", "leder", "chef",
             "medarbejder", "borger", "pårørende", "kontaktperson", "sagsbehandler"],
}
NEGATIVE_WORDS = ["antal", "beløb", "sum", "procent", "pct", "andel", "gennemsnit",
                  "total", "timer", "kr.", "dato", "periode", "nøgletal"]
GENERIC_TAIL = {"navn", "name"}
NAME_TOKEN_SKIP = {"van", "von", "der", "den", "del", "til", "fra", "med", "og"}

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


# ---------------------------------------------------------------------------
# CPR, e-mail og telefon
# ---------------------------------------------------------------------------

CPR_RE = re.compile(r"^(\d{6})[- ]?(\d{4})$")
CPR_IN_TEXT_RE = re.compile(r"(?<![\d])(\d{6})([- ]?)(\d{4})(?![\d])")
EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+\.[\w.-]+$")
EMAIL_IN_TEXT_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]*\w")
PHONE_RE = re.compile(r"^(\+45\s?|0045\s?)?\d{2}\s?\d{2}\s?\d{2}\s?\d{2}$")
PHONE_IN_TEXT_RE = re.compile(
    r"(?<![\d+])(?:(?:\+45|0045) ?\d{8}|(?:(?:\+45|0045) ?)?\d{2} \d{2} \d{2} \d{2})(?!\d)")


def cpr_info(s):
    """None hvis s (10 cifre) ikke kan være et CPR-nummer.
    Ellers True/False for om modulus 11-kontrollen passer.

    Tjekker: gyldig dato (inkl. skudår), århundrede ud fra 7. ciffer og at
    fødselsdatoen ikke ligger i fremtiden. Modulus 11 er ikke et krav (bruges
    ikke for alle numre efter 2007), men giver højere sikkerhed."""
    if len(s) != 10 or not s.isdigit():
        return None
    dd, mm, yy, d7 = int(s[:2]), int(s[2:4]), int(s[4:6]), int(s[6])
    if d7 <= 3:
        year = 1900 + yy
    elif d7 in (4, 9):
        year = (2000 if yy <= 36 else 1900) + yy
    else:                       # 5-8: 2000-2057 eller 1858-1899 (afvises)
        if yy > 57:
            return None
        year = 2000 + yy
    try:
        born = datetime.date(year, mm, dd)
    except ValueError:
        return None
    if born > datetime.date.today():
        return None
    return sum(int(a) * w for a, w in zip(s, (4, 3, 2, 7, 6, 5, 4, 3, 2, 1))) % 11 == 0


def valid_cpr(s):
    return cpr_info(s) is not None


def cpr_digits(v):
    """Returnér CPR som 10 cifre, hvis v ligner et CPR-nummer, ellers None."""
    if isinstance(v, bool):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, int):
        s = str(v)
        if len(s) == 9:          # Excel har fjernet foranstillet 0
            s = "0" + s
        return s if valid_cpr(s) else None
    if isinstance(v, str):
        m = CPR_RE.match(v.strip())
        if m:
            s = m.group(1) + m.group(2)
            return s if valid_cpr(s) else None
    return None


def is_email(v):
    return isinstance(v, str) and bool(EMAIL_RE.match(v.strip()))


def is_phone_text(v):
    if not isinstance(v, str):
        return False
    s = v.strip()
    return bool(PHONE_RE.match(s)) and (" " in s or s.startswith("+") or s.startswith("00"))


def normalize_header(h):
    return re.sub(r"\s+", " ", str(h).strip().lower().replace("_", " "))


def classify_header(header):
    """Returnér (kategori, nøgleord) ud fra overskriften, eller (None, None)."""
    if header is None or str(header).strip() == "":
        return None, None
    h = normalize_header(header)
    tokens = re.findall(r"[a-zæøå0-9]+", h)
    hits = []
    for cat, words in KEYWORDS.items():
        for w in words:
            if len(w) <= 3:
                for m in re.finditer(r"(?<![a-zæøå])" + re.escape(w) + r"(?![a-zæøå])", h):
                    hits.append((m.end(), cat, w))
            else:
                start = 0
                while True:
                    i = h.find(w, start)
                    if i < 0:
                        break
                    hits.append((i + len(w), cat, w))
                    start = i + 1
    if not hits:
        return None, None
    if not any(c == "FODSEL" for _, c, _ in hits):
        if any(n in tokens or (len(n) > 4 and n in h) for n in NEGATIVE_WORDS):
            return None, None
    hits.sort()
    end, cat, w = hits[-1]
    if w in GENERIC_TAIL:
        earlier = [x for x in hits if x[2] not in GENERIC_TAIL and x[0] <= end - len(w)]
        if earlier:
            end, cat, w = earlier[-1]
    return cat, w


def is_empty(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def find_header_row(rows):
    top = rows[:MAX_HEADER_ROW]
    counts = [sum(1 for c in r if not is_empty(c)) for r in top]
    if not counts or max(counts) < 2:
        return None
    max_count = max(counts)
    for i, r in enumerate(top):
        cells = [c for c in r if not is_empty(c)]
        if len(cells) < 2:
            continue
        texts = [c for c in cells if isinstance(c, str)]
        if len(texts) / len(cells) < 0.8:
            continue
        if len(cells) < 0.6 * max_count:
            continue
        return i
    return None


# ---------------------------------------------------------------------------
# Excel-kryptering via Excel selv (ingen ekstra pakker)
# ---------------------------------------------------------------------------

class KeyPasswordError(Exception):
    pass


PS_EXCEL = r'''
$ErrorActionPreference = "Stop"
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    if ($env:ANON_MODE -eq "encrypt") {
        $wb = $xl.Workbooks.Open($env:ANON_SRC)
        $wb.SaveAs($env:ANON_DST, 51, $env:ANON_PW)
    } else {
        $wb = $xl.Workbooks.Open($env:ANON_SRC, 0, $true, 5, $env:ANON_PW)
        $wb.SaveAs($env:ANON_DST, 51, "")
    }
    $wb.Close($false)
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
'''


def is_encrypted(path):
    """Krypterede Office-filer er OLE-containere i stedet for zip."""
    with open(path, "rb") as f:
        return f.read(4) == b"\xd0\xcf\x11\xe0"


def _run_excel(mode, src, dst, password):
    env = dict(os.environ, ANON_MODE=mode, ANON_SRC=str(src), ANON_DST=str(dst), ANON_PW=password)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS_EXCEL],
                           env=env, capture_output=True, text=True, errors="replace", timeout=300,
                           creationflags=NO_WINDOW)
    except FileNotFoundError:
        raise RuntimeError("PowerShell blev ikke fundet.")
    if r.returncode != 0 or not Path(dst).exists():
        err = (r.stderr or r.stdout or "").strip()
        if mode == "decrypt":
            raise KeyPasswordError("Nøglefilen kunne ikke åbnes - forkert adgangskode?")
        raise RuntimeError("Excel kunne ikke kryptere nøglefilen. Er Excel installeret?\n\n" + err[-500:])


def excel_encrypt(src, dst, password):
    _run_excel("encrypt", src, dst, password)


def excel_decrypt(src, dst, password):
    _run_excel("decrypt", src, dst, password)


# ---------------------------------------------------------------------------
# Nøglefil
# ---------------------------------------------------------------------------

class KeyData:
    """Indholdet af en nøglefil: koder <-> oprindelige værdier."""

    def __init__(self):
        self.maps = {c: {} for c in CATEGORIES}       # kategori -> norm -> kode
        self.originals = {c: {} for c in CATEGORIES}  # kategori -> kode -> original
        self.counters = {c: 0 for c in CATEGORIES}
        self.key_id = "N-" + secrets.token_hex(4).upper()
        self.created = datetime.datetime.now().strftime("%d-%m-%Y %H:%M")
        self.folder = ""
        self.files = []        # [anonymiseret fil, oprindelig fil, dato]
        self.encrypted = False

    @staticmethod
    def norm(cat, v):
        if cat == "CPR":
            d = cpr_digits(v)
            if d:
                return d
        if isinstance(v, (datetime.datetime, datetime.date)):
            return v.strftime("%Y-%m-%d")
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return re.sub(r"\s+", " ", str(v).strip()).casefold()

    @staticmethod
    def stored(v):
        if isinstance(v, float) and v.is_integer():
            return int(v)
        if isinstance(v, str):
            return v.strip()
        return v

    def code(self, cat, v):
        key = self.norm(cat, v)
        m = self.maps[cat]
        if key not in m:
            self.counters[cat] += 1
            c = f"{CATEGORIES[cat][1]}_{self.counters[cat]:04d}"
            m[key] = c
            self.originals[cat][c] = self.stored(v)
        return m[key]

    def lookup(self):
        """kode (casefold) -> (kategori, original)"""
        out = {}
        for cat, d in self.originals.items():
            for code, orig in d.items():
                out[str(code).casefold()] = (cat, orig)
        return out

    def count(self):
        return sum(len(d) for d in self.originals.values())

    # -- læs / skriv --
    @classmethod
    def load(cls, path, password=None):
        kd = cls()
        path = Path(path)
        if not path.exists():
            return kd
        tmpdir = None
        try:
            if is_encrypted(path):
                if not password:
                    raise KeyPasswordError("Nøglefilen er beskyttet med adgangskode.")
                tmpdir = tempfile.mkdtemp(prefix="anon_")
                plain = Path(tmpdir) / "n.xlsx"
                excel_decrypt(path, plain, password)
                kd.encrypted = True
            else:
                plain = path
            wb = openpyxl.load_workbook(plain)
            ws = wb["Nøgle"] if "Nøgle" in wb.sheetnames else wb.worksheets[0]
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 0 or not row or row[0] is None or len(row) < 3:
                    continue
                label, code, orig = row[0], row[1], row[2]
                cat = LABEL_TO_CAT.get(label, label if label in CATEGORIES else None)
                if not cat or not code:
                    continue
                orig = cls.stored(orig)
                kd.maps[cat][cls.norm(cat, orig)] = code
                kd.originals[cat][code] = orig
                m = re.search(r"_(\d+)$", str(code))
                if m:
                    kd.counters[cat] = max(kd.counters[cat], int(m.group(1)))
            if "Info" in wb.sheetnames:
                info = {r[0]: r[1] for r in wb["Info"].iter_rows(values_only=True) if r and r[0]}
                kd.key_id = info.get("Nøgle-id") or kd.key_id
                kd.created = info.get("Oprettet") or kd.created
                kd.folder = info.get("Mappe") or ""
            if "Filer" in wb.sheetnames:
                kd.files = [list(r[:3]) for i, r in enumerate(wb["Filer"].iter_rows(values_only=True))
                            if i > 0 and r and r[0]]
            wb.close()
        finally:
            if tmpdir:
                shutil.rmtree(tmpdir, ignore_errors=True)
        return kd

    def save(self, path, password=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Nøgle"
        ws.append(["Kategori", "Kode", "Original"])
        for cat in CATEGORIES:
            for code, orig in sorted(self.originals[cat].items()):
                ws.append([CATEGORIES[cat][0], code, orig])
                c = ws.cell(row=ws.max_row, column=3)
                if isinstance(orig, (datetime.datetime, datetime.date)):
                    c.number_format = "dd-mm-yyyy"
                elif isinstance(orig, str):
                    c.number_format = "@"
        ws.freeze_panes = "A2"
        for col, w in zip("ABC", (18, 16, 40)):
            ws.column_dimensions[col].width = w

        wf = wb.create_sheet("Filer")
        wf.append(["Anonymiseret fil", "Oprindelig fil", "Anonymiseret"])
        for r in self.files:
            wf.append(r)
        for col, w in zip("ABC", (50, 50, 18)):
            wf.column_dimensions[col].width = w

        wi = wb.create_sheet("Info")
        for k, v in (("Nøgle-id", self.key_id), ("Mappe", self.folder), ("Oprettet", self.created),
                     ("Sidst opdateret", datetime.datetime.now().strftime("%d-%m-%Y %H:%M")),
                     ("Bemærk", "Indeholder de oprindelige følsomme værdier. Del aldrig denne fil.")):
            wi.append([k, v])
        wi.column_dimensions["A"].width = 18
        wi.column_dimensions["B"].width = 70
        for s in (ws, wf, wi):
            for c in s[1]:
                c.font = Font(bold=True)
        wb.properties.creator = "Excel-anonymisering"

        path = Path(path)
        if password:
            tmpdir = tempfile.mkdtemp(prefix="anon_")
            try:
                plain = Path(tmpdir) / "n.xlsx"
                wb.save(plain)
                tmp_out = Path(tmpdir) / "krypteret.xlsx"
                excel_encrypt(plain, tmp_out, password)
                shutil.copyfile(tmp_out, path)
            finally:
                shutil.rmtree(tmpdir, ignore_errors=True)
        else:
            wb.save(path)


# ---------------------------------------------------------------------------
# Anonymisering - scanning
# ---------------------------------------------------------------------------

@dataclass
class ColInfo:
    idx: int
    header: str
    category: str = None
    reason: str = ""
    enabled: bool = False
    n_values: int = 0


@dataclass
class SheetInfo:
    name: str
    hidden: bool = False
    status: str = "ok"          # ok / fejl / tom
    message: str = ""
    header_row: int = None
    warnings: list = field(default_factory=list)
    cols: list = field(default_factory=list)
    rows: list = field(default_factory=list)
    include: bool = True


@dataclass
class FileInfo:
    path: Path
    rel: Path
    status: str = "ok"
    message: str = ""
    sheets: list = field(default_factory=list)


def analyze_column(values, header):
    col = ColInfo(idx=0, header=header)
    vals = [v for v in values if not is_empty(v)]
    col.n_values = len(vals)
    cat, kw = classify_header(header)
    if cat:
        col.category, col.reason, col.enabled = cat, f'overskrift ("{kw}")', True
        return col
    if vals:
        n = len(vals)
        for cat, test in (("CPR", cpr_digits), ("EMAIL", is_email), ("TELEFON", is_phone_text)):
            share = sum(1 for v in vals if test(v)) / n
            if share >= CONTENT_THRESHOLD:
                col.category, col.enabled = cat, True
                col.reason = f"indhold ({share:.0%} ligner {CATEGORIES[cat][0].lower()})"
                return col
    return col


def formulas_without_cache(path, sheet_values):
    missing = {}
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    except Exception:
        return missing
    try:
        for ws in wb.worksheets:
            vals = sheet_values.get(ws.title)
            if vals is None:
                continue
            n = 0
            for r, row in enumerate(ws.iter_rows(values_only=True)):
                for c, v in enumerate(row):
                    if isinstance(v, str) and v.startswith("="):
                        cached = vals[r][c] if r < len(vals) and c < len(vals[r]) else None
                        if cached is None:
                            n += 1
            if n:
                missing[ws.title] = n
    finally:
        wb.close()
    return missing


def read_sheet_rows(ws):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    while rows and all(is_empty(v) for v in rows[-1]):
        rows.pop()
    width = max((len(r) for r in rows), default=0)
    return [r + [None] * (width - len(r)) for r in rows]


def scan_file(path, root):
    fi = FileInfo(path=path, rel=path.relative_to(root))
    if path.suffix.lower() == ".xls":
        fi.status, fi.message = "fejl", "Gammelt .xls-format - gem som .xlsx i Excel først"
        return fi
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        fi.status = "fejl"
        fi.message = f"Kunne ikke åbnes (adgangskode eller beskadiget?): {type(e).__name__}"
        return fi

    sheet_values = {}
    for ws in wb.worksheets:
        si = SheetInfo(name=ws.title, hidden=ws.sheet_state != "visible")
        rows = read_sheet_rows(ws)
        width = len(rows[0]) if rows else 0
        si.rows = rows
        sheet_values[ws.title] = rows
        if si.hidden:
            si.warnings.append("arket er skjult i originalen")
        if not rows or all(is_empty(v) for r in rows for v in r):
            si.status, si.message, si.include = "tom", "Tomt ark - springes over", False
            fi.sheets.append(si)
            continue

        h = find_header_row(rows)
        if h is None:
            si.status, si.include = "fejl", False
            si.message = (f"Ingen overskriftsrække fundet i de øverste {MAX_HEADER_ROW} rækker "
                          "- arket udelades")
            fi.sheets.append(si)
            continue
        si.header_row = h
        if h > 0:
            si.warnings.append(f"overskrifter i række {h + 1}; teksten over renses kun for kendte navne/CPR")
        merged_below = [m for m in ws.merged_cells.ranges if m.max_row > h + 1]
        if merged_below:
            si.warnings.append(f"{len(merged_below)} flettede celler i dataområdet (kun øverste værdi bevares)")

        data = rows[h + 1:]
        for c in range(width):
            hv = rows[h][c]
            header = str(hv).strip() if not is_empty(hv) else f"(uden overskrift, kolonne {get_column_letter(c + 1)})"
            col = analyze_column([r[c] for r in data], "" if is_empty(hv) else header)
            col.idx, col.header = c, header
            if col.n_values == 0 and is_empty(hv):
                continue
            si.cols.append(col)
        fi.sheets.append(si)

    if any(getattr(ws, "_pivots", None) for ws in wb.worksheets):
        for si in fi.sheets:
            if si.status == "ok":
                si.warnings.append("filen indeholder pivottabeller - kun værdierne kommer med")
                break
    wb.close()

    for name, n in formulas_without_cache(path, sheet_values).items():
        for si in fi.sheets:
            if si.name == name:
                si.warnings.append(f"{n} formler uden gemt resultat bliver tomme - åbn og gem filen i Excel først")
    if not any(si.status == "ok" for si in fi.sheets):
        fi.status = "fejl"
        fi.message = "Ingen ark opfylder betingelserne - filen springes over"
    return fi


def find_excel_files(folder, recursive=True, exts=(".xlsx", ".xlsm", ".xls")):
    folder = Path(folder)
    pattern = "**/*" if recursive else "*"
    files = []
    for p in sorted(folder.glob(pattern)):
        if not p.is_file() or p.name.startswith("~$"):
            continue
        if p.suffix.lower() not in exts:
            continue
        if any(part.endswith(OUT_SUFFIX) for part in p.relative_to(folder).parts[:-1]):
            continue
        files.append(p)
    return files


# ---------------------------------------------------------------------------
# Projektprofiler - gemte kolonnevalg
# ---------------------------------------------------------------------------
# En profil gemmer valg ud fra kolonneoverskrift (ikke kolonnebogstav), så den
# virker, selvom kolonnerne står i en anden rækkefølge. Profilen indeholder kun
# overskrifter og arknavne - ingen data.

PROFILE_DIR = Path(__file__).resolve().parent / "profiler"
NO_PROFILE = "(ingen profil - automatiske forslag)"


def profile_path(name):
    return PROFILE_DIR / (safe_filename(name) + ".json")


def list_profiles():
    if not PROFILE_DIR.is_dir():
        return []
    return sorted(p.stem for p in PROFILE_DIR.glob("*.json"))


def load_profile(name):
    with open(profile_path(name), encoding="utf-8") as f:
        return json.load(f)


def build_profile(name, files):
    cols, sheets_out = {}, set()
    for fi in files:
        if fi.status != "ok":
            continue
        for si in fi.sheets:
            if si.status != "ok":
                continue
            if not si.include:
                sheets_out.add(si.name)
            for col in si.cols:
                if col.header.startswith("(uden overskrift"):
                    continue
                cols[normalize_header(col.header)] = {
                    "overskrift": col.header,
                    "skjul": bool(col.enabled and col.category),
                    "kategori": col.category if col.enabled else None,
                }
    return {"navn": name, "gemt": datetime.datetime.now().strftime("%d-%m-%Y %H:%M"),
            "kolonner": cols, "udeladte_ark": sorted(sheets_out)}


def save_profile(name, files):
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    prof = build_profile(name, files)
    with open(profile_path(name), "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=2)
    return prof


def apply_profile(files, prof, only_profile=False):
    """Anvend profilen på scannede filer. Returnér (antal kolonner fra profil, nye kolonner).
    Kolonner, profilen ikke kender, beholder de automatiske forslag - medmindre only_profile."""
    rules = prof.get("kolonner", {})
    out_sheets = set(prof.get("udeladte_ark", []))
    matched, unknown = 0, set()
    label = f"profil: {prof.get('navn', '')}"
    for fi in files:
        if fi.status != "ok":
            continue
        for si in fi.sheets:
            if si.status != "ok":
                continue
            if si.name in out_sheets:
                si.include = False
            for col in si.cols:
                rule = rules.get(normalize_header(col.header))
                if rule:
                    matched += 1
                    col.enabled = bool(rule.get("skjul"))
                    if rule.get("kategori") in CATEGORIES:
                        col.category = rule["kategori"]
                    col.reason = label + ("" if col.enabled else " (skjules ikke)")
                else:
                    unknown.add(col.header)
                    if only_profile:
                        col.enabled = False
                    elif col.enabled:
                        col.reason = "NY kolonne - ikke i profilen; " + col.reason
    return matched, sorted(unknown)


# ---------------------------------------------------------------------------
# Anonymisering - skrivning
# ---------------------------------------------------------------------------

class TextCleaner:
    """Erstatter kendte følsomme værdier, CPR-numre og e-mails inde i fri tekst."""

    def __init__(self, keydata, known):
        self.kd = keydata
        self.full = {}
        tokens = set()
        for cat, values in known.items():
            for v in values:
                if not isinstance(v, str):
                    continue
                s = re.sub(r"\s+", " ", v.strip())
                if len(s) >= 4:
                    self.full[s.casefold()] = (cat, s)
                if cat == "NAVN":
                    for t in re.split(r"[\s,;/()-]+", s):
                        if len(t) >= 3 and t.isalpha() and t.lower() not in NAME_TOKEN_SKIP:
                            tokens.update({t, t.title(), t.upper()})
        self.full_re = self._compile(sorted({v for _, v in self.full.values()}, key=len, reverse=True), re.IGNORECASE)
        self.token_re = self._compile(sorted(tokens, key=len, reverse=True), 0)
        self.count = 0

    @staticmethod
    def _compile(words, flags):
        if not words:
            return None
        alt = "|".join(re.escape(w) for w in words)
        return re.compile(r"(?<!\w)(?:" + alt + r")(?!\w)", flags)

    def clean(self, s):
        if not isinstance(s, str) or not s:
            return s
        orig = s

        def cpr_sub(m):
            d = m.group(1) + m.group(3)
            return self.kd.code("CPR", d) if valid_cpr(d) else m.group(0)

        s = CPR_IN_TEXT_RE.sub(cpr_sub, s)
        s = EMAIL_IN_TEXT_RE.sub(lambda m: self.kd.code("EMAIL", m.group(0)), s)
        if self.full_re:
            def full_sub(m):
                cat, _ = self.full[re.sub(r"\s+", " ", m.group(0)).casefold()]
                return self.kd.code(cat, m.group(0))
            s = self.full_re.sub(full_sub, s)
        if self.token_re:
            s = self.token_re.sub("[NAVN]", s)
        if s != orig:
            self.count += 1
        return s


def safe_sheet_title(title, used):
    t = re.sub(r"[\[\]:*?/\\]", "_", str(title)).strip("'") or "Ark"
    t = t[:31]
    base, n = t, 2
    while t.lower() in used:
        suffix = f" ({n})"
        t = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(t.lower())
    return t


def safe_filename(name):
    return re.sub(r'[<>:"/\\|?*]', "_", name).strip() or "fil"


KEY_ID_RE = re.compile(r"N-[0-9A-F]{8}")


def key_id_from_name(path):
    """Nøgle-id står i nøglefilens navn, så det kan tjekkes uden adgangskode."""
    m = KEY_ID_RE.search(Path(path).name)
    return m.group(0) if m else None


def new_keyfile_path(src_folder, key_id):
    src = Path(src_folder)
    return src.parent / f"{src.name} - NØGLEFIL {key_id} (del ikke).xlsx"


def find_keyfile(src_folder):
    """Eksisterende nøglefil for mappen (nyeste, hvis der er flere) eller None."""
    src = Path(src_folder)
    hits = [p for p in src.parent.glob(glob.escape(src.name) + " - NØGLEFIL*.xlsx")
            if not p.name.startswith("~$")]
    return max(hits, key=lambda p: p.stat().st_mtime) if hits else None


def output_paths(src_folder):
    src = Path(src_folder)
    return src.parent / (src.name + OUT_SUFFIX), find_keyfile(src)


def add_info_sheet(wb, kd, keyfile):
    ws = wb.create_sheet(INFO_SHEET)
    rows = [
        ("Denne fil er anonymiseret", ""),
        ("Nøgle-id", kd.key_id),
        ("Nøglefil", Path(keyfile).name),
        ("Nøglefil gemt i mappe", str(Path(keyfile).parent)),
        ("Nøglefil oprettet", kd.created),
        ("Fil anonymiseret", datetime.datetime.now().strftime("%d-%m-%Y %H:%M")),
        ("Anonymiseret fra mappe", kd.folder),
        ("Bemærk", "Koderne (Person_xxxx, CPR_xxxx osv.) kan gendannes med Excel-anonymisering, fanen Gendan, "
                   "og nøglefilen ovenfor. Lad gerne dette ark blive i filen."),
    ]
    for r in rows:
        ws.append(list(r))
    ws["A1"].font = Font(bold=True)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 90
    try:
        wb.custom_doc_props.append(StringProperty(name=KEY_PROP, value=kd.key_id))
        wb.custom_doc_props.append(StringProperty(name="Anonymisering-noeglefil", value=str(keyfile)))
        wb.custom_doc_props.append(StringProperty(name="Anonymisering-noeglefil-oprettet", value=kd.created))
    except Exception:
        pass


def anonymize(files, src_folder, password=None, log=print, progress=None):
    """Skriv anonymiserede kopier. Returnér dict med stier og resultater."""
    src = Path(src_folder)
    out_dir, old_keyfile = output_paths(src)

    # fejler ved forkert adgangskode - før noget skrives
    kd = KeyData.load(old_keyfile, password) if old_keyfile else KeyData()
    kd.folder = str(src)
    keyfile = new_keyfile_path(src, kd.key_id)   # nøgle-id står altid i navnet
    out_dir.mkdir(parents=True, exist_ok=True)

    known = {c: set() for c in CATEGORIES}
    for fi in files:
        if fi.status != "ok":
            continue
        for si in fi.sheets:
            if not si.include or si.status != "ok":
                continue
            for col in si.cols:
                if not col.enabled or not col.category:
                    continue
                for r in si.rows[si.header_row + 1:]:
                    v = r[col.idx]
                    if not is_empty(v):
                        kd.code(col.category, v)
                        known[col.category].add(v)
    cleaner = TextCleaner(kd, known)

    now = datetime.datetime.now().strftime("%d-%m-%Y %H:%M")
    report = [
        "RAPPORT - Excel-anonymisering",
        f"Kørt: {now}",
        f"Nøglefil: {keyfile.name}  (nøgle-id {kd.key_id}, oprettet {kd.created})",
        f"Nøglefil gemt i: {keyfile.parent}",
        "Rapporten indeholder ingen oprindelige værdier.",
        "",
    ]
    written = []
    total = len(files)
    for n, fi in enumerate(files, 1):
        if progress:
            progress(n, total)
        stem = cleaner.clean(fi.path.stem)
        rel_dir = Path(*[cleaner.clean(p) for p in fi.rel.parts[:-1]]) if len(fi.rel.parts) > 1 else Path()
        out_name = safe_filename(stem + OUT_SUFFIX) + ".xlsx"
        out_path = out_dir / rel_dir / out_name
        report.append(f"=== {Path(rel_dir, out_name)}")
        if fi.status != "ok":
            report.append(f"    SPRUNGET OVER: {fi.message}")
            report.append("")
            log(f"Sprunget over: {fi.rel.name} - {fi.message}")
            continue

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        used = {INFO_SHEET.lower()}
        n_sheets = 0
        for si in fi.sheets:
            title = cleaner.clean(si.name)
            if not si.include or si.status != "ok":
                why = si.message if si.status != "ok" else "fravalgt"
                report.append(f"    Ark '{title}': UDELADT - {why}")
                continue
            ws = wb.create_sheet(safe_sheet_title(title, used))
            n_sheets += 1
            flagged = {c.idx: c for c in si.cols if c.enabled and c.category}
            before = cleaner.count
            for r_i, row in enumerate(si.rows):
                for c_i, v in enumerate(row):
                    if is_empty(v):
                        continue
                    if r_i > si.header_row and c_i in flagged:
                        nv = kd.code(flagged[c_i].category, v)
                    elif isinstance(v, str):
                        nv = cleaner.clean(v)
                    else:
                        nv = v
                    cell = ws.cell(row=r_i + 1, column=c_i + 1, value=nv)
                    if isinstance(nv, str) and nv.startswith("="):
                        cell.data_type = "s"
                    elif isinstance(nv, datetime.datetime):
                        cell.number_format = "dd-mm-yyyy" if nv.time() == datetime.time(0) else "dd-mm-yyyy hh:mm"
                    elif isinstance(nv, datetime.date):
                        cell.number_format = "dd-mm-yyyy"
            hr = si.header_row + 1
            for cell in ws[hr]:
                cell.font = Font(bold=True)
            ws.freeze_panes = ws.cell(row=hr + 1, column=1)
            for c_i in range(len(si.rows[0]) if si.rows else 0):
                width = max((len(str(ws.cell(row=r + 1, column=c_i + 1).value or ""))
                             for r in range(min(len(si.rows), 200))), default=8)
                ws.column_dimensions[get_column_letter(c_i + 1)].width = min(max(width + 2, 8), 50)

            report.append(f"    Ark '{ws.title}': {len(si.rows) - hr} datarækker")
            if flagged:
                for col in flagged.values():
                    report.append(f"      - kolonne {get_column_letter(col.idx + 1)} '{cleaner.clean(col.header)}'"
                                  f" -> {CATEGORIES[col.category][0]} ({col.reason})")
            else:
                report.append("      - ingen kolonner erstattet")
            if cleaner.count - before:
                report.append(f"      - {cleaner.count - before} tekstceller renset for kendte navne/CPR/e-mail")
            for w in si.warnings:
                report.append(f"      ! {cleaner.clean(w)}")

        if n_sheets == 0:
            report.append("    INGEN ARK SKREVET - filen er ikke oprettet")
            report.append("")
            continue
        add_info_sheet(wb, kd, keyfile)
        wb.properties.creator = "Anonymiseret"
        wb.properties.lastModifiedBy = "Anonymiseret"
        wb.properties.title = None
        out_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out_path)
        written.append(out_path)
        kd.files.append([str(Path(rel_dir, out_name)), str(fi.rel), now])
        report.append("")
        log(f"Skrevet: {Path(rel_dir, out_name)}")

    kd.save(keyfile, password)
    if old_keyfile and Path(old_keyfile).resolve() != keyfile.resolve():
        Path(old_keyfile).unlink()   # gammelt navn uden nøgle-id er erstattet af det nye

    # Automatisk kontrol-scan af de nye filer
    log("Kører kontrol-scan af de anonymiserede filer …")
    findings = []
    for p in written:
        findings.extend(control_scan(p))
    report.insert(4, f"Filer skrevet: {len(written)} af {total}")
    report.append("=== KONTROL-SCAN AF DE ANONYMISEREDE FILER")
    real = [f for f in findings if f.kind != "Fejl"]
    if not real:
        report.append("    Ingen CPR-numre, e-mails eller telefonnumre fundet.")
    else:
        report.append(f"    {len(real)} mulige fund - se fanen Kontrol-scan (værdier vises ikke her):")
        for f in real[:500]:
            report.append(f"    ! {f.kind} ({f.confidence}) i {f.file}, ark '{f.sheet}', {f.cell} {f.note}")
    report_path = out_dir / "Rapport.txt"
    report_path.write_text("\n".join(report), encoding="utf-8")
    return {"out_dir": out_dir, "keyfile": keyfile, "report": report_path,
            "written": written, "findings": findings, "encrypted": bool(password)}


# ---------------------------------------------------------------------------
# Gendannelse
# ---------------------------------------------------------------------------

CODE_RE = re.compile(
    r"(?<!\w)(?:" + "|".join(re.escape(v[1]) for v in CATEGORIES.values()) + r")_\d{4,}(?!\w)",
    re.IGNORECASE)


def key_hint(path):
    """Find nøgle-id og nøglefilnavn i en anonymiseret fil (info-ark eller filegenskab)."""
    info = {}
    try:
        wb = openpyxl.load_workbook(path, read_only=False, keep_vba=False)
    except Exception:
        return info
    try:
        if INFO_SHEET in wb.sheetnames:
            for r in wb[INFO_SHEET].iter_rows(values_only=True):
                if r and r[0] and len(r) > 1:
                    info[r[0]] = r[1]
        for p in getattr(wb, "custom_doc_props", []) or []:
            if p.name == KEY_PROP:
                info.setdefault("Nøgle-id", p.value)
            elif p.name == "Anonymisering-noeglefil":
                info.setdefault("Nøglefil", Path(p.value).name)
                info.setdefault("Nøglefil gemt i mappe", str(Path(p.value).parent))
            elif p.name == "Anonymisering-noeglefil-oprettet":
                info.setdefault("Nøglefil oprettet", p.value)
    finally:
        wb.close()
    return info


def locate_keyfile(path, key_name, key_dir=None, key_id=None):
    """Find nøglefilen: først det gemte sted, så i nærliggende mapper (med samme nøgle-id)."""
    p = Path(path)
    if key_name and key_dir and (Path(key_dir) / key_name).exists():
        return Path(key_dir) / key_name
    dirs = [p.parent, p.parent.parent, p.parent.parent.parent]
    if key_dir:
        dirs.insert(0, Path(key_dir))
    for d in dirs:
        if not d.is_dir():
            continue
        if key_name and (d / key_name).exists():
            return d / key_name
        if key_id:
            hits = [h for h in d.glob("*NØGLEFIL*.xlsx") if key_id_from_name(h) == key_id]
        else:
            hits = list(d.glob("*NØGLEFIL*.xlsx"))
        if len(hits) == 1:
            return hits[0]
    return None


def _as_text(cat, orig):
    if isinstance(orig, (datetime.datetime, datetime.date)):
        return orig.strftime("%d-%m-%Y")
    s = str(orig)
    if cat == "CPR" and s.isdigit() and len(s) == 9:
        s = "0" + s
    return s


def _as_value(cat, orig):
    if cat == "CPR":
        return _as_text(cat, orig)
    if isinstance(orig, str) and orig.isdigit() and not orig.startswith("0") and len(orig) < 16:
        return int(orig)
    return orig


def count_codes(path, kd):
    """(antal koder i filen, antal der findes i nøglefilen)"""
    lookup = kd.lookup()
    total = known = 0
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        for ws in wb.worksheets:
            if ws.title == INFO_SHEET:
                continue
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if isinstance(v, str):
                        for m in CODE_RE.finditer(v):
                            total += 1
                            known += m.group(0).casefold() in lookup
    finally:
        wb.close()
    return total, known


def restore_output_name(src, kd):
    lookup = kd.lookup()
    stem = CODE_RE.sub(lambda m: _as_text(*lookup[m.group(0).casefold()])
                       if m.group(0).casefold() in lookup else m.group(0), Path(src).stem)
    if stem.endswith(OUT_SUFFIX):
        stem = stem[: -len(OUT_SUFFIX)]
    ext = ".xlsm" if Path(src).suffix.lower() == ".xlsm" else ".xlsx"
    return safe_filename(stem + RESTORE_SUFFIX) + ext


def restore_file(src, kd, dst):
    """Erstat alle koder i src med de oprindelige værdier og gem som dst.
    Den bearbejdede fils formatering, formler og nye kolonner bevares."""
    src, dst = Path(src), Path(dst)
    lookup = kd.lookup()
    restored, unknown = Counter(), Counter()
    warnings = []

    keep_vba = src.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(src, keep_vba=keep_vba)
    if INFO_SHEET in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb[INFO_SHEET]
    try:
        wb.custom_doc_props = type(wb.custom_doc_props)()
    except Exception:
        pass

    def sub_text(s, formula=False):
        def r(m):
            hit = lookup.get(m.group(0).casefold())
            if not hit:
                unknown[m.group(0)] += 1
                return m.group(0)
            restored[hit[0]] += 1
            t = _as_text(*hit)
            return t.replace('"', '""') if formula else t
        return CODE_RE.sub(r, s)

    used = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or not CODE_RE.search(v):
                    continue
                if cell.data_type == "f" or v.startswith("="):
                    cell.value = sub_text(v, formula=True)
                    continue
                stripped = v.strip()
                hit = lookup.get(stripped.casefold()) if CODE_RE.fullmatch(stripped) else None
                if hit:
                    cat, orig = hit
                    restored[cat] += 1
                    nv = _as_value(cat, orig)
                    cell.value = nv
                    if isinstance(nv, (datetime.datetime, datetime.date)):
                        cell.number_format = "dd-mm-yyyy"
                    elif cat == "CPR":
                        cell.number_format = "@"
                else:
                    cell.value = sub_text(v)
        new_title = sub_text(ws.title) if CODE_RE.search(ws.title) else ws.title
        if new_title != ws.title:
            ws.title = safe_sheet_title(new_title, used)
        else:
            used.add(ws.title.lower())
        if getattr(ws, "_pivots", None):
            warnings.append(f"Arket '{ws.title}' har pivottabeller - åbn filen og vælg Data > Opdater alle.")

    try:
        with zipfile.ZipFile(src) as z:
            if any(n.startswith("xl/drawings/drawing") for n in z.namelist()):
                warnings.append("Filen har tegninger/figurer - tjek at diagrammer og figurer ser rigtige ud.")
    except Exception:
        pass

    wb.save(dst)
    return restored, unknown, warnings


# ---------------------------------------------------------------------------
# Kontrol-scan
# ---------------------------------------------------------------------------

@dataclass
class Finding:
    kind: str
    value: str
    confidence: str
    file: str
    sheet: str
    cell: str
    note: str = ""


RAW_SKIP_RE = re.compile(
    r"^(xl/worksheets/sheet\d+\.xml|xl/sharedStrings\.xml|xl/styles\.xml|xl/theme/.*|"
    r"xl/comments\d*\.xml|docProps/core\.xml|docProps/app\.xml|.*\.rels)$")


class Scanner:
    def __init__(self, path):
        self.path = Path(path)
        self.findings = []
        self.seen = set()

    def add(self, kind, value, conf, sheet, cell, note="", raw=False):
        norm = re.sub(r"\D", "", value) if kind == "CPR" else str(value).casefold()
        if raw:
            if (kind, norm) in self.seen:
                return
        self.seen.add((kind, norm))
        if len(self.findings) < MAX_FINDINGS:
            self.findings.append(Finding(kind, str(value), conf, self.path.name, sheet, cell, note))

    def text(self, s, sheet, cell, note="", header_cpr=False, header_phone=False, raw=False):
        if not isinstance(s, str) or not s:
            return
        for m in CPR_IN_TEXT_RE.finditer(s):
            d = m.group(1) + m.group(3)
            info = cpr_info(d)
            if info is None:
                continue
            conf = "Høj" if (info or m.group(2) == "-" or header_cpr) else "Mulig"
            self.add("CPR", m.group(0), conf, sheet, cell, note, raw)
        for m in EMAIL_IN_TEXT_RE.finditer(s):
            self.add("E-mail", m.group(0), "Høj", sheet, cell, note, raw)
        for m in PHONE_IN_TEXT_RE.finditer(s):
            self.add("Telefon", m.group(0), "Mulig", sheet, cell, note, raw)
        if header_phone and re.fullmatch(r"\d{8}", s.strip()):
            self.add("Telefon", s.strip(), "Høj", sheet, cell, note, raw)

    def number(self, v, sheet, cell, note="", header_cpr=False, header_phone=False):
        if isinstance(v, bool):
            return
        if isinstance(v, float):
            if not v.is_integer():
                return
            v = int(v)
        if not isinstance(v, int) or v < 0:
            return
        s = str(v)
        if len(s) in (9, 10):
            s10 = s.zfill(10)
            info = cpr_info(s10)
            if info is not None:
                extra = "gemt som tal" + (", foranstillet 0 mangler" if len(s) == 9 else "")
                conf = "Høj" if (info or header_cpr) else "Mulig"
                self.add("CPR", s10, conf, sheet, cell, ", ".join(x for x in (note, extra) if x))
        elif len(s) == 8 and header_phone:
            self.add("Telefon", s, "Høj", sheet, cell, note)

    def rows(self, rows, sheet, note=""):
        h = find_header_row(rows) if rows else None
        cpr_cols, phone_cols = set(), set()
        if h is not None:
            for c, hv in enumerate(rows[h]):
                cat, _ = classify_header(hv)
                if cat == "CPR":
                    cpr_cols.add(c)
                elif cat == "TELEFON":
                    phone_cols.add(c)
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if is_empty(v):
                    continue
                below = h is not None and r > h
                hc, hp = below and c in cpr_cols, below and c in phone_cols
                ref = f"{get_column_letter(c + 1)}{r + 1}"
                if isinstance(v, str):
                    self.text(v, sheet, ref, note, hc, hp)
                else:
                    self.number(v, sheet, ref, note, hc, hp)

    def run(self):
        ext = self.path.suffix.lower()
        try:
            if ext in (".csv", ".txt"):
                self.scan_csv()
            elif ext == ".xls":
                self.add("Fejl", "", "", "", "", "Gammelt .xls-format kan ikke scannes - gem som .xlsx")
            elif is_encrypted(self.path):
                self.add("Fejl", "", "", "", "", "Filen er krypteret med adgangskode og kan ikke scannes")
            else:
                self.scan_xlsx()
        except Exception as e:
            self.add("Fejl", "", "", "", "", f"Kunne ikke scannes: {type(e).__name__}: {e}")
        return self.findings

    def scan_csv(self):
        raw = self.path.read_bytes()
        for enc in ("utf-8-sig", "cp1252"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            dialect = csv.Sniffer().sniff(text[:5000], delimiters=";,\t|")
        except csv.Error:
            dialect = csv.excel
            dialect.delimiter = ";"
        rows = [list(r) for r in csv.reader(text.splitlines(), dialect)]
        self.rows(rows, "(csv)")

    def scan_xlsx(self):
        wbv = openpyxl.load_workbook(self.path, data_only=True)
        for ws in wbv.worksheets:
            note = "skjult ark" if ws.sheet_state != "visible" else ""
            self.rows(read_sheet_rows(ws), ws.title, note)
            self.text(ws.title, ws.title, "(arknavn)", note)
            for part in ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"):
                hf = getattr(ws, part, None)
                for pos in ("left", "center", "right"):
                    try:
                        self.text(getattr(hf, pos).text, ws.title, "(sidehoved/-fod)", note)
                    except Exception:
                        pass
        wbv.close()

        wbf = openpyxl.load_workbook(self.path, data_only=False)
        for ws in wbf.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    v = cell.value
                    if isinstance(v, str) and v.startswith("="):
                        self.text(v, ws.title, cell.coordinate, "i formel")
                    if cell.comment is not None:
                        self.text(cell.comment.text, ws.title, cell.coordinate, "i kommentar")
        try:
            for name, dn in wbf.defined_names.items():
                self.text(f"{name} {dn.attr_text}", "(navngivne områder)", name)
        except Exception:
            pass
        props = wbf.properties
        for attr in ("creator", "lastModifiedBy", "title", "subject", "description", "keywords", "category"):
            self.text(getattr(props, attr, None) or "", "(filegenskaber)", attr)
        wbf.close()
        self.text(self.path.stem, "(filnavn)", "")

        # Skjulte steder: pivot-cache, eksterne links, diagrammer, egne egenskaber m.m.
        with zipfile.ZipFile(self.path) as z:
            for name in z.namelist():
                if not name.endswith(".xml") or RAW_SKIP_RE.match(name):
                    continue
                txt = z.read(name).decode("utf-8", errors="ignore")
                txt = re.sub(r"<[^>]+>", " ", txt) + " " + " ".join(re.findall(r'v="([^"]*)"', txt))
                self.text(txt, "(skjult indhold)", name, "fx pivot-cache eller link", raw=True)


def control_scan(path):
    return Scanner(path).run()


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

CHECK_ON, CHECK_OFF = "☑", "☐"


class Tab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, padding=8)
        self.app = app

    def make_bottom(self, button_text, command):
        bottom = ttk.Frame(self)
        bottom.pack(fill="x", side="bottom", pady=(6, 0))
        self.status_var = tk.StringVar()
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(bottom, length=200, mode="determinate")
        self.progress.pack(side="left", padx=8)
        self.run_btn = ttk.Button(bottom, text=button_text, command=command)
        self.run_btn.pack(side="left")

    def set_progress(self, n, total, text=None):
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = n
        if text:
            self.status_var.set(text)
        self.update()


class AnonymizeTab(Tab):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.files = []
        self.node_map = {}

        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Label(top, text="Mappe med regneark:").pack(side="left")
        self.folder_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.folder_var).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(top, text="Vælg mappe…", command=self.choose_folder).pack(side="left")
        self.recursive_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(top, text="Medtag undermapper", variable=self.recursive_var).pack(side="left", padx=8)
        ttk.Button(top, text="1. Scan filer", command=self.scan).pack(side="left")

        pw = ttk.Frame(self)
        pw.pack(fill="x", pady=(8, 0))
        ttk.Label(pw, text="Adgangskode til nøglefil:").pack(side="left")
        self.pw1 = ttk.Entry(pw, show="•", width=28)
        self.pw1.pack(side="left", padx=6)
        ttk.Label(pw, text="Gentag:").pack(side="left")
        self.pw2 = ttk.Entry(pw, show="•", width=28)
        self.pw2.pack(side="left", padx=6)
        ttk.Label(pw, foreground="#555",
                  text="Brug en lang sætning, fx 4 tilfældige ord. Glemmes koden, kan data ikke gendannes.").pack(side="left")

        pr = ttk.Frame(self)
        pr.pack(fill="x", pady=(8, 0))
        ttk.Label(pr, text="Projektprofil:").pack(side="left")
        self.profile_var = tk.StringVar(value=NO_PROFILE)
        self.profile_box = ttk.Combobox(pr, textvariable=self.profile_var, state="readonly", width=40)
        self.profile_box.pack(side="left", padx=6)
        self.profile_box.bind("<<ComboboxSelected>>", lambda e: self.on_profile_selected())
        self.only_profile_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(pr, text="Skjul kun profilens kolonner (ingen automatiske forslag)",
                        variable=self.only_profile_var,
                        command=self.on_profile_selected).pack(side="left", padx=6)
        ttk.Button(pr, text="Gem valg som profil…", command=self.save_profile).pack(side="left", padx=(12, 4))
        ttk.Button(pr, text="Slet profil", command=self.delete_profile).pack(side="left")
        self.refresh_profiles(self.last_profile())

        ttk.Label(
            self, padding=(0, 6),
            text=("Klik i kolonnen 'Skjul' for at til- eller fravælge en kolonne eller et ark. "
                  "Højreklik på en kolonne for at ændre kategori. "
                  "Røde linjer opfylder ikke betingelserne og bliver ikke kopieret."),
            wraplength=1050, foreground="#444",
        ).pack(fill="x")

        self.make_bottom("2. Anonymisér", self.run)
        self.run_btn.configure(state="disabled")
        self.status_var.set("Vælg en mappe og tryk '1. Scan filer'.")

        mid = ttk.Frame(self)
        mid.pack(fill="both", expand=True)
        cols = ("valgt", "kategori", "grund", "antal")
        self.tree = ttk.Treeview(mid, columns=cols, show="tree headings")
        for c, t, w in (("#0", "Fil / ark / kolonne", 330), ("valgt", "Skjul", 50),
                        ("kategori", "Kategori", 130), ("grund", "Fundet via / besked", 480),
                        ("antal", "Værdier", 70)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="center" if c == "valgt" else ("e" if c == "antal" else "w"))
        self.tree.tag_configure("fejl", foreground="#b00020")
        self.tree.tag_configure("advarsel", foreground="#9a6700")
        self.tree.tag_configure("valgt", foreground="#1f5fa8")
        self.tree.tag_configure("fil", font=("Segoe UI", 9, "bold"))
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree.bind("<Button-1>", self.on_click)
        self.tree.bind("<Button-3>", self.on_right_click)

        self.menu = tk.Menu(self, tearoff=0)
        for cat, (label, _) in CATEGORIES.items():
            self.menu.add_command(label=label, command=lambda c=cat: self.set_category(c))
        self.menu.add_separator()
        self.menu.add_command(label="Skjul ikke denne kolonne", command=lambda: self.set_category(None))
        self.menu_target = None

    def choose_folder(self):
        d = filedialog.askdirectory(title="Vælg mappen med regneark")
        if d:
            self.folder_var.set(os.path.normpath(d))

    # -- profiler --
    @staticmethod
    def last_profile():
        try:
            name = (PROFILE_DIR / "_sidste.txt").read_text(encoding="utf-8").strip()
            return name if name in list_profiles() else NO_PROFILE
        except OSError:
            return NO_PROFILE

    def refresh_profiles(self, select=None):
        self.profile_box["values"] = [NO_PROFILE] + list_profiles()
        if select:
            self.profile_var.set(select)

    def current_profile(self):
        name = self.profile_var.get()
        if name == NO_PROFILE or name not in list_profiles():
            return None
        try:
            return load_profile(name)
        except Exception as e:
            messagebox.showerror("Profil", f"Profilen kunne ikke læses:\n{e}")
            return None

    def apply_current_profile(self):
        """Anvend valgt profil på de scannede filer. Returnér en kort statustekst."""
        prof = self.current_profile()
        if not prof or not self.files:
            return ""
        matched, unknown = apply_profile(self.files, prof, self.only_profile_var.get())
        txt = f" Profil '{prof['navn']}' anvendt på {matched} kolonner."
        if unknown:
            txt += f" {len(unknown)} kolonner er nye for profilen - tjek dem."
        return txt

    def on_profile_selected(self):
        name = self.profile_var.get()
        try:
            PROFILE_DIR.mkdir(parents=True, exist_ok=True)
            (PROFILE_DIR / "_sidste.txt").write_text(name, encoding="utf-8")
        except OSError:
            pass
        if self.files:
            if name == NO_PROFILE:
                self.status_var.set("Profil fravalgt - tryk '1. Scan filer' igen for de automatiske forslag.")
                return
            txt = self.apply_current_profile()
            self.fill_tree()
            self.status_var.set(txt.strip())

    def save_profile(self):
        if not self.files:
            messagebox.showinfo("Profil", "Scan filerne og vælg kolonnerne først - så gemmes dine valg.")
            return
        default = self.profile_var.get() if self.profile_var.get() != NO_PROFILE else ""
        name = simpledialog.askstring("Gem profil", "Navn på profilen (fx 'Lønudtræk'):",
                                      initialvalue=default, parent=self)
        if not name or not name.strip():
            return
        name = name.strip()
        if name in list_profiles() and name != default:
            if not messagebox.askyesno("Profil findes", f"Profilen '{name}' findes allerede. Overskriv?"):
                return
        prof = save_profile(name, self.files)
        self.refresh_profiles(safe_filename(name))
        self.on_profile_selected()
        n = sum(1 for c in prof["kolonner"].values() if c["skjul"])
        messagebox.showinfo("Profil gemt", f"Profilen '{name}' er gemt med {len(prof['kolonner'])} kolonner "
                            f"({n} skjules).\n\nDen gemmer kun kolonneoverskrifter - ingen data.\n"
                            f"Placering: {profile_path(name)}")

    def delete_profile(self):
        name = self.profile_var.get()
        if name == NO_PROFILE:
            return
        if messagebox.askyesno("Slet profil", f"Slet profilen '{name}'?"):
            profile_path(name).unlink(missing_ok=True)
            self.refresh_profiles(NO_PROFILE)
            self.on_profile_selected()

    def scan(self):
        folder = self.folder_var.get().strip()
        if not folder or not Path(folder).is_dir():
            messagebox.showwarning("Mangler mappe", "Vælg en mappe, der findes.")
            return
        files = find_excel_files(folder, self.recursive_var.get())
        if not files:
            messagebox.showinfo("Ingen filer", "Der er ingen Excel-filer (.xlsx/.xlsm) i mappen.")
            return
        self.files = []
        for i, p in enumerate(files, 1):
            self.set_progress(i - 1, len(files), f"Scanner {p.name} ({i}/{len(files)}) …")
            try:
                self.files.append(scan_file(p, Path(folder)))
            except Exception as e:
                self.files.append(FileInfo(path=p, rel=p.relative_to(folder), status="fejl",
                                           message=f"Uventet fejl: {type(e).__name__}: {e}"))
        self.set_progress(len(files), len(files))
        prof_txt = self.apply_current_profile()
        self.fill_tree()
        ok = sum(1 for f in self.files if f.status == "ok")
        n_cols = sum(1 for f in self.files for s in f.sheets for c in s.cols if c.enabled)
        _, keyfile = output_paths(folder)
        extra = prof_txt
        if keyfile:
            extra += f" Nøglefilen '{keyfile.name}' findes allerede og genbruges (samme adgangskode)."
        self.status_var.set(f"{len(self.files)} filer scannet - {ok} kan behandles, "
                            f"{n_cols} kolonner foreslået skjult.{extra}")
        self.run_btn.configure(state="normal" if ok else "disabled")

    def fill_tree(self):
        self.tree.delete(*self.tree.get_children())
        self.node_map.clear()
        for fi in self.files:
            ftags = ("fil", "fejl") if fi.status != "ok" else ("fil",)
            fid = self.tree.insert("", "end", text=str(fi.rel), open=fi.status == "ok",
                                   values=("", "", fi.message, ""), tags=ftags)
            self.node_map[fid] = ("file", fi)
            for si in fi.sheets:
                if si.status == "tom":
                    continue
                msg = si.message if si.status != "ok" else "; ".join(si.warnings)
                tag = "fejl" if si.status != "ok" else ("advarsel" if si.warnings else "")
                label = f"Ark: {si.name}" + (f"  (overskrift i række {si.header_row + 1})" if si.status == "ok" else "")
                sid = self.tree.insert(fid, "end", text=label, open=True,
                                       values=(CHECK_ON if si.include else CHECK_OFF, "", msg, ""),
                                       tags=(tag,) if tag else ())
                self.node_map[sid] = ("sheet", fi, si)
                if si.status != "ok":
                    continue
                for col in si.cols:
                    cid = self.tree.insert(sid, "end", text=f"{get_column_letter(col.idx + 1)}: {col.header}")
                    self.node_map[cid] = ("col", fi, si, col)
                    self.refresh_col(cid)

    def refresh_col(self, iid):
        col = self.node_map[iid][3]
        on = col.enabled and col.category
        self.tree.item(iid, values=(
            CHECK_ON if on else CHECK_OFF,
            CATEGORIES[col.category][0] if col.category else "",
            col.reason, col.n_values,
        ), tags=("valgt",) if on else ())

    def on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell" or self.tree.identify_column(event.x) != "#1":
            return
        iid = self.tree.identify_row(event.y)
        node = self.node_map.get(iid)
        if not node:
            return
        if node[0] == "col":
            col = node[3]
            if col.enabled:
                col.enabled = False
            else:
                if not col.category:
                    col.category, col.reason = "ANDET", "valgt manuelt"
                col.enabled = True
            self.refresh_col(iid)
        elif node[0] == "sheet":
            si = node[2]
            if si.status != "ok":
                messagebox.showinfo("Kan ikke medtages", si.message)
                return
            si.include = not si.include
            vals = list(self.tree.item(iid, "values"))
            vals[0] = CHECK_ON if si.include else CHECK_OFF
            self.tree.item(iid, values=vals)
        return "break"

    def on_right_click(self, event):
        iid = self.tree.identify_row(event.y)
        node = self.node_map.get(iid)
        if not node or node[0] != "col":
            return
        self.tree.selection_set(iid)
        self.menu_target = iid
        self.menu.tk_popup(event.x_root, event.y_root)

    def set_category(self, cat):
        iid = self.menu_target
        if not iid:
            return
        col = self.node_map[iid][3]
        if cat is None:
            col.enabled = False
        else:
            if col.category != cat:
                col.reason = "valgt manuelt"
            col.category, col.enabled = cat, True
        self.refresh_col(iid)

    def run(self):
        folder = Path(self.folder_var.get().strip())
        out_dir, keyfile = output_paths(folder)
        p1, p2 = self.pw1.get(), self.pw2.get()
        existing_encrypted = keyfile is not None and is_encrypted(keyfile)
        if p1 != p2 and not (existing_encrypted and p1 and not p2):
            messagebox.showwarning("Adgangskode", "De to adgangskoder er ikke ens.")
            return
        if not p1:
            if existing_encrypted:
                messagebox.showwarning("Adgangskode", "Den eksisterende nøglefil er beskyttet. "
                                       "Skriv dens adgangskode.")
                return
            if not messagebox.askyesno("Ingen adgangskode",
                                       "Nøglefilen gemmes UDEN adgangskode og indeholder CPR-numre, navne m.m.\n\n"
                                       "Fortsæt uden adgangskode?"):
                return
        elif len(p1) < 12 and not existing_encrypted:
            if not messagebox.askyesno("Kort adgangskode",
                                       "Adgangskoden er kort og kan gættes, hvis nogen får fat i filen.\n"
                                       "Brug hellere en sætning på 4 ord eller mere.\n\nFortsæt alligevel?"):
                return
        if out_dir.exists() and any(out_dir.iterdir()):
            if not messagebox.askyesno("Mappen findes", f"Mappen findes allerede:\n{out_dir}\n\n"
                                       "Filer med samme navn bliver overskrevet. Fortsæt?"):
                return
        self.run_btn.configure(state="disabled")
        self.status_var.set("Arbejder … (Excel bruges i baggrunden til adgangskoden)")
        self.update()
        try:
            res = anonymize(self.files, folder, password=p1 or None,
                            log=lambda m: (self.status_var.set(m), self.update()),
                            progress=lambda n, t: self.set_progress(n, t, f"Skriver fil {n} af {t} …"))
        except KeyPasswordError as e:
            messagebox.showerror("Adgangskode", str(e))
            self.run_btn.configure(state="normal")
            return
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Fejl", f"Noget gik galt:\n{type(e).__name__}: {e}")
            self.run_btn.configure(state="normal")
            return
        self.run_btn.configure(state="normal")
        self.pw1.delete(0, "end")
        self.pw2.delete(0, "end")
        n = len(res["written"])
        self.status_var.set(f"Færdig - {n} filer skrevet til {res['out_dir']}")

        real = [f for f in res["findings"] if f.kind != "Fejl"]
        self.app.scan_tab.show(res["findings"], f"Automatisk kontrol af {n} anonymiserede filer")
        lock = "med adgangskode" if res["encrypted"] else "UDEN adgangskode"
        msg = (f"{n} anonymiserede filer er gemt i:\n{res['out_dir']}\n\n"
               f"Nøglefilen ({lock}) er gemt her - del den ALDRIG:\n{res['keyfile']}\n\n")
        if real:
            msg += (f"ADVARSEL: Kontrol-scanningen fandt {len(real)} mulige følsomme værdier i de "
                    "anonymiserede filer. Se fanen Kontrol-scan, før du deler filerne.\n\n")
            self.app.nb.select(self.app.scan_tab)
            messagebox.showwarning("Færdig - med fund", msg + "Vil du åbne mappen?")
        else:
            msg += "Kontrol-scanningen fandt ingen CPR-numre, e-mails eller telefonnumre.\n\n"
            if messagebox.askyesno("Færdig", msg + "Vil du åbne mappen nu?"):
                os.startfile(res["out_dir"])


class RestoreTab(Tab):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        ttk.Label(self, wraplength=1050, foreground="#444", text=(
            "Sæt de oprindelige værdier tilbage i en anonymiseret fil - også efter den er bearbejdet. "
            "Alle koder (fx Person_0007, CPR_0001) erstattes, uanset hvor de står. Nye kolonner, "
            "formler og formatering bevares. Resultatet gemmes som en ny fil.")).pack(fill="x", pady=(0, 8))

        grid = ttk.Frame(self)
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)
        ttk.Label(grid, text="Bearbejdet fil:").grid(row=0, column=0, sticky="w", pady=3)
        self.file_var = tk.StringVar()
        ttk.Entry(grid, textvariable=self.file_var).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(grid, text="Vælg fil…", command=self.choose_file).grid(row=0, column=2)
        ttk.Label(grid, text="Nøglefil:").grid(row=1, column=0, sticky="w", pady=3)
        self.key_var = tk.StringVar()
        ttk.Entry(grid, textvariable=self.key_var).grid(row=1, column=1, sticky="ew", padx=6)
        ttk.Button(grid, text="Vælg nøglefil…", command=self.choose_key).grid(row=1, column=2)
        ttk.Label(grid, text="Adgangskode:").grid(row=2, column=0, sticky="w", pady=3)
        self.pw = ttk.Entry(grid, show="•", width=30, state="disabled")
        self.pw.grid(row=2, column=1, sticky="w", padx=6)
        self.file_info_var = tk.StringVar()
        ttk.Label(self, textvariable=self.file_info_var, foreground="#1f5fa8",
                  wraplength=1050, justify="left").pack(fill="x", pady=(8, 2))
        self.check_var = tk.StringVar(value="Vælg først den bearbejdede fil.")
        self.check_label = tk.Label(self, textvariable=self.check_var, wraplength=1050, justify="left",
                                    anchor="w", font=("Segoe UI", 10, "bold"))
        self.check_label.pack(fill="x", pady=(2, 6))

        self.make_bottom("Gendan", self.run)
        self.run_btn.configure(state="disabled")
        self.result = tk.Text(self, height=15, wrap="word")
        self.result.pack(fill="both", expand=True)
        self.info = {}
        self.key_ok = False

    # -- hjælp til den rigtige nøglefil --
    def correct_key_text(self):
        i = self.info
        return (f"Den korrekte nøglefil hedder:\n   {i.get('Nøglefil', '(ukendt navn)')}\n"
                f"Den blev oprettet {i.get('Nøglefil oprettet', '(ukendt dato)')} og gemt i mappen:\n"
                f"   {i.get('Nøglefil gemt i mappe', '(ukendt mappe)')}\n"
                f"Nøgle-id: {i.get('Nøgle-id')}")

    def set_check(self, text, ok):
        self.check_var.set(text)
        self.check_label.configure(fg={True: "#1a7f37", False: "#b00020", None: "#9a6700"}[ok])

    def choose_file(self):
        f = filedialog.askopenfilename(title="Vælg den bearbejdede (anonymiserede) fil",
                                       filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not f:
            return
        self.file_var.set(os.path.normpath(f))
        self.key_var.set("")
        self.info = key_hint(f)
        i = self.info
        if i.get("Nøgle-id"):
            self.file_info_var.set(
                f"Filen hører til nøglefilen '{i.get('Nøglefil')}' (nøgle-id {i.get('Nøgle-id')}), "
                f"oprettet {i.get('Nøglefil oprettet', '?')} og gemt i: {i.get('Nøglefil gemt i mappe', '?')}")
            found = locate_keyfile(f, i.get("Nøglefil"), i.get("Nøglefil gemt i mappe"), i.get("Nøgle-id"))
            if found:
                self.key_var.set(str(found))
                self.verify_key()
            else:
                self.lock_password()
                self.set_check("Nøglefilen ligger ikke længere det gemte sted. Vælg den med 'Vælg nøglefil…'.\n\n"
                               + self.correct_key_text(), None)
        else:
            self.file_info_var.set("Filen har intet info-ark (måske fjernet under bearbejdningen), så det kan "
                                   "ikke ses, hvilken nøglefil den hører til.")
            self.lock_password()
            self.set_check("Vælg nøglefilen. Efter adgangskoden tjekkes det, om koderne i filen passer.", None)

    def choose_key(self):
        start = self.info.get("Nøglefil gemt i mappe")
        f = filedialog.askopenfilename(title="Vælg nøglefilen", filetypes=[("Nøglefil", "*.xlsx")],
                                       initialdir=start if start and Path(start).is_dir() else None)
        if f:
            self.key_var.set(os.path.normpath(f))
            self.verify_key()

    def lock_password(self):
        self.pw.delete(0, "end")
        self.pw.configure(state="disabled")
        self.run_btn.configure(state="disabled")
        self.key_ok = False

    def unlock(self, need_password):
        self.key_ok = True
        self.run_btn.configure(state="normal")
        if need_password:
            self.pw.configure(state="normal")
            self.pw.focus_set()
        else:
            self.pw.configure(state="disabled")

    def verify_key(self):
        """Tjek nøglefilen ud fra nøgle-id i filnavnet - FØR der spørges om adgangskode."""
        key = self.key_var.get().strip()
        self.lock_password()
        if not key or not Path(key).is_file() or not self.file_var.get().strip():
            return
        expected = self.info.get("Nøgle-id")
        name_id = key_id_from_name(key)
        encrypted = is_encrypted(key)
        pw_text = " Skriv adgangskoden og tryk Gendan." if encrypted else " (Nøglefilen har ingen adgangskode.)"
        if not expected:
            self.set_check("Kan ikke tjekkes på forhånd - filen har intet nøgle-id. Koderne tjekkes efter "
                           "adgangskoden." + pw_text, None)
            self.unlock(encrypted)
        elif name_id == expected:
            self.set_check(f"✔ Det er den rigtige nøglefil (nøgle-id {expected})." + pw_text, True)
            self.unlock(encrypted)
        elif name_id:
            self.set_check(f"✘ Forkert nøglefil - den valgte har nøgle-id {name_id}.\n\n"
                           + self.correct_key_text(), False)
            messagebox.showerror("Forkert nøglefil",
                                 f"Den valgte nøglefil passer ikke til filen (nøgle-id {name_id}).\n\n"
                                 + self.correct_key_text())
        else:
            self.set_check("Nøglefilens navn er ændret, så nøgle-id ikke kan ses. Det tjekkes, når "
                           "filen er åbnet med adgangskoden.\n\n" + self.correct_key_text(), None)
            self.unlock(encrypted)

    def log(self, s):
        self.result.insert("end", s + "\n")
        self.result.see("end")
        self.update()

    def run(self):
        src, key = self.file_var.get().strip(), self.key_var.get().strip()
        if not (src and Path(src).is_file() and key and Path(key).is_file()):
            messagebox.showwarning("Mangler", "Vælg både den bearbejdede fil og nøglefilen.")
            return
        if not self.key_ok:
            self.verify_key()
            if not self.key_ok:
                return
        if is_encrypted(key) and not self.pw.get():
            messagebox.showwarning("Adgangskode", "Skriv nøglefilens adgangskode.")
            return
        self.result.delete("1.0", "end")
        self.status_var.set("Åbner nøglefil …")
        self.update()
        try:
            kd = KeyData.load(key, self.pw.get() or None)
        except KeyPasswordError as e:
            messagebox.showerror("Adgangskode", str(e))
            self.status_var.set("")
            return
        except Exception as e:
            messagebox.showerror("Fejl", f"Nøglefilen kunne ikke læses:\n{type(e).__name__}: {e}")
            return
        expected = self.info.get("Nøgle-id")
        if expected and kd.key_id != expected:
            self.set_check(f"✘ Forkert nøglefil - den indeholder nøgle-id {kd.key_id}.\n\n"
                           + self.correct_key_text(), False)
            messagebox.showerror("Forkert nøglefil", f"Nøglefilen har nøgle-id {kd.key_id}, men filen hører "
                                 f"til {expected}.\n\n" + self.correct_key_text())
            self.lock_password()
            return

        total, known = count_codes(src, kd)
        self.log(f"Nøglefil: {Path(key).name}  (nøgle-id {kd.key_id}, {kd.count()} værdier)")
        self.log(f"Koder i filen: {total}, heraf {known} kendt af nøglefilen.")
        if total == 0:
            messagebox.showinfo("Ingen koder", "Der er ingen koder (fx Person_0001) i filen.")
            return
        problems = []
        if known < total * 0.9:
            problems.append(f"Kun {known} af {total} koder findes i nøglefilen.")
        if problems and not messagebox.askyesno(
                "Passer nøglefilen?", "\n".join(problems) + "\n\nDet er måske den forkerte nøglefil. Fortsæt alligevel?"):
            return

        dst = filedialog.asksaveasfilename(
            title="Gem den gendannede fil (indeholder følsomme data)",
            initialdir=str(Path(key).parent), initialfile=restore_output_name(src, kd),
            defaultextension=Path(src).suffix, filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not dst:
            return
        if Path(dst).resolve() == Path(src).resolve():
            messagebox.showwarning("Samme fil", "Vælg et andet navn end den bearbejdede fil.")
            return
        self.status_var.set("Gendanner …")
        self.update()
        try:
            restored, unknown, warnings = restore_file(src, kd, dst)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Fejl", f"Noget gik galt:\n{type(e).__name__}: {e}")
            return
        self.log("")
        self.log(f"Gemt: {dst}")
        self.log(f"Gendannet i alt: {sum(restored.values())} forekomster")
        for cat, n in restored.most_common():
            self.log(f"   {CATEGORIES[cat][0]}: {n}")
        if unknown:
            self.log(f"\nIkke fundet i nøglefilen ({sum(unknown.values())} forekomster) - står uændret:")
            for code, n in unknown.most_common(50):
                self.log(f"   {code} ({n}x)")
        for w in warnings:
            self.log("! " + w)
        self.pw.delete(0, "end")
        self.status_var.set("Færdig.")
        if messagebox.askyesno("Færdig", f"Den gendannede fil er gemt:\n{dst}\n\n"
                               "Husk: den indeholder følsomme data igen.\n\nVil du åbne den?"):
            os.startfile(dst)


class ScanTab(Tab):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self.findings = []
        ttk.Label(self, wraplength=1050, foreground="#444", text=(
            "Ekstra sikkerhedstjek før du deler en fil: finder CPR-numre (med kontrol af dato, "
            "århundrede og modulus 11), e-mails og telefonnumre. Kigger også i skjulte ark, formler, "
            "kommentarer, sidehoved/-fod, arknavne, filnavn, filegenskaber og pivot-cache. "
            "Virker på alle Excel- og CSV-filer.")).pack(fill="x", pady=(0, 8))

        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Button(top, text="Vælg fil(er) og scan…", command=self.choose_files).pack(side="left")
        ttk.Button(top, text="Vælg mappe og scan…", command=self.choose_folder).pack(side="left", padx=6)
        ttk.Button(top, text="Gem fund som Excel…", command=self.export).pack(side="right")

        self.summary_var = tk.StringVar(value="Ingen scanning endnu.")
        self.summary = tk.Label(self, textvariable=self.summary_var, font=("Segoe UI", 11, "bold"),
                                anchor="w", pady=6)
        self.summary.pack(fill="x")

        self.make_bottom("", lambda: None)
        self.run_btn.pack_forget()

        mid = ttk.Frame(self)
        mid.pack(fill="both", expand=True)
        cols = ("type", "fundet", "sikkerhed", "fil", "ark", "celle", "note")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings")
        for c, t, w in (("type", "Type", 80), ("fundet", "Fundet", 170), ("sikkerhed", "Sikkerhed", 75),
                        ("fil", "Fil", 230), ("ark", "Ark", 140), ("celle", "Celle/sted", 150),
                        ("note", "Bemærkning", 250)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w)
        self.tree.tag_configure("Høj", foreground="#b00020")
        self.tree.tag_configure("Mulig", foreground="#9a6700")
        self.tree.tag_configure("Fejl", foreground="#555")
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

    def choose_files(self):
        fs = filedialog.askopenfilenames(title="Vælg filer der skal scannes",
                                         filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv *.txt *.xls")])
        if fs:
            self.scan([Path(f) for f in fs])

    def choose_folder(self):
        d = filedialog.askdirectory(title="Vælg mappe der skal scannes")
        if d:
            files = find_excel_files(d, True, (".xlsx", ".xlsm", ".csv", ".xls"))
            if not files:
                messagebox.showinfo("Ingen filer", "Ingen Excel- eller CSV-filer i mappen.")
                return
            self.scan(files)

    def scan(self, files):
        findings = []
        for i, f in enumerate(files, 1):
            self.set_progress(i - 1, len(files), f"Scanner {f.name} ({i}/{len(files)}) …")
            findings.extend(control_scan(f))
        self.set_progress(len(files), len(files), "Færdig.")
        self.show(findings, f"{len(files)} fil(er) scannet")

    def show(self, findings, title):
        self.findings = findings
        self.tree.delete(*self.tree.get_children())
        order = {"Høj": 0, "Mulig": 1, "": 2}
        for f in sorted(findings, key=lambda f: (order.get(f.confidence, 2), f.file, f.sheet)):
            tag = f.confidence or "Fejl"
            self.tree.insert("", "end", values=(f.kind, f.value, f.confidence, f.file, f.sheet, f.cell, f.note),
                             tags=(tag,))
        c = Counter(f.kind for f in findings if f.kind != "Fejl")
        errors = sum(1 for f in findings if f.kind == "Fejl")
        if not c:
            text = f"{title}: Ingen CPR-numre, e-mails eller telefonnumre fundet."
            color = "#1a7f37"
        else:
            parts = ", ".join(f"{n} {k}" for k, n in c.most_common())
            high = sum(1 for f in findings if f.confidence == "Høj")
            text = f"{title}: {parts} fundet ({high} med høj sikkerhed)."
            color = "#b00020"
        if errors:
            text += f"  {errors} fil(er) kunne ikke scannes."
        if len(findings) >= MAX_FINDINGS:
            text += f"  (Stoppet efter {MAX_FINDINGS} fund.)"
        self.summary_var.set(text)
        self.summary.configure(fg=color)

    def export(self):
        if not self.findings:
            messagebox.showinfo("Ingen fund", "Der er ingen fund at gemme.")
            return
        f = filedialog.asksaveasfilename(title="Gem fund (indeholder de fundne værdier)",
                                         defaultextension=".xlsx", initialfile="Kontrol-scan fund.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not f:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Fund"
        ws.append(["Type", "Fundet", "Sikkerhed", "Fil", "Ark", "Celle/sted", "Bemærkning"])
        for x in self.findings:
            ws.append([x.kind, x.value, x.confidence, x.file, x.sheet, x.cell, x.note])
        for c in ws[1]:
            c.font = Font(bold=True)
        wb.save(f)
        self.status_var.set(f"Gemt: {f}")


class App:
    def __init__(self, root):
        self.root = root
        root.title("Excel-anonymisering")
        root.geometry("1150x740")
        root.minsize(850, 520)
        self.nb = ttk.Notebook(root)
        self.nb.pack(fill="both", expand=True)
        self.anon_tab = AnonymizeTab(self.nb, self)
        self.restore_tab = RestoreTab(self.nb, self)
        self.scan_tab = ScanTab(self.nb, self)
        self.nb.add(self.anon_tab, text="  Anonymisér  ")
        self.nb.add(self.restore_tab, text="  Gendan  ")
        self.nb.add(self.scan_tab, text="  Kontrol-scan  ")


def main():
    root = tk.Tk()
    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
