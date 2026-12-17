import io
import re
import warnings
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill

warnings.filterwarnings("ignore", message="Data Validation extension")

BASE = Path(__file__).resolve().parent
INPUT = BASE / "input"
OUTPUT = BASE / "output"
ANAGRAFICA = BASE / "anagrafica.xlsx"

# Fineco: una riga e' un investimento se contiene un ISIN o una di queste parole
FINECO_KEYWORDS = ["ACQUISTO TITOLI", "VENDITA TITOLI", "COMPRAVENDITA", "ETF", "ISHARES",
                   "AMUNDI", "VANGUARD", "XTRACKERS", "LYXOR", "MSCI", "INVESTIMENT"]
# Fineco: righe scartate se contengono una di queste parole (affitto, dividendi, spese, cambi...)
FINECO_ESCLUDI = ["LA CORTE", "BEN:", "DIVIDEND", "CEDOL", "COMMISSION", "CANONE",
                  "IMPOSTA", "BOLLO", "SPESE", "INTERESS", "DIVISE", "CAMBIO"]

TIPI_ACQUISTO = ("ACQUIST", "BUY", "SAVINGS", "PIANO", "ROUNDUP")
TIPI_VENDITA = ("VENDIT", "SELL")
TIPI_OK = ("ACQUISTO", "VENDITA")
# Strumenti non presenti in anagrafica: "svuota" = colonne evidenziate vuote, "escludi" = riga tolta
SENZA_RIFERIMENTO = "svuota"
ISIN_RE = re.compile(r"\b[A-Z]{2}[A-Z0-9]{9}[0-9]\b")
QTY_RE = re.compile(r"(?:Q\.?TA(?:/VAL\.?\s?NOM\.?)?|QUANTITA|QTY|N\.)\W{0,3}(\d+(?:[.,]\d+)?)", re.I)
COLONNE = ["Name", "Data BUY", "Qty", "Val Op", "Piattaforma", "Mercato (Fineco)"]
EXTRA = ["ISIN", "Tipo operazione", "Descrizione originale"]


def s(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    return str(x).strip()


def num(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    if isinstance(x, (int, float)):
        return float(x)
    t = s(x).replace("\u20ac", "").replace(" ", "")
    if t in ("", "-"):
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def trova(chiave):
    if not INPUT.exists():
        return None
    for p in sorted(INPUT.iterdir()):
        if chiave in p.name.lower() and p.suffix.lower() in (".csv", ".xlsx", ".xls"):
            return p
    return None


def tipo_norm(t):
    u = t.upper()
    if "SAVEBACK" in u:
        return "SAVEBACK"
    if any(k in u for k in TIPI_VENDITA):
        return "VENDITA"
    if any(k in u for k in TIPI_ACQUISTO):
        return "ACQUISTO"
    return t or "ALTRO"


def record(piattaforma, data, qty, val, isin, tipo, nome, desc):
    t = tipo_norm(tipo)
    if t == "ACQUISTO":
        qty = abs(qty) if qty is not None else None
        val = abs(val) if val is not None else None
    elif t == "VENDITA":
        qty = -abs(qty) if qty is not None else None
        val = abs(val) if val is not None else None
    return {"Name": nome, "Data BUY": data, "Qty": qty, "Val Op": val,
            "Piattaforma": piattaforma, "Mercato (Fineco)": None,
            "ISIN": isin, "Tipo operazione": t, "Descrizione originale": desc}


def data_tr(r):
    d = s(r.get("date"))
    if d:
        f = "%Y-%m-%d" if re.match(r"\d{4}-\d{2}-\d{2}", d) else "%d/%m/%Y"
        x = pd.to_datetime(d[:10], format=f, errors="coerce")
        if not pd.isna(x):
            return x
    t = pd.to_datetime(s(r.get("datetime")), utc=True, errors="coerce")
    if pd.isna(t):
        return pd.NaT
    return t.tz_convert("Europe/Rome").tz_localize(None).normalize()


def leggi_directa(p):
    righe = p.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    i = next(k for k, r in enumerate(righe) if r.lower().startswith("data operazione"))
    df = pd.read_csv(p, sep=";", skiprows=i, encoding="utf-8-sig", dtype=str, index_col=False)
    out = []
    for _, r in df.iterrows():
        tipo, isin = s(r.get("Tipo operazione")), s(r.get("Isin")).upper()
        if tipo_norm(tipo) not in TIPI_OK:
            continue
        data = pd.to_datetime(s(r.get("Data operazione")), format="%d-%m-%Y", errors="coerce")
        out.append(record("Directa", data, num(r.get("Quantità")), num(r.get("Importo euro")),
                          isin, tipo, s(r.get("Descrizione")), s(r.get("Descrizione"))))
    return out


def leggi_tr(p):
    df = pd.read_csv(p, dtype=str)
    out = []
    for _, r in df.iterrows():
        asset, sym = s(r.get("asset_class")), s(r.get("symbol")).upper()
        cat, typ = s(r.get("category")).upper(), s(r.get("type"))
        if tipo_norm(typ) not in TIPI_OK:
            continue
        if not (asset or cat == "TRADING" or ISIN_RE.fullmatch(sym)):
            continue
        out.append(record("Trade Republic", data_tr(r), num(r.get("shares")), num(r.get("amount")),
                          sym, typ, s(r.get("name")), s(r.get("description"))))
    return out


def leggi_fineco(p):
    raw = pd.read_excel(p, header=None, dtype=object)
    i = raw.index[raw.iloc[:, 0].astype(str).str.strip() == "Data_Operazione"][0]
    df = raw.iloc[i + 1:].copy()
    df.columns = [s(c) for c in raw.iloc[i]]
    out = []
    for _, r in df.iterrows():
        d, dc, mm = s(r.get("Descrizione")), s(r.get("Descrizione_Completa")), s(r.get("Moneymap"))
        testo = f"{d} {dc} {mm}".upper()
        if any(k in testo for k in FINECO_ESCLUDI):
            continue
        m = ISIN_RE.search(testo)
        if not (m or any(k in testo for k in FINECO_KEYWORDS)):
            continue
        data = pd.to_datetime(r.get("Data_Operazione"), dayfirst=True, errors="coerce")
        imp = (num(r.get("Entrate")) or 0) - abs(num(r.get("Uscite")) or 0)
        q = QTY_RE.search(f"{d} {dc}")
        qty = num(q.group(1)) if q else None
        pulito = testo.replace("COMPRAVENDITA", "")
        if "VENDIT" in pulito:
            tipo = "VENDITA"
        elif "ACQUIST" in pulito or "COMPRA" in pulito:
            tipo = "ACQUISTO"
        else:
            tipo = "VENDITA" if imp > 0 else "ACQUISTO"
        out.append(record("Fineco", data, qty, imp, m.group(0) if m else "", tipo, dc or d, dc or d))
    return out


def carica_anagrafica(df):
    if df is None or df.empty:
        return {}
    cols = {s(c).upper(): c for c in df.columns}
    if "NOME" not in cols or "ISIN" not in cols:
        return {}
    ana = {}
    for _, r in df.iterrows():
        nome = s(r[cols["NOME"]])
        k = s(r[cols["ISIN"]]).upper()
        if k and nome:
            ana[k] = nome
        if nome and "ALIAS" in cols:
            for a in s(r[cols["ALIAS"]]).split(";"):
                if a.strip():
                    ana[a.strip().upper()] = nome
    return ana


def applica_nome(rec, ana):
    isin, orig = rec["ISIN"].upper(), rec["Name"]
    if isin and isin in ana:
        rec["Name"] = ana[isin]
        return True
    for k, v in ana.items():
        if not ISIN_RE.fullmatch(k) and k.lower() in orig.lower():
            rec["Name"] = v
            return True
    return False


def elabora(cartella, ana_df=None):
    global INPUT
    INPUT = Path(cartella)
    log = []
    ana = carica_anagrafica(ana_df)
    if not ana:
        log.append("Anagrafica non disponibile: nessuna riga viene svuotata")
    recs = []
    for chiave, fn in [("fineco", leggi_fineco), ("directa", leggi_directa), ("trade", leggi_tr)]:
        p = trova(chiave)
        if p is None:
            log.append(f"MANCA file '{chiave}'")
            continue
        try:
            r = fn(p)
            log.append(f"OK {p.name}: {len(r)} righe investimento")
            recs += r
        except Exception as e:
            log.append(f"ERRORE {p.name}: {e}")
    if not recs:
        return None, log, []
    for r in recs:
        r["_ana"] = applica_nome(r, ana)
    df = pd.DataFrame(recs)
    df = df[df["Tipo operazione"].isin(TIPI_OK)]
    df = df.sort_values(["Data BUY", "Piattaforma"], na_position="last").reset_index(drop=True)
    non_mappati = df[~df["_ana"]] if ana else df.iloc[0:0]
    note = []
    for _, r in df.iterrows():
        m = []
        if pd.isna(r["Data BUY"]):
            m.append("data mancante")
        if pd.isna(r["Qty"]):
            m.append("quantita mancante")
        if pd.isna(r["Val Op"]):
            m.append("importo mancante")
        note.append(", ".join(m))
    df["Da completare"] = note
    finale = df[COLONNE + EXTRA + ["Da completare"]].copy()
    finale["_rosso"] = (~df["_ana"]) if ana else False
    mancanti, visti = [], set()
    for _, r in non_mappati.iterrows():
        k = r["ISIN"] or s(r["Descrizione originale"])[:70]
        if k not in visti:
            visti.add(k)
            mancanti.append(f"{r['Piattaforma']}: {k}")
    for (pf, t), n in df.groupby(["Piattaforma", "Tipo operazione"]).size().items():
        log.append(f"{pf} {t}: {n}")
    return finale, log, mancanti


def excel_bytes(finale):
    cols = ["Name", "Data BUY", "Qty", "Val Op", "Piattaforma"]
    out = finale[cols].copy()
    out["Data BUY"] = pd.to_datetime(out["Data BUY"], errors="coerce").dt.date
    rosso = finale["_rosso"].astype(bool)
    ordine = pd.to_datetime(finale["Data BUY"], errors="coerce").argsort(kind="stable").values
    out, rosso = out.iloc[ordine].reset_index(drop=True), rosso.iloc[ordine].reset_index(drop=True)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out.to_excel(w, sheet_name="Investimenti", index=False)
        ws = w.sheets["Investimenti"]
        giallo = PatternFill("solid", start_color="FFD966", end_color="FFD966")
        for c in ws[1]:
            c.fill = giallo
            c.font = Font(bold=True)
        for r in range(2, len(out) + 2):
            ws.cell(row=r, column=2).number_format = "DD/MM/YYYY"
            ws.cell(row=r, column=4).number_format = '"\u20ac "#,##0'
            if rosso.iloc[r - 2]:
                ws.cell(row=r, column=1).font = Font(color="FF0000")
        for col, w_ in zip("ABCDE", (40, 12, 8, 12, 16)):
            ws.column_dimensions[col].width = w_
        ws.freeze_panes = "A2"
    return buf.getvalue()
