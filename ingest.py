import os
import re
import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
FUSO = "Europe/Rome"


def _ultima_domenica(anno, mese):
    d = pd.Timestamp(year=anno, month=mese, day=31 if mese in (3, 10) else 30, hour=1)
    return d - pd.Timedelta(days=(d.weekday() + 1) % 7)


def a_roma(valori):
    """Converte date UTC (Series o Timestamp) in ora di Roma senza fuso. Non richiede tzdata."""
    scalare = not isinstance(valori, pd.Series)
    s = pd.Series([valori]) if scalare else valori
    s = pd.to_datetime(s, utc=True).dt.tz_localize(None)
    out = s.copy()
    for anno in s.dropna().dt.year.unique():
        inizio, fine = _ultima_domenica(int(anno), 3), _ultima_domenica(int(anno), 10)
        estate = (s >= inizio) & (s < fine) & (s.dt.year == anno)
        out = out.where(~(s.dt.year == anno), s + pd.Timedelta(hours=1))
        out = out.where(~estate, s + pd.Timedelta(hours=2))
    return out.iloc[0] if scalare else out

COLONNE_STANDARD = ["data", "banca", "importo", "valuta", "descrizione_originale", "categoria_banca"]
COLONNE_OUTPUT = ["data", "banca", "importo", "valuta", "descrizione_originale",
                  "cluster1", "cluster2", "conf", "fonte", "giro", "rivedere", "file"]


def pulisci(testo):
    testo = "" if testo is None or (isinstance(testo, float) and pd.isna(testo)) else str(testo)
    return re.sub(r"\s+", " ", testo).strip().upper()


def parse_data(serie):
    s = pd.Series(serie).reset_index(drop=True)
    if pd.api.types.is_datetime64_any_dtype(s):
        out = pd.to_datetime(s)
        if getattr(out.dt, "tz", None) is not None:
            out = a_roma(out)
        return out.dt.normalize()

    s = s.astype(str).str.strip()
    iso_tz = s.str.match(r"^\d{4}-\d{2}-\d{2}.*(Z|[+-]\d{2}:?\d{2})$")
    iso = s.str.match(r"^\d{4}-\d{2}-\d{2}") & ~iso_tz
    resto = ~(iso | iso_tz)
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")

    if iso_tz.any():
        t = pd.to_datetime(s[iso_tz], errors="coerce", utc=True, format="ISO8601")
        out[iso_tz] = a_roma(t).astype("datetime64[ns]")
    if iso.any():
        out[iso] = pd.to_datetime(s[iso], errors="coerce", format="ISO8601").astype("datetime64[ns]")
    if resto.any():
        out[resto] = pd.to_datetime(s[resto], errors="coerce", dayfirst=True,
                                    format="mixed").astype("datetime64[ns]")
    return out.dt.normalize()


def numero(valore, italiano=False):
    if valore is None:
        return float("nan")
    if isinstance(valore, (int, float)):
        return float(valore)
    s = str(valore).strip().replace("€", "").replace("EUR", "").replace("\u00a0", "").replace(" ", "")
    if s in ("", "-", "nan", "None", "NaN"):
        return float("nan")
    negativo = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    if italiano:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        n = float(s)
    except ValueError:
        return float("nan")
    return -n if negativo else n


def serie_numerica(serie, italiano=False):
    return serie.apply(lambda v: numero(v, italiano))


def normalizza_colonne(df):
    df = df.copy()
    df.columns = [re.sub(r"\s+", " ", str(c)).strip().lower().rstrip(":").strip() for c in df.columns]
    return df


def leggi_testo(percorso):
    for enc in ("utf-8-sig", "cp1252", "latin1"):
        try:
            with open(percorso, encoding=enc) as f:
                return f.read().splitlines()
        except UnicodeDecodeError:
            continue
    raise ValueError("encoding non riconosciuto")


def tabella_da_testo(percorso, inizio_header, sep=";"):
    righe = leggi_testo(percorso)
    idx = None
    for i, r in enumerate(righe):
        if r.strip().lower().startswith(inizio_header.lower()):
            idx = i
            break
    if idx is None:
        raise ValueError(f"intestazione '{inizio_header}' non trovata")

    header = [h.strip() for h in righe[idx].rstrip(", \t").split(sep)]
    dati = []
    for r in righe[idx + 1:]:
        r = r.rstrip(", \t")
        if not r.strip():
            continue
        campi = [c.strip() for c in r.split(sep, len(header) - 1)]
        campi += [""] * (len(header) - len(campi))
        dati.append(campi)
    return normalizza_colonne(pd.DataFrame(dati, columns=header))


def finalizza(df, banca):
    df = df.copy()
    df["banca"] = banca
    df["valuta"] = df["valuta"].replace("", "EUR").fillna("EUR")
    df["descrizione_originale"] = df["descrizione_originale"].fillna("").astype(str).str.strip()
    df["categoria_banca"] = df["categoria_banca"].fillna("").astype(str).str.strip()
    df = df.dropna(subset=["data", "importo"])
    df = df[df["descrizione_originale"] != ""]
    if df.empty:
        raise ValueError("nessuna riga valida trovata")
    return df[COLONNE_STANDARD].reset_index(drop=True)


def leggi_credem(percorso):
    d = tabella_da_testo(percorso, "Data contabile")
    df = pd.DataFrame({
        "data": parse_data(d["data contabile"]),
        "importo": serie_numerica(d["importo"], italiano=True),
        "valuta": d.get("divisa orig.", "EUR"),
        "descrizione_originale": d["descrizione"],
        "categoria_banca": d.get("categoria", "") + "/" + d.get("causale", ""),
    })
    return finalizza(df, "Credem")


def leggi_directa(percorso):
    d = tabella_da_testo(percorso, "Data operazione")
    tipo = d["tipo operazione"]
    df = pd.DataFrame({
        "data": parse_data(d["data operazione"]),
        "importo": serie_numerica(d["importo euro"], italiano=True),
        "valuta": "EUR",
        "descrizione_originale": (tipo + " " + d["descrizione"]).str.strip(),
        "categoria_banca": tipo,
    })
    return finalizza(df, "Directa")


def leggi_revolut(percorso):
    righe = leggi_testo(percorso)
    d = pd.read_csv(pd.io.common.StringIO("\n".join(righe)), dtype=str, sep=None, engine="python")
    d = normalizza_colonne(d)
    if "state" in d.columns:
        d = d[d["state"].fillna("").str.upper().isin(["COMPLETATO", "COMPLETED"])]
    col_data = next((c for c in ["data di completamento", "completed date",
                                 "data di inizio", "started date"] if c in d.columns), None)
    if col_data is None:
        raise ValueError("colonna data non trovata")
    data = parse_data(d[col_data])
    if col_data.startswith("data di completamento") or col_data.startswith("completed"):
        inizio = next((c for c in ["data di inizio", "started date"] if c in d.columns), None)
        if inizio:
            data = data.fillna(parse_data(d[inizio]))
    col_imp = "importo" if "importo" in d.columns else "amount"
    col_fee = next((c for c in ["costo", "fee"] if c in d.columns), None)
    importo = serie_numerica(d[col_imp])
    if col_fee:
        importo = importo - serie_numerica(d[col_fee]).fillna(0.0)
    col_val = "valuta" if "valuta" in d.columns else "currency"
    col_desc = "descrizione" if "descrizione" in d.columns else "description"
    col_tipo = "tipo" if "tipo" in d.columns else "type"
    df = pd.DataFrame({
        "data": data.values, "importo": importo.values,
        "valuta": d[col_val].values if col_val in d.columns else "EUR",
        "descrizione_originale": d[col_desc].values,
        "categoria_banca": d[col_tipo].values if col_tipo in d.columns else "",
    })
    return finalizza(df, "Revolut")


def leggi_trade_republic(percorso):
    righe = leggi_testo(percorso)
    d = pd.read_csv(pd.io.common.StringIO("\n".join(righe)), dtype=str)
    d = normalizza_colonne(d)

    def col(nome):
        if nome in d.columns:
            return serie_numerica(d[nome]).fillna(0.0)
        return pd.Series(0.0, index=d.index)

    importo = col("amount") + col("fee") + col("tax")
    vuoto = pd.Series("", index=d.index)
    nome = d["name"].fillna("").str.strip() if "name" in d.columns else vuoto
    descr = d["description"].fillna("").str.strip() if "description" in d.columns else vuoto
    base = pd.Series([n if (d == "" or d.lower() in n.lower()) else (d if (n == "" or n.lower() in d.lower()) else f"{n} {d}")
                      for n, d in zip(nome, descr)], index=d.index)
    ctp = d["counterparty_name"].fillna("").str.strip() if "counterparty_name" in d.columns else vuoto
    desc = pd.Series([b if (c == "" or c.lower() in b.lower()) else f"{b} {c}".strip()
                      for b, c in zip(base, ctp)], index=d.index)

    data = parse_data(d["date"]) if "date" in d.columns else pd.Series(pd.NaT, index=d.index)
    if "datetime" in d.columns:
        data = data.fillna(parse_data(d["datetime"]))

    cat = (d["category"].fillna("") if "category" in d.columns else vuoto) + "/" + \
          (d["type"].fillna("") if "type" in d.columns else vuoto)
    df = pd.DataFrame({
        "data": data.values, "importo": importo.values,
        "valuta": d["currency"].fillna("EUR").values if "currency" in d.columns else "EUR",
        "descrizione_originale": desc.values, "categoria_banca": cat.values,
    })
    return finalizza(df, "Trade Republic")


def leggi_fineco(percorso):
    raw = pd.read_excel(percorso, header=None)
    idx = None
    for i, riga in raw.iterrows():
        if any(str(v).strip().lower() in ("data_operazione", "data operazione") for v in riga.tolist()):
            idx = i
            break
    if idx is None:
        raise ValueError("intestazione 'Data_Operazione' non trovata")

    d = raw.iloc[idx + 1:].copy()
    d.columns = [str(c).strip() for c in raw.iloc[idx].tolist()]
    d = normalizza_colonne(d.reset_index(drop=True))
    d = d.rename(columns={c: c.replace("_", " ") for c in d.columns})

    def num(nome):
        if nome not in d.columns:
            return pd.Series(0.0, index=d.index)
        return serie_numerica(d[nome], italiano=True).fillna(0.0)

    importo = num("entrate") + num("uscite")
    breve = d["descrizione"].fillna("").astype(str).str.strip()
    lunga = d["descrizione completa"].fillna("").astype(str).str.strip() if "descrizione completa" in d.columns else breve
    desc = pd.Series([l if (b == "" or b.lower() in l.lower()) else f"{b} {l}".strip()
                      for b, l in zip(breve, lunga)], index=d.index)
    df = pd.DataFrame({
        "data": parse_data(d["data operazione"]).values, "importo": importo.values,
        "valuta": "EUR", "descrizione_originale": desc.values,
        "categoria_banca": d["moneymap"].fillna("").values if "moneymap" in d.columns else "",
    })
    return finalizza(df, "Fineco")


LETTORI = [
    ("credem", leggi_credem),
    ("directa", leggi_directa),
    ("revolut", leggi_revolut),
    ("trade", leggi_trade_republic),
    ("fineco", leggi_fineco),
]


def carica(cartella):
    if not os.path.isabs(cartella):
        cartella = os.path.join(BASE, cartella)
    if not os.path.isdir(cartella):
        print(f"Cartella input non trovata: {cartella}")
        return pd.DataFrame(columns=COLONNE_STANDARD)

    blocchi = []
    for nome in sorted(os.listdir(cartella)):
        percorso = os.path.join(cartella, nome)
        if not os.path.isfile(percorso) or nome.startswith("~$"):
            continue
        if os.path.splitext(nome)[1].lower() not in (".csv", ".xlsx", ".xls"):
            continue
        chiave = nome.lower()
        lettore = next((f for k, f in LETTORI if k in chiave), None)
        if lettore is None:
            print(f"File ignorato {nome}: banca non riconosciuta dal nome")
            continue
        try:
            df = lettore(percorso)
            df["file"] = nome
            blocchi.append(df)
            print(f"Caricato {nome}: {len(df)} righe")
        except Exception as e:
            print(f"File ignorato {nome}: {e}")

    if not blocchi:
        return pd.DataFrame(columns=COLONNE_STANDARD)
    return pd.concat(blocchi, ignore_index=True)


def a_template(df):
    df = df.copy()
    df["data"] = pd.to_datetime(df["data"], errors="coerce").dt.date
    df["importo"] = pd.to_numeric(df["importo"], errors="coerce").round(2)
    for c in COLONNE_OUTPUT:
        if c not in df.columns:
            df[c] = ""
    return df[COLONNE_OUTPUT]


def salva_excel(df, percorso):
    os.makedirs(os.path.dirname(percorso), exist_ok=True)
    with pd.ExcelWriter(percorso, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="spese")
        ws = w.sheets["spese"]
        colonne = list(df.columns)
        for nome, fmt in (("data", "DD/MM/YYYY"), ("importo", "#,##0.00")):
            if nome in colonne:
                c = colonne.index(nome) + 1
                for r in range(2, len(df) + 2):
                    ws.cell(row=r, column=c).number_format = fmt
        for i, nome in enumerate(colonne, start=1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = \
                60 if nome == "descrizione_originale" else 14
    print(f"File salvato: {percorso}")
