import io, os, re, tempfile, contextlib
import pandas as pd
from openpyxl.styles import Font
from ingest import LETTORI, COLONNE_STANDARD, pulisci

GIORNI_GIROCONTO = 3
CAMPI_OK = ("descrizione", "categoria", "entrambi")
SEGNI_OK = ("", "+", "-")


def norm_c1(x):
    x = str(x or "").strip()
    return x.lower() if x.lower() == "z" else x.upper()


def norm_c2(x):
    return str(x or "").strip().lower()


def norm_frase(x):
    return " ".join(re.findall(r"[A-Z]{2,}", pulisci(x)))


def _celle(df):
    return df.fillna("").astype(str).apply(lambda c: c.str.strip())


def leggi_csv(testo):
    return _celle(pd.read_csv(io.StringIO(testo), header=None, dtype=str, keep_default_na=False))


def leggi_liste(df):
    df = _celle(df)
    coppie, segni, conti, campi = [], [], [], []
    for _, r in df.iterrows():
        a, b = (r.iloc[0] if len(r) > 0 else ""), (r.iloc[1] if len(r) > 1 else "")
        if a and b and a.upper() != "AGGIUSTAMENTI":
            coppie.append((norm_c1(a), norm_c2(b)))
        for lista, i in ((segni, 2), (conti, 3), (campi, 4)):
            if len(r) > i and r.iloc[i]:
                lista.append(r.iloc[i])
    return {"coppie": list(dict.fromkeys(coppie)),
            "segni": [s for s in segni if s in ("+", "-")],
            "conti": conti,
            "campi": [c.lower() for c in campi if c.lower() in CAMPI_OK] or list(CAMPI_OK)}


def leggi_regole(df, liste):
    df = _celle(df)
    h = next((i for i in range(len(df)) if df.iat[i, 0].lower() == "frase"), None)
    if h is None:
        return [], ["Intestazione 'frase' non trovata nella cella A1 del foglio Regole"]
    cols = {str(c).strip().lower(): j for j, c in enumerate(df.iloc[h].tolist())}
    for k in ("frase", "cluster1", "cluster2"):
        if k not in cols:
            return [], [f"Colonna '{k}' mancante nel foglio Regole"]
    validi = set(liste["coppie"])
    conti_ok = {c.lower() for c in liste["conti"]}
    out, errori, visti = [], [], {}

    def val(r, k):
        j = cols.get(k)
        return r.iloc[j] if j is not None and j < len(r) else ""

    for i in range(h + 1, len(df)):
        r = df.iloc[i]
        n = i + 1
        if not any(r.tolist()):
            continue
        frase = norm_frase(val(r, "frase"))
        c1, c2 = norm_c1(val(r, "cluster1")), norm_c2(val(r, "cluster2"))
        segno, conti = val(r, "segno"), val(r, "conto")
        campo = val(r, "campo").lower() or "descrizione"
        if not frase:
            errori.append(f"Riga {n}: frase vuota o senza lettere ({val(r, 'frase')!r})")
            continue
        if (c1, c2) not in validi:
            errori.append(f"Riga {n} ({frase}): combinazione non prevista {c1} + {c2} - regola ignorata")
            continue
        if segno not in SEGNI_OK:
            errori.append(f"Riga {n} ({frase}): segno '{segno}' non valido - regola ignorata")
            continue
        if campo not in CAMPI_OK:
            errori.append(f"Riga {n} ({frase}): campo '{campo}' non valido - regola ignorata")
            continue
        brutti = [c for c in conti.split(",") if c.strip() and conti_ok and c.strip().lower() not in conti_ok]
        if brutti:
            errori.append(f"Riga {n} ({frase}): conto non in elenco {brutti} - regola ignorata")
            continue
        chiave = (frase, segno, conti.lower(), campo)
        if chiave in visti:
            prec = visti[chiave]
            if prec[1] != (c1, c2):
                errori.append(f"Riga {n} ({frase}): in conflitto con la riga {prec[0]} "
                              f"({prec[1][0]}/{prec[1][1]} vs {c1}/{c2}), vale la prima")
            else:
                errori.append(f"Riga {n} ({frase}): duplicato della riga {prec[0]} (innocuo)")
            continue
        visti[chiave] = (n, (c1, c2))
        out.append((frase, c1, c2, segno, conti, campo))
    return out, errori


def applica_regole(tok_desc, tok_cat, importo, banca, frasi):
    best = None
    for frase, c1, c2, segno, conti, campo in frasi:
        if conti and str(banca).lower() not in [c.strip().lower() for c in conti.split(",")]:
            continue
        if segno == "+" and importo <= 0:
            continue
        if segno == "-" and importo >= 0:
            continue
        t = tok_desc if campo == "descrizione" else tok_cat if campo == "categoria" else tok_desc + tok_cat
        if (" " + frase + " ") not in t:
            continue
        punteggio = (len(frase), bool(conti))
        if best is None or punteggio > best[0]:
            best = (punteggio, c1, c2)
    return (best[1], best[2]) if best else None


def token_riga(t):
    tok = [x for x in re.findall(r"[A-Z]{2,}", pulisci(t)) if x not in {"ENTR", "USC"}]
    return " " + " ".join(tok) + " "


def segna_giroconti(df):
    df["giro"] = False
    for i, a in df.iterrows():
        if df.at[i, "giro"] or a["importo"] == 0:
            continue
        m = df[(~df["giro"]) & (df["banca"] != a["banca"]) & (df.index != i)
               & ((df["importo"] + a["importo"]).abs() < 0.01)
               & ((df["data"] - a["data"]).abs() <= pd.Timedelta(days=GIORNI_GIROCONTO))]
        if len(m):
            df.at[i, "giro"] = True
            df.at[m.index[0], "giro"] = True


def riconosci_banca(nome):
    n = nome.lower()
    return next((k for k, _ in LETTORI if k in n), None)


def leggi_banche(files):
    """files: lista di (nome_file, bytes). La banca si riconosce dal nome del file."""
    lettori = dict(LETTORI)
    blocchi, stato = [], []
    with tempfile.TemporaryDirectory() as d:
        for i, (nome, dati) in enumerate(files):
            chiave = riconosci_banca(nome)
            if chiave is None:
                stato.append({"chiave": None, "file": nome, "righe": 0,
                              "errore": "banca non riconosciuta dal nome del file"})
                continue
            p = os.path.join(d, f"{i}_{chiave}" + (os.path.splitext(nome)[1].lower() or ".csv"))
            with open(p, "wb") as f:
                f.write(dati)
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    df = lettori[chiave](p)
                df["file"] = nome
                blocchi.append(df)
                stato.append({"chiave": chiave, "file": nome, "righe": len(df), "errore": ""})
            except Exception as e:
                stato.append({"chiave": chiave, "file": nome, "righe": 0, "errore": str(e)})
    df = pd.concat(blocchi, ignore_index=True) if blocchi else pd.DataFrame(columns=COLONNE_STANDARD)
    return df, stato


def classifica_df(df, frasi):
    if df.empty:
        return df
    df = df.reset_index(drop=True)
    segna_giroconti(df)
    df["cluster1"], df["cluster2"], df["fonte"] = "", "", ""
    tok = [token_riga(d) for d in df["descrizione_originale"]]
    tok_cat = [token_riga(d) for d in df["categoria_banca"]]
    for i, r in df.iterrows():
        if r["giro"]:
            df.loc[i, ["cluster1", "cluster2", "fonte"]] = ["z", "transfer", "giroconto"]
            continue
        esito = applica_regole(tok[i], tok_cat[i], r["importo"], r["banca"], frasi)
        if esito:
            df.loc[i, ["cluster1", "cluster2", "fonte"]] = [esito[0], esito[1], "regole"]
    return df


def suggerisci_frase(desc, n=2):
    tok = [t for t in re.findall(r"[A-Z]{3,}", pulisci(desc))
           if t not in {"PAGAMENTO", "CARTA", "POS", "BONIFICO", "ADDEBITO", "ACCREDITO", "EUR", "SEPA", "DATA"}]
    return " ".join(tok[:n])


def excel_bytes(df):
    out = pd.DataFrame({
        "CONTO": df["banca"], "DATA": pd.to_datetime(df["data"], errors="coerce").dt.date,
        "IMPORTO (+/-)": pd.to_numeric(df["importo"], errors="coerce").round(2),
        "VALUTA": df["valuta"], "CLUSTER 1": df["cluster1"], "CLUSTER 2": df["cluster2"],
        "CLUSTER 3": "", "DESCRIZIONE": df["descrizione_originale"]})
    out = out.sort_values("DATA", kind="stable").reset_index(drop=True)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out.to_excel(w, index=False, sheet_name="spese")
        ws = w.sheets["spese"]
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in range(2, len(out) + 2):
            ws.cell(row=r, column=2).number_format = "DD/MM/YYYY"
            ws.cell(row=r, column=3).number_format = "#,##0.00"
        for col, w_ in zip("ABCDEFGH", (16, 12, 14, 8, 14, 14, 14, 90)):
            ws.column_dimensions[col].width = w_
        ws.freeze_panes = "A2"
    return buf.getvalue()


def riga_regola(frase, c1, c2, segno="", conto="", campo="descrizione"):
    return "\t".join([norm_frase(frase), c1, c2, segno, conto, campo])


def verifica_nuova(frase, c1, c2, segno, conto, campo, frasi):
    f = norm_frase(frase)
    msg = []
    if not f:
        return ["La frase deve contenere almeno una parola di 2+ lettere."], False
    ok = True
    for e in frasi:
        if e[0] == f and e[3] == segno and e[4].lower() == conto.lower() and e[5] == campo:
            if (e[1], e[2]) == (c1, c2):
                msg.append("Regola gia presente con lo stesso risultato."); ok = False
            else:
                msg.append(f"Regola gia presente con risultato diverso ({e[1]}/{e[2]}): vale la prima nel foglio.")
                ok = False
        elif f in e[0] and e[0] != f:
            msg.append(f"Esiste una regola piu specifica '{e[0]}' ({e[1]}/{e[2]}) che prevale sulle descrizioni che la contengono.")
        elif e[0] in f and e[0] != f and (e[1], e[2]) != (c1, c2):
            msg.append(f"La nuova regola e piu specifica di '{e[0]}' ({e[1]}/{e[2]}) e la sostituira dove entrambe valgono.")
    return msg, ok
