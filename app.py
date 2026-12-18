import io, os, tempfile
import pandas as pd
import streamlit as st
import motore, investimenti

SHEET_ID = "1OBqF9ZyA4BoO-COvAoY66gQJlcou4h2qSqr5gCnaGsQ"
SHEET_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit"


def url_csv(scheda, headers):
    return (f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq"
            f"?tqx=out:csv&headers={headers}&sheet={scheda}")


def scarica(url):
    try:
        from pyodide.http import open_url
        return open_url(url).read()
    except ImportError:
        import urllib.request
        return urllib.request.urlopen(url, timeout=20).read().decode("utf-8")


def costruisci(df_regole, df_liste, df_ana):
    liste = motore.leggi_liste(df_liste)
    frasi, errori = motore.leggi_regole(df_regole, liste)
    return {"liste": liste, "frasi": frasi, "errori": errori, "ana": df_ana}


def carica_da_google():
    reg = motore.leggi_csv(scarica(url_csv("Regole", 1)))
    lis = motore.leggi_csv(scarica(url_csv("Liste", 0)))
    ana, ana_err = None, ""
    try:
        a = pd.read_csv(io.StringIO(scarica(url_csv("ISIN", 1))), dtype=str)
        if {"NOME", "ISIN"} <= {str(c).strip().upper() for c in a.columns}:
            ana = a
        else:
            ana_err = "scheda ISIN senza colonne NOME e ISIN (colonne trovate: " + ", ".join(map(str, a.columns)) + ")"
    except Exception as e:
        ana_err = str(e)
    R = costruisci(reg, lis, ana)
    R["ana_err"] = ana_err
    return R


def periodi(serie):
    d = pd.to_datetime(serie, errors="coerce")
    ordine = sorted(d.dropna().dt.to_period("M").unique())
    etichette = [p.strftime("%m/%Y") for p in ordine]
    return d, etichette, d.isna().any()


def filtra_mesi(df, colonna, chiave):
    d, etichette, senza = periodi(df[colonna])
    scelti = st.multiselect("Mesi da esportare", etichette + (["senza data"] if senza else []),
                            default=etichette + (["senza data"] if senza else []), key=chiave)
    mask = d.dt.strftime("%m/%Y").isin(scelti) | (d.isna() & ("senza data" in scelti))
    st.caption(f"{int(mask.sum())} righe su {len(df)} selezionate")
    return df[mask]



def salva_upload(files):
    d = tempfile.mkdtemp()
    for f in files:
        with open(os.path.join(d, f.name), "wb") as o:
            o.write(f.getvalue())
    return d


st.set_page_config(page_title="Portale spese e investimenti", layout="wide")
with st.sidebar:
    st.subheader("Regole")
    if st.button("Ricarica da Google Sheet") or "R" not in st.session_state:
        try:
            st.session_state["R"] = carica_da_google()
        except Exception as e:
            st.session_state.pop("R", None)
            st.session_state["errore_sheet"] = str(e)
    st.link_button("Apri il foglio regole", SHEET_URL)
    if "R" not in st.session_state:
        st.error("Foglio regole non raggiungibile. Carica una copia di regole.xlsx (fogli Regole e Liste).")
        up = st.file_uploader("regole.xlsx", type=["xlsx"], key="up_regole")
        if up:
            x = pd.read_excel(up, sheet_name=None, header=None, dtype=str)
            st.session_state["R"] = costruisci(x["Regole"], x["Liste"], None)
            st.rerun()

R = st.session_state.get("R")
if not R:
    st.stop()

with st.sidebar:
    st.success(f"{len(R['frasi'])} regole valide, {len(R['liste']['coppie'])} combinazioni ammesse")
    if R.get("ana") is not None:
        st.success(f"{len(R['ana'])} strumenti in anagrafica (scheda ISIN)")
    elif R.get("ana_err"):
        st.warning("Anagrafica non letta: " + R["ana_err"])
    if R["errori"]:
        with st.expander(f"{len(R['errori'])} segnalazioni sulle regole", expanded=True):
            for e in R["errori"]:
                st.write("- " + e)

BANCHE = [("credem", "Credem"), ("directa", "Directa"), ("revolut", "Revolut"),
          ("trade", "Trade Republic"), ("fineco", "Fineco")]
BANCHE_INV = ("fineco", "directa", "trade")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
nomi = dict(BANCHE)

tab_s, tab_i = st.tabs(["Spese", "Investimenti"])

with tab_s:
    st.caption("Carica insieme le estrazioni di tutti i conti. Il nome di ogni file deve contenere la banca: "
               "credem, directa, revolut, trade, fineco.")
    up_s = st.file_uploader("Estrazioni dei conti", type=["csv", "xlsx", "xls"],
                            accept_multiple_files=True, key="up_s")
    if st.button("Classifica spese", type="primary", disabled=not up_s):
        df, stato = motore.leggi_banche([(f.name, f.getvalue()) for f in up_s])
        st.session_state["spese"] = (motore.classifica_df(df, R["frasi"]), stato)
    if "spese" in st.session_state:
        df, stato = st.session_state["spese"]
        righe = []
        for s_ in stato:
            ok = not s_["errore"]
            sub = df[df["file"] == s_["file"]] if (ok and len(df)) else df.iloc[0:0]
            righe.append({"Banca": nomi.get(s_["chiave"], "?"), "File": s_["file"],
                          "Movimenti letti": s_["righe"],
                          "Classificati": int((sub["fonte"] != "").sum()),
                          "Senza regola": int((sub["fonte"] == "").sum()),
                          "Esito": "OK" if ok else "ERRORE: " + s_["errore"]})
        st.dataframe(pd.DataFrame(righe), hide_index=True, use_container_width=True)
        mancanti = [n for k, n in BANCHE if k not in {s_["chiave"] for s_ in stato}]
        if mancanti:
            st.info("Non caricati: " + ", ".join(mancanti))
        if len(df):
            sel = filtra_mesi(df, "data", "mesi_spese")
            st.download_button("Scarica spese.xlsx", motore.excel_bytes(sel), "spese.xlsx", XLSX,
                               disabled=sel.empty)

with tab_i:
    st.caption("Carica insieme le estrazioni di Fineco, Directa e Trade Republic (nome file con fineco, directa, trade).")
    up_i = st.file_uploader("Estrazioni investimenti", type=["csv", "xlsx", "xls"],
                            accept_multiple_files=True, key="up_i")
    if st.button("Classifica investimenti", type="primary", disabled=not up_i):
        d = tempfile.mkdtemp()
        ignorati = []
        for f in up_i:
            if motore.riconosci_banca(f.name) in BANCHE_INV:
                with open(os.path.join(d, f.name), "wb") as o:
                    o.write(f.getvalue())
            else:
                ignorati.append(f.name)
        st.session_state["inv"] = (investimenti.elabora(d, R["ana"]), ignorati)
    if "inv" in st.session_state:
        (fin, log, manc), ignorati = st.session_state["inv"]
        for l in log:
            st.write(l)
        if ignorati:
            st.info("File non usati per gli investimenti: " + ", ".join(ignorati))
        if fin is None:
            st.warning("Nessuna riga di investimento trovata.")
        else:
            sel = filtra_mesi(fin, "Data BUY", "mesi_inv")
            st.download_button("Scarica investimenti.xlsx", investimenti.excel_bytes(sel),
                               "investimenti.xlsx", XLSX, disabled=sel.empty)
            if manc:
                st.warning(f"{len(manc)} strumenti non presenti in anagrafica: nome scritto in rosso nel file")
