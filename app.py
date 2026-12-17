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
    ana = None
    try:
        a = pd.read_csv(io.StringIO(scarica(url_csv("Anagrafica", 1))), dtype=str)
        if {"NOME", "ISIN"} <= {str(c).strip().upper() for c in a.columns}:
            ana = a
    except Exception:
        pass
    return costruisci(reg, lis, ana)


def salva_upload(files):
    d = tempfile.mkdtemp()
    for f in files:
        with open(os.path.join(d, f.name), "wb") as o:
            o.write(f.getvalue())
    return d


st.set_page_config(page_title="Portale spese e investimenti", layout="wide")
st.title("Portale spese e investimenti")
st.caption("I file della banca vengono elaborati solo nel tuo browser: non vengono inviati ne salvati online.")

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
    if R["errori"]:
        with st.expander(f"{len(R['errori'])} segnalazioni sulle regole", expanded=True):
            for e in R["errori"]:
                st.write("- " + e)

BANCHE = [("credem", "Credem"), ("directa", "Directa"), ("revolut", "Revolut"),
          ("trade", "Trade Republic"), ("fineco", "Fineco")]

st.subheader("1. Carica tutte le estrazioni in un colpo solo")
st.caption("Seleziona o trascina insieme i file di tutte le banche. Il nome di ogni file deve contenere "
           "il nome della banca: credem, directa, revolut, trade, fineco.")
up = st.file_uploader("Estrazioni bancarie", type=["csv", "xlsx", "xls"], accept_multiple_files=True,
                      label_visibility="collapsed")

st.subheader("2. Elabora")
if st.button("Classifica spese e investimenti", type="primary", disabled=not up):
    files = [(f.name, f.getvalue()) for f in up]
    df, stato = motore.leggi_banche(files)
    df = motore.classifica_df(df, R["frasi"])
    d = tempfile.mkdtemp()
    for nome, dati in files:
        if motore.riconosci_banca(nome):
            with open(os.path.join(d, nome), "wb") as o:
                o.write(dati)
    inv = investimenti.elabora(d, R["ana"])
    st.session_state["ris"] = (df, stato, inv)

if "ris" in st.session_state:
    df, stato, (fin, log_inv, manc) = st.session_state["ris"]
    st.subheader("Esito")
    nomi = dict(BANCHE)
    righe = []
    for s_ in stato:
        sub = df[df["file"] == s_["file"]] if len(df) else df
        ok = not s_["errore"]
        righe.append({
            "Banca": nomi.get(s_["chiave"], "?"), "File": s_["file"],
            "Movimenti letti": s_["righe"],
            "Classificati": int((sub["fonte"] != "").sum()) if ok and len(sub) else 0,
            "Senza regola": int((sub["fonte"] == "").sum()) if ok and len(sub) else 0,
            "Esito": "OK" if ok else "ERRORE: " + s_["errore"]})
    st.dataframe(pd.DataFrame(righe), hide_index=True, use_container_width=True)
    mancanti = [nome for k, nome in BANCHE if k not in {s_["chiave"] for s_ in stato}]
    if mancanti:
        st.info("Non caricati: " + ", ".join(mancanti))

    if len(df):
        st.download_button("Scarica spese.xlsx", motore.excel_bytes(df), "spese.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if fin is not None:
        st.write("Investimenti: " + "; ".join(l for l in log_inv if not l.startswith("MANCA")))
        st.download_button("Scarica investimenti.xlsx", investimenti.excel_bytes(fin), "investimenti.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if manc:
            st.warning(f"{len(manc)} strumenti non presenti in anagrafica (colonne lasciate vuote)")
    elif any(s_["chiave"] in ("fineco", "directa", "trade") for s_ in stato):
        st.warning("Investimenti: nessuna riga trovata. " + "; ".join(log_inv))
