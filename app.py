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
    ana_up = st.file_uploader("Anagrafica investimenti (facoltativa)", type=["xlsx"], key="up_ana")

R = st.session_state.get("R")
if not R:
    st.stop()

with st.sidebar:
    st.success(f"{len(R['frasi'])} regole valide, {len(R['liste']['coppie'])} combinazioni ammesse")
    if R["errori"]:
        with st.expander(f"{len(R['errori'])} segnalazioni sulle regole", expanded=True):
            for e in R["errori"]:
                st.write("- " + e)

COMBO = [f"{a} | {b}" for a, b in R["liste"]["coppie"]]
tab_s, tab_i, tab_r = st.tabs(["Spese", "Investimenti", "Nuova regola"])

with tab_s:
    files = st.file_uploader("Estrazioni dei conti (nome file con Credem, Directa, Revolut, Trade, Fineco)",
                             accept_multiple_files=True, key="f_spese")
    if st.button("Classifica spese", type="primary", disabled=not files):
        df, log = motore.classifica(salva_upload(files), R["frasi"])
        st.session_state["S"], st.session_state["S_log"] = df, log
    if "S_log" in st.session_state:
        with st.expander("Dettaglio caricamento file"):
            st.text(st.session_state["S_log"])
    S = st.session_state.get("S")
    if S is not None and not S.empty:
        c = S["fonte"].replace("", "da rivedere").value_counts()
        st.write("Righe per metodo: " + ", ".join(f"{k}: {v}" for k, v in c.items()) + f" - totale {len(S)}")
        rev = S[S["rivedere"]].copy()
        finale = S.copy()
        nuove = []
        if len(rev):
            st.subheader(f"Da rivedere ({len(rev)})")
            ed = pd.DataFrame({
                "data": rev["data"].dt.date, "banca": rev["banca"], "importo": rev["importo"],
                "descrizione": rev["descrizione_originale"],
                "classificazione": "", "frase regola": [motore.suggerisci_frase(d) for d in rev["descrizione_originale"]],
                "salva come regola": False}, index=rev.index)
            out = st.data_editor(
                ed, key="ed_rev", use_container_width=True, hide_index=True,
                disabled=["data", "banca", "importo", "descrizione"],
                column_config={"classificazione": st.column_config.SelectboxColumn(options=[""] + COMBO)})
            for i, r in out.iterrows():
                if r["classificazione"]:
                    c1, c2 = [x.strip() for x in r["classificazione"].split("|")]
                    finale.loc[i, ["cluster1", "cluster2", "fonte", "rivedere"]] = [c1, c2, "manuale", False]
                    if r["salva come regola"] and motore.norm_frase(r["frase regola"]):
                        nuove.append(motore.riga_regola(r["frase regola"], c1, c2))
        if nuove:
            st.write("Righe da incollare in fondo al foglio Regole (colonne A-F):")
            st.code("\n".join(dict.fromkeys(nuove)), language=None)
        st.download_button("Scarica spese.xlsx", motore.excel_bytes(finale), "spese.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with st.expander("Tutte le righe"):
            st.dataframe(finale.drop(columns=["conf"]), use_container_width=True)

with tab_i:
    files_i = st.file_uploader("Estrazioni investimenti (Fineco, Directa, Trade Republic)",
                               accept_multiple_files=True, key="f_inv")
    if st.button("Classifica investimenti", type="primary", disabled=not files_i):
        ana = pd.read_excel(ana_up, dtype=str) if ana_up else R["ana"]
        fin, log, manc = investimenti.elabora(salva_upload(files_i), ana)
        st.session_state["I"] = (fin, log, manc)
    if "I" in st.session_state:
        fin, log, manc = st.session_state["I"]
        st.text("\n".join(log))
        if fin is None:
            st.warning("Nessuna riga di investimento trovata.")
        else:
            st.dataframe(fin, use_container_width=True)
            st.download_button("Scarica investimenti.xlsx", investimenti.excel_bytes(fin), "investimenti.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            if manc:
                with st.expander(f"{len(manc)} strumenti non in anagrafica"):
                    st.write("\n".join("- " + m for m in manc))

with tab_r:
    st.write("Le regole vivono nel foglio Google: qui controlli la regola e copi la riga pronta da incollare.")
    c1_, c2_ = st.columns(2)
    frase = c1_.text_input("Parola o gruppo di parole")
    combo = c2_.selectbox("Classificazione (cluster 1 | cluster 2)", COMBO)
    s1, s2, s3 = st.columns(3)
    segno = s1.selectbox("Segno", ["", "+", "-"], format_func=lambda x: {"": "qualsiasi", "+": "solo entrate", "-": "solo uscite"}[x])
    conti = s2.multiselect("Solo per questi conti", R["liste"]["conti"])
    campo = s3.selectbox("Cerca in", R["liste"]["campi"], index=0)
    if frase:
        c1, c2 = [x.strip() for x in combo.split("|")]
        conto = ",".join(conti)
        st.caption(f"Frase letta come: {motore.norm_frase(frase) or '-'}")
        msg, ok = motore.verifica_nuova(frase, c1, c2, segno, conto, campo, R["frasi"])
        for m in msg:
            (st.warning if not ok else st.info)(m)
        S = st.session_state.get("S")
        if S is not None and motore.norm_frase(frase):
            t = " " + motore.norm_frase(frase) + " "
            hit = S[[t in motore.token_riga(d) for d in S["descrizione_originale"]]]
            st.write(f"Righe delle estrazioni caricate che la contengono: {len(hit)}")
            if len(hit):
                st.dataframe(hit[["data", "banca", "importo", "descrizione_originale", "cluster1", "cluster2"]].head(20))
        if ok and motore.norm_frase(frase):
            st.write("Riga da incollare in fondo al foglio Regole (colonne A-F):")
            st.code(motore.riga_regola(frase, c1, c2, segno, conto, campo), language=None)
