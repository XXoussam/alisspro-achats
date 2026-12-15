"""Tableau de bord achats : factures -> Google Drive, données -> Google Sheets, chat avec OpenAI.
Lancer :  streamlit run app.py   (credentials.json + clés OpenAI et Supabase dans .env, voir factures.py et supabase.sql)
"""
import datetime as dt
import hashlib
import json
import math
import os
import shelve
import threading
import time
import uuid
from pathlib import Path

import altair as alt
import fitz  # PyMuPDF
import pandas as pd
import streamlit as st
from google.auth.exceptions import RefreshError
from gspread.exceptions import APIError
from openai import OpenAIError
from supabase import AuthApiError, create_client

from factures import HERE, MODELE, openai, SHEET_ID, SHEET_URL, google, importer, lister_drive, telecharger

st.set_page_config(page_title="ALISSPRO · Achats", page_icon="🥐", layout="wide")
st.secrets.load_if_toml_exists()  # Streamlit Cloud secrets -> os.environ (OpenAI, Supabase, Google keys)
VIOLET, GRIS, TEXTE, DISCRET = "#7b6cf6", "#2a2a33", "#f2f2f5", "#9a9aa5"

st.markdown(f"""<style>
header[data-testid="stHeader"] {{display:none}}
.block-container {{padding-top:1.2rem; max-width:1400px}}
.logo {{display:flex; align-items:center; gap:.7rem; font-weight:600; font-size:1.05rem}}
.logo b {{background:{VIOLET}; border-radius:8px; width:32px; height:32px; display:grid; place-items:center}}
.stTabs [data-baseweb="tab-list"] {{gap:.35rem}}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{display:none}}
.stTabs button[data-baseweb="tab"] {{background:transparent; border-radius:8px; padding:.35rem .9rem; height:auto}}
.stTabs button[aria-selected="true"] {{background:#22222a}}
.kpi {{background:#111116; border:1px solid #26262e; border-radius:12px; padding:1rem 1.1rem; height:100%}}
.kpi-t {{color:#d5d5dd; font-size:.9rem; display:flex; align-items:center; gap:.45rem}}
.kpi-v {{font-size:2rem; font-weight:700; margin:.15rem 0 .45rem; color:{TEXTE}}}
.pill {{background:#22222a; color:#b5b5c0; border-radius:6px; padding:.15rem .5rem; font-size:.8rem}}
.ok {{color:#3ecf8e}}
.card-t {{font-weight:600; display:flex; gap:.45rem; align-items:center}}
.card-s {{color:{DISCRET}; font-size:.85rem; margin-bottom:.4rem}}
[data-testid="stVerticalBlockBorderWrapper"] {{background:#111116; border-color:#26262e !important; border-radius:12px}}
.st-key-zone [data-testid="stChatMessage"] {{background:transparent; padding:.3rem 0; gap:.6rem}}
.st-key-zone [data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) {{
  flex-direction:row-reverse; margin-left:auto; max-width:75%; width:fit-content;
  background:#26262e; border-radius:18px; padding:.55rem 1rem}}
.st-key-zone [data-testid="stChatMessageAvatarUser"] {{display:none}}
.st-key-zone [data-testid="stChatMessageAvatarAssistant"] {{background:{VIOLET}}}
.st-key-historique button {{justify-content:flex-start; text-align:left}}
.st-key-historique button p {{white-space:nowrap; overflow:hidden; text-overflow:ellipsis}}
.st-key-importer [data-testid="stFileUploaderDropzone"] {{padding:0; background:none; border:none; display:block; min-height:0}}
.st-key-importer [data-testid="stFileUploaderDropzone"] > span {{display:block}}
.st-key-importer [data-testid="stFileUploaderDropzoneInstructions"] {{display:none}}
.st-key-importer button {{width:100%}}
.st-key-importer button p {{display:none}}
.st-key-importer button span:has(> [data-testid="stIconMaterial"])::after {{content:"Importer des factures"; margin-left:.5rem}}
.accueil {{text-align:center; font-size:1.7rem; font-weight:600; margin:5rem 0 .4rem}}
</style>""", unsafe_allow_html=True)


def eur(x, d=0):
    return f"{x:,.{d}f}".replace(",", " ").replace(".", ",") + " €"


def titre(t, s=""):
    st.markdown(f'<div class="card-t">{t} <span class="ok">●</span></div><div class="card-s">{s}</div>',
                unsafe_allow_html=True)


def jauge(p, valeur, legende):
    """270° SVG gauge open at the bottom, filled to p (0..1)."""
    def point(deg):
        return 150 + 110 * math.cos(math.radians(deg)), 140 + 110 * math.sin(math.radians(deg))

    def arc(fin, couleur):
        (x0, y0), (x1, y1) = point(135), point(fin)
        return (f'<path d="M{x0:.1f},{y0:.1f} A110,110 0 {int(fin - 135 > 180)} 1 {x1:.1f},{y1:.1f}" '
                f'stroke="{couleur}" stroke-width="22" stroke-linecap="round" fill="none"/>')
    return (f'<svg viewBox="0 0 300 260" style="width:100%;max-height:320px" role="img" aria-label="{valeur} — {legende}">'
            f'{arc(405, GRIS)}{arc(135 + 270 * min(max(p, 0.002), 1), VIOLET)}'
            f'<text x="150" y="150" text-anchor="middle" font-size="40" font-weight="700" fill="{TEXTE}">{valeur}</text>'
            f'<text x="150" y="182" text-anchor="middle" font-size="13" fill="#b5b5c0">{legende}</text></svg>')


ONGLETS = ("Fournisseurs", "Produits", "Comparaison", "Économies")


@st.cache_data(ttl=600, show_spinner="Lecture du Google Sheet...")
def tableaux():
    """Computed values from the Google Sheet, all tabs in one request (~0.3 s instead of ~4 s).
    Cached 10 min; imports and the refresh button clear it, so edits made in Sheets show up there."""
    plages = google().http_client.values_batch_get(SHEET_ID, [f"'{nom}'" for nom in ONGLETS], params={
        "valueRenderOption": "UNFORMATTED_VALUE", "dateTimeRenderOption": "FORMATTED_STRING"})["valueRanges"]
    grilles = {}
    for nom, plage in zip(ONGLETS, plages):
        rows = plage.get("values", [])
        largeur = max(map(len, rows), default=0)  # the API trims empty trailing cells: pad rows back to full width
        grilles[nom] = [r + [""] * (largeur - len(r)) for r in rows]

    def grille(nom):
        return grilles[nom]

    def df(rows):
        return pd.DataFrame(rows[1:], columns=rows[0]).replace("", None).dropna(how="all")

    t = {nom: df(grille(nom)) for nom in ("Fournisseurs", "Produits", "Comparaison")}
    eco = grille("Économies")  # 3-row summary on top, detail table from row 7
    t["Résumé"], t["Économies"] = df(eco[:4]).dropna(axis=1, how="all"), df(eco[6:])
    return t


CONVERSATIONS = HERE / "conversations.json"  # pre-Supabase local history, imported once then renamed


def importer_conversations_locales(sb):
    """Moves the conversations saved on this PC before Supabase into the first account that logs in."""
    if not CONVERSATIONS.exists():
        return
    for c in json.loads(CONVERSATIONS.read_text(encoding="utf-8")).values():
        cid = sb.table("conversations").insert({"titre": c["titre"], "maj": c["maj"]}).execute().data[0]["id"]
        sb.table("messages").insert([{"conversation_id": cid, "role": m["role"], "content": m["content"],
                                      "cache": m.get("cache", False)} for m in c["messages"]]).execute()
    CONVERSATIONS.rename(CONVERSATIONS.with_suffix(".importé.json"))


if not (os.environ.get("SUPABASE_URL", "").strip() and os.environ.get("SUPABASE_ANON_KEY", "").strip()):
    st.error("Supabase n'est pas configuré : ajoutez **SUPABASE_URL** et **SUPABASE_ANON_KEY** dans le fichier .env, "
             "puis relancez l'app.")
    st.stop()
if "sb" not in st.session_state:
    # one client per browser session: it carries that person's login, so the database only returns their rows
    st.session_state.sb = create_client(os.environ["SUPABASE_URL"].strip(), os.environ["SUPABASE_ANON_KEY"].strip())
sb = st.session_state.sb

if "utilisateur" not in st.session_state:
    # shortcut: the login lives in the browser tab's session, so reloading the page asks for it again;
    # upgrade to a cookie holding the refresh token if that gets annoying
    _, centre, _ = st.columns([1, 1.1, 1])
    with centre.form("connexion"):
        st.markdown('<div class="logo"><b>🥐</b> ALISSPRO · OSO — Achats fournisseurs</div>', unsafe_allow_html=True)
        st.write("")
        email = st.text_input("E-mail")
        mdp = st.text_input("Mot de passe", type="password")
        if st.form_submit_button("Se connecter", type="primary", width="stretch"):
            try:
                st.session_state.utilisateur = sb.auth.sign_in_with_password(
                    {"email": email.strip(), "password": mdp}).user.email
            except AuthApiError:
                st.error("E-mail ou mot de passe incorrect.")
            else:
                importer_conversations_locales(sb)
                st.rerun()
    st.stop()

try:
    T = tableaux()
except FileNotFoundError:
    st.error("Connexion Google manquante : placez **credentials.json** dans le dossier puis lancez "
             "`python factures.py` une fois pour autoriser l'accès (voir factures.py).")
    st.stop()
except RefreshError:  # Google expires the login every 7 days while the OAuth app is in "Testing"
    (HERE / "token.json").unlink(missing_ok=True)
    st.warning("La connexion Google a expiré. Cliquez sur **Se reconnecter** : une page Google va s'ouvrir "
               "dans le navigateur de cet ordinateur.")
    if st.button("Se reconnecter", type="primary"):
        st.rerun()
    st.stop()
except APIError as e:  # Google sometimes answers 503 for a few seconds
    st.warning(f"Google Sheets ne répond pas pour l'instant ({e}). Réessayez dans quelques secondes.")
    if st.button("Réessayer", type="primary"):
        st.rerun()
    st.stop()

@st.cache_data(ttl=300, show_spinner=False)
def factures_drive():
    """PDFs of the Drive folder, re-listed every 5 min (or with the refresh button) so files added in Drive show up."""
    return lister_drive(google())


@st.cache_data(max_entries=20, show_spinner="Chargement de la facture...")
def pages_pdf(file_id):
    """Invoice pages as PNG, fetched with the app's Google login: works in any browser, phones included,
    with no Google sign-in or PDF plugin needed on the viewer's side."""
    doc = fitz.open(stream=telecharger(google(), file_id), filetype="pdf")
    return [page.get_pixmap(dpi=110).tobytes("png") for page in doc]


@st.cache_resource
def file_attente():
    """Invoice missions shared by every browser tab, processed one at a time by a background thread.
    shortcut: kept in memory, so missions still waiting are lost if the app restarts (their PDFs stay in factures/)."""
    return {"missions": [], "thread": None, "verrou": threading.Lock()}


def travailler(fa):
    while True:
        with fa["verrou"]:
            m = next((m for m in fa["missions"] if m["etat"] == "attente"), None)
            if m is None:
                fa["thread"] = None
                return
            m["etat"], m["etape"] = "en cours", "Lecture des tableaux"
        try:
            m["rapport"] = importer([m["chemin"]], etape=lambda t: m.update(etape=t))
            m["etat"] = "doublon" if m["rapport"].startswith("DÉJÀ CONNUE") else "terminé"
        except Exception as e:  # one bad invoice must not stop the others
            m["etat"], m["rapport"] = "erreur", f"ERREUR : {e}"
        m["fin"] = time.time()


def ajouter_missions(fichiers):
    """fichiers: [(name, bytes)] -> local copy in factures/, then queued for Drive + OpenAI + Google Sheet."""
    dossier = HERE / "factures"
    dossier.mkdir(exist_ok=True)
    fa = file_attente()
    with fa["verrou"]:
        for nom, data in fichiers:
            chemin = dossier / Path(nom).name  # keep only the file name from the upload
            chemin.write_bytes(data)
            fa["missions"].append({"id": uuid.uuid4().hex[:8], "nom": chemin.name, "chemin": chemin,
                                   "etat": "attente", "etape": "En attente", "debut": time.time(), "fin": None})
        if fa["thread"] is None:
            fa["thread"] = threading.Thread(target=travailler, args=(fa,), daemon=True)
            fa["thread"].start()


ICONES = {"attente": "⏳", "en cours": "⚙️", "terminé": "✅", "doublon": "♻️", "erreur": "❌"}


def suivi_missions():
    """Live list of the queued invoices (refreshed every 2 s while some are running).
    When one finishes, the whole page reloads the tables."""
    fa = file_attente()
    missions = fa["missions"]
    finies = sum(m["fin"] is not None for m in missions)
    if finies != st.session_state.setdefault("finies_vues", finies):
        st.session_state.finies_vues = finies
        tableaux.clear()
        factures_drive.clear()
        st.rerun(scope="app")
    if not missions:
        return
    actives = sum(m["fin"] is None for m in missions)
    with st.container(border=True):
        t, b = st.columns([8, 1.3], vertical_alignment="center")
        t.markdown(f"**Traitement des factures** · {actives} en cours ou en attente · {finies} terminée(s)"
                   if actives else f"**Traitement des factures** · {finies} terminée(s), tableaux à jour")
        if not actives and b.button("Effacer", icon=":material/clear_all:", width="stretch"):
            with fa["verrou"]:
                fa["missions"][:] = [m for m in fa["missions"] if m["fin"] is None]
            st.rerun()
        for m in reversed(missions):
            duree = int((m["fin"] or time.time()) - m["debut"])
            texte = {"terminé": "Terminé : tableaux mis à jour", "doublon": "Déjà connue : rien à ajouter",
                     "erreur": "Erreur"}.get(m["etat"], m["etape"])
            if m["fin"] is None:
                st.markdown(f"{ICONES[m['etat']]} **{m['nom']}** — {texte} · {duree} s")
            else:
                with st.expander(f"{ICONES[m['etat']]} {m['nom']} — {texte} · {duree} s"):
                    st.code(m["rapport"], language=None)


# ---------- barre du haut ----------
gauche, b1, b2, b3, b4 = st.columns([5.5, 1.6, 1.3, 0.5, 0.5], vertical_alignment="center")
gauche.markdown('<div class="logo"><b>🥐</b> ALISSPRO · OSO — Achats fournisseurs</div>', unsafe_allow_html=True)
with b1.container(key="importer"):  # the uploader, styled as one button by the CSS above
    st.session_state.setdefault("envoi", 0)
    pdfs = st.file_uploader("Importer des factures", type="pdf", accept_multiple_files=True,
                            key=f"envoi_{st.session_state.envoi}", label_visibility="collapsed")
    if pdfs:
        ajouter_missions([(f.name, f.getvalue()) for f in pdfs])
        st.session_state.envoi += 1  # fresh, empty uploader: the same files are not queued twice
        st.rerun()
b2.link_button("Google Sheet", SHEET_URL, icon=":material/table:", use_container_width=True)
if b4.button("", icon=":material/logout:", help=f"Se déconnecter ({st.session_state.utilisateur})"):
    sb.auth.sign_out()
    for k in ("utilisateur", "sb", "conv", "convs"):
        st.session_state.pop(k, None)
    st.rerun()
if b3.button("", icon=":material/refresh:", help="Relire le Google Sheet et le dossier Drive"):
    tableaux.clear()
    factures_drive.clear()
    st.rerun()

# refresh only while missions run: a refresh would also fold back the report the user opened
st.fragment(suivi_missions, run_every=2 if any(m["fin"] is None for m in file_attente()["missions"]) else None)()

vue, onglet_factures, produits, comparaison, fournisseurs, assistant = st.tabs(
    ["Vue d'ensemble", "Factures", "Produits", "Comparaison", "Fournisseurs", "Assistant"])

# ---------- factures (dossier Drive) ----------
with onglet_factures:
    fichiers = factures_drive()
    if not fichiers:
        st.info("Aucune facture PDF dans le dossier Drive pour l'instant.")
    else:
        liste, apercu = st.columns([1, 1.8])
        with liste.container(border=True):
            titre(f"{len(fichiers)} factures dans Drive", "Cliquez une ligne pour l'afficher.")
            choix = st.dataframe(
                pd.DataFrame({"Facture": [f["name"].removesuffix(".pdf") for f in fichiers],
                              "Ajoutée le": [f["createdTime"][:10] for f in fichiers],
                              "Ko": [int(f.get("size", 0)) // 1024 for f in fichiers]}),
                hide_index=True, width="stretch", height=560, on_select="rerun", selection_mode="single-row")
            f = fichiers[choix.selection.rows[0] if choix.selection.rows else 0]
            st.link_button("Ouvrir dans Drive", f["webViewLink"], icon=":material/open_in_new:", width="stretch")
        with apercu.container(height=680, border=True):
            for i, png in enumerate(pages_pdf(f["id"]), 1):
                st.image(png, caption=f"{f['name']} — page {i}", width="stretch")

# ---------- vue d'ensemble ----------
four, resume, eco = T["Fournisseurs"], T["Résumé"], T["Économies"]
total = four["Montant HT €"].sum()
economie, compare, part = resume.iloc[2, 1], resume.iloc[2, 2], resume.iloc[2, 3]
principal = four.loc[four["Montant HT €"].idxmax()]

with vue:
    st.markdown("#### Santé des achats")
    kpis = [
        ("Achats HT", eur(total), f"{len(four)} fournisseurs"),
        ("Économie possible", eur(economie), f"{part:.1%} des achats comparés".replace(".", ",")),
        ("Factures", f"{int(four['Nb factures'].sum())}", f"depuis le {min(four['1re facture'])}"),
        ("Fournisseur principal", f"{principal['Montant HT €'] / total:.0%}", principal["Fournisseur"]),
    ]
    for col, (t, v, p) in zip(st.columns(4), kpis):
        col.markdown(f'<div class="kpi"><div class="kpi-t">{t} <span class="ok">●</span></div>'
                     f'<div class="kpi-v">{v}</div><span class="pill">{p}</span></div>', unsafe_allow_html=True)
    st.write("")

    c1, c2 = st.columns([1.6, 1])
    with c1.container(border=True, height=420):
        titre("Achats par fournisseur", "Part de chaque fournisseur dans le montant HT de toutes les factures.")
        parts = four.assign(Part=four["Montant HT €"] / total).sort_values("Montant HT €", ascending=False)
        parts["Légende"] = [f"{f} · {eur(m)} · {p:.1%}".replace(".", ",")
                            for f, m, p in zip(parts["Fournisseur"], parts["Montant HT €"], parts["Part"])]
        st.altair_chart(
            alt.Chart(parts).mark_arc(innerRadius=70, cornerRadius=3, padAngle=0.01).encode(
                theta="Montant HT €:Q",
                color=alt.Color("Légende:N", sort=list(parts["Légende"]), title=None,
                                scale=alt.Scale(range=[VIOLET, "#3ecf8e", "#f5a524", "#4cc3ff", "#f25f8b",
                                                       "#b58cff", "#9a9aa5"]),
                                legend=alt.Legend(labelColor="#d5d5dd", labelLimit=320, symbolType="circle")),
                order=alt.Order("Montant HT €:Q", sort="descending"),
                tooltip=["Fournisseur", alt.Tooltip("Montant HT €:Q", format=",.2f"),
                         alt.Tooltip("Part:Q", format=".1%"), "Nb factures"],
            ).properties(height=330).configure(background="transparent").configure_view(stroke=None),
            use_container_width=True, theme=None)
    with c2.container(border=True, height=420):
        titre("Économies possibles", "En achetant chaque produit comparé chez le moins cher.")
        st.markdown(jauge(part, f"{part:.1%}".replace(".", ","), f"{eur(economie)} sur {eur(compare)}"),
                    unsafe_allow_html=True)

    with st.container(border=True):
        titre("Plus gros leviers", "Produits identiques ou proches, moins chers chez un autre fournisseur.")
        top = eco.sort_values("Économie €", ascending=False).head(10)
        st.dataframe(top[["Produit", "Lien", "Payé chez", "Moins cher chez", "Payé HT €", "Économie €"]],
                     hide_index=True, width="stretch", column_config={
                         "Payé HT €": st.column_config.NumberColumn(format="%.0f €"),
                         "Économie €": st.column_config.ProgressColumn(
                             format="%.0f €", min_value=0, max_value=float(top["Économie €"].max()))})

for tab, nom in ((produits, "Produits"), (comparaison, "Comparaison"), (fournisseurs, "Fournisseurs")):
    tab.dataframe(T[nom], hide_index=True, width="stretch", height=640)

# ---------- assistant ----------
@st.cache_data(show_spinner=False)
def contexte(T):
    """Compact summary sent to the model instead of the raw tables, rebuilt only when the sheet data changes.
    Returns (text, version); the version keys the answer cache, so a new invoice invalidates old answers."""
    lignes = ["# Meilleur prix par produit comparé (prix HT les plus récents de chaque fournisseur)"]
    for _, r in T["Comparaison"].iterrows():
        type_, lien, art_a, prix_a, art_b, prix_b, unite, moins_cher = r.iloc[:8]
        (bon, p_bon), (autre, p_autre) = sorted([(art_a, prix_a), (art_b, prix_b)], key=lambda x: x[1])
        note = f" — {r.iloc[8]}" if len(r) > 8 and r.iloc[8] else ""
        lignes.append(f"- {type_} [{lien}] : moins cher {moins_cher} ({bon} {p_bon} {unite}) ; "
                      f"sinon {autre} {p_autre} {unite}{note}")
    lignes.append("\n# Économies possibles si tout est acheté au moins cher")
    lignes += [f"- {r.iloc[0]} : {r.iloc[1]:.0f} € sur {r.iloc[2]:.0f} € payés ({r.iloc[3]:.1%})"
               for _, r in T["Résumé"].iterrows()]
    lignes.append("\n# Fournisseurs (nb factures, 1re et dernière facture, montant HT, ce qu'il fournit)")
    lignes += [f"- {r.iloc[0]} : {r.iloc[1]} factures, {r.iloc[2]} → {r.iloc[3]}, {r.iloc[6]:.0f} €, {r.iloc[7]}"
               for _, r in T["Fournisseurs"].iterrows()]
    lignes.append("\n# Catalogue par fournisseur (produit ; dernier prix unitaire HT ; total HT acheté ; dernier achat)")
    for fournisseur, g in T["Produits"].groupby(T["Produits"].columns[0], sort=False):
        lignes.append(f"## {fournisseur}")
        lignes += [f"{r.iloc[1]} ; {r.iloc[4]} ; {r.iloc[5]} ; {r.iloc[7]}" for _, r in g.iterrows()]
    texte = "\n".join(lignes)
    return texte, hashlib.sha256(texte.encode()).hexdigest()[:16]


def repondre(systeme, messages):
    with openai().responses.stream(model=MODELE, instructions=systeme, input=messages,
                                   reasoning={"effort": "low"}, prompt_cache_key="alisspro-chat") as flux:
        for ev in flux:
            if ev.type == "response.output_text.delta":
                yield ev.delta


SUGGESTIONS = ["Où acheter la farine T65 le moins cher ?", "Quels sont mes 3 plus gros leviers d'économie ?",
               "Quel fournisseur pour les croissants ?", "Combien ai-je dépensé chez Leboucq ?"]


def periode(iso):
    jours = (dt.date.today() - dt.date.fromisoformat(iso[:10])).days
    return "Aujourd'hui" if jours == 0 else "7 derniers jours" if jours < 7 else "Plus ancien"


with assistant:
    donnees, version = contexte(T)
    # kept in the session and re-read only after a change: saves ~1 s of database calls on every click
    if "convs" not in st.session_state:
        st.session_state.convs = {c["id"]: c for c in
                                  sb.table("conversations").select("id,titre,maj").order("maj", desc=True).execute().data}
        st.session_state.msgs = {}
    convs = st.session_state.convs
    st.session_state.setdefault("conv", None)
    actif = st.session_state.conv if st.session_state.conv in convs else None
    if actif and actif not in st.session_state.msgs:
        st.session_state.msgs[actif] = sb.table("messages").select("role,content,cache")             .eq("conversation_id", actif).order("id").execute().data
    messages = st.session_state.msgs[actif] if actif else []
    historique, discussion = st.columns([1, 3.3])

    with historique.container(border=True, height=700, key="historique"):
        if st.button("Nouvelle conversation", icon=":material/edit_square:", type="primary", width="stretch"):
            st.session_state.conv = None
            st.rerun()
        groupe = None
        for cid, c in convs.items():
            if periode(c["maj"]) != groupe:
                groupe = periode(c["maj"])
                st.caption(groupe)
            if st.button(c["titre"], key=f"conv_{cid}", width="stretch",
                         type="secondary" if cid == actif else "tertiary"):
                st.session_state.conv = cid
                st.rerun()

    with discussion.container(border=True, height=700, key="discussion"):
        if actif:
            t, sup = st.columns([10, 1], vertical_alignment="center")
            t.markdown(f"**{convs[actif]['titre']}**")
            if sup.button("", icon=":material/delete:", help="Supprimer cette conversation"):
                sb.table("conversations").delete().eq("id", actif).execute()  # its messages go with it
                st.session_state.pop("convs")
                st.session_state.conv = None
                st.rerun()
        zone = st.container(height=540 if actif else 596, border=False, key="zone")
        clic = None
        with zone:
            if not messages:
                st.markdown('<div class="accueil">Comment puis-je vous aider ?</div>'
                            '<div class="card-s" style="text-align:center">Prix, fournisseurs, économies : '
                            'je réponds à partir de vos factures.</div>', unsafe_allow_html=True)
                for col, s in zip(st.columns(2) * 2, SUGGESTIONS):
                    if col.button(s, width="stretch", key=f"sugg_{s}"):
                        clic = s
            for m in messages:
                with st.chat_message(m["role"]):
                    st.markdown(m["content"])
                    if m.get("cache"):
                        st.caption("Réponse en cache : données inchangées, 0 token utilisé.")
        question = st.chat_input("Posez une question sur vos fournisseurs...") or clic

    if question:
        messages = messages + [{"role": "user", "content": question}]
        # same questions in the same order, on the same data -> same answer, no API call
        cle = "v2|" + version + "|" + "\n".join(" ".join(m["content"].lower().split()).rstrip(" ?!.")
                                        for m in messages if m["role"] == "user")
        systeme = ("Tu aides le gérant de 2 boulangeries parisiennes (ALISSPRO 75011, OSO SARL 75018) à choisir "
                   "ses fournisseurs. Réponds en français, court et concret, chiffres HT. Pour recommander un "
                   "fournisseur, pars de la section « Meilleur prix par produit comparé » ; un produit absent de "
                   "cette section n'a été trouvé que chez un seul fournisseur (voir le catalogue). Compare toujours le "
                   "dernier prix de chaque fournisseur, jamais un ancien prix ni une moyenne (total acheté / quantité). "
                   "Si un fournisseur a le même produit sous plusieurs noms proches dans le catalogue, prends celui "
                   "dont la date de dernier achat est la plus récente. Base-toi uniquement "
                   "sur ces données extraites des factures et dis-le quand une donnée manque.\n\n" + donnees)
        with zone:
            st.chat_message("user").markdown(question)
            with st.chat_message("assistant"):
                # shortcut: shelve is not safe for many simultaneous users; fine for one shop PC, use a DB if shared widely
                with shelve.open(str(HERE / "cache_reponses")) as cache:
                    reponse = cache.get(cle)
                en_cache = bool(reponse)
                if not en_cache:
                    try:
                        reponse = st.write_stream(repondre(
                            systeme, [{"role": m["role"], "content": m["content"]} for m in messages]))
                    except OpenAIError as e:
                        st.error(f"OpenAI : {e}")
                        st.stop()
                    with shelve.open(str(HERE / "cache_reponses")) as cache:
                        cache[cle] = reponse
        if not actif:
            actif = sb.table("conversations").insert(
                {"titre": question[:45] + ("…" if len(question) > 45 else "")}).execute().data[0]["id"]
        sb.table("messages").insert([
            {"conversation_id": actif, "role": "user", "content": question, "cache": False},  # same keys on both rows
            {"conversation_id": actif, "role": "assistant", "content": reponse, "cache": en_cache}]).execute()
        sb.table("conversations").update({"maj": dt.datetime.now(dt.timezone.utc).isoformat()})             .eq("id", actif).execute()
        st.session_state.pop("convs")  # re-read once: new title / new order
        st.session_state.conv = actif
        st.rerun()
