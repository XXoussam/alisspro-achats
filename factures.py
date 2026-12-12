"""Facture fournisseur (PDF) -> Google Drive + JSON -> onglets Produits, Fournisseurs, Comparaison, Économies.

Usage :  python factures.py                       (1re fois : connexion Google dans le navigateur)
         python factures.py facture1.pdf [...]    (importe des factures)
Besoin : credentials.json (client OAuth Google, type "Application de bureau") dans ce dossier,
         et la clé OPENAI_API_KEY dans le fichier .env.
"""
import base64
import datetime as dt
import hashlib
import json
import os
import sys
from pathlib import Path

import gspread
from dotenv import load_dotenv
from openai import OpenAI, OpenAIError
from pydantic import BaseModel

HERE = Path(__file__).parent
load_dotenv(HERE / ".env")  # OPENAI_API_KEY; a variable already set in Windows wins
JSON_DIR = HERE / "json"
SHEET_ID = "1a0-sXH4sXYs8znkdCZU53Lzf5ZPKeN2ma5rkN306rqk"  # "Fournisseurs ALISSPRO — produits et comparaison"
DRIVE_FOLDER_ID = "1h9RxPl3IM_-LLtGVqWvDWR7RSHoJikyP"       # dossier des factures
SHEET_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}"
MODELE = "gpt-6.2-sol"  # OpenAI model for invoice reading and the chat (gpt-5 was shut down on 2026-12-11)
EPOCH = dt.date(1899, 12, 30)  # Google Sheets date serial 0
DATE_COLS = {"Produits": (6, 7), "Fournisseurs": (2, 3)}


class Ligne(BaseModel):
    produit: str
    categorie: str
    quantite: float  # in the same unit as prix_unitaire_ht
    prix_unitaire_ht: float
    total_ht: float


class Facture(BaseModel):
    fournisseur: str
    numero: str
    date: dt.date
    total_ht: float
    lignes: list[Ligne]


class Extraction(BaseModel):
    factures: list[Facture]


class Cote(BaseModel):
    fournisseur: str  # exact supplier name in Produits
    produit: str      # exact product name in Produits
    facteur: float    # compared units in one invoice unit: compared price = invoice price / facteur
    nom_court: str    # "Leboucq", "METRO"...
    article: str      # short label shown in Comparaison


class Comparaison(BaseModel):
    type_produit: str
    lien: str         # Identique | Très proche | Similaire
    unite: str        # "€/kg", "€/pièce"...
    a: Cote
    b: Cote
    note: str


class Rapprochement(BaseModel):
    comparaisons: list[Comparaison]


# ---------- Google ----------

def google():
    """On this PC: credentials.json + token.json. On a server (Streamlit Cloud): token.json's content
    in the GOOGLE_TOKEN secret, since there is no browser there to log in."""
    if not (HERE / "token.json").exists() and os.environ.get("GOOGLE_TOKEN", "").strip():
        from google.oauth2.credentials import Credentials
        return gspread.authorize(Credentials.from_authorized_user_info(
            json.loads(os.environ["GOOGLE_TOKEN"]), gspread.auth.DEFAULT_SCOPES))
    return gspread.oauth(credentials_filename=HERE / "credentials.json",
                         authorized_user_filename=HERE / "token.json")


def lire(sh, nom):
    """Raw grid: formulas as text, numbers as numbers, dates as datetime.date."""
    rows = sh.worksheet(nom).get_all_values(value_render_option="FORMULA")
    for r in rows[1:]:
        for c in DATE_COLS.get(nom, ()):
            if isinstance(r[c], (int, float)):
                r[c] = EPOCH + dt.timedelta(days=r[c])
    return rows


def ecrire(sh, tables):
    """One request for all tabs. Text gets a leading ' so Sheets never turns a product name into a number/date."""
    def cell(v):
        if isinstance(v, dt.date):
            return v.isoformat()
        if isinstance(v, str) and not v.startswith("="):
            return "'" + v if v else v
        return v
    sh.values_batch_update({"valueInputOption": "USER_ENTERED", "data": [
        {"range": f"'{nom}'!A1", "values": [[cell(v) for v in r] for r in rows]} for nom, rows in tables.items()]})


def envoyer_drive(gc, nom, data: bytes):
    """Uploads the PDF to the invoices folder unless the same file (same content, whatever its name) is there.
    A different file with an already-used name gets a suffix, so both stay visible."""
    s = gc.http_client.session
    r = s.get("https://www.googleapis.com/drive/v3/files", params={
        "q": f"'{DRIVE_FOLDER_ID}' in parents and trashed = false",
        "fields": "files(name,md5Checksum)", "pageSize": 1000})
    r.raise_for_status()
    presents = r.json()["files"]
    md5 = hashlib.md5(data).hexdigest()
    doublon = next((f["name"] for f in presents if f.get("md5Checksum") == md5), None)
    if doublon:
        return f"doublon, déjà dans Drive sous « {doublon} » : pas renvoyé"
    if any(f["name"] == nom for f in presents):
        nom = f"{Path(nom).stem} ({md5[:6]}).pdf"
    r = s.post("https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable",
               json={"name": nom, "parents": [DRIVE_FOLDER_ID]})
    r.raise_for_status()
    s.put(r.headers["Location"], data=data, headers={"Content-Type": "application/pdf"}).raise_for_status()
    return f"envoyé dans Drive sous « {nom} »"


def lister_drive(gc):
    """PDFs in the invoices folder, newest name first (names start with the invoice date)."""
    r = gc.http_client.session.get("https://www.googleapis.com/drive/v3/files", params={
        "q": f"'{DRIVE_FOLDER_ID}' in parents and mimeType = 'application/pdf' and trashed = false",
        "fields": "files(id,name,createdTime,size,webViewLink)", "orderBy": "name desc", "pageSize": 1000})
    r.raise_for_status()
    return r.json()["files"]


def telecharger(gc, file_id) -> bytes:
    r = gc.http_client.session.get(f"https://www.googleapis.com/drive/v3/files/{file_id}", params={"alt": "media"})
    r.raise_for_status()
    return r.content


# ---------- OpenAI ----------

def openai():
    if not os.environ.get("OPENAI_API_KEY", "").strip():
        raise OpenAIError("Clé OpenAI manquante : collez-la dans le fichier .env (OPENAI_API_KEY=...), puis relancez l'app.")
    return OpenAI()


def connus(produits):
    """Existing supplier -> product names, so the model reuses the exact names the Économies SUMIFS rely on."""
    par_fournisseur, categories = {}, set()
    for f, p, c, *_ in produits[1:]:
        if f:
            par_fournisseur.setdefault(f, []).append(p)
            categories.add(c)
    return par_fournisseur, sorted(c for c in categories if c)


def extraire(pdf: Path, par_fournisseur, categories) -> Extraction:
    consigne = f"""Extrais chaque facture de ce PDF (un PDF peut en contenir plusieurs). Une ligne par article facturé, frais compris (livraison, gasoil...), montants HT.
- date : date de la facture, année sur 4 chiffres (une date imprimée 04/12/26 est le 4 décembre 2026).
- quantite et prix_unitaire_ht dans la même unité (kg, pièce, carton...), de sorte que quantite x prix_unitaire_ht = total_ht de la ligne.
- fournisseur : si c'est l'un de ceux-ci, reprends exactement son nom : {list(par_fournisseur)}. Le nom peut n'apparaître que dans le logo.
- produit : si l'article est déjà connu chez ce fournisseur, reprends exactement le nom de la liste ci-dessous ; sinon un nom court en français (désignation + conditionnement).
- categorie : une de {categories}.
Produits connus par fournisseur :
{json.dumps(par_fournisseur, ensure_ascii=False)}"""
    rep = openai().responses.parse(
        model=MODELE,
        reasoning={"effort": "medium"},
        text_format=Extraction,
        input=[{"role": "user", "content": [
            {"type": "input_file", "filename": pdf.name,
             "file_data": "data:application/pdf;base64," + base64.b64encode(pdf.read_bytes()).decode()},
            {"type": "input_text", "text": consigne},
        ]}],
    )
    if rep.status != "completed" or rep.output_parsed is None:
        raise RuntimeError(f"{pdf.name} : extraction incomplète (statut {rep.status}, {rep.incomplete_details})")
    return rep.output_parsed


def rapprocher(nouveaux, produits, comparaisons) -> Rapprochement:
    """Asks the model which new products match a product bought from another supplier."""
    consigne = f"""Tu tiens le tableau de comparaison des fournisseurs de 2 boulangeries.
Nouveaux produits (fournisseur ; produit ; prix unitaire HT de la facture) :
{chr(10).join(f"{f} ; {p} ; {prix}" for f, p, prix in nouveaux)}

Pour chaque nouveau produit, cherche dans le catalogue un produit identique, très proche ou similaire (même usage) chez un AUTRE fournisseur.
- Ne propose une comparaison que si elle est utile pour choisir un fournisseur ; aucune plutôt qu'une douteuse ; pas de paire déjà comparée.
- fournisseur et produit : recopie exactement les noms du catalogue.
- unite : l'unité comparée, la même des deux côtés (€/kg, €/L, €/pièce...).
- facteur : nombre d'unités comparées dans une unité de prix de la facture (prix au carton de 150 pièces comparé à la pièce -> 150 ; seau de 4,7 kg comparé au kg -> 4.7 ; prix déjà au kg -> 1).
- lien : Identique, Très proche ou Similaire. note : la différence à connaître (format, qualité), sinon vide.

Comparaisons existantes :
{chr(10).join(f"- {r[0]} : {r[2]} / {r[4]}" for r in comparaisons[1:] if r[0])}

Catalogue (fournisseur ; produit ; dernier prix unitaire HT) :
{chr(10).join(f"{r[0]} ; {r[1]} ; {r[4]}" for r in produits[1:] if r[0])}"""
    rep = openai().responses.parse(model=MODELE, reasoning={"effort": "medium"}, text_format=Rapprochement,
                                   input=consigne)
    if rep.status != "completed" or rep.output_parsed is None:
        raise RuntimeError(f"rapprochement incomplet (statut {rep.status})")
    return rep.output_parsed


# ---------- Fusion ----------

def _crit(s):
    """Text as an exact SUMIFS criterion: quotes doubled, wildcards * ? ~ escaped."""
    for c in "~*?":
        s = s.replace(c, "~" + c)
    return '"' + s.replace('"', '""') + '"'


def somme_produit(col, fournisseur, produit):
    return f"SUMIFS(Produits!${col}:${col},Produits!$A:$A,{_crit(fournisseur)},Produits!$B:$B,{_crit(produit)})"


def prix_formule(fournisseur, produit, facteur):
    """Comparaison price that follows the product's latest invoice price in Produits."""
    return f"=ROUND({somme_produit('E', fournisseur, produit)}/{facteur:g},3)"


def ajouter_comparaisons(tables, rapprochement, nouveaux) -> str:
    """Appends checked matches to Comparaison and Économies (price cells are formulas on Produits)."""
    prix = {(r[0], r[1]): r[4] for r in tables["Produits"][1:] if r[0]}
    comp, eco = tables["Comparaison"], tables["Économies"]
    deja = {(r[2], r[4]) for r in comp[1:]}
    payes = {r[3] for r in eco[7:]}
    lignes = []
    for c in rapprochement.comparaisons:
        a, b = c.a, c.b
        cles = (a.fournisseur, a.produit), (b.fournisseur, b.produit)
        # the model's answer is untrusted: names must exist, one side must be new, prices must be in the same range
        if (not all(k in prix and isinstance(prix[k], (int, float)) for k in cles) or a.fournisseur == b.fournisseur
                or not any(k in nouveaux for k in cles) or min(a.facteur, b.facteur) <= 0
                or c.lien not in ("Identique", "Très proche", "Similaire")):
            lignes.append(f"   comparaison écartée (noms ou lien invalides) : {c.type_produit}")
            continue
        pa, pb = prix[cles[0]] / a.facteur, prix[cles[1]] / b.facteur
        if not (0 < pa < 3 * pb and 0 < pb < 3 * pa):
            lignes.append(f"   comparaison écartée (prix trop éloignés : {pa:.3f} / {pb:.3f}) : {c.type_produit}")
            continue
        art_a, art_b = f"{a.nom_court} — {a.article}", f"{b.nom_court} — {b.article}"
        if (art_a, art_b) in deja:
            continue
        n = len(comp) + 1
        comp.append([c.type_produit, c.lien, art_a, prix_formule(a.fournisseur, a.produit, a.facteur), art_b,
                     prix_formule(b.fournisseur, b.produit, b.facteur), c.unite,
                     f'=IF(D{n}<F{n},LEFT(C{n},FIND(" —",C{n})-1),LEFT(E{n},FIND(" —",E{n})-1))', c.note])
        deja.add((art_a, art_b))
        cher = a if pa >= pb else b  # savings come from what is bought at the higher price
        f_ht = "=" + somme_produit("F", cher.fournisseur, cher.produit)
        # shortcut: a product already in Économies is not added twice (avoids double-counting its savings);
        # the new comparison still shows in Comparaison. Upgrade: point the old row at the cheaper comparison.
        if f_ht not in payes:
            m = len(eco) + 1
            eco.append([c.type_produit, c.lien, cher.nom_court, f_ht,
                        f"={somme_produit('I', cher.fournisseur, cher.produit)}*{cher.facteur:g}",
                        c.unite.removeprefix("€/"), f"=Comparaison!H{n}", f"=MIN(Comparaison!D{n},Comparaison!F{n})",
                        f"=E{m}*H{m}", f"=D{m}-I{m}"])
            payes.add(f_ht)
        lignes.append(f"   nouvelle comparaison : {c.type_produit} ({art_a} {pa:.3f} / {art_b} {pb:.3f} {c.unite})")
    return "\n".join(lignes)


def fusionner(tables, facture: Facture) -> str:
    """Adds one invoice into tables["Produits"] + tables["Fournisseurs"] (lists of rows, header first)."""
    four, prod = tables["Fournisseurs"], tables["Produits"]
    ligne_f = next((r for r in four[1:] if r[0] == facture.fournisseur), None)
    # shortcut: an invoice dated on/before the supplier's last known invoice counts as already in the sheet
    # (also blocks a 2nd invoice from the same supplier on the same day); upgrade to an invoice-number ledger if that bites.
    if ligne_f and ligne_f[3] >= facture.date:
        return f"IGNORÉE {facture.fournisseur} n°{facture.numero} du {facture.date} (déjà couverte)"

    index = {(r[0], r[1]): r for r in prod[1:] if r[0]}
    nouveaux, prix_changes = [], []
    for l in facture.lignes:
        r = index.get((facture.fournisseur, l.produit))
        if r is None:
            r = [facture.fournisseur, l.produit, l.categorie, 1, l.prix_unitaire_ht,
                 l.total_ht, facture.date, facture.date, l.quantite]
            prod.append(r)
            index[(facture.fournisseur, l.produit)] = r
            nouveaux.append(l.produit)
            continue
        r[3] += 1
        r[5] = round(r[5] + l.total_ht, 2)
        if isinstance(r[8], (int, float)):  # some rows hold a =F/E formula instead: leave those
            r[8] += l.quantite
        r[6] = min(r[6], facture.date)
        if facture.date >= r[7]:
            if abs(r[4] - l.prix_unitaire_ht) > 0.0005:
                prix_changes.append(f"{l.produit}: {r[4]} -> {l.prix_unitaire_ht}")
            r[4], r[7] = l.prix_unitaire_ht, facture.date

    if ligne_f is None:
        n = len(four) + 1
        four.append([facture.fournisseur, 1, facture.date, facture.date, f"=ROUND((D{n}-C{n})/30.44,1)",
                     f"=ROUND((TODAY()-C{n})/30.44,1)", facture.total_ht, "À compléter"])
    else:
        ligne_f[1] += 1
        ligne_f[2] = min(ligne_f[2], facture.date)
        ligne_f[3] = max(ligne_f[3], facture.date)
        ligne_f[6] = round(ligne_f[6] + facture.total_ht, 2)

    ecart = round(sum(l.total_ht for l in facture.lignes) - facture.total_ht, 2)
    rapport = f"OK {facture.fournisseur} n°{facture.numero} du {facture.date} : {len(facture.lignes)} lignes, {facture.total_ht} € HT"
    if ecart:
        rapport += f"\n   ! somme des lignes - total facture = {ecart} € : vérifier"
    if nouveaux:
        rapport += "\n   nouveaux produits : " + "; ".join(nouveaux)
    if prix_changes:
        rapport += "\n   prix changés (Comparaison et Économies suivent) : " + "; ".join(prix_changes)
    return rapport


def importer(pdfs, etape=print):
    """PDF paths -> Drive upload + OpenAI extraction (cached in json/) + merge into the Google Sheet.
    etape(text) is called at each step, for progress display."""
    gc = google()
    sh = gc.open_by_key(SHEET_ID)
    tables = {nom: lire(sh, nom) for nom in ("Produits", "Fournisseurs", "Comparaison", "Économies")}
    avant = {(r[0], r[1]) for r in tables["Produits"][1:]}
    par_fournisseur, categories = connus(tables["Produits"])
    JSON_DIR.mkdir(exist_ok=True)
    rapports = []
    for pdf in map(Path, pdfs):
        data = pdf.read_bytes()
        etape("Envoi dans Google Drive")
        rapports.append(f"{pdf.name} : {envoyer_drive(gc, pdf.name, data)}")
        # keyed by content: the same PDF under another name is never sent to OpenAI twice
        out = JSON_DIR / f"{hashlib.md5(data).hexdigest()}.json"
        if out.exists():
            extraction = Extraction.model_validate_json(out.read_text(encoding="utf-8"))
        else:
            etape("Lecture de la facture par l'IA")
            extraction = extraire(pdf, par_fournisseur, categories)
            # a misread year would make the duplicate guard skip a new invoice without a word: fail loudly instead
            mauvaises = [f.date for f in extraction.factures
                         if not dt.date(2020, 1, 1) <= f.date <= dt.date.today() + dt.timedelta(days=31)]
            if mauvaises:
                raise RuntimeError(f"{pdf.name} : date de facture lue invalide ({mauvaises[0]}), rien n'a été ajouté")
            out.write_text(extraction.model_dump_json(indent=2), encoding="utf-8")
        for f in sorted(extraction.factures, key=lambda f: f.date):
            rapports.append(fusionner(tables, f))
    nouveaux = {(r[0], r[1]): r[4] for r in tables["Produits"][1:] if (r[0], r[1]) not in avant}
    if nouveaux:
        etape("Recherche des produits comparables")
        r = rapprocher([(f, p, prix) for (f, p), prix in nouveaux.items()], tables["Produits"], tables["Comparaison"])
        rapports.append(ajouter_comparaisons(tables, r, nouveaux) or "   aucun produit comparable chez un autre fournisseur")
    etape("Mise à jour du Google Sheet")
    ecrire(sh, tables)
    return "\n".join(x for x in rapports if x)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Connecté à :", google().open_by_key(SHEET_ID).title)
    else:
        print(importer(sys.argv[1:]))
