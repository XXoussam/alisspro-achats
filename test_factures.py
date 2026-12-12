"""python test_factures.py  — checks the merge logic on in-memory tables (no Google, no API)."""
import datetime as dt

import factures
from factures import Extraction, nom_facture, verifier, Comparaison, Cote, Facture, Ligne, Rapprochement, ajouter_comparaisons, fusionner

D = dt.date
tables = {
    "Produits": [
        ["Fournisseur", "Produit", "Catégorie", "Nb achats", "Prix", "Total", "1er", "Dernier", "Qté"],
        ["Moulins Bourgeois", "Farine sac 25 kg", "Boulangerie", 2, 0.68, 680, D(2025, 10, 22), D(2026, 12, 3), 1000],
        ["Moulins Bourgeois", "Sac vide", "Emballage", 1, 1.59, 9.54, D(2026, 12, 3), D(2026, 12, 3), "=IFERROR(F3/E3,0)"],
    ],
    "Fournisseurs": [
        ["Fournisseur", "Nb", "1re", "Dernière", "Période", "Ancienneté", "Montant", "Quoi"],
        ["Moulins Bourgeois", 2, D(2025, 10, 22), D(2026, 12, 3), "=ROUND((D2-C2)/30.44,1)", "=x", 810.65, "Meunier"],
    ],
}
farine, sac = tables["Produits"][1], tables["Produits"][2]

f = Facture(fournisseur="Moulins Bourgeois", numero="T1", date=D(2026, 12, 20), total_ht=382.04, total_ttc=403.05, lignes=[
    Ligne(produit="Farine sac 25 kg", categorie="Boulangerie", quantite=500, prix_unitaire_ht=0.7, total_ht=350),
    Ligne(produit="Sac vide", categorie="Emballage", quantite=6, prix_unitaire_ht=1.59, total_ht=9.54),
    Ligne(produit="Produit nouveau", categorie="Boulangerie", quantite=1, prix_unitaire_ht=22.5, total_ht=22.5),
])
print(fusionner(tables, f))
assert farine[3:] == [3, 0.7, 1030, D(2025, 10, 22), D(2026, 12, 20), 1500]
assert sac[8] == "=IFERROR(F3/E3,0)" and sac[5] == 19.08  # formula column left alone
assert tables["Produits"][3][:2] == ["Moulins Bourgeois", "Produit nouveau"]
assert tables["Fournisseurs"][1][1:4] == [3, D(2025, 10, 22), D(2026, 12, 20)]
assert tables["Fournisseurs"][1][6] == 1192.69

assert fusionner(tables, f).startswith("IGNORÉE")  # same invoice again
assert farine[3] == 3

print(fusionner(tables, f.model_copy(update={"fournisseur": "Nouveau fournisseur"})))
assert tables["Fournisseurs"][2][4] == "=ROUND((D3-C3)/30.44,1)"

# --- new products matched to another supplier -> Comparaison + Économies rows built as formulas
tables["Produits"].append(["METRO", 'Farine "T65" 25 kg', "Boulangerie", 1, 15.0, 15.0, D(2026, 12, 20), D(2026, 12, 20), 1])
tables["Comparaison"] = [["Type", "Lien", "A", "Prix A", "B", "Prix B", "Unité", "Moins cher", "Note"]]
tables["Économies"] = [["r"]] * 6 + [["Produit", "Lien", "Payé chez"]]
cote = lambda f, p, k, court: Cote(fournisseur=f, produit=p, facteur=k, nom_court=court, article=p)
r = Rapprochement(comparaisons=[
    Comparaison(type_produit="Farine T65", lien="Identique", unite="€/kg", note="",
                a=cote("Moulins Bourgeois", "Farine sac 25 kg", 1, "Bourgeois"),
                b=cote("METRO", 'Farine "T65" 25 kg', 25, "METRO")),
    Comparaison(type_produit="Inventé", lien="Identique", unite="€/kg", note="",   # unknown product: dropped
                a=cote("Moulins Bourgeois", "N'existe pas", 1, "Bourgeois"), b=cote("METRO", 'Farine "T65" 25 kg', 25, "METRO")),
    Comparaison(type_produit="Facteur faux", lien="Identique", unite="€/kg", note="",  # 15 €/kg vs 0.7: dropped
                a=cote("Moulins Bourgeois", "Farine sac 25 kg", 1, "Bourgeois"), b=cote("METRO", 'Farine "T65" 25 kg', 1, "METRO")),
])
print(ajouter_comparaisons(tables, r, {("METRO", 'Farine "T65" 25 kg'): 15.0}))
comp, eco = tables["Comparaison"], tables["Économies"]
assert len(comp) == 2 and len(eco) == 8
assert comp[1][5] == '=ROUND(SUMIFS(Produits!$E:$E,Produits!$A:$A,"METRO",Produits!$B:$B,"Farine ""T65"" 25 kg")/25,3)'
assert comp[1][7].startswith('=IF(D2<F2')
assert eco[7][2] == "Bourgeois" and eco[7][6:] == ["=Comparaison!H2", "=MIN(Comparaison!D2,Comparaison!F2)", "=E8*H8", "=D8-I8"]
assert eco[7][3] == '=SUMIFS(Produits!$F:$F,Produits!$A:$A,"Moulins Bourgeois",Produits!$B:$B,"Farine sac 25 kg")'
ajouter_comparaisons(tables, r, {("METRO", 'Farine "T65" 25 kg'): 15.0})  # same answer again: nothing added
assert len(comp) == 2 and len(eco) == 8

# --- Drive file name, like the existing ones
g = f.model_copy(update={"fournisseur": "Délice & Création Île-de-France", "numero": "FA/26 001", "date": D(2026, 12, 4)})
assert nom_facture(g) == "2026-12-04_Délice-Création-Île-de-France_Facture-FA-26-001_403.05EUR.pdf", nom_facture(g)

# --- readings that don't hold together are rejected
def rejet(**changes):
    try:
        verifier(Extraction(factures=[f.model_copy(update=changes)]))
    except ValueError as e:
        return str(e)
verifier(Extraction(factures=[f]))  # the good one passes
assert "somme des lignes" in rejet(total_ht=500)
assert "date" in rejet(date=D(411, 12, 26))
assert "aucune ligne" in rejet(lignes=[])
assert "TTC" in rejet(total_ttc=100)

# --- all-or-nothing: if the Sheet write fails after the Drive upload, the file is taken back out of Drive
import tempfile
from pathlib import Path
journal = []
pdf = Path(tempfile.mkdtemp()) / "scan.pdf"
pdf.write_bytes(b"%PDF-test")
h = f.model_copy(update={"fournisseur": "Fournisseur test", "date": D(2026, 12, 21)})
base = {"Produits": [["F", "P", "C", "N", "Px", "T", "1er", "Der", "Q"]], "Fournisseurs": [["F"] * 8],
        "Comparaison": [["T"] * 9], "Économies": [["r"]] * 7}
factures.JSON_DIR = pdf.parent
factures.lire = lambda sh, nom: [list(r) for r in base[nom]]
factures.dossier_drive = lambda gc: []
factures.extraire = lambda *a: Extraction(factures=[h])
factures.rapprocher = lambda *a: factures.Rapprochement(comparaisons=[])
factures.envoyer_drive = lambda gc, nom, data, presents: (journal.append(("envoi", nom)), ("id42", nom))[1]
factures.retirer_drive = lambda gc, fid: journal.append(("retrait", fid))
def panne(sh, tables): raise ConnectionError("Sheets indisponible")
factures.ecrire = panne
try:
    factures.importer_un(None, None, pdf, lambda t: None)
    raise AssertionError("aurait dû échouer")
except RuntimeError as e:
    assert "retirée de Drive" in str(e), e
assert journal == [("envoi", "2026-12-21_Fournisseur-test_Facture-T1_403.05EUR.pdf"), ("retrait", "id42")], journal

# a bad AI reading stops before Drive: nothing sent
journal.clear()
(pdf.parent / "scan2.pdf").write_bytes(b"%PDF-autre")
factures.extraire = lambda *a: Extraction(factures=[h.model_copy(update={"total_ht": 999})])
try:
    factures.importer_un(None, None, pdf.parent / "scan2.pdf", lambda t: None)
    raise AssertionError("aurait dû échouer")
except RuntimeError as e:
    assert "Rien n'a été envoyé" in str(e), e
assert journal == [], journal
print("tests OK")
