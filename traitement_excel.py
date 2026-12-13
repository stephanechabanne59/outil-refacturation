import io
from pathlib import Path

import pandas as pd

APERCU_LIGNES = 50
FORMATS_SORTIE = ("xlsx", "csv", "json")


def lister_feuilles(chemin):
    feuilles = []
    for nom in pd.ExcelFile(chemin).sheet_names:
        brut = pd.read_excel(chemin, sheet_name=nom, header=None)
        feuilles.append({
            "nom": nom,
            "nb_lignes": int(len(brut)),
            "nb_colonnes": int(brut.shape[1]),
        })
    return feuilles


def lire_feuille(chemin, feuille, ligne_entetes=None):
    if feuille not in pd.ExcelFile(chemin).sheet_names:
        raise ValueError(f"Feuille inconnue : {feuille}")
    brut = pd.read_excel(chemin, sheet_name=feuille, header=None)
    index_entete = 0 if ligne_entetes is None else max(0, int(ligne_entetes) - 1)
    if index_entete >= len(brut):
        raise ValueError("La ligne des en-têtes dépasse le nombre de lignes.")
    df = brut.iloc[index_entete + 1:].copy()
    df.columns = [str(c) for c in brut.iloc[index_entete].values]
    return df.dropna(how="all").reset_index(drop=True)


def parser_renommages(texte):
    renommages = {}
    for ligne in (texte or "").splitlines():
        ligne = ligne.strip()
        if not ligne or "=" not in ligne:
            continue
        ancien, nouveau = ligne.split("=", 1)
        ancien, nouveau = ancien.strip(), nouveau.strip()
        if ancien and nouveau:
            renommages[ancien] = nouveau
    return renommages


def transformer(df, renommages=None, garder=None, remplir_vides=None, supprimer_doublons=False):
    out = df.copy()
    if renommages:
        out = out.rename(columns=renommages)
    if garder:
        garder = [c for c in garder if c in out.columns]
        if garder:
            out = out[garder]
    if remplir_vides is not None:
        out = out.fillna(remplir_vides)
    if supprimer_doublons:
        out = out.drop_duplicates()
    return out.reset_index(drop=True)


def convertir(df, format_sortie):
    if format_sortie == "csv":
        return df.to_csv(index=False, sep=";").encode("utf-8-sig")
    if format_sortie == "json":
        return df.to_json(orient="records", force_ascii=False, date_format="iso", indent=2).encode("utf-8")
    buffer = io.BytesIO()
    df.to_excel(buffer, index=False, engine="openpyxl")
    return buffer.getvalue()


def nom_fichier_sortie(nom_original, format_sortie):
    base = Path(nom_original).stem or "resultat"
    return f"{base}.{format_sortie}"


def apercu(df, max_lignes=APERCU_LIGNES):
    colonnes = [str(c) for c in df.columns]
    lignes = [
        ["" if pd.isna(v) else str(v) for v in ligne]
        for ligne in df.head(max_lignes).itertuples(index=False, name=None)
    ]
    return colonnes, lignes
