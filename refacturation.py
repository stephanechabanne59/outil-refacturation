import unicodedata

import pandas as pd

SYNONYMES_VENTES = {
    "date": [
        "date", "date facture", "date de facture", "date emission",
        "date de vente", "date operation", "date de prestation",
    ],
    "client": [
        "client", "nom client", "raison sociale", "customer",
        "societe", "acheteur", "payeur",
    ],
    "description": [
        "description", "prestation", "libelle", "designation",
        "article", "produit", "service", "intitule", "detail",
    ],
    "quantite": ["quantite", "qte", "qty", "nombre", "nb"],
    "prix_unitaire": [
        "prix unitaire ht", "prix unitaire", "pu ht", "pu", "tarif",
    ],
    "montant_ht": [
        "montant ht", "total ht", "montant total ht", "prix total ht",
        "sous total ht", "ht",
    ],
    "montant_tva": ["montant tva", "total tva", "tva montant"],
    "taux_tva": [
        "taux tva", "taux de tva", "taux de la tva", "taux", "vat",
        "tva %", "tva",
    ],
}

SYNONYMES_GL = {
    "date": ["date", "date ecriture"],
    "journal": ["cj fol", "cj", "code journal", "journal"],
    "description": ["libelle", "intitule", "detail ecriture"],
    "piece": ["piece", "n piece", "no piece", "ref piece"],
    "quantite": ["qte", "quantite"],
    "debit": ["debit", "montant debit"],
    "credit": ["credit", "montant credit"],
    "solde": ["solde"],
}

SYNONYMES = {}
for source in (SYNONYMES_VENTES, SYNONYMES_GL):
    for champ, synonymes in source.items():
        SYNONYMES.setdefault(champ, [])
        for syn in synonymes:
            if syn not in SYNONYMES[champ]:
                SYNONYMES[champ].append(syn)

TAUX_TVA_DEFAUT = 20.0


def _normaliser_texte(texte):
    texte = unicodedata.normalize("NFKD", str(texte))
    texte = "".join(c for c in texte if not unicodedata.combining(c))
    return " ".join("".join(c if c.isalnum() else " " for c in texte.lower()).split())


def detecter_colonnes(df):
    entetes = {_normaliser_texte(c): c for c in df.columns}
    mapping = {}
    for champ, synonymes in SYNONYMES.items():
        trouve = None
        for syn in synonymes:
            if syn in entetes:
                trouve = entetes[syn]
                break
        if trouve is None:
            for syn in synonymes:
                for entete_norm, original in entetes.items():
                    if syn in entete_norm and original not in mapping.values():
                        trouve = original
                        break
                if trouve is not None:
                    break
        if trouve is not None:
            mapping[champ] = trouve
    return mapping


def normaliser(df):
    out = df.copy()
    out["date"] = pd.to_datetime(out["date"], errors="coerce", dayfirst=True)
    for champ in ["quantite", "prix_unitaire", "montant_ht", "montant_tva", "taux_tva"]:
        out[champ] = pd.to_numeric(out[champ], errors="coerce")
    out["quantite"] = out["quantite"].fillna(1)
    out["montant_ht"] = out["montant_ht"].fillna(out["quantite"] * out["prix_unitaire"])
    out["prix_unitaire"] = out["prix_unitaire"].fillna(
        out["montant_ht"] / out["quantite"].replace(0, pd.NA)
    )
    out["taux_tva"] = out["taux_tva"].apply(
        lambda t: t * 100 if pd.notna(t) and 0 < t <= 1 else t
    )
    derive = out["montant_tva"] / out["montant_ht"].replace(0, pd.NA) * 100
    out["taux_tva"] = out["taux_tva"].fillna(derive).fillna(TAUX_TVA_DEFAUT)
    out["montant_tva"] = out["montant_tva"].fillna(
        out["montant_ht"] * out["taux_tva"] / 100
    )
    out["ttc"] = out["montant_ht"] + out["montant_tva"]
    out["client"] = (
        out["client"].fillna("Client non renseigne").astype(str).str.strip()
    )
    return out


def detecter_ligne_entetes(df_brut, max_lignes=15):
    for i in range(min(max_lignes, len(df_brut))):
        candidats = pd.DataFrame(columns=df_brut.iloc[i].astype(str))
        mapping = detecter_colonnes(candidats)
        if len(mapping) >= 2 and any(
            c in mapping for c in ["client", "montant_ht", "description"]
        ):
            return i
    return 0


def _lire_avec_entetes(chemin, ligne_entetes=None):
    brut = pd.read_excel(chemin, header=None)
    if ligne_entetes is None:
        index_entete = detecter_ligne_entetes(brut)
    else:
        index_entete = max(0, int(ligne_entetes) - 1)
    df = brut.iloc[index_entete + 1:].copy()
    df.columns = brut.iloc[index_entete].values
    return df.dropna(how="all").reset_index(drop=True)


def detecter_format(chemin, ligne_entetes=None):
    df = _lire_avec_entetes(chemin, ligne_entetes)
    mapping = detecter_colonnes(df)
    if "debit" in mapping and "credit" in mapping:
        return "gl"
    return "ventes"


def lire_excel(chemin, ligne_entetes=None):
    df = _lire_avec_entetes(chemin, ligne_entetes)
    mapping = detecter_colonnes(df)
    if not any(c in mapping for c in ["client", "description", "montant_ht"]):
        raise ValueError(
            "Aucune colonne reconnue (client, prestation, montant...). "
            "Vérifiez les en-têtes du fichier."
        )
    data = pd.DataFrame(index=df.index)
    for champ in SYNONYMES_VENTES:
        data[champ] = df[mapping[champ]] if champ in mapping else pd.NA
    return normaliser(data)


def lire_gl(chemin, ligne_entetes=None):
    df = _lire_avec_entetes(chemin, ligne_entetes)
    mapping = detecter_colonnes(df)
    requis = ["date", "journal", "description", "debit", "credit", "solde"]
    manquants = [c for c in requis if c not in mapping]
    if manquants:
        raise ValueError(
            "Format grand livre incomplet, colonnes manquantes : "
            + ", ".join(manquants)
        )
    ecritures = []
    compte = None
    libelle_compte = None
    for _, r in df.iterrows():
        journal = r[mapping["journal"]]
        libelle = r[mapping["description"]]
        date = r[mapping["date"]]
        if pd.notna(journal) and pd.isna(date) and str(journal).replace(" ", "").isdigit():
            compte = str(journal).strip()
            libelle_compte = str(libelle).strip() if pd.notna(libelle) else ""
            continue
        if pd.notna(libelle) and str(libelle).strip().lower().startswith("total"):
            continue
        if pd.isna(date):
            continue
        piece = r[mapping["piece"]] if "piece" in mapping else None
        ecritures.append({
            "compte": compte,
            "libelle_compte": libelle_compte,
            "date": pd.to_datetime(date, errors="coerce", dayfirst=True),
            "journal": str(journal).strip() if pd.notna(journal) else "",
            "libelle": str(libelle).strip() if pd.notna(libelle) else "",
            "piece": str(piece).strip() if pd.notna(piece) else "",
            "debit": pd.to_numeric(r[mapping["debit"]], errors="coerce"),
            "credit": pd.to_numeric(r[mapping["credit"]], errors="coerce"),
            "solde": pd.to_numeric(r[mapping["solde"]], errors="coerce"),
        })
    out = pd.DataFrame(ecritures)
    if out.empty:
        raise ValueError("Aucune écriture trouvée dans le grand livre.")
    out["debit"] = out["debit"].fillna(0)
    out["credit"] = out["credit"].fillna(0)
    return out


def lire_totaux_comptes(chemin, ligne_entetes=None):
    df = _lire_avec_entetes(chemin, ligne_entetes)
    mapping = detecter_colonnes(df)
    requis = ["date", "journal", "description", "debit", "credit", "solde"]
    manquants = [c for c in requis if c not in mapping]
    if manquants:
        raise ValueError(
            "Format grand livre incomplet, colonnes manquantes : "
            + ", ".join(manquants)
        )
    totaux = []
    compte = None
    libelle_compte = None
    for _, r in df.iterrows():
        journal = r[mapping["journal"]]
        libelle = r[mapping["description"]]
        if pd.notna(journal) and pd.isna(r[mapping["date"]]) and str(journal).replace(" ", "").isdigit():
            compte = str(journal).strip()
            libelle_compte = str(libelle).strip() if pd.notna(libelle) else ""
            continue
        if pd.notna(libelle) and str(libelle).strip().lower().startswith("total compte"):
            totaux.append({
                "compte": compte,
                "libelle_compte": libelle_compte,
                "total_debit": pd.to_numeric(r[mapping["debit"]], errors="coerce"),
                "total_credit": pd.to_numeric(r[mapping["credit"]], errors="coerce"),
                "solde": pd.to_numeric(r[mapping["solde"]], errors="coerce"),
            })
    out = pd.DataFrame(totaux)
    if out.empty:
        raise ValueError("Aucune ligne « Total compte » trouvée dans le fichier.")
    return out


def recap_gl_par_compte(df):
    return (
        df.groupby(["compte", "libelle_compte"], dropna=False)
        .agg(
            nb_ecritures=("debit", "size"),
            total_debit=("debit", "sum"),
            total_credit=("credit", "sum"),
            solde=("solde", "last"),
        )
        .reset_index()
        .sort_values("compte")
        .reset_index(drop=True)
    )


def recap_par_client(df):
    recap = (
        df.groupby("client")
        .agg(
            nb_lignes=("montant_ht", "size"),
            total_ht=("montant_ht", "sum"),
            total_tva=("montant_tva", "sum"),
            total_ttc=("ttc", "sum"),
        )
        .reset_index()
        .sort_values("total_ttc", ascending=False)
        .reset_index(drop=True)
    )
    return recap


def recap_par_mois(df):
    d = df.dropna(subset=["date"])
    if d.empty:
        return None
    periode = d["date"].dt.to_period("M").astype(str)
    recap = (
        d.groupby(periode)
        .agg(
            nb_lignes=("montant_ht", "size"),
            total_ht=("montant_ht", "sum"),
            total_tva=("montant_tva", "sum"),
            total_ttc=("ttc", "sum"),
        )
        .reset_index()
        .rename(columns={"date": "periode"})
    )
    return recap


def generer_excel_recap(df, chemin_sortie):
    recap_client = recap_par_client(df)
    recap_mois = recap_par_mois(df)
    with pd.ExcelWriter(chemin_sortie, engine="xlsxwriter") as writer:
        recap_client.to_excel(writer, sheet_name="Récap par client", index=False)
        if recap_mois is not None:
            recap_mois.to_excel(writer, sheet_name="Récap par mois", index=False)
        df.to_excel(writer, sheet_name="Détail", index=False)
        workbook = writer.book
        fmt_entete = workbook.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
        fmt_monnaie = workbook.add_format({"num_format": "#,##0.00 €"})
        fmt_date = workbook.add_format({"num_format": "dd/mm/yyyy"})
        fmt_taux = workbook.add_format({"num_format": "0.0\\ %"})
        for feuille, colonnes in {
            "Récap par client": {
                "nb_lignes": (None, 12), "total_ht": (fmt_monnaie, 16),
                "total_tva": (fmt_monnaie, 16), "total_ttc": (fmt_monnaie, 16),
            },
            "Récap par mois": {
                "nb_lignes": (None, 12), "total_ht": (fmt_monnaie, 16),
                "total_tva": (fmt_monnaie, 16), "total_ttc": (fmt_monnaie, 16),
            },
            "Détail": {
                "date": (fmt_date, 12), "quantite": (None, 10),
                "prix_unitaire": (fmt_monnaie, 14), "montant_ht": (fmt_monnaie, 14),
                "taux_tva": (fmt_taux, 10), "montant_tva": (fmt_monnaie, 14),
                "ttc": (fmt_monnaie, 14),
            },
        }.items():
            if feuille not in writer.sheets:
                continue
            ws = writer.sheets[feuille]
            df_feuille = {"Récap par client": recap_client, "Récap par mois": recap_mois, "Détail": df}[feuille]
            for idx, col in enumerate(df_feuille.columns):
                ws.write(0, idx, col, fmt_entete)
                fmt, largeur = colonnes.get(col, (None, 22))
                ws.set_column(idx, idx, largeur, fmt)
    return chemin_sortie


def generer_excel_gl(df_ecritures, chemin_sortie):
    recap = recap_gl_par_compte(df_ecritures)
    with pd.ExcelWriter(chemin_sortie, engine="xlsxwriter") as writer:
        recap.to_excel(writer, sheet_name="Récap par compte", index=False)
        df_ecritures.to_excel(writer, sheet_name="Écritures", index=False)
        workbook = writer.book
        fmt_entete = workbook.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
        fmt_monnaie = workbook.add_format({"num_format": "#,##0.00 €"})
        fmt_date = workbook.add_format({"num_format": "dd/mm/yyyy"})
        for feuille, colonnes in {
            "Récap par compte": {
                "nb_ecritures": (None, 12), "total_debit": (fmt_monnaie, 14),
                "total_credit": (fmt_monnaie, 14), "solde": (fmt_monnaie, 14),
            },
            "Écritures": {
                "date": (fmt_date, 12), "debit": (fmt_monnaie, 14),
                "credit": (fmt_monnaie, 14), "solde": (fmt_monnaie, 14),
            },
        }.items():
            ws = writer.sheets[feuille]
            df_feuille = {"Récap par compte": recap, "Écritures": df_ecritures}[feuille]
            for idx, col in enumerate(df_feuille.columns):
                ws.write(0, idx, col, fmt_entete)
                fmt, largeur = colonnes.get(col, (None, 24))
                ws.set_column(idx, idx, largeur, fmt)
    return chemin_sortie
