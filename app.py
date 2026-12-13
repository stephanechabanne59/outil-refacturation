import os
import tempfile
import uuid
from pathlib import Path

from flask import (
    Flask, flash, redirect, render_template, request, send_file, url_for,
)

from refacturation import (
    detecter_format, generer_excel_gl, generer_excel_recap, lire_excel,
    lire_gl, lire_totaux_comptes, recap_gl_par_compte, recap_par_client,
)
from traitement_excel import (
    FORMATS_SORTIE, apercu, convertir, lire_feuille, lister_feuilles,
    nom_fichier_sortie, parser_renommages, transformer,
)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-cle-locale-outil-refacturation")
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

DOSSIER_TRAVAIL = Path(tempfile.gettempdir()) / "outil-refacturation"
DOSSIER_TRAVAIL.mkdir(exist_ok=True)

RESULTATS = {}
FICHIERS_EN_ATTENTE = {}
EXPLORATEUR_FICHIERS = {}
EXPLORATEUR_SORTIES = {}

EXTENSIONS_AUTORISEES = {".xlsx", ".xls"}


def _fmt_monnaie(valeur):
    return f"{valeur:,.2f}".replace(",", "\u202f") + " €"


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    fichier = request.files.get("fichier")
    if fichier is None or fichier.filename == "":
        flash("Aucun fichier sélectionné.")
        return redirect(url_for("index"))
    extension = Path(fichier.filename).suffix.lower()
    if extension not in EXTENSIONS_AUTORISEES:
        flash("Format non supporté : choisissez un fichier .xlsx ou .xls.")
        return redirect(url_for("index"))
    ligne_entetes = request.form.get("ligne_entetes", "").strip()
    try:
        ligne_entetes = int(ligne_entetes) if ligne_entetes else None
    except ValueError:
        flash("La ligne des en-têtes doit être un nombre entier.")
        return redirect(url_for("index"))
    entree = DOSSIER_TRAVAIL / f"entree-{uuid.uuid4().hex}{extension}"
    fichier.save(entree)
    garder = False
    try:
        format_detecte = detecter_format(entree, ligne_entetes=ligne_entetes)
        if format_detecte == "gl":
            garder = True
            totaux = lire_totaux_comptes(entree, ligne_entetes=ligne_entetes)
            token = uuid.uuid4().hex
            FICHIERS_EN_ATTENTE[token] = (entree, ligne_entetes)
            lignes = [
                [
                    str(r["compte"]), r["libelle_compte"],
                    _fmt_monnaie(r["total_debit"]), _fmt_monnaie(r["total_credit"]),
                    _fmt_monnaie(r["solde"]),
                ]
                for r in totaux.to_dict("records")
            ]
            return render_template(
                "selection.html", token=token, lignes=lignes,
                nb_comptes=len(totaux),
            )
        sortie = DOSSIER_TRAVAIL / f"recap-{uuid.uuid4().hex}.xlsx"
        df = lire_excel(entree, ligne_entetes=ligne_entetes)
        generer_excel_recap(df, sortie)
        recap = recap_par_client(df)
        colonnes = ["Client", "Nb lignes", "Total HT", "TVA", "Total TTC"]
        lignes = [
            [
                r["client"], int(r["nb_lignes"]),
                _fmt_monnaie(r["total_ht"]), _fmt_monnaie(r["total_tva"]),
                _fmt_monnaie(r["total_ttc"]),
            ]
            for r in recap.to_dict("records")
        ]
        nb_lignes = len(df)
        titre = "Récapitulatif par client"
    except Exception as exc:
        flash(f"Impossible de traiter le fichier : {exc}")
        return redirect(url_for("index"))
    finally:
        if not garder:
            entree.unlink(missing_ok=True)
    token = uuid.uuid4().hex
    RESULTATS[token] = sortie
    return render_template(
        "resultat.html", titre=titre, colonnes=colonnes, lignes=lignes,
        token=token, nb_lignes=nb_lignes,
    )


@app.route("/generer", methods=["POST"])
def generer():
    token = request.form.get("token", "")
    entree, ligne_entetes = FICHIERS_EN_ATTENTE.get(token, (None, None))
    if entree is None or not entree.exists():
        flash("Le fichier chargé n'est plus disponible, recommencez.")
        return redirect(url_for("index"))
    comptes = request.form.getlist("comptes")
    if not comptes:
        flash("Cochez au moins un compte à refacturer.")
        return redirect(url_for("index"))
    try:
        ecritures = lire_gl(entree, ligne_entetes=ligne_entetes)
        ecritures = ecritures[ecritures["compte"].astype(str).isin(comptes)]
        if ecritures.empty:
            raise ValueError("Aucune écriture pour les comptes sélectionnés.")
        sortie = DOSSIER_TRAVAIL / f"recap-{uuid.uuid4().hex}.xlsx"
        generer_excel_gl(ecritures, sortie)
        recap = recap_gl_par_compte(ecritures)
        colonnes = ["Compte", "Libellé", "Nb écritures", "Total débit", "Total crédit", "Solde"]
        lignes = [
            [
                str(r["compte"]), r["libelle_compte"], int(r["nb_ecritures"]),
                _fmt_monnaie(r["total_debit"]), _fmt_monnaie(r["total_credit"]),
                _fmt_monnaie(r["solde"]),
            ]
            for r in recap.to_dict("records")
        ]
    except Exception as exc:
        flash(f"Impossible de générer le récapitulatif : {exc}")
        return redirect(url_for("index"))
    finally:
        FICHIERS_EN_ATTENTE.pop(token, None)
        entree.unlink(missing_ok=True)
    token_resultat = uuid.uuid4().hex
    RESULTATS[token_resultat] = sortie
    return render_template(
        "resultat.html", titre="Récapitulatif des comptes sélectionnés",
        colonnes=colonnes, lignes=lignes, token=token_resultat,
        nb_lignes=len(ecritures),
    )


@app.route("/download/<token>")
def download(token):
    chemin = RESULTATS.pop(token, None)
    if chemin is None or not chemin.exists():
        flash("Le fichier demandé n'est plus disponible.")
        return redirect(url_for("index"))
    return send_file(
        chemin, as_attachment=True, download_name="recapitulatif-refacturation.xlsx"
    )


def _lire_ligne_entetes(formulaire):
    brut = formulaire.get("ligne_entetes", "").strip()
    return int(brut) if brut else None


def _donnees_explorateur(token):
    donnees = EXPLORATEUR_FICHIERS.get(token)
    if donnees is None or not donnees["chemin"].exists():
        return None
    return donnees


@app.route("/explorateur")
def explorateur():
    return render_template("explorateur.html")


@app.route("/explorateur/upload", methods=["POST"])
def explorateur_upload():
    fichier = request.files.get("fichier")
    if fichier is None or fichier.filename == "":
        flash("Aucun fichier sélectionné.")
        return redirect(url_for("explorateur"))
    extension = Path(fichier.filename).suffix.lower()
    if extension not in EXTENSIONS_AUTORISEES:
        flash("Format non supporté : choisissez un fichier .xlsx ou .xls.")
        return redirect(url_for("explorateur"))
    entree = DOSSIER_TRAVAIL / f"explorateur-{uuid.uuid4().hex}{extension}"
    fichier.save(entree)
    token = uuid.uuid4().hex
    try:
        feuilles = lister_feuilles(entree)
    except Exception as exc:
        entree.unlink(missing_ok=True)
        flash(f"Impossible de lire le fichier : {exc}")
        return redirect(url_for("explorateur"))
    EXPLORATEUR_FICHIERS[token] = {"chemin": entree, "nom": fichier.filename}
    return render_template(
        "explorateur_feuilles.html", token=token, nom_fichier=fichier.filename,
        feuilles=feuilles,
    )


@app.route("/explorateur/feuille", methods=["POST"])
def explorateur_feuille():
    token = request.form.get("token", "")
    donnees = _donnees_explorateur(token)
    if donnees is None:
        flash("Le fichier chargé n'est plus disponible, recommencez.")
        return redirect(url_for("explorateur"))
    feuille = request.form.get("feuille", "")
    try:
        ligne_entetes = _lire_ligne_entetes(request.form)
        df = lire_feuille(donnees["chemin"], feuille, ligne_entetes=ligne_entetes)
    except Exception as exc:
        flash(f"Impossible de lire la feuille : {exc}")
        return redirect(url_for("explorateur"))
    colonnes, lignes = apercu(df)
    return render_template(
        "explorateur_feuille.html", token=token, feuille=feuille,
        ligne_entetes=request.form.get("ligne_entetes", ""),
        nom_fichier=donnees["nom"], nb_lignes=len(df), nb_colonnes=len(df.columns),
        colonnes=colonnes, lignes=lignes, formats=FORMATS_SORTIE,
    )


@app.route("/explorateur/traiter", methods=["POST"])
def explorateur_traiter():
    token = request.form.get("token", "")
    donnees = _donnees_explorateur(token)
    if donnees is None:
        flash("Le fichier chargé n'est plus disponible, recommencez.")
        return redirect(url_for("explorateur"))
    feuille = request.form.get("feuille", "")
    format_sortie = request.form.get("format_sortie", "xlsx")
    if format_sortie not in FORMATS_SORTIE:
        format_sortie = "xlsx"
    try:
        ligne_entetes = _lire_ligne_entetes(request.form)
        df = lire_feuille(donnees["chemin"], feuille, ligne_entetes=ligne_entetes)
        resultat = transformer(
            df,
            renommages=parser_renommages(request.form.get("renommages", "")),
            garder=request.form.getlist("garder") or None,
            remplir_vides=request.form.get("remplir_vides", "").strip() or None,
            supprimer_doublons=request.form.get("supprimer_doublons") == "on",
        )
        contenu = convertir(resultat, format_sortie)
    except Exception as exc:
        flash(f"Impossible de traiter la feuille : {exc}")
        return redirect(url_for("explorateur"))
    sortie = DOSSIER_TRAVAIL / f"sortie-{uuid.uuid4().hex}.{format_sortie}"
    sortie.write_bytes(contenu)
    token_sortie = uuid.uuid4().hex
    EXPLORATEUR_SORTIES[token_sortie] = (
        sortie, nom_fichier_sortie(donnees["nom"], format_sortie)
    )
    colonnes, lignes = apercu(resultat)
    return render_template(
        "explorateur_resultat.html", token=token_sortie, feuille=feuille,
        nom_fichier=nom_fichier_sortie(donnees["nom"], format_sortie),
        format_sortie=format_sortie, nb_lignes=len(resultat),
        nb_colonnes=len(resultat.columns), colonnes=colonnes, lignes=lignes,
    )


@app.route("/explorateur/download/<token>")
def explorateur_download(token):
    entree = EXPLORATEUR_SORTIES.pop(token, None)
    if entree is None or not entree[0].exists():
        flash("Le fichier demandé n'est plus disponible.")
        return redirect(url_for("explorateur"))
    chemin, nom = entree
    return send_file(chemin, as_attachment=True, download_name=nom)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
