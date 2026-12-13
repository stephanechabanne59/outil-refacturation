import os
import tempfile
import uuid
from pathlib import Path

from flask import (
    Flask, flash, redirect, render_template, request, send_file, url_for,
)

from refacturation import (
    detecter_format, generer_excel_gl, generer_excel_recap, lire_excel,
    lire_gl, recap_gl_par_compte, recap_par_client,
)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-cle-locale-outil-refacturation")
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

DOSSIER_TRAVAIL = Path(tempfile.gettempdir()) / "outil-refacturation"
DOSSIER_TRAVAIL.mkdir(exist_ok=True)

RESULTATS = {}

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
    try:
        format_detecte = detecter_format(entree, ligne_entetes=ligne_entetes)
        sortie = DOSSIER_TRAVAIL / f"recap-{uuid.uuid4().hex}.xlsx"
        if format_detecte == "gl":
            ecritures = lire_gl(entree, ligne_entetes=ligne_entetes)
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
            nb_lignes = len(ecritures)
            titre = "Récapitulatif par compte (grand livre)"
        else:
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
        entree.unlink(missing_ok=True)
    token = uuid.uuid4().hex
    RESULTATS[token] = sortie
    return render_template(
        "resultat.html", titre=titre, colonnes=colonnes, lignes=lignes,
        token=token, nb_lignes=nb_lignes,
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


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
