import io

import pandas as pd
import pytest

from app import app
from refacturation import (
    detecter_colonnes, detecter_format, generer_excel_gl, generer_excel_recap,
    lire_excel, lire_gl, lire_totaux_comptes, recap_gl_par_compte,
    recap_par_client, recap_par_mois,
)


@pytest.fixture
def fichier_gl(tmp_path):
    brut = pd.DataFrame([
        ["Grand livre octobre 2026", None, None, None, None, None, None, None, None, None, None, None, None],
        [None, None, None, None, None, None, None, None, None, None, None, None, None],
        [None, None, None, None, None, None, None, None, None, None, None, None, None],
        [None, "Date", "CJ Fol", "Libellé", "Pièce", None, None, None, None, "Débit", None, "Crédit", "Solde"],
        [None, None, "60220100", "FOURN CONSOMMABLES JARDIN", None, None, None, None, None, None, None, None, None],
        [None, "20/10/26", "AC  000", "AMENAVRAC ARDOISE", "32/10", None, None, None, None, 212.13, None, None, 212.13],
        [None, "23/10/26", "AC  000", "AMENAVRAC TOILE", "33/10", None, None, None, None, 114.45, None, None, 326.58],
        [None, None, None, "Total compte 60220100", None, None, None, None, None, 390.54, None, None, 390.54],
        [None, None, "70621000", "VENTES PRESTATIONS", None, None, None, None, None, None, None, 1000.0, -1000.0],
        [None, "31/10/26", "VE  001", "REFAC PRESTATION 10/26", "45/10", None, None, None, None, None, None, 1000.0, -1000.0],
        [None, None, None, "Total compte 70621000", None, None, None, None, None, None, None, 1000.0, -1000.0],
        [None, None, None, "TOTAL GENERAL", None, None, None, None, None, 390.54, None, 1000.0, -609.46],
    ])
    chemin = tmp_path / "gl.xlsx"
    brut.to_excel(chemin, index=False, header=False)
    return chemin


def test_detecter_format_gl(fichier_gl):
    assert detecter_format(fichier_gl) == "gl"


def test_detecter_format_ventes(fichier_exemple):
    assert detecter_format(fichier_exemple) == "ventes"


def test_lire_gl(fichier_gl):
    df = lire_gl(fichier_gl)
    assert len(df) == 3
    assert set(df["compte"]) == {"60220100", "70621000"}
    assert df[df["compte"] == "60220100"]["debit"].sum() == 326.58
    assert "Total" not in " ".join(df["libelle"].astype(str))


def test_recap_gl_par_compte(fichier_gl):
    recap = recap_gl_par_compte(lire_gl(fichier_gl))
    c = recap[recap["compte"] == "60220100"].iloc[0]
    assert c["nb_ecritures"] == 2
    assert c["total_debit"] == 326.58
    v = recap[recap["compte"] == "70621000"].iloc[0]
    assert v["total_credit"] == 1000.0


def test_generer_excel_gl(fichier_gl, tmp_path):
    sortie = tmp_path / "recap_gl.xlsx"
    generer_excel_gl(lire_gl(fichier_gl), sortie)
    xl = pd.ExcelFile(sortie)
    assert "Récap par compte" in xl.sheet_names
    assert "Écritures" in xl.sheet_names


def test_lire_totaux_comptes(fichier_gl):
    totaux = lire_totaux_comptes(fichier_gl)
    assert list(totaux["compte"]) == ["60220100", "70621000"]
    c = totaux[totaux["compte"] == "60220100"].iloc[0]
    assert c["total_debit"] == 390.54
    assert c["libelle_compte"] == "FOURN CONSOMMABLES JARDIN"


def test_upload_gl_web(fichier_gl):
    app.config["TESTING"] = True
    with app.test_client() as client:
        with open(fichier_gl, "rb") as f:
            reponse = client.post("/upload", data={"fichier": (f, "gl.xlsx")})
        body = reponse.get_data(as_text=True)
        assert reponse.status_code == 200
        assert 'name="comptes"' in body
        assert "60220100" in body and "FOURN CONSOMMABLES" in body


def test_generer_comptes_coches_web(fichier_gl):
    import re
    app.config["TESTING"] = True
    with app.test_client() as client:
        with open(fichier_gl, "rb") as f:
            reponse = client.post("/upload", data={"fichier": (f, "gl.xlsx")})
        token = re.search(r'name="token" value="([a-f0-9]+)"', reponse.get_data(as_text=True)).group(1)
        reponse = client.post("/generer", data={"token": token, "comptes": ["60220100"]})
        body = reponse.get_data(as_text=True)
        assert reponse.status_code == 200
        assert "60220100" in body and "70621000" not in body


def test_generer_sans_compte_web(fichier_gl):
    import re
    app.config["TESTING"] = True
    with app.test_client() as client:
        with open(fichier_gl, "rb") as f:
            reponse = client.post("/upload", data={"fichier": (f, "gl.xlsx")})
        token = re.search(r'name="token" value="([a-f0-9]+)"', reponse.get_data(as_text=True)).group(1)
        reponse = client.post("/generer", data={"token": token}, follow_redirects=True)
        assert "Cochez au moins un compte" in reponse.get_data(as_text=True)


@pytest.fixture
def fichier_exemple(tmp_path):
    df = pd.DataFrame({
        "Date": ["10/01/2025", "15/01/2025", "05/02/2025"],
        "Client": ["Société A", "Société A", "Société B"],
        "Prestation": ["Audit", "Formation", "Audit"],
        "Quantité": [2, 1, 3],
        "Prix unitaire HT": [500, 1200, 500],
        "Taux de TVA": [20, 20, 10],
    })
    chemin = tmp_path / "ventes.xlsx"
    df.to_excel(chemin, index=False)
    return chemin


def test_detecter_colonnes_accentuees():
    df = pd.DataFrame(columns=["Date", "Client", "Prestation", "Quantité", "Prix unitaire HT", "Taux de TVA"])
    mapping = detecter_colonnes(df)
    assert mapping["quantite"] == "Quantité"
    assert mapping["prix_unitaire"] == "Prix unitaire HT"
    assert mapping["taux_tva"] == "Taux de TVA"
    assert mapping["description"] == "Prestation"


def test_lire_excel_calcule_montants(fichier_exemple):
    df = lire_excel(fichier_exemple)
    assert len(df) == 3
    assert df.loc[0, "montant_ht"] == 1000
    assert df.loc[0, "montant_tva"] == 200
    assert df.loc[0, "ttc"] == 1200
    assert df.loc[2, "taux_tva"] == 10


def test_lire_excel_montant_ht_direct(tmp_path):
    df = pd.DataFrame({
        "Client": ["X"], "Montant HT": [100.0], "Taux de TVA": [20],
    })
    chemin = tmp_path / "direct.xlsx"
    df.to_excel(chemin, index=False)
    out = lire_excel(chemin)
    assert out.loc[0, "ttc"] == 120


def test_lire_excel_taux_en_fraction(tmp_path):
    df = pd.DataFrame({
        "Client": ["X"], "Montant HT": [100.0], "TVA": [0.2],
    })
    chemin = tmp_path / "fraction.xlsx"
    df.to_excel(chemin, index=False)
    out = lire_excel(chemin)
    assert out.loc[0, "taux_tva"] == 20
    assert out.loc[0, "ttc"] == 120


def test_lire_excel_entetes_ligne_4_auto(tmp_path):
    brut = pd.DataFrame([
        ["Export ventes 2025", None, None, None, None, None],
        ["Généré le 01/03/2025", None, None, None, None, None],
        [None, None, None, None, None, None],
        ["Date", "Client", "Prestation", "Quantité", "Prix unitaire HT", "Taux de TVA"],
        ["10/01/2025", "Société A", "Audit", 2, 500, 20],
    ])
    chemin = tmp_path / "ligne4.xlsx"
    brut.to_excel(chemin, index=False, header=False)
    df = lire_excel(chemin)
    assert len(df) == 1
    assert df.loc[0, "client"] == "Société A"
    assert df.loc[0, "ttc"] == 1200


def test_lire_excel_ligne_entetes_explicite(tmp_path):
    brut = pd.DataFrame([
        ["Titre", None, None],
        ["Client", "Montant HT", "Taux de TVA"],
        ["Société B", 100.0, 20],
    ])
    chemin = tmp_path / "ligne2.xlsx"
    brut.to_excel(chemin, index=False, header=False)
    df = lire_excel(chemin, ligne_entetes=2)
    assert len(df) == 1
    assert df.loc[0, "ttc"] == 120


def test_lire_excel_colonnes_inconnues(tmp_path):
    df = pd.DataFrame({"Foo": [1], "Bar": [2]})
    chemin = tmp_path / "inconnu.xlsx"
    df.to_excel(chemin, index=False)
    with pytest.raises(ValueError):
        lire_excel(chemin)


def test_recap_par_client(fichier_exemple):
    df = lire_excel(fichier_exemple)
    recap = recap_par_client(df)
    a = recap[recap["client"] == "Société A"].iloc[0]
    assert a["nb_lignes"] == 2
    assert a["total_ht"] == 2200
    assert a["total_tva"] == 440
    assert a["total_ttc"] == 2640
    b = recap[recap["client"] == "Société B"].iloc[0]
    assert b["total_ttc"] == 1650


def test_recap_par_mois(fichier_exemple):
    df = lire_excel(fichier_exemple)
    recap = recap_par_mois(df)
    assert list(recap["periode"]) == ["2025-01", "2025-02"]
    assert recap.iloc[0]["total_ttc"] == 2640


def test_generer_excel_recap(fichier_exemple, tmp_path):
    df = lire_excel(fichier_exemple)
    sortie = tmp_path / "recap.xlsx"
    generer_excel_recap(df, sortie)
    assert sortie.exists()
    xl = pd.ExcelFile(sortie)
    assert "Récap par client" in xl.sheet_names
    assert "Récap par mois" in xl.sheet_names
    assert "Détail" in xl.sheet_names


def test_upload_web(fichier_exemple):
    app.config["TESTING"] = True
    with app.test_client() as client:
        with open(fichier_exemple, "rb") as f:
            reponse = client.post("/upload", data={"fichier": (f, "ventes.xlsx")})
        assert reponse.status_code == 200
        assert "Société A" in reponse.get_data(as_text=True)


def test_upload_mauvais_format():
    app.config["TESTING"] = True
    with app.test_client() as client:
        reponse = client.post(
            "/upload", data={"fichier": (io.BytesIO(b"abc"), "fichier.txt")}, follow_redirects=True,
        )
        assert reponse.status_code == 200
        assert "Format non supporté" in reponse.get_data(as_text=True)
