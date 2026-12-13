import io

import pandas as pd
import pytest

from app import app
from refacturation import (
    detecter_colonnes, generer_excel_recap, lire_excel, recap_par_client,
    recap_par_mois,
)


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
