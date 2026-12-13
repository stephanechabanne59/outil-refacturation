import io
import json
import re

import pandas as pd
import pytest

from app import app
from traitement_excel import (
    apercu, convertir, lire_feuille, lister_feuilles, nom_fichier_sortie,
    parser_renommages, transformer,
)


@pytest.fixture
def fichier_multi_feuilles(tmp_path):
    brut = pd.DataFrame([
        ["Export", None, None, None],
        ["Nom", "Ville", "CA", "Remarque"],
        ["Société A", "Paris", 1000, None],
        ["Société B", None, 500, "ok"],
        ["Société A", "Paris", 1000, None],
    ])
    notes = pd.DataFrame({"Info": ["à propos"]})
    chemin = tmp_path / "clients.xlsx"
    with pd.ExcelWriter(chemin) as writer:
        brut.to_excel(writer, sheet_name="Données", index=False, header=False)
        notes.to_excel(writer, sheet_name="Notes", index=False)
    return chemin


def test_lister_feuilles(fichier_multi_feuilles):
    feuilles = lister_feuilles(fichier_multi_feuilles)
    assert [f["nom"] for f in feuilles] == ["Données", "Notes"]
    assert feuilles[0]["nb_lignes"] == 5
    assert feuilles[0]["nb_colonnes"] == 4


def test_lire_feuille_ligne_entetes_2(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Données", ligne_entetes=2)
    assert list(df.columns) == ["Nom", "Ville", "CA", "Remarque"]
    assert len(df) == 3


def test_lire_feuille_feuille_inconnue(fichier_multi_feuilles):
    with pytest.raises(ValueError):
        lire_feuille(fichier_multi_feuilles, "Inconnue")


def test_parser_renommages():
    assert parser_renommages("Nom = Client\nCA=Chiffre\nligne invalide\n= vide") == {
        "Nom": "Client", "CA": "Chiffre",
    }


def test_transformer_complet(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Données", ligne_entetes=2)
    out = transformer(
        df,
        renommages={"Nom": "Client"},
        garder=["Client", "CA"],
        remplir_vides=0,
        supprimer_doublons=True,
    )
    assert list(out.columns) == ["Client", "CA"]
    assert len(out) == 2
    assert out["CA"].tolist() == [1000, 500]


def test_transformer_sans_garder_garde_tout(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Données", ligne_entetes=2)
    out = transformer(df, garder=[])
    assert len(out.columns) == 4


def test_convertir_xlsx(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Données", ligne_entetes=2)
    contenu = convertir(df, "xlsx")
    relu = pd.read_excel(io.BytesIO(contenu))
    assert list(relu.columns) == ["Nom", "Ville", "CA", "Remarque"]
    assert len(relu) == 3


def test_convertir_csv(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Notes")
    contenu = convertir(df, "csv")
    assert contenu.startswith(b"\xef\xbb\xbf")
    texte = contenu.decode("utf-8-sig")
    assert texte.splitlines()[0] == "Info"
    assert "à propos" in texte


def test_convertir_json(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Notes")
    contenu = convertir(df, "json")
    assert json.loads(contenu.decode("utf-8")) == [{"Info": "à propos"}]


def test_nom_fichier_sortie():
    assert nom_fichier_sortie("clients.xlsx", "csv") == "clients.csv"
    assert nom_fichier_sortie("", "json") == "resultat.json"


def test_apercu_vide_na(fichier_multi_feuilles):
    df = lire_feuille(fichier_multi_feuilles, "Données", ligne_entetes=2)
    colonnes, lignes = apercu(df)
    assert colonnes == ["Nom", "Ville", "CA", "Remarque"]
    assert lignes[0][1] == "Paris"
    assert lignes[0][3] == ""


def _token_de(body):
    return re.search(r'name="token" value="([a-f0-9]+)"', body).group(1)


def test_explorateur_pages_web(fichier_multi_feuilles):
    app.config["TESTING"] = True
    with app.test_client() as client:
        reponse = client.get("/explorateur")
        assert reponse.status_code == 200
        with open(fichier_multi_feuilles, "rb") as f:
            reponse = client.post("/explorateur/upload", data={"fichier": (f, "clients.xlsx")})
        body = reponse.get_data(as_text=True)
        assert reponse.status_code == 200
        assert "Données" in body and "Notes" in body
        token = _token_de(body)
        reponse = client.post("/explorateur/feuille", data={
            "token": token, "feuille": "Données", "ligne_entetes": "2",
        })
        body = reponse.get_data(as_text=True)
        assert reponse.status_code == 200
        assert "Société A" in body
        assert 'name="garder"' in body
        assert 'name="renommages"' in body
        reponse = client.post("/explorateur/traiter", data={
            "token": token, "feuille": "Données", "ligne_entetes": "2",
            "renommages": "Nom = Client", "garder": ["Client", "CA"],
            "supprimer_doublons": "on", "format_sortie": "csv",
        })
        body = reponse.get_data(as_text=True)
        assert reponse.status_code == 200
        assert "Client" in body and "Société B" in body
        token_sortie = re.search(r"/explorateur/download/([a-f0-9]+)", body).group(1)
        reponse = client.get(f"/explorateur/download/{token_sortie}")
        assert reponse.status_code == 200
        texte = reponse.get_data(as_text=True)
        assert texte.lstrip("\ufeff").splitlines()[0] == "Client;CA"
        assert "Société B;500" in texte
        reponse = client.get(f"/explorateur/download/{token_sortie}", follow_redirects=True)
        assert "plus disponible" in reponse.get_data(as_text=True)


def test_explorateur_upload_mauvais_format():
    app.config["TESTING"] = True
    with app.test_client() as client:
        reponse = client.post(
            "/explorateur/upload",
            data={"fichier": (io.BytesIO(b"abc"), "fichier.txt")},
            follow_redirects=True,
        )
        assert "Format non supporté" in reponse.get_data(as_text=True)


def test_explorateur_token_inconnu():
    app.config["TESTING"] = True
    with app.test_client() as client:
        reponse = client.post(
            "/explorateur/feuille",
            data={"token": "inconnu", "feuille": "Données"},
            follow_redirects=True,
        )
        assert "plus disponible" in reponse.get_data(as_text=True)
