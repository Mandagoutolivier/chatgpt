import json
import stat
import warnings

import pytest

import preparer_sms as outil


@pytest.fixture
def fichier(tmp_path, monkeypatch):
    monkeypatch.setattr(outil, "__file__", str(tmp_path / "preparer_sms.py"))
    return tmp_path / "secrets" / "sms.json"


def repondre(monkeypatch, *valeurs):
    reponses = iter(valeurs)
    monkeypatch.setattr(outil.getpass, "getpass", lambda invite: next(reponses))
    outil.main()


def essai(monkeypatch, *action, mobile="+33600000000", confirmation=None, sender="", nom="Cabinet test",
          fixe="0199000001", confirm_fixe=None):
    repondre(monkeypatch, *action, "sms-fictif", "application-test", "secret-test",
             "consumer-test", sender, nom, fixe, mobile, confirm_fixe or fixe, confirmation or mobile)


def test_essai_activation_et_retour_sans_fuite(fichier, monkeypatch, capsys):
    essai(monkeypatch)
    config = json.loads(fichier.read_text())
    assert config["mode"] == "essai" and config["sender"] == "SECRETARIAT"
    assert config["mobile_essai"] == "+33600000000"
    assert stat.S_IMODE(fichier.parent.stat().st_mode) == 0o700
    assert stat.S_IMODE(fichier.stat().st_mode) == 0o600

    fichier.chmod(0o640)
    repondre(monkeypatch, "ACTIVER REEL")
    reel = json.loads(fichier.read_text())
    del config["mobile_essai"]
    assert reel == dict(config, mode="reel")
    assert stat.S_IMODE(fichier.stat().st_mode) == 0o600

    essai(monkeypatch, "REMPLACER", sender="BUREAU")
    assert json.loads(fichier.read_text())["mode"] == "essai"
    assert json.loads(fichier.read_text())["sender"] == "BUREAU"
    captures = capsys.readouterr()
    for valeur in ("0199000001", "+33600000000", "sms-fictif", "application-test", "secret-test", "consumer-test"):
        assert valeur not in captures.out + captures.err


@pytest.mark.parametrize("saisie", [
    {"fixe": "0600000000"}, {"fixe": "0700000000"}, {"confirm_fixe": "0199000002"},
    {"nom": ""}, {"nom": "A"*25}, {"nom": "Cabinet 0600000000"}, {"nom": "Cabinêt"},
    {"mobile": "+33100000000"}, {"mobile": "0600000000"}, {"mobile": "+3360000000"},
    {"confirmation": "+33700000000"}, {"sender": "0600000000"}, {"sender": "NOMTROPLOOOOONG"},
])
def test_refus_sans_creation(fichier, monkeypatch, saisie):
    with pytest.raises(SystemExit):
        essai(monkeypatch, **saisie)
    assert not fichier.exists()


def test_conservation_et_echec_atomique(fichier, monkeypatch):
    essai(monkeypatch)
    avant = fichier.read_bytes()
    for choix in ("", "oui", "activer reel"):
        repondre(monkeypatch, choix)
        assert fichier.read_bytes() == avant

    def panne(*args):
        raise OSError
    monkeypatch.setattr(outil.os, "replace", panne)
    with pytest.raises(SystemExit):
        repondre(monkeypatch, "ACTIVER REEL")
    assert fichier.read_bytes() == avant
    assert list(fichier.parent.iterdir()) == [fichier]


def test_pas_de_repli_avec_echo(fichier, monkeypatch):
    def sans_terminal(invite):
        warnings.warn("saisie visible", outil.getpass.GetPassWarning)
        pytest.fail("la saisie sans protection aurait dû être interrompue")
    monkeypatch.setattr(outil.getpass, "getpass", sans_terminal)
    with pytest.raises(SystemExit):
        outil.main()
    assert not fichier.exists()
