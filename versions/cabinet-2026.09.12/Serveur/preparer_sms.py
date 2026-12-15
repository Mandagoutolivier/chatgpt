"""Configuration locale du NAS. Aucune connexion au prestataire."""
import fcntl
import getpass
import json
import os
from pathlib import Path
import re
import stat
import sys
import tempfile
import warnings


def saisir(invite):
    # Refuser le repli de getpass sur une saisie visible, y compris via SSH.
    with warnings.catch_warnings():
        warnings.simplefilter("error", getpass.GetPassWarning)
        return getpass.getpass(invite + " ").strip()


def verifier(config):
    formats = {
        "service_name": r"sms-[a-zA-Z0-9][a-zA-Z0-9-]{0,63}",
        "fixe": r"0[1-59][0-9]{8}",
        "denomination": r"[A-Za-zÉéèùà][A-Za-zÉéèùà .&'-]{0,21}",
        "sender": r"[A-Za-z][A-Za-z0-9]{0,10}",
        "application_key": r"[A-Za-z0-9_-]{1,256}",
        "application_secret": r"[A-Za-z0-9_-]{1,256}",
        "consumer_key": r"[A-Za-z0-9_-]{1,256}",
    }
    if not isinstance(config, dict) or config.get("mode") not in ("essai", "reel"):
        raise ValueError
    if config["mode"] == "essai":
        formats["mobile_essai"] = r"\+33[67][0-9]{8}"
    if set(config) != set(formats) | {"mode"}:
        raise ValueError
    for champ, motif in formats.items():
        if not isinstance(config[champ], str) or not re.fullmatch(motif, config[champ]):
            raise ValueError
    if re.search(r"[0-9]{9}", config["sender"]):
        raise ValueError


def nouvel_essai():
    print("Essai facturé, limité au mobile du cabinet. Toutes les saisies sont masquées.")
    config = {
        "mode": "essai",
        "service_name": saisir("Nom du service OVHcloud (sms-…)"),
        "application_key": saisir("Application Key"),
        "application_secret": saisir("Application Secret"),
        "consumer_key": saisir("Consumer Key"),
        "sender": saisir("Expéditeur validé (Entrée pour SECRETARIAT)") or "SECRETARIAT",
        "denomination": saisir("Dénomination du cabinet à inclure dans le SMS (1 à 22 caractères, voir guide)"),
        "fixe": re.sub(r"[ .-]", "", saisir("Fixe public du cabinet à afficher (ex. Orange, 01 à 05 ou 09). Ne pas saisir la ligne de la box")),
        "mobile_essai": saisir("Mobile du cabinet au format +336… ou +337… sans espaces"),
    }
    if config["fixe"] != re.sub(r"[ .-]", "", saisir("Confirmer le fixe public du cabinet affiché dans le SMS")):
        raise ValueError
    if config["mobile_essai"] != saisir("Confirmer le mobile du cabinet"):
        raise ValueError
    return config


def preparer(fichier):
    config = None
    if fichier.is_symlink():
        raise ValueError
    existe = fichier.exists()
    if existe:
        droits = fichier.stat().st_mode
        if not stat.S_ISREG(droits) or droits & 0o037:
            raise ValueError
        config = json.loads(fichier.read_text(encoding="utf-8"))
        verifier(config)
        print("Mode actuel", config["mode"])
        if config["mode"] == "essai":
            print("Après vérification de la réception, ACTIVER REEL autorise les envois aux patients.")
        print("REMPLACER recommence en mode essai avec de nouveaux paramètres.")
        choix = saisir("Action (saisie masquée, Entrée pour conserver)")
        if choix == "ACTIVER REEL" and config["mode"] == "essai":
            del config["mobile_essai"]
            config["mode"] = "reel"
        elif choix == "REMPLACER":
            config = None
        else:
            print("Configuration conservée.")
            return
    if config is None:
        config = nouvel_essai()
    verifier(config)
    # Même dossier, mode 0600. Création sans écrasement ou remplacement explicite.
    fd, temporaire = tempfile.mkstemp(dir=fichier.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as flux:
            json.dump(config, flux)
            flux.flush()
            os.fsync(flux.fileno())
        if existe:
            os.replace(temporaire, fichier)
        else:
            os.link(temporaire, fichier)
    finally:
        Path(temporaire).unlink(missing_ok=True)
    print("Configuration enregistrée en mode", config["mode"])
    print("Appliquer à secrets/sms.json le groupe CABINET_GID (chgrp) et les droits 640 (chmod).")
    print("Recréer ensuite le conteneur api avec compose.yaml et compose.sms.yaml.")


def main():
    dossier = Path(__file__).resolve().parent / "secrets"
    try:
        dossier.mkdir(mode=0o700, exist_ok=True)
        if dossier.is_symlink() or dossier.stat().st_mode & 0o077:
            raise ValueError
        verrou = os.open(dossier, os.O_RDONLY | os.O_DIRECTORY)
        try:
            fcntl.flock(verrou, fcntl.LOCK_EX | fcntl.LOCK_NB)
            preparer(dossier / "sms.json")
        finally:
            os.close(verrou)
    except (OSError, ValueError, EOFError, KeyboardInterrupt, getpass.GetPassWarning):
        sys.exit("Configuration interrompue. Vérifier le terminal, les droits et les valeurs saisies.")


if __name__ == "__main__":
    if len(sys.argv) != 1:
        sys.exit("Lancer python3 preparer_sms.py sans argument.")
    main()
