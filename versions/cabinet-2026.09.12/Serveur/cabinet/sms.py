"""Notifications de retrait. Le poste ne fournit ni destinataire libre ni texte."""
from __future__ import annotations

from datetime import timedelta, timezone
import hashlib
import hmac
import json
import re
import secrets
from typing import Protocol
import uuid
from zoneinfo import ZoneInfo

import phonenumbers as tel

from .domain import Refus

TEXTE = ("Votre dossier est disponible. Retrait au secrétariat les lundis, mardis, "
         "jeudis et vendredis de 8h30 à 12h30 uniquement.")
DOUBLON = timedelta(hours=24)
DELAI_VALIDATION = 300
PARIS = ZoneInfo('Europe/Paris')
DETAILS = {
    'simule': 'Simulation terminée. Aucun SMS envoyé.',
    'en_cours': 'Demande enregistrée. Envoi à vérifier avant toute nouvelle action.',
    'accepte': 'SMS accepté par le prestataire. Livraison à confirmer.',
    'livre': 'Livraison du SMS confirmée par le prestataire.',
    'echec': 'Échec de livraison signalé par le prestataire.',
    'refuse': 'Envoi refusé. Vérifiez le compte SMS, les crédits et l’expéditeur.',
    'incertain': 'Envoi incertain. Vérifiez le suivi chez le prestataire avant tout nouvel envoi.',
}
LIBELLES = {'simule':'Simulation, aucun envoi', 'en_cours':'En cours, ne pas renvoyer',
            'accepte':'Accepté, livraison à confirmer', 'livre':'Livré', 'echec':'Échec de livraison',
            'refuse':'Refusé', 'incertain':'Envoi incertain, à vérifier'}


class EnvoiRefuse(Exception):
    """Le transport garantit qu'aucun SMS n'a été accepté."""


class Passerelle(Protocol):
    sender: str

    def send(self, mobile: str, message: str, tag: str) -> int: ...
    def status(self, tag: str) -> str: ...


def mobile_fr(valeur: str) -> str:
    """Métropole uniquement. Ne pas deviner le pays ni prendre le champ Tel."""
    numero = re.sub(r'[ .\u00a0\u202f-]', '', valeur.strip())
    if not re.fullmatch(r'(?:0|(?:\+|00)33(?:\(0\))?)[67][0-9]{8}', numero):
        return ''
    numero = re.sub(r'^(?:\+|00)33(?:\(0\))?', '0', numero)
    n = tel.parse(numero, 'FR')
    if not tel.is_valid_number_for_region(n, 'FR') or tel.number_type(n) != tel.PhoneNumberType.MOBILE:
        return ''
    return tel.format_number(n, tel.PhoneNumberFormat.E164)


def ligne_fixe(numero: str) -> str:
    """Ligne fixe ou téléphonie IP du cabinet. Refuser toute ligne mobile."""
    if not isinstance(numero, str) or not re.fullmatch(r'0[1-59][0-9]{8}', numero):
        raise ValueError('Ligne fixe du cabinet requise.')
    ligne = tel.parse(numero, 'FR')
    if not tel.is_valid_number_for_region(ligne, 'FR') or tel.number_type(ligne) not in (
            tel.PhoneNumberType.FIXED_LINE, tel.PhoneNumberType.VOIP):
        raise ValueError('Ligne fixe du cabinet invalide.')
    return ' '.join(numero[i:i+2] for i in range(0, 10, 2))


def resultat(ident, statut):
    return {'ID':ident, 'Statut':statut, 'Detail':DETAILS[statut]}


class Notifications:
    def __init__(self, mode='simulation', passerelle: Passerelle | None=None, mobile_essai='',
                 denomination='', fixe=''):
        self.mode = mode
        self.passerelle = passerelle
        self.mobile_essai = mobile_essai
        self.expediteur = passerelle.sender if passerelle else 'SECRETARIAT'
        if mode not in {'simulation','indisponible','essai','reel'}:
            raise ValueError('Mode SMS invalide.')
        if (mode in {'essai','reel'}) != (passerelle is not None):
            raise ValueError('Passerelle SMS incohérente.')
        if mode == 'essai' and (not mobile_essai or mobile_fr(mobile_essai) != mobile_essai):
            raise ValueError('Numéro de test invalide.')
        if mode != 'essai' and mobile_essai:
            raise ValueError('Le numéro de test est réservé au mode essai.')
        # La dénomination identifie le cabinet même si le réseau remplace l'expéditeur.
        # Alphabet GSM 7 bits et un seul numéro de rappel, le fixe du cabinet.
        if mode in {'essai','reel'}:
            if (not isinstance(denomination, str)
                    or not re.fullmatch(r"[A-Za-zÉéèùà][A-Za-zÉéèùà .&'-]{0,21}", denomination)
                    or denomination != denomination.strip()):
                raise ValueError('Dénomination du cabinet invalide.')
            rappel = ligne_fixe(fixe)
        else:
            denomination, rappel = 'Cabinet test', '0X XX XX XX XX'
        self.texte = f'{denomination} - {rappel}\n{TEXTE}'
        if len(self.texte) > 160:
            raise ValueError('SMS trop long.')
        self._secret = secrets.token_bytes(32)

    def _signature(self, patient, acteur, mobile, seconde):
        # Un redémarrage, une modification de la fiche ou un autre compte
        # imposent une nouvelle prévisualisation et une nouvelle confirmation.
        corps = json.dumps([patient['ID'], patient['_revision'], acteur, mobile, self.texte,
                            self.mode, self.expediteur, seconde], separators=(',', ':'))
        return hmac.new(self._secret, corps.encode(), hashlib.sha256).hexdigest()

    def _blocage(self, db, patient, mobile, maintenant):
        if not patient.get('Mobile', '').strip():
            return 'absent', 'Aucun numéro de portable renseigné pour ce patient.'
        if not mobile:
            return 'invalide', 'Portable invalide ou hors France métropolitaine. Vérifiez le numéro.'
        if self.mode == 'indisponible':
            return 'indisponible', 'Configuration SMS indisponible sur le serveur. Aucun envoi possible.'
        if self.mode == 'simulation':
            return '', ''
        if self.mode == 'essai' and mobile != self.mobile_essai:
            return 'essai', 'Mode essai. Seul le numéro de test enregistré sur le serveur est autorisé.'
        recent = db.execute(
            """SELECT 1 FROM sms_notifications WHERE patient_id=%s AND cree_le>%s
               AND etat IN ('en_cours','incertain','accepte','livre') LIMIT 1""",
            (patient['ID'], maintenant.astimezone(timezone.utc) - DOUBLON)).fetchone()
        if recent:
            return 'doublon', 'Une demande existe déjà pour ce patient depuis moins de 24 h. Vérifiez le suivi.'
        return '', ''

    def apercu(self, db, patient, acteur, maintenant):
        ident = patient['ID']
        mobile = mobile_fr(patient.get('Mobile',''))
        blocage, detail = self._blocage(db, patient, mobile, maintenant)
        lignes = db.execute("""SELECT mode, etat, cree_le FROM sms_notifications
                            WHERE patient_id=%s ORDER BY cree_le DESC, id LIMIT 3""", (ident,))
        historique = []
        for ligne in lignes:
            date = ligne['cree_le'].astimezone(PARIS).strftime('%d/%m/%Y %H:%M')
            essai = 'Essai - ' if ligne['mode'] == 'essai' else ''
            etat = ligne['etat']
            if etat == 'en_cours' and ligne['cree_le'] < maintenant.astimezone(timezone.utc) - timedelta(minutes=1):
                etat = 'incertain'
            historique.append(f"{date}   {essai}{LIBELLES[etat]}")
        seconde = int(maintenant.timestamp())
        validation = '' if blocage else f'{seconde}.{self._signature(patient, acteur, mobile, seconde)}'
        return {**{k:patient[k] for k in ('ID','Nom','Prenom','DDN')}, 'Mobile':mobile,
                'Texte':self.texte, 'Expediteur':self.expediteur, 'Mode':self.mode, 'Blocage':blocage,
                'Detail':detail, 'Historique':'\r\n'.join(historique), 'Validation':validation}

    def reserver(self, db, patient, acteur, params, maintenant):
        """Sous le verrou des mutations du cabinet, jamais d'appel réseau ici."""
        if set(params) != {'id','validation','confirme'} or params['confirme'] is not True:
            raise Refus('Confirmation explicite requise.', 422)
        mobile = mobile_fr(patient.get('Mobile',''))
        blocage, detail = self._blocage(db, patient, mobile, maintenant)
        if blocage:
            raise Refus(detail)
        token = params['validation']
        if not isinstance(token, str) or not re.fullmatch(r'[0-9]{1,12}\.[0-9a-f]{64}', token):
            raise Refus('Aperçu requis.', 422)
        seconde, signature = token.split('.')
        age = int(maintenant.timestamp()) - int(seconde)
        attendu = self._signature(patient, acteur, mobile, int(seconde))
        if not 0 <= age <= DELAI_VALIDATION or not hmac.compare_digest(attendu, signature):
            raise Refus('Aperçu expiré ou fiche modifiée. Vérifiez à nouveau le destinataire.')
        ident = uuid.uuid4().hex
        etat = 'simule' if self.mode == 'simulation' else 'en_cours'
        db.execute("""INSERT INTO sms_notifications(id,patient_id,compte,mode,etat,cree_le)
                      VALUES (%s,%s,%s,%s,%s,%s)""",
                   (ident,patient['ID'],acteur,self.mode,etat,maintenant))
        return resultat(ident, etat), mobile

    def transmettre(self, connexion, ident, mobile):
        """Une seule tentative après commit. Une coupure ne doit pas créer de renvoi."""
        try:
            self.passerelle.send(mobile, self.texte, ident)
            statut = 'accepte'
        except EnvoiRefuse:
            statut = 'refuse'
        except Exception:
            # La requête a pu aboutir. Ne pas journaliser l'exception du transport.
            statut = 'incertain'
        with connexion() as db:
            db.execute("""UPDATE sms_notifications SET etat=%s WHERE id=%s
                          AND etat='en_cours'""", (statut, ident))
            return self.relire(db, ident)

    @staticmethod
    def relire(db, ident):
        ligne = db.execute('SELECT etat FROM sms_notifications WHERE id=%s', (ident,)).fetchone()
        if not ligne:
            raise Refus('État du SMS indisponible. Vérifiez le compte SMS.')
        return resultat(ident, ligne['etat'])

    def actualiser(self, connexion, patient_id, maintenant):
        """Consultation seule de la dernière notification en attente. Aucun port entrant."""
        if self.passerelle is None:
            return
        with connexion() as db:
            ligne = db.execute("""SELECT id, etat, cree_le FROM sms_notifications
                WHERE patient_id=%s AND etat IN ('accepte','incertain','en_cours')
                ORDER BY cree_le DESC LIMIT 1""", (patient_id,)).fetchone()
        if not ligne:
            return
        abandon = ligne['etat']=='en_cours' and ligne['cree_le'] < maintenant.astimezone(timezone.utc) - timedelta(minutes=1)
        if ligne['etat']=='en_cours' and not abandon:
            return
        try:
            suivi = self.passerelle.status(ligne['id'])
        except Exception:
            suivi = 'unknown'
        etat = {'delivered':'livre', 'failed':'echec', 'pending':'accepte'}.get(suivi)
        if not etat and abandon:
            etat = 'incertain'
        if etat and etat != ligne['etat']:
            with connexion() as db:
                db.execute("UPDATE sms_notifications SET etat=%s WHERE id=%s AND etat=%s",
                           (etat, ligne['id'], ligne['etat']))
