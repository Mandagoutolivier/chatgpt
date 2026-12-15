"""SMS transactionnels, API OVHcloud Europe v1. Aucun renvoi automatique."""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
import json
import re
import time

import httpx

from .sms import EnvoiRefuse


class OvhRefused(EnvoiRefuse):
    """Aucun POST effectué ou refus explicite du prestataire."""


class OvhUnknown(Exception):
    """Envoi possible. Vérifier l'historique avant toute autre action."""


def _matches(pattern, value):
    return isinstance(value, str) and re.fullmatch(pattern, value) is not None


def _one_id(ids):
    return (isinstance(ids, list) and len(ids) == 1
            and type(ids[0]) is int and 0 < ids[0] < 2**63)


@dataclass(frozen=True, repr=False)
class OvhSms:
    service_name: str
    application_key: str
    application_secret: str
    consumer_key: str
    sender: str = 'SECRETARIAT'

    def __post_init__(self):
        if (not _matches(r'sms-[a-zA-Z0-9][a-zA-Z0-9-]{0,63}', self.service_name)
                or not _matches(r'[A-Za-z][A-Za-z0-9]{0,10}', self.sender)
                or re.search(r'[0-9]{9}', self.sender)
                or not all(_matches(r'[A-Za-z0-9_-]{1,256}', key) for key in
                           (self.application_key, self.application_secret, self.consumer_key))):
            raise ValueError("Configuration OVHcloud SMS invalide.")

    def _call(self, client, method, resource, payload=None):
        url = f'https://eu.api.ovh.com/1.0/sms/{self.service_name}/{resource}'
        body = '' if payload is None else json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
        timestamp = str(int(time.time()))
        # Signature v1 OVHcloud sur les octets exacts envoyés. Horloge du NAS synchronisée.
        data = '+'.join((self.application_secret, self.consumer_key, method, url, body, timestamp))
        headers = {
            'Content-Type': 'application/json',
            'X-Ovh-Application': self.application_key,
            'X-Ovh-Consumer': self.consumer_key,
            'X-Ovh-Timestamp': timestamp,
            'X-Ovh-Signature': '$1$' + hashlib.sha1(data.encode('utf-8')).hexdigest(),
        }
        # Ne jamais propager les réponses ou exceptions HTTP : elles peuvent
        # contenir un numéro, le message ou des données d'authentification.
        try:
            deadline = time.monotonic() + 6
            with client.stream(method, url, content=body.encode('utf-8'), headers=headers) as response:
                if response.status_code in {400, 401, 402, 403, 404, 405, 413, 415, 422, 429}:
                    raise OvhRefused
                if response.status_code == 200:
                    data = bytearray()
                    for part in response.iter_bytes():
                        if len(data) + len(part) > 65536 or time.monotonic() > deadline:
                            raise OvhUnknown
                        data.extend(part)
                    return json.loads(data)
        except (httpx.HTTPError, ValueError, RecursionError):
            pass
        raise OvhUnknown

    def send(self, mobile: str, message: str, tag: str) -> int:
        """Un message, un destinataire. Un identifiant confirme la prise en charge uniquement."""
        if (not _matches(r'\+33[67][0-9]{8}', mobile)
                or not _matches(r'[a-f0-9]{32}', tag)
                or not isinstance(message, str) or not message.strip() or len(message) > 160):
            raise OvhRefused
        with httpx.Client(timeout=3.0, follow_redirects=False, trust_env=False) as client:
            try:
                sender = self._call(client, 'GET', 'senders/' + self.sender)
            except OvhUnknown:
                raise OvhRefused from None  # aucun POST à ce stade
            if (not isinstance(sender, dict) or sender.get('sender') != self.sender
                    or sender.get('type') != 'alpha' or sender.get('status') != 'enable'):
                raise OvhRefused
            report = self._call(client, 'POST', 'jobs', {
                'sender': self.sender, 'senderForResponse': False, 'receivers': [mobile],
                'message': message, 'charset': 'UTF-8', 'noStopClause': True, 'tag': tag,
            })
        if not isinstance(report, dict) or report.get('tag', tag) != tag:
            raise OvhUnknown
        valid, invalid, ids = (report.get(k) for k in ('validReceivers', 'invalidReceivers', 'ids'))
        expected = ([mobile], ['00' + mobile[1:]])
        if valid == [] and invalid in expected and ids == []:
            raise OvhRefused
        if invalid != [] or valid not in expected or not _one_id(ids):
            raise OvhUnknown
        return ids[0]

    def status(self, tag: str) -> str:
        """Retrouve aussi un envoi dont la réponse au POST a été perdue."""
        if not _matches(r'[a-f0-9]{32}', tag):
            return 'unknown'
        try:
            with httpx.Client(timeout=3.0, follow_redirects=False, trust_env=False) as client:
                ids = self._call(client, 'GET', 'outgoing?tag=' + tag)
                if not _one_id(ids):
                    return 'unknown'
                sms = self._call(client, 'GET', f'outgoing/{ids[0]}')
        except (OvhRefused, OvhUnknown):
            return 'unknown'
        if (not isinstance(sms, dict) or type(sms.get('id')) is not int
                or sms.get('id') != ids[0] or sms.get('tag') != tag
                or type(sms.get('ptt')) is not int):
            return 'unknown'
        # Codes PTT OVHcloud (distincts de deliveryReceipt). Aucun code
        # inconnu ou intermédiaire ne constitue une preuve de livraison.
        ptt = sms['ptt']
        if ptt == 4:
            return 'delivered'
        if ptt in {1, 2, 3}:
            return 'pending'
        if ptt in {5, 8, 20, 21, 23, 24, 25, 26, 27, 28, 29, 33, 39, 73, 74, 76, 202}:
            return 'failed'
        return 'unknown'
