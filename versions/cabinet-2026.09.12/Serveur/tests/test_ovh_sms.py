"""Requêtes simulées jusque dans le transport HTTP : aucun accès à OVHcloud."""
import hashlib
import json

import httpx
import pytest

from cabinet.ovh_sms import OvhSms, OvhRefused, OvhUnknown


TAG = '1871dd6db61c4857ba818229c2dab449'
NUMBER = '+33639980001'
MESSAGE = 'Votre dossier est disponible au secrétariat de 8 h 30 à 12 h 30.'
ROOT = 'https://eu.api.ovh.com/1.0/sms/sms-fictif-1/'
CONFIG = dict(service_name='sms-fictif-1', application_key='dummyAK',
              application_secret='dummyAS', consumer_key='dummyCK')
SENDER = {'sender': 'SECRETARIAT', 'type': 'alpha', 'status': 'enable'}
REPORT = {'ids': [1234], 'validReceivers': [NUMBER], 'invalidReceivers': [], 'tag': TAG}


@pytest.fixture(autouse=True)
def transport(monkeypatch):
    history, responses = [], []

    def handle_request(self, request):
        history.append(request)
        assert responses, 'Requête imprévue (renvoi ou redirection ?)'
        result = responses.pop(0)
        if isinstance(result, Exception):
            raise result
        if isinstance(result, httpx.Response):
            return result
        return httpx.Response(200, json=result)

    monkeypatch.setattr(httpx.HTTPTransport, 'handle_request', handle_request)
    return history, responses


def test_notification_unique_signee(transport, caplog):
    history, responses = transport
    responses.extend([SENDER, REPORT])
    api = OvhSms(**CONFIG)
    assert api.send(NUMBER, MESSAGE, TAG) == 1234
    check, job = history
    assert [(r.method, str(r.url)) for r in history] == [
        ('GET', ROOT + 'senders/SECRETARIAT'), ('POST', ROOT + 'jobs')]
    assert check.content == b''
    assert json.loads(job.content) == {
        'charset': 'UTF-8', 'sender': 'SECRETARIAT', 'receivers': [NUMBER],
        'tag': TAG, 'senderForResponse': False, 'noStopClause': True, 'message': MESSAGE}
    for request in history:
        assert all(0 < t <= 3 for t in request.extensions['timeout'].values())
        assert request.headers['X-Ovh-Application'] == 'dummyAK'
        assert request.headers['X-Ovh-Consumer'] == 'dummyCK'
        stamp = request.headers['X-Ovh-Timestamp']
        assert stamp.isdigit()
        signed = f'dummyAS+dummyCK+{request.method}+{request.url}+{request.content.decode()}+{stamp}'
        assert request.headers['X-Ovh-Signature'] == '$1$' + hashlib.sha1(signed.encode()).hexdigest()
    for private in [NUMBER, MESSAGE, 'dummyAS', 'dummyCK', 'dummyAK']:
        assert private not in repr(api) + caplog.text


@pytest.mark.parametrize('bad', [
    {'sender': NUMBER}, {'sender': '0639980001'}, {'sender': 'X0639980001'}, {'sender': 'DOSSIER MED'},
    {'sender': 'ABCDEFGHIJKLMNOP'}, {'sender': ''}, {'application_key': '\r\n'},
    {'service_name': 'sms-x/../'}, {'consumer_key': ''}, {'application_secret': None},
])
def test_configuration_invalide(bad):
    with pytest.raises(ValueError):
        OvhSms(**{**CONFIG, **bad})


@pytest.mark.parametrize('number', ['+33123456789', '0639980001', '0033639980001', NUMBER + '1', None])
def test_destinataire_non_normalise_bloque(transport, number):
    with pytest.raises(OvhRefused):
        OvhSms(**CONFIG).send(number, MESSAGE, TAG)
    assert transport[0] == []


@pytest.mark.parametrize('sender', [
    dict(SENDER, status='waitingValidation'), dict(SENDER, status='refused'),
    dict(SENDER, sender='AUTRE'), dict(SENDER, type='numeric'), {}, None,
    httpx.ConnectTimeout('Indisponible'), httpx.Response(503),
    httpx.Response(302, headers={'location': 'https://example.invalid/'}),
])
def test_absence_expediteur_valide_bloque_le_post(transport, sender):
    history, responses = transport
    responses.append(sender)
    with pytest.raises(OvhRefused):
        OvhSms(**CONFIG).send(NUMBER, MESSAGE, TAG)
    assert [r.method for r in history] == ['GET']


@pytest.mark.parametrize('report,error', [
    (httpx.Response(400, text=NUMBER), OvhRefused),
    (httpx.Response(403), OvhRefused),
    ({'validReceivers': [], 'invalidReceivers': [NUMBER], 'ids': []}, OvhRefused),
    (httpx.Response(307, headers={'location': 'https://example.invalid/'}), OvhUnknown),
    (httpx.Response(503, text=MESSAGE), OvhUnknown),
    (httpx.Response(408), OvhUnknown),
    (httpx.ReadTimeout(NUMBER), OvhUnknown),
    (httpx.Response(200, text=NUMBER + ' broken'), OvhUnknown),
    (dict(REPORT, extra='a' * 65536), OvhUnknown),
    ({'validReceivers': [], 'invalidReceivers': True, 'ids': []}, OvhUnknown),
    (dict(REPORT, ids=[1, 2]), OvhUnknown),
    (dict(REPORT, ids=[True]), OvhUnknown),
    (dict(REPORT, tag='mismatch'), OvhUnknown),
    (dict(REPORT, validReceivers=['+33639980002']), OvhUnknown),
    (None, OvhUnknown),
])
def test_aucun_renvoi_ni_fuite(transport, report, error, caplog):
    history, responses = transport
    responses.extend([SENDER, report])
    with pytest.raises(error) as failure:
        OvhSms(**CONFIG).send(NUMBER, MESSAGE, TAG)
    assert [r.method for r in history] == ['GET', 'POST']
    assert failure.value.__context__ is None
    assert NUMBER not in str(failure.value) + caplog.text


@pytest.mark.parametrize('ptt,expected', [
    (1, 'pending'), (2, 'pending'), (3, 'pending'), (4, 'delivered'), (5, 'failed'),
    (6, 'unknown'), (8, 'failed'), (23, 'failed'), (999, 'unknown'), ('4', 'unknown')])
def test_suivi_par_tag_sans_renvoi(transport, ptt, expected):
    history, responses = transport
    responses.extend([[12], {'id': 12, 'tag': TAG, 'ptt': ptt}])
    assert OvhSms(**CONFIG).status(TAG) == expected
    assert [(r.method, str(r.url)) for r in history] == [
        ('GET', ROOT + 'outgoing?tag=' + TAG), ('GET', ROOT + 'outgoing/12')]


@pytest.mark.parametrize('replies', [
    [[]], [[44, 45]], [httpx.Response(401)], [httpx.ReadTimeout('Timeout')],
    [[12], {'id': 12, 'tag': 'AUTRE', 'ptt': 4}],
    [[12], {'id': 23, 'tag': TAG, 'ptt': 4}],
    [[12], {'id': 12, 'tag': TAG, 'deliveryReceipt': 1}],
])
def test_suivi_non_concluant(transport, replies):
    history, responses = transport
    responses.extend(replies)
    assert OvhSms(**CONFIG).status(TAG) == 'unknown'
    assert all(r.method == 'GET' for r in history)


def test_tag_obligatoire_et_opaque(transport):
    api = OvhSms(**CONFIG)
    with pytest.raises(OvhRefused):
        api.send(NUMBER, MESSAGE, NUMBER)
    assert api.status('NON&receiver=' + NUMBER) == 'unknown'
    assert transport[0] == []
