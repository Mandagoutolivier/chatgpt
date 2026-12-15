"""Parcours sur PostgreSQL local et numéros de synthèse. Aucune sortie réseau."""
from concurrent.futures import ThreadPoolExecutor
from datetime import timedelta
import json
import threading
import uuid

import httpx
import pytest
from fastapi.testclient import TestClient

from cabinet.api import create_app, notifications_environnement
from cabinet.domain import Refus
from cabinet.sms import Notifications, TEXTE, mobile_fr
from cabinet.ovh_sms import OvhRefused
from test_service import service, rpc


NUMERO = '+33600000000'
AUTRE = '+33755555555'


@pytest.fixture(autouse=True)
def sans_reseau(monkeypatch):
    def bloquer(*args, **kwargs):
        pytest.fail("Connexion Internet inattendue")
    monkeypatch.setattr(httpx.HTTPTransport, 'handle_request', bloquer)


@pytest.mark.parametrize('valeur, resultat', [
    ('06 00 00 00 00', NUMERO), ('+33 (0)6.00.00.00.00', NUMERO),
    ('0033 7 55-55-55-55', AUTRE), ('07\u00a055\u202f55 55 55', AUTRE),
    ('', ''), ('01 23 45 67 89',''), ('06 00 00 00',''), ('600000000', ''),
    ('06 00 00 00 00 / 07 55 55 55 55',''), ('+33600000000#123',''),
    ('0692 12 34 56',''), ('+262692123456',''), ('+32 472 12 34 56',''),
])
def test_numero_unique_metropole(valeur, resultat):
    assert mobile_fr(valeur) == resultat


def test_sms_un_segment():
    assert TEXTE == ("Votre dossier est disponible. Retrait au secrétariat les lundis, mardis, "
                     "jeudis et vendredis de 8h30 à 12h30 uniquement.")
    assert len(TEXTE) <= 160
    assert set(TEXTE) <= set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 .,éà')


class FauxTransport:
    sender = 'BUREAU'
    erreur = None
    statut = 'unknown'

    def __init__(self):
        self.envois, self.lectures = [], []

    def send(self, mobile, texte, tag):
        self.envois.append((mobile, texte, tag))
        if self.erreur:
            raise self.erreur
        return 42

    def status(self, tag):
        self.lectures.append(tag)
        return self.statut


def creer(s, mobile=NUMERO):
    return rpc(s,'table.add',{'genre':'PATIENTS','data':{
        'Nom':'NOM FICTIF','Prenom':'PRENOM FICTIF','Sexe':'F','DDN':'01/01/1980',
        'Mobile':mobile,'Tel':AUTRE,'Notes':'DONNEE CONFIDENTIELLE'}})


def apercu(s, patient):
    return rpc(s,'sms.preview',{'id':patient['ID']})


def confirmation(a):
    return {'id':a['ID'], 'validation':a['Validation'], 'confirme':True}


def test_mode_par_defaut_et_secret(tmp_path, monkeypatch, caplog):
    monkeypatch.delenv('CABINET_SMS_CONFIG', raising=False)
    assert notifications_environnement().mode == 'simulation'
    f = tmp_path / 'sms.json'
    monkeypatch.setenv('CABINET_SMS_CONFIG', str(f))
    assert notifications_environnement().mode == 'indisponible'
    cfg = dict(mode='essai', sender='SECRETARIAT', denomination='Cabinet test', fixe='0199000001', service_name='sms-fictif',
               application_key='dummyAk', application_secret='dummyAs', consumer_key='dummyCk')
    for invalide in [cfg, dict(cfg, mobile_essai=''), dict(cfg, mode='REEL'),
                     dict(cfg, mode='reel', mobile_essai=NUMERO), dict(cfg, sender=NUMERO),
                     dict(cfg, mobile_essai='+33100000000')]:
        f.write_text(json.dumps(invalide))
        assert notifications_environnement().mode == 'indisponible'
    f.write_text(json.dumps(dict(cfg, mobile_essai=NUMERO)))
    assert notifications_environnement().mode == 'essai'
    f.write_text(json.dumps(dict(cfg, mode='reel')))
    assert notifications_environnement().mode == 'reel'
    assert all(x not in caplog.text for x in ('dummyAk','dummyAs','dummyCk',NUMERO))


@pytest.mark.parametrize('mobile,motif',[(' ', 'absent'),('01 00 00 00 00','invalide')])
def test_pas_de_repli_sur_tel(service, mobile, motif):
    faux = FauxTransport()
    service.sms = Notifications('reel',faux, denomination='Cabinet test', fixe='0199000001')
    a = apercu(service, creer(service,mobile))
    assert (a['Blocage'],a['Mobile'],a['Validation']) == (motif,'','')
    with pytest.raises(Refus):
        rpc(service,'sms.send',confirmation(a))
    assert faux.envois == []


def test_rpc_simulation_et_droits(service):
    pat = creer(service)
    with TestClient(create_app(service)) as c:
        def appel(role, op, params):
            return c.post('/v1/rpc', headers={'Authorization':'Bearer '+('test-'+role+'-')*6},
                          json={'operation':op,'params':params,'request_id':uuid.uuid4().hex})
        p = {'id':pat['ID']}
        assert appel('medecin','sms.preview',p).status_code == 403
        a = appel('secretariat','sms.preview',p).json()['result']
        assert a['Mode']=='simulation' and a['Texte']=='Cabinet test - 0X XX XX XX XX\n'+TEXTE and a['Mobile']==NUMERO
        assert 'Notes' not in a and 'Tel' not in a
        assert appel('medecin','sms.send',confirmation(a)).status_code == 403
        assert appel('secretariat','sms.send',confirmation(a)).json()['result']['Statut']=='simule'
        assert 'aucun envoi' in apercu(service,pat)['Historique']
    service.sms = Notifications('reel', FauxTransport(), denomination='Cabinet test', fixe='0199000001')
    with pytest.raises(Refus):
        rpc(service, 'sms.send', confirmation(a))
    assert not apercu(service,pat)['Blocage']


def test_approbation_serveur(service):
    faux = FauxTransport()
    service.sms = Notifications('reel',faux, denomination='Cabinet test', fixe='0199000001')
    patient = creer(service)
    params = confirmation(apercu(service,patient))
    for changement in [{'confirme':1},{'confirme':False},{'validation':''},{'Mobile':AUTRE},
                       {'texte':'Remplacement'},{'id':creer(service)['ID']},{'mode':'essai'}]:
        with pytest.raises(Refus):
            rpc(service,'sms.send',dict(params,**changement))
    with pytest.raises(Refus):
        service.executer({'identifiant':'autre','roles':['secretariat']},'sms.send',params,uuid.uuid4().hex)
    date = service.clock()
    service.clock = lambda:date+timedelta(seconds=301)
    with pytest.raises(Refus):
        rpc(service,'sms.send',params)
    params = confirmation(apercu(service,patient))
    rpc(service,'table.update',{'genre':'PATIENTS','data':dict(patient,Mobile=AUTRE)})
    with pytest.raises(Refus):
        rpc(service,'sms.send',params)
    assert faux.envois == []


def test_essai_seul_mobile_autorise_et_suivi(service):
    faux = FauxTransport()
    service.sms = Notifications('essai',faux,NUMERO,'Cabinet test','0199000001')
    autre = apercu(service,creer(service,AUTRE))
    assert autre['Blocage']=='essai'
    with pytest.raises(Refus):
        rpc(service, 'sms.send', confirmation(autre))
    patient = creer(service)
    a = apercu(service,patient)
    assert a['Mode']=='essai' and a['Expediteur']==faux.sender
    params, rid = confirmation(a), uuid.uuid4().hex
    rep = rpc(service,'sms.send',params,rid=rid)
    assert rep['Statut']=='accepte'
    assert rpc(service,'sms.send',params,rid=rid)==rep
    assert apercu(service,patient)['Blocage']=='doublon'
    assert 'Accepté' in apercu(service,patient)['Historique']
    faux.statut='delivered'
    assert 'Essai - Livré' in apercu(service,patient)['Historique']
    assert rpc(service,'sms.send',params,rid=rid)['Statut']=='livre'
    assert faux.envois == [(NUMERO, 'Cabinet test - 01 99 00 00 01\n'+TEXTE, rep['ID'])]
    assert set(faux.lectures)=={rep['ID']}
    with service.connexion() as db:
        suivi = db.execute('SELECT * FROM sms_notifications').fetchall()
        ev = db.execute("SELECT * FROM evenements WHERE operation='sms.send'").fetchall()
        c = db.execute("SELECT * FROM commandes WHERE id=%s",(rid,)).fetchall()
        assert len(suivi)==len(ev)==len(c)==1
        for prive in (NUMERO, AUTRE, TEXTE,'NOM FICTIF','DONNEE CONFIDENTIELLE'):
            assert prive not in str([suivi,ev,c])
    date=service.clock()
    service.clock=lambda:date+timedelta(hours=24)
    assert not apercu(service,patient)['Blocage']


@pytest.mark.parametrize('erreur,statut', [(TimeoutError(),'incertain'),(OvhRefused(),'refuse')])
def test_panne_sans_reessai(service,erreur,statut):
    faux = FauxTransport()
    faux.erreur = erreur
    service.sms = Notifications('reel',faux, denomination='Cabinet test', fixe='0199000001')
    patient = creer(service)
    params, rid = confirmation(apercu(service,patient)), uuid.uuid4().hex
    rep = rpc(service,'sms.send',params,rid=rid)
    assert rep['Statut']==statut
    assert rpc(service,'sms.send',params,rid=rid)==rep
    if statut=='incertain':
        assert apercu(service,patient)['Blocage']=='doublon'
        with pytest.raises(Refus):
            rpc(service,'sms.send',params)
        faux.statut='failed'
        assert 'Échec' in apercu(service,patient)['Historique']
    assert not apercu(service,patient)['Blocage']
    assert len(faux.envois)==1


def test_double_clic_deux_postes_et_verrou_libere(service):
    parti, finir = threading.Event(), threading.Event()

    class Lent(FauxTransport):
        def send(self, *args):
            super().send(*args)
            parti.set()
            assert finir.wait(timeout=6)
            return 42

    service.sms = Notifications('reel',Lent(), denomination='Cabinet test', fixe='0199000001')
    params = confirmation(apercu(service,creer(service)))
    rid = uuid.uuid4().hex
    with ThreadPoolExecutor() as pool:
        t = pool.submit(rpc,service,'sms.send',params,rid=rid)
        try:
            assert parti.wait(timeout=4)
            assert rpc(service,'sms.send',params,rid=rid)['Statut']=='en_cours'
            with pytest.raises(Refus,match='24 h'):
                rpc(service,'sms.send',params)
        finally:
            finir.set()
        assert t.result()['Statut']=='accepte'
    assert len(service.sms.passerelle.envois)==1


def test_coupure_juste_apres_reservation(service):
    faux = FauxTransport()
    service.sms = Notifications('reel',faux, denomination='Cabinet test', fixe='0199000001')
    patient = creer(service)
    params = confirmation(apercu(service,patient))
    rid = uuid.uuid4().hex
    def coupure(*args):
        raise ConnectionError
    service.sms.transmettre = coupure
    with pytest.raises(ConnectionError):
        rpc(service,'sms.send',params,rid=rid)
    date=service.clock()
    service.clock=lambda:date+timedelta(minutes=2)
    service.sms = Notifications('reel',faux, denomination='Cabinet test', fixe='0199000001')
    assert 'incertain' in apercu(service,patient)['Historique']
    assert rpc(service,'sms.send',params,rid=rid)['Statut']=='incertain'
    assert faux.envois==[]


def test_mode_uniquement_pour_secretariat(service):
    assert rpc(service,'whoami')['mode_sms']=='simulation'
    assert 'mode_sms' not in rpc(service,'whoami',role='medecin')


def test_doublon_changement_heure(service):
    # Au passage à l'heure d'été, 24 heures locales ne font que 23 heures.
    from datetime import datetime
    from zoneinfo import ZoneInfo
    zone = ZoneInfo('Europe/Paris')
    service.clock = lambda: datetime(2026,3,28,10,tzinfo=zone)
    service.sms = Notifications('reel',FauxTransport(), denomination='Cabinet test', fixe='0199000001')
    p = creer(service)
    rpc(service,'sms.send',confirmation(apercu(service,p)))
    service.clock = lambda: datetime(2026,3,29,10,tzinfo=zone)
    assert apercu(service,p)['Blocage']=='doublon'
    service.clock = lambda: datetime(2026,3,29,11,tzinfo=zone)
    assert not apercu(service,p)['Blocage']


def test_identification_du_cabinet_sans_numero():
    for invalide in ('', 'Cabinet 0600000000', 'Cabinêt', 'X'*25, 'Y\nZ'):
        with pytest.raises(ValueError):
            Notifications('reel', FauxTransport(), denomination=invalide, fixe='0199000001')
    assert len(Notifications('reel', FauxTransport(), denomination='X'*22, fixe='0199000001').texte) == 160


@pytest.mark.parametrize('fixe', [NUMERO, '0600000000', '0755555555', '0811111111', '123', '', None])
def test_numero_personnel_exclu_du_texte(fixe):
    with pytest.raises(ValueError):
        Notifications('reel', FauxTransport(), denomination='Cabinet test', fixe=fixe)


def test_ligne_fixe_ip():
    n = Notifications('reel', FauxTransport(), denomination='Cabinet test', fixe='0999000001')
    assert n.texte.startswith('Cabinet test - 09 99 00 00 01\n')


def test_parcours_complet_ovh_fictif(service, tmp_path, monkeypatch):
    cfg = dict(mode='essai', sender='SECRETARIAT', denomination='Cabinet test', fixe='0199000001',
               service_name='sms-fictif', application_key='dummyAk', application_secret='dummyAs',
               consumer_key='dummyCk', mobile_essai=NUMERO)
    f = tmp_path / 'sms.json'
    f.write_text(json.dumps(cfg))
    monkeypatch.setenv('CABINET_SMS_CONFIG', str(f))
    service.sms = notifications_environnement()
    messages = []

    def ovh(self, requete):
        if requete.url.path.endswith('/senders/SECRETARIAT'):
            return httpx.Response(200,json={'sender':'SECRETARIAT','type':'alpha','status':'enable'})
        if requete.url.path.endswith('/jobs') and requete.method=='POST':
            messages.append(json.loads(requete.content))
            return httpx.Response(200,json={'ids':[123], 'validReceivers':[NUMERO],
                                            'invalidReceivers':[], 'tag':messages[0]['tag']})
        if requete.url.path.endswith('/outgoing'):
            assert requete.url.params['tag']==messages[0]['tag']
            return httpx.Response(200,json=[321])
        if requete.url.path.endswith('/outgoing/321'):
            return httpx.Response(200,json={'id':321, 'ptt':4, 'tag':messages[0]['tag']})
        pytest.fail('Accès inattendu')

    monkeypatch.setattr(httpx.HTTPTransport,'handle_request',ovh)
    p = creer(service)
    a = apercu(service, p)
    rep = rpc(service,'sms.send',confirmation(a))
    assert rep['Statut']=='accepte'
    assert len(messages)==1
    assert messages[0]['receivers']==[NUMERO]
    assert messages[0]['message']==a['Texte']=='Cabinet test - 01 99 00 00 01\n'+TEXTE
    assert messages[0]['sender']==a['Expediteur']=='SECRETARIAT'
    for prive in (p['ID'], p['Nom'], p['DDN'], p['Notes'], p['Tel']):
        assert prive not in json.dumps(messages)
    assert 'Livré' in apercu(service,p)['Historique']
    assert len(messages)==1
