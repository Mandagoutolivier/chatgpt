# Installer et vérifier les SMS de retrait

Le [mode d’emploi du secrétariat](../SMS.md) décrit le bouton et les messages. Les opérations suivantes concernent l’administrateur du cabinet. Les commandes NAS sont à lancer dans le répertoire `Serveur` de la version d’essai. **Ne pas utiliser les volumes, comptes ou données de production pendant ces essais.**

## 1. Simulation sans achat

1. Récupérer le dossier complet `versions/cabinet-2026.09.12` de la branche SMS. Conserver la version actuelle et sa sauvegarde. Préparer un dossier de code réservé à l’administrateur sur le Synology.
2. Suivre la [mise en place du NAS](INSTALLATION_NAS.md) sur un partage vide et des volumes PostgreSQL et sauvegarde **distincts**. Si la production fonctionne sur le même Synology, donner aussi un nom et un port différents au projet d’essai dans son propre `.env`. Exemple pour un port libre, après contrôle dans DSM.

   ```dotenv
   COMPOSE_PROJECT_NAME=cabinet_sms_essai
   CABINET_API_PORT=18765
   ```

   Configurer une adresse HTTPS **interne** dédiée vers `127.0.0.1:18765`. Le port par défaut reste 8765. Ne pas exposer le Synology sur Internet. Sur un partage neuf, laisser les bases réelles en place sans les importer. Le script `init-db.sh` doit être lisible par PostgreSQL. Vérifier les chemins dans `docker compose config` avant tout démarrage.
3. Démarrer avec `docker compose -f compose.yaml up -d --build` puis vérifier `/health`. Le démarrage de l’API ajoute la table `sms_notifications` si nécessaire. Créer sur cette base un compte dédié à l’essai.

   ```sh
   docker compose exec -T api python -m cabinet.admin compte essai-sms --roles secretariat
   ```

   Garder le jeton affiché une fois pour la session d’essai. Ne le mettre ni dans une commande, ni dans GitHub, ni dans une conversation.
4. Dans un **profil Windows d’essai vierge**, avant de lancer l’installateur, ouvrir PowerShell dans le dossier de version extrait. Remplacer les exemples de chemin et d’adresse par ceux de l’essai. Préparer les ressources du partage si nécessaire, puis saisir le jeton NAS à la demande.

   ```powershell
   .\Build\initialiser_nas.ps1 -RacineNas '\\NAS\CabinetEssai'
   .\Build\connecter_essai_sms.ps1 -RacineNas '\\NAS\CabinetEssai' -UrlService 'https://essai.example.invalid'
   ```

   Le second script refuse d’écraser un profil Cabinet Cardio existant. Il vérifie l’adresse HTTPS, le compte `essai-sms`, le rôle secrétariat et la simulation. Les paramètres du poste sont conservés dans le profil Windows d’essai.
5. Ouvrir `Installer.cmd` à la racine de la version et choisir **2 – Secrétariat**, puis le partage d’essai. Suivre la [compilation Office](../INSTALLATION_MULTI_POSTES.md). Dans Excel, ouvrir le classeur **préparé** après compilation. Le modèle d’origine du dossier `ModelesSource` ne contient pas le nouveau bouton. Utiliser **PAUSE** tant que les essais applicables ne sont pas validés.

### Vérifications sans crédit

- Fiche fictive sans mobile, même si le champ Tel est rempli. Vérifier le blocage, puis l’ouverture de la fiche pour correction. Essayer un fixe dans Mobile, puis un mobile de test autorisé par le cabinet.
- Vérifier l’aperçu « SIMULATION », les horaires, le destinataire et la réponse par défaut **Non**. Annuler puis simuler. Rouvrir le bouton et vérifier la ligne de simulation.
- Modifier le mobile sur un autre poste pendant l’aperçu. Vérifier qu’aucun envoi ne peut partir avec l’ancien aperçu. Vérifier le refus pour un compte médecin seul.

## 2. Essai réel limité à un mobile du cabinet

Lorsque les essais précédents sont concluants, choisir le prestataire. Vérifier les conditions de confidentialité, les sous-traitants, la conservation et le traitement des oppositions. L’[article 3 du contrat SMS](https://contract.eu.ovhapis.com/1.0/pdf/contrat_genSms-FR.pdf) impose notamment l’identification du cabinet et l’accord exprès des destinataires. L’article 13 décrit le traitement du numéro et du contenu. Valider ces points pour l’usage envisagé avant de contacter des patients.

### Chez OVHcloud

- Ouvrir le service SMS Europe. Vérifier d’abord la possibilité d’utiliser les crédits de test. Demander un expéditeur alphanumérique identifiable dans **SMS → Expéditeurs**. Exemple possible sous réserve d’acceptation, `SECRETARIAT`. La modération peut prendre jusqu’à 48 heures ouvrées et nécessiter des justificatifs. Si ce libellé générique est refusé, choisir un nom validé désignant le cabinet, de 1 à 11 lettres ou chiffres sans accent, commençant par une lettre. Ne pas enregistrer de numéro personnel.
- Relever le nom du service `sms-…` et créer des [identifiants API Europe dédiés](https://eu.api.ovh.com/createToken/) à durée limitée. Remplacer SERVICE et EXPEDITEUR ci-dessous par les valeurs exactes. L’application utilise uniquement ces quatre autorisations.

  | Méthode | Chemin | Usage |
  |---|---|---|
  | GET | `/sms/SERVICE/senders/EXPEDITEUR` | Vérification du nom approuvé avant envoi |
  | POST | `/sms/SERVICE/jobs` | Envoi d’un SMS transactionnel |
  | GET | `/sms/SERVICE/outgoing` | Recherche du SMS par référence aléatoire |
  | GET | `/sms/SERVICE/outgoing/*` | Suivi de livraison |

- Réserver si possible un compte SMS au cabinet. Les droits de consultation donnent accès à l’historique de ce service. Conserver Application Key, Application Secret et Consumer Key dans un gestionnaire de secrets. Autoriser HTTPS sortant vers `eu.api.ovh.com` et synchroniser l’horloge du NAS. Aucun port entrant supplémentaire.

### Sur le Synology

Dans le dossier `Serveur` du projet d’essai, sous le compte administrateur propriétaire de `secrets` (droits 700, Python 3.8 ou plus récent), lancer la configuration interactive. Les saisies sont masquées.

```sh
python3 preparer_sms.py
```

Renseigner le service, les trois identifiants, le nom d’expéditeur approuvé, la dénomination courte du cabinet, la ligne fixe, puis le mobile qui recevra l’essai. Répéter les deux numéros à la demande.

- Dénomination de 1 à 22 caractères, commençant par une lettre. Lettres latines sans accent ou É é è ù à, espaces, points, tirets, apostrophes droites et &. Le modèle reste dans la limite de 160 caractères GSM 7 bits. Si la dénomination ne convient pas, faire valider une forme courte par OVHcloud.
- Ligne fixe métropolitaine à 10 chiffres, de 01 à 05 ou 09. Saisir uniquement la ligne publique du cabinet (par exemple le fixe Orange). Laisser la ligne de la Freebox hors de la configuration. Le logiciel vérifie le format et exclut les mobiles. Il ne peut pas distinguer deux lignes fixes valides. Vérifier la prévisualisation et rappeler le numéro pour contrôler qu’il aboutit bien au secrétariat.
- Mobile de réception autorisé au format +336 ou +337 suivi de huit chiffres, sans espaces. Prévoir une fiche **fictive** avec exactement ce mobile. Aucun numéro du cabinet ne sert à émettre les SMS.

Le fichier `secrets/sms.json` est privé et exclu de Git et du contexte de construction Docker. Après chaque écriture, appliquer les droits et recréer l’API. Remplacer 100 par le groupe `CABINET_GID` de l’API.

```sh
sudo chgrp 100 secrets/sms.json
sudo chmod 640 secrets/sms.json
docker compose -f compose.yaml -f compose.sms.yaml up -d --no-deps --force-recreate api
```

Contrôler le mode effectif, sans afficher de clé ni de numéro.

```sh
docker compose exec -T api python -c "from cabinet.api import notifications_environnement as config; print(config().mode)"
```

Le résultat attendu est `essai`. Une configuration illisible ou incorrecte bloque les envois. Rouvrir l’aperçu sur une autre fiche fictive et vérifier le blocage. Sur la fiche du mobile autorisé, relire la signature, le fixe et le texte puis confirmer **un seul envoi réel**. Vérifier l’expéditeur affiché, l’absence du numéro personnel, la possibilité de rappeler le fixe, le texte reçu, la consommation d’un crédit et le statut dans Excel. Une réponse incertaine exige de vérifier le suivi OVHcloud avant toute nouvelle demande.

## 3. Activation distincte après validation au cabinet

Le test ne déclenche aucune mise en production. Conserver l’essai isolé. Après validation de la [recette Windows](../RECETTE_WINDOWS.md) et sauvegarde vérifiée, déployer les sources validées sur le projet habituel en préservant ses volumes, ses chemins et ses secrets. Reconstruire son API avec `docker compose -f compose.yaml up -d --build --no-deps api` puis vérifier la simulation. Utiliser l’assistant du secrétariat pour le nouveau classeur et le compte habituel autorisé.

Configurer l’essai limité sur ce serveur avec la même procédure. Une fois la réception vérifiée, relancer `python3 preparer_sms.py` et saisir **ACTIVER REEL**. Ce choix retire la restriction au numéro de test. Réappliquer les droits et recréer l’API avec les deux fichiers Compose. Vérifier le mode `reel` et le premier aperçu avec le secrétariat. **REMPLACER** permet de saisir de nouveaux paramètres et revient au mode essai.

Pour couper les envois et revenir en simulation, recréer uniquement l’API sans le complément SMS. Les confirmations antérieures ne sont pas réutilisables après le redémarrage.

```sh
docker compose -f compose.yaml up -d --no-deps --force-recreate api
```

## Suivi et évolution

L’opération `sms.preview` associe l’aperçu à la fiche, à sa révision, au compte, au mobile, au texte, au mode et à l’expéditeur pendant cinq minutes. `sms.send` vérifie la confirmation et réserve la demande dans PostgreSQL avant de contacter le prestataire. Le double clic, la répétition de la même commande et une coupure ne provoquent aucun renvoi automatique. Les demandes en cours, incertaines, acceptées ou livrées bloquent un autre envoi sur la même fiche pendant 24 heures. En cas de doute après ce délai, contrôler aussi le suivi du prestataire.

L’historique SMS local conserve l’identifiant patient, le compte, l’heure, le mode, la référence et le statut. Il ne recopie ni le numéro ni le corps du message. Les trois dernières lignes sont affichées. Définir une durée de conservation adaptée avec le responsable du cabinet, la version d’essai ne purge pas automatiquement cet historique. Le prestataire reçoit le numéro, le message, le nom d’expéditeur, les paramètres d’acheminement et une référence aléatoire sans identifiant patient.

Le code métier est dans `cabinet/sms.py`. Le client OVHcloud est dans `cabinet/ovh_sms.py`. Pour passer à Free Pro, implémenter l’interface `Passerelle`, adapter la configuration et tester le suivi avec le nouveau prestataire. Terminer le suivi des envois OVHcloud en attente avant tout changement. Aucun basculement automatique.
