# Prévenir un patient que son dossier est disponible

**Le téléphone personnel peut rester éteint.** Le secrétariat utilise Excel. Le service du Synology transmet la demande par Internet via la Freebox à OVHcloud. OVHcloud achemine le SMS vers le mobile du patient. La seule ligne de rappel dans le texte est le **fixe public du cabinet**, par exemple la ligne Orange. Aucun envoi ne passe par la ligne téléphonique de la Freebox ou par une carte SIM. Leurs numéros ne sont jamais récupérés automatiquement.

**Cette branche démarre en simulation.** La simulation fonctionne sans abonnement, sans identifiant OVHcloud et sans achat de SMS. Pour installer la version d’essai, suivre le [guide du poste et du Synology](Serveur/SMS_OVHCLOUD.md).

## Au secrétariat

1. Vérifier que le dossier est prêt et que le patient a expressément accepté de recevoir les SMS du cabinet à ce numéro. Tenir compte de tout retrait d’accord. La confirmation dans Excel ne gère pas les préférences du patient.
2. Sur **Accueil**, cliquer sur **Envoi de SMS**, à droite de **Modifier un patient**. Rechercher la fiche et vérifier le nom, le prénom et la date de naissance.
3. Vérifier le **portable**, le **mode**, le texte et la **ligne fixe de rappel**. En cas de numéro absent ou invalide, l’envoi est bloqué. Le bouton permet d’ouvrir la fiche pour la corriger. Sauvegarder puis recommencer depuis Accueil. Seul le champ **Mobile** est utilisé.
4. Confirmer volontairement. **Non** est la réponse par défaut. Une fiche modifiée ou un aperçu de plus de cinq minutes nécessite un nouvel aperçu.

Exemple de simulation avec une ligne fictive. Le nom de l’expéditeur est soumis à l’accord d’OVHcloud.

> **SECRETARIAT**<br>
> Cabinet test - 0X XX XX XX XX<br>
> Votre dossier est disponible. Retrait au secrétariat les lundis, mardis, jeudis et vendredis de 8h30 à 12h30 uniquement.

Les horaires concernent le **retrait**. La secrétaire peut prévenir le patient à un autre moment. Le modèle est fixe et sans nom de patient, spécialité, diagnostic, pièce jointe ni lien. Utiliser un nom du cabinet identifiable et discret. La ligne de rappel est une ligne fixe française, y compris les lignes 09 de téléphonie par Internet. Les mobiles 06 ou 07 sont refusés comme coordonnées du cabinet.

## Comment contrôler un envoi

Rouvrir **Envoi de SMS** et sélectionner la même fiche. L’aperçu affiche les trois dernières demandes et interroge le prestataire pour la dernière demande en attente en mode connecté.

| Indication | Action |
|---|---|
| Simulation | Aucun SMS émis, aucun crédit consommé. |
| Essai | Un vrai SMS peut partir uniquement vers le mobile de test autorisé sur le Synology. |
| Accepté | Attendre le suivi. L’opérateur n’a pas encore confirmé la livraison. |
| Livré | L’opérateur confirme la livraison. La lecture par le patient reste inconnue. |
| Refusé ou échec | Contrôler le mobile, les crédits, l’expéditeur et le compte avant une nouvelle confirmation. |
| En cours, incertain ou coupure | Ne pas relancer. Consulter le suivi dans Excel et chez OVHcloud. Contacter le patient par une autre voie si nécessaire. |

Un envoi en cours, incertain, accepté ou livré bloque une nouvelle demande pendant **24 heures par fiche**. Cette précaution vise les doubles clics et les confirmations depuis deux postes. Le logiciel ne réessaie jamais automatiquement et ne bascule vers aucun téléphone. Il accepte pour le moment les destinataires mobiles de France métropolitaine. La validité du format ne prouve pas que le mobile appartient toujours au patient.

## Quand acheter les crédits

Terminer la simulation sous Excel et sur le NAS avant tout achat. Vérifier les conditions du fournisseur, notamment la confidentialité, l’expéditeur autorisé et le coût pour le volume prévu. Les [tarifs OVHcloud](https://www.ovhcloud.com/fr/sms/) indiquent **6 € HT pour 100 crédits**, soit **7,20 € TTC** en France au tarif consulté. Le lot est prépayé. Laisser la recharge automatique désactivée pendant l’essai. L’[article 8.2.6 du contrat](https://contract.eu.ovhapis.com/1.0/pdf/contrat_genSms-FR.pdf) indique une durée de 24 mois pour les crédits achetés.

OVHcloud annonce aussi [20 crédits de test pour les nouveaux clients](https://www.ovhcloud.com/fr/sms/prices/). Vérifier que l’offre d’essai autorise l’API et l’expéditeur choisi. Acheter les 100 crédits seulement s’ils sont nécessaires pour le premier essai réel ou après épuisement des crédits offerts. Une offre Free Pro SmarText pourra être comparée sur cette base. Son intégration demanderait un autre connecteur sur le Synology.
