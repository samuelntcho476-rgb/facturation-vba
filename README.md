# 🧾 Système de facturation automatisée — Excel VBA

Classeurs Excel avec macros VBA développés pour **Sigma Cylinders CI**, automatisant la génération, l'enregistrement et l'archivage des factures de production et de requalification de bouteilles de gaz GPL.

*(Données anonymisées : les noms de clients, coordonnées et numéros fiscaux réels ont été remplacés par des exemples fictifs pour préserver la confidentialité)*

---

## 🎯 Objectif

Remplacer la saisie manuelle des factures par un système semi-automatisé : sélection du client, calcul automatique des montants (HT, TVA, TTC), montant en lettres, archivage structuré et export PDF en un clic.

---

## 📦 Deux classeurs

- **Facture_VBA_Production_Exemple.xlsm** — facturation de la confection de bouteilles de gaz GPL (B6, B12)
- **Facture_VBA_Requalification_Exemple.xlsm** — facturation de la requalification de bouteilles (remplacement de manche et/ou pieds)

---

## ⚙️ Fonctionnalités automatisées (VBA)

- **Auto-complétion client** : la sélection d'un client en feuille Facture va chercher automatiquement ses coordonnées (adresse, téléphone, identifiants fiscaux) dans une feuille Clients dédiée
- **Montant en toutes lettres** : conversion automatique du montant TTC en texte français (ex. *"Trois cent quarante et un millions... francs CFA"*), avec gestion complète des règles grammaticales françaises (accords, exceptions)
- **Enregistrement structuré** : chaque facture validée est automatiquement archivée ligne par ligne (numéro, date, client, description, quantités, montants) dans une feuille Enregistrements, avec une ligne de synthèse HT/TVA/TTC
- **Export PDF en un clic** : génération automatique d'un PDF nommé `N°Facture - Client.pdf`, avec nettoyage des caractères invalides dans le nom de fichier

---

## 🛠️ Stack technique

`VBA` `Excel avancé`

- `Worksheet_Change` pour la recherche automatique des données client
- Fonction récursive de conversion nombre → lettres (gestion unités, dizaines, centaines, milliers, millions, milliards)
- Manipulation de plages dynamiques et détection de dernière ligne libre pour l'archivage
- Export PDF via `ExportAsFixedFormat`

---

## 🔒 Confidentialité

Les fichiers fournis dans ce dépôt sont des **versions anonymisées** des classeurs réellement utilisés chez Sigma Cylinders CI : tous les noms de clients, adresses, téléphones et numéros fiscaux ont été remplacés par des données fictives. La structure, les formules et le code VBA sont identiques à la version de production.

---

## 💡 Ce que ce projet démontre

- Connaissance de VBA pour l'automatisation de tâches administratives répétitives
- Capacité à concevoir un outil métier complet (saisie → calcul → archivage → export) sans base de données externe
- Attention portée à la fiabilité (gestion d'erreurs, nettoyage de données) et à l'expérience utilisateur (auto-complétion, messages de confirmation)
