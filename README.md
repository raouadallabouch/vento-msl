# Vento MSL — Pilotage Commercial & Couverture Terrain

Application web progressive (**PWA hors-ligne**) conçue pour le suivi de distribution, l'analyse MSL (*Must Stock List*) et l'accompagnement des vendeurs terrain sur mobile et ordinateur.

---

## Fonctionnalités Principales

- **100% Hors-Ligne (PWA) :** S'installe directement sur l'écran d'accueil du téléphone (Android & iOS) et fonctionne sans aucune connexion internet.
- **Sauvegarde Permanente sur l'Appareil (`IndexedDB`) :** Une fois le fichier Excel importé, les données et le profil du vendeur mémorisé restent disponibles même après fermeture de l'application ou redémarrage du téléphone.
- **Interface Bilingue (Français / العربية) :** Prise en charge complète du mode RTL (droite à gauche), typographie Cairo en arabe, et thème Sombre / Clair avec transition radiale.
- **Navigation Épurée (Clients / Profil / Agence) :**
  - Recherche rapide par nom de vendeur (à partir de 3 caractères) avec tolérance orthographique et phonétique.
  - Filtres latéraux par segment (`A`, `B`, `C`, `D`), tri et actions rapides (*Opportunités*, *Non Activés*, *En Cours*, *Bien Engagés*, *100% Validé*, *Top 20% CA*).
  - Classement global affichant uniquement le rang réel du vendeur actif.
- **Diagnostic Client & Éligibilité Remise MSL (2%) :**
  - Suivi des **7 Piliers MTO** et validation automatique de l'éligibilité remise 2% (quota atteint + au moins 1 pilier MTO validé).
  - Priorités de vente recommandées selon la pénétration des produits dans le même segment.
- **Export & Partage :**
  - Export Excel individuel multi-feuilles par vendeur (*Synthèse* + *Matrice Détaillée*).
  - Partage rapide de fiches clients et du résumé quotidien via WhatsApp.

---

## Installation sur Téléphone (Sans Internet)

1. Ouvrez le lien de l'application une première fois avec une connexion Wi-Fi / 4G.
2. Ouvrez le menu latéral et appuyez sur **« Installer l'App / تثبيت التطبيق »** (ou sur iPhone Safari : **Partager → Sur l'écran d'accueil**).
3. Importez votre fichier Excel (`.xlsx` / `.xls`), recherchez et sélectionnez votre nom de vendeur.
4. L'application reste accessible à tout moment depuis l'écran d'accueil, **même sans internet**.

---

## Confidentialité des Données

Toutes les données Excel sont lues et traitées **exclusivement en local** sur votre appareil (navigateur / téléphone). Aucune donnée commerciale ou fichier client n'est envoyé vers un serveur externe.

---

## Disclaimer / Avertissement

**Vento MSL** is an independent, unofficial open-source PWA built around Moroccan FMCG Must-Stock-List (MSL) distribution workflows (currently preconfigured for Lesieur Cristal-style MSL tracking sheets). It is **not affiliated with, endorsed by, or sponsored by Lesieur Cristal**.

- All product and brand names referenced in the compatibility rules (`Cristal`, `Huilor`, `Alhorra`, `Familia`, `LEDDA`, `Taous`, `El Kef`, `El Menjel`) are trademarks of their respective owners and are used strictly for spreadsheet compatibility.
- This repository contains **no proprietary, company, vendor, or customer data** — users import their own Excel files locally, and all processing runs 100% offline on the user's device.

*Vento MSL est un projet open-source indépendant et non officiel, non affilié à, approuvé ou sponsorisé par Lesieur Cristal. Toutes les marques citées appartiennent à leurs propriétaires respectifs et sont uniquement utilisées à des fins de compatibilité avec les fichiers de suivi Excel. Aucune donnée propriétaire ou client n'est incluse dans ce dépôt.*
