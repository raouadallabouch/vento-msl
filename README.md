<p align="center">
  <img src="assets/vento-msl-hero.webp" alt="Vento MSL — Offline PWA Preview" width="100%" />
</p>

<h1 align="center">Vento MSL</h1>

<p align="center">
  <strong>Pilotage Commercial &amp; Couverture Terrain — Offline-First PWA</strong>
</p>

<p align="center">
  <a href="https://raouadallabouch.github.io/vento-msl/"><img src="https://img.shields.io/badge/Ouvrir%20l'App-Vento%20MSL-22c55e?style=for-the-badge" alt="Ouvrir Vento MSL" /></a>
  <img src="https://img.shields.io/badge/PWA-100%25%20Hors--ligne-181818?style=for-the-badge" alt="100% Hors-ligne" />
  <img src="https://img.shields.io/badge/Langues-FR%20%2F%20AR-181818?style=for-the-badge" alt="FR / AR" />
  <img src="https://img.shields.io/badge/Backend-Z%C3%A9ro%20Serveur-181818?style=for-the-badge" alt="Zéro Serveur" />
</p>

<p align="center">
  <sub><em>Les visuels ci-dessus utilisent uniquement des données fictives de démonstration.</em></sub>
</p>

---

## À propos de Vento MSL

**Vento MSL** est une application web progressive (**PWA hors-ligne**) conçue pour les vendeurs terrain et agents de distribution FMCG. Elle transforme un fichier Excel de suivi **MSL (*Must Stock List*)** en une interface mobile et bureau rapide pour suivre la couverture de chaque boutique, repérer les opportunités de **remise 2%** et vérifier les **7 piliers MTO** en quelques secondes lors des visites terrain.

**Zéro donnée intégrée & zéro serveur :** l'application est livrée **totalement vide de données**. C'est le vendeur / l'employé lui-même qui importe son propre fichier Excel (`.xlsx` / `.xls`) directement sur son téléphone ou son ordinateur, **100% hors-ligne**. Il n'existe **aucun backend, aucun serveur distant et aucune base externe** qui reçoit, transmet ou enregistre vos fichiers ou vos données commerciales — tout est traité et mémorisé exclusivement en local dans le navigateur (`IndexedDB`).

> [!NOTE]
> **Disclaimer / Avertissement**
>
> **Vento MSL** is an independent, unofficial open-source PWA built around Moroccan FMCG Must-Stock-List (MSL) distribution workflows (currently preconfigured for Lesieur Cristal-style MSL tracking sheets). It is **not affiliated with, endorsed by, or sponsored by Lesieur Cristal**.
>
> - The application itself ships **completely empty of data** — employees import their own Excel files locally and offline, with **no backend, server, or third party** ever receiving or storing their data.
> - All product and brand names referenced in the compatibility rules (`Cristal`, `Huilor`, `Alhorra`, `Familia`, `LEDDA`, `Taous`, `El Kef`, `El Menjel`) are trademarks of their respective owners and are used strictly for spreadsheet compatibility.
>
> *Projet open-source indépendant et non officiel, non affilié à, approuvé ou sponsorisé par Lesieur Cristal. Toutes les marques citées appartiennent à leurs propriétaires respectifs et sont uniquement utilisées à des fins de compatibilité avec les fichiers de suivi Excel.*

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

1. Ouvrez [Vento MSL](https://raouadallabouch.github.io/vento-msl/) une première fois avec une connexion Wi-Fi / 4G.
2. Ouvrez le menu latéral et appuyez sur **« Installer l'App / تثبيت التطبيق »** (ou sur iPhone Safari : **Partager → Sur l'écran d'accueil**).
3. Importez votre fichier Excel (`.xlsx` / `.xls`), recherchez et sélectionnez votre nom de vendeur.
4. L'application reste accessible à tout moment depuis l'écran d'accueil, **même sans internet**.
