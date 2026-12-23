# Vento MSL — Pilotage Commercial & Couverture Terrain

Application web progressive (**PWA hors-ligne**) conçue pour le suivi de distribution, l'analyse MSL (*Must Stock List*) et l'accompagnement des vendeurs terrain sur mobile et ordinateur.

---

## ✨ Fonctionnalités Principales

- **100% Hors-Ligne (PWA) :** S'installe directement sur l'écran d'accueil du téléphone (Android & iOS) et fonctionne sans aucune connexion internet.
- **Sauvegarde Permanente sur l'Appareil (`IndexedDB`) :** Une fois le fichier Excel importé, les données et le profil du vendeur (`⭐`) restent mémorisés même après fermeture de l'application ou redémarrage du téléphone.
- **Interface Bilingue (Français / العربية) :** Prise en charge complète du mode RTL (droite à gauche) et du thème Sombre / Clair.
- **Filtrage Intelligent & Priorités Terrain :**
  - Isolation instantanée par vendeur et par segment (`A`, `B`, `C`, `D`).
  - Filtres rapides : *Opportunités Rapides (≤ 3 SKUs restants)*, *Non Activés (0%)*, *En Cours*, *100% Validé*, *Top 20% CA*.
- **Diagnostic Client & Éligibilité Remise MSL (2%) :**
  - Suivi en temps réel des **7 Piliers Incontournables** et vérification automatique des seuils minimums de commande (**MTO**).
  - Argumentaire de vente personnalisé basé sur les références les plus commandées par les magasins du même segment.
- **Export & Partage :**
  - Export Excel individuel multi-feuilles par vendeur (*Synthèse* + *Matrice Détaillée*).
  - Partage rapide de fiches clients et du résumé quotidien via WhatsApp.

---

## 📱 Installation sur Téléphone (Sans Internet)

1. Ouvrez le lien de l'application une première fois avec une connexion Wi-Fi / 4G.
2. Appuyez sur **« Installer l'App / تثبيت التطبيق »** dans la barre supérieure (ou sur iPhone Safari : **Partager ⬆️ → Sur l'écran d'accueil**).
3. Importez votre fichier Excel (`.xlsx` / `.xls`), sélectionnez votre nom de vendeur et cliquez sur l'étoile **`⭐ Mémoriser mon profil`**.
4. L'application est désormais disponible à tout moment depuis l'écran d'accueil de votre téléphone, **même sans internet**.

---

## 🔒 Confidentialité des Données

Toutes les données Excel sont lues et traitées **exclusivement en local** sur votre appareil (navigateur / téléphone). Aucune donnée commerciale ou fichier client n'est envoyé vers un serveur externe.

---

## Disclaimer / Avertissement

**Vento MSL** is an independent, unofficial open-source PWA built around Moroccan FMCG Must-Stock-List (MSL) distribution workflows (currently preconfigured for Lesieur Cristal-style MSL tracking sheets). It is **not affiliated with, endorsed by, or sponsored by Lesieur Cristal**.

- All product and brand names referenced in the compatibility rules (`Cristal`, `Huilor`, `Alhorra`, `Familia`, `LEDDA`, `Taous`, `El Kef`, `El Menjel`) are trademarks of their respective owners and are used strictly for spreadsheet compatibility.
- This repository contains **no proprietary, company, vendor, or customer data** — users import their own Excel files locally, and all processing runs 100% offline on the user's device.

*Vento MSL est un projet open-source indépendant et non officiel, non affilié à, approuvé ou sponsorisé par Lesieur Cristal. Toutes les marques citées appartiennent à leurs propriétaires respectifs et sont uniquement utilisées à des fins de compatibilité avec les fichiers de suivi Excel. Aucune donnée propriétaire ou client n'est incluse dans ce dépôt.*
