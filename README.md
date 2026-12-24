<p align="center">
  <img src="assets/vento-msl-hero-light.webp" alt="Vento MSL — Offline-First PWA Preview" width="100%" />
</p>

<h1 align="center">Vento MSL</h1>

<p align="center">
  <strong>Offline-First Field Distribution &amp; Must-Stock-List (MSL) Analytics PWA</strong>
</p>

<p align="center">
  <a href="https://raouadallabouch.github.io/vento-msl/"><img src="https://img.shields.io/badge/Live%20App-Vento%20MSL-16a34a?style=for-the-badge&amp;labelColor=e4e4e7" alt="Open Vento MSL" /></a>
  <img src="https://img.shields.io/badge/PWA-100%25%20Offline-f4f4f5?style=for-the-badge&amp;labelColor=e4e4e7" alt="100% Offline PWA" />
  <img src="https://img.shields.io/badge/UI-FR%20%2F%20AR%20RTL-f4f4f5?style=for-the-badge&amp;labelColor=e4e4e7" alt="Bilingual FR / AR RTL" />
  <img src="https://img.shields.io/badge/Architecture-Zero%20Backend-f4f4f5?style=for-the-badge&amp;labelColor=e4e4e7" alt="Zero Backend" />
</p>

<p align="center">
  <sub><em>Preview mockups above use synthetic demo data only.</em></sub>
</p>

---

## Overview

**Vento MSL** is an independent, offline-first Progressive Web App (PWA) built specifically for **Lesieur Cristal** field sales representatives and distributors. It converts Lesieur Cristal's multi-vendor **Must-Stock-List (MSL)** Excel tracking reports (*Suivi Plan MSL*) into a fast, responsive mobile and desktop workspace — allowing reps to track per-store SKU activation, spot **2% rebate opportunities**, and inspect the **7 MTO pillar thresholds** in seconds during store visits.

**Zero bundled data & zero backend:** The application itself ships **completely empty of data**. Each employee imports their own Excel file (`.xlsx` / `.xls`) directly on their device while offline. There is **no backend, no remote server, and no external database** receiving, processing, or saving any files or sales records — all parsing and persistence happen 100% locally in the browser via `IndexedDB`.

> [!NOTE]
> **Disclaimer**
>
> **Vento MSL** is an independent, unofficial open-source project built specifically around Lesieur Cristal's MSL tracking structure and commercial rebate rules. It is **not affiliated with, endorsed by, or sponsored by Lesieur Cristal**.
>
> - The application ships **completely empty of data** — employees import their own Excel spreadsheets locally and offline, with **no backend, server, or third party** ever receiving or storing their data.
> - All product and brand names referenced in the compatibility rules (`Lesieur Cristal`, `Cristal`, `Huilor`, `Alhorra`, `Familia`, `LEDDA`, `Taous`, `El Kef`, `El Menjel`) are trademarks of their respective owners and are used strictly for spreadsheet compatibility.

---

## Key Features

- **100% Offline-First PWA:** Installs directly to the home screen on iOS and Android via Service Worker caching and runs without an internet connection after the first visit.
- **Persistent Local Storage (`IndexedDB`):** Imported spreadsheets and the pinned vendor profile persist across app restarts and device reboots, with automatic fallback handling for large multi-vendor files.
- **Bilingual UI (French / Arabic RTL):** Full right-to-left layout support, Cairo Arabic typography, and Dark/Light themes with a radial View Transitions API animation.
- **Streamlined Workspace (Clients / Profile / Agency):**
  - Mandatory vendor picker (3-character minimum) with accent-insensitive, word-order, and phonetic fuzzy search.
  - Collapsible sidebar (docked on desktop, slide-over drawer on mobile/tablet) with segment filters (`A`, `B`, `C`, `D`), sorting, and quick status filters (*Quick Wins*, *0% Inactive*, *In Progress*, *Engaged*, *100% Validated*, *Top 20% Revenue*).
  - Profile KPI breakdown and an Agency view displaying only the active vendor's true overall rank.
- **Client Diagnostic & 2% Rebate Eligibility:**
  - Real-time evaluation of the **7 MTO pillars** and automatic 2% rebate eligibility checking (segment quota reached + at least 1 validated MTO pillar).
  - Prioritized SKU pitch recommendations ranked by peer penetration within the same store segment.
- **Export & Field Sharing:**
  - Multi-sheet Excel export filtered to the active vendor (*Summary* + *Detailed MSL Matrix*).
  - One-tap WhatsApp summary and per-client diagnostic sharing.

---

## Architecture

- **Zero-framework frontend:** Pure vanilla JavaScript, semantic HTML5, and custom CSS design tokens (no build step required).
- **Client-side Excel engine:** Local `.xlsx` / `.xls` parsing and multi-sheet generation powered by bundled SheetJS (`libs/xlsx.full.min.js`).
- **Offline persistence:** `IndexedDB` dataset storage paired with a network-first Service Worker (`sw.js`) and offline navigation fallback.

---

## Install as an Offline Mobile App

1. Open [Vento MSL](https://raouadallabouch.github.io/vento-msl/) once with an active internet connection.
2. Open the sidebar menu and tap **Install App** (or in iOS Safari: **Share → Add to Home Screen**).
3. Import your Excel tracking file (`.xlsx` / `.xls`), search for your vendor name, and select your profile.
4. Launch directly from your home screen anytime — **completely offline**.

---

## Author

Created by [Raouad Allabouch](https://raouad.com).

---

## License

This project is licensed under the [MIT License](LICENSE). The bundled SheetJS Community Edition library (`libs/xlsx.full.min.js`) remains under its original Apache-2.0 license.
