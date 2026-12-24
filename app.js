/**
 * VENTO MSL - Core Application Logic
 * Architecture: Zero-dependency, offline-ready, cardless minimalist UI
 * Features: Bilingual (FR/AR) with RTL, interactive feature explanations,
 *           auto-vendor isolation, peer recommendation pitch & multi-sheet Excel export.
 */

(function () {
  'use strict';

  // =========================================================================
  // BILINGUAL TRANSLATIONS & FEATURE EXPLANATIONS
  // =========================================================================
  const i18n = {
    fr: {
      appSubtitle: 'Pilotage Commercial & Couverture Terrain',
      btnInstallApp: "Installer l'App",
      btnImport: 'Importer Excel',
      btnExport: 'Exporter Excel',
      dropTitle: 'Glissez votre fichier de Suivi Excel ici',
      dropSubtitle: 'Formats acceptés : .xlsx, .xls (Fichier volumineux multi-vendeurs ou individuel)',
      btnSelectFile: 'Sélectionner le fichier Excel (.xlsx)',
      vendorLabel: 'Vendeur :',
      pinProfile: 'Mémoriser mon profil',
      pinnedProfile: 'Profil par défaut (Mémorisé)',
      tabClients: 'Clients & Ventes',
      tabLeaderboard: 'Classement Agence',
      navClientsShort: 'Clients',
      navProfileShort: 'Profil',
      navAgencyShort: 'Agence',
      sidebarNavSection: 'Navigation',
      sidebarFiltersSection: 'Filtres Clients',
      btnResetShort: 'Réinitialiser',
      profileSegTitle: 'Répartition par Segment',
      vendorPickerMinChars: 'Tapez au moins 3 lettres pour rechercher votre nom',
      kpiRevenue: "Chiffre d'Affaires",
      kpiAvgBasket: 'Panier moyen :',
      kpiMslRate: "Taux d'Activation MSL",
      kpiClients: 'Portefeuille Clients',
      kpiActive: 'actifs',
      kpiDormant: 'dormants (0 DH)',
      kpiOpportunities: 'Opportunités Remise (2%)',
      kpiNear100: '≤ 3 pour 2% Remise',
      kpiReached100: 'Remise 2% Validée',
      filterSegment: 'Segment :',
      all: 'Tous',
      filterSort: 'Trier :',
      sortCADesc: 'CA TTC (Plus élevé)',
      sortCAAsc: 'CA TTC (Moins élevé)',
      sortActDesc: 'Taux Activation % (Décroissant)',
      sortActAsc: 'Taux Activation % (Croissant)',
      sortRemAsc: 'SKUs restants (Proches 100%)',
      sortNomAsc: 'Nom Client (A - Z)',
      smartFilterLabel: 'Actions rapides :',
      chipQuickWins: 'Opportunités (≤3)',
      chipZero: 'Non Activés (0%)',
      chipMid: 'En Cours (1% - 50%)',
      chipHigh: 'Bien Engagés (>50%)',
      chipFull: '100% Validé',
      chipTopCA: 'Top 20% CA',
      showing: 'Affichage de',
      clientsOf: 'client(s) sur',
      btnPrint: 'Imprimer / PDF',
      btnCopyWhatsApp: 'Résumé WhatsApp',
      thCode: 'Code',
      thClient: 'Boutique / Client',
      thSegment: 'Segment',
      thCA: 'CA TTC',
      thActivation: 'Activation MSL',
      thRemaining: 'SKUs Restants',
      thDiagnostic: 'Diagnostic',
      noResultsTitle: 'Aucun client trouvé',
      noResultsDesc: 'Essayez de modifier votre recherche ou de réinitialiser les filtres.',
      btnReset: 'Réinitialiser les filtres',
      btnPrev: 'Précédent',
      btnNext: 'Suivant',
      leaderboardTitle: "Classement des Vendeurs de l'Agence",
      leaderboardDesc: "Comparatif de performance globale du chiffre d'affaires et de taux MSL.",
      modalVendor: 'Vendeur :',
      modalCA: 'CA TTC :',
      modalActivation: 'Quota MSL',
      modalRemaining: 'Restants (Remise 2%)',
      modalPillarsTitle: 'Les 7 Piliers MTO (Remise 2%)',
      modalPitchTitle: 'Priorités à proposer',
      modalPitchTag: 'Priorités',
      modalOrderedSkus: 'Commandés',
      modalMissingSkus: 'Non détenus',
      modalSkuSearchPlaceholder: 'Rechercher un article...',
      modalNoSkuFound: 'Aucun article trouvé',
      modalBtnWhatsApp: 'Partager WhatsApp',
      modalBtnClose: 'Fermer',
      searchPlaceholder: 'Rechercher par nom de boutique ou code client...',
      vendorSearchPlaceholder: 'Tapez au moins 3 lettres...',
      noVendorFound: 'Aucun vendeur trouvé',
      vendorPickerTitle: 'Trouvez votre nom',
      vendorPickerSubtitle: 'Tapez au moins 3 lettres de votre nom puis cliquez dessus.',
      sidebarVendorSection: 'Profil Vendeur',
      btnChangeVendor: 'Changer de vendeur',
      sidebarDataSection: 'Données & Export',
      sidebarPrefsSection: 'Préférences',
      themeDark: 'Mode Sombre',
      themeLight: 'Mode Clair',
      loadingApp: 'Chargement...',
      loadingFile: 'Analyse du fichier Excel...',
    },
    ar: {
      appSubtitle: 'التتبع التجاري وتغطية نقاط البيع',
      btnInstallApp: 'تثبيت التطبيق',
      btnImport: 'تحميل ملف إكسيل',
      btnExport: 'تصدير إكسيل',
      dropTitle: 'ضع ملف الإكسيل هنا مباشرة',
      dropSubtitle: 'الصيغ المقبولة: .xlsx أو .xls (ملف شامل لجميع البائعين أو فردي)',
      btnSelectFile: 'اختيار ملف إكسيل (.xlsx)',
      vendorLabel: 'البائع :',
      pinProfile: 'حفظ كحسابي الافتراضي',
      pinnedProfile: 'حسابي الافتراضي (محفوظ)',
      tabClients: 'الزبناء والمبيعات',
      tabLeaderboard: 'ترتيب الوكالة',
      navClientsShort: 'الزبناء',
      navProfileShort: 'حسابي',
      navAgencyShort: 'الوكالة',
      sidebarNavSection: 'القائمة',
      sidebarFiltersSection: 'تصفية الزبناء',
      btnResetShort: 'إعادة ضبط',
      profileSegTitle: 'التوزيع حسب الصنف',
      vendorPickerMinChars: 'اكتب 3 أحرف على الأقل للبحث عن اسمك',
      kpiRevenue: 'المبيعات الكلية (CA)',
      kpiAvgBasket: 'متوسط السلة :',
      kpiMslRate: 'نسبة التفعيل الإلزامي (MSL)',
      kpiClients: 'محفظة المحلات',
      kpiActive: 'محل نشط',
      kpiDormant: 'راكد (0 درهم)',
      kpiOpportunities: 'فرص تأهيل الخصم (2%)',
      kpiNear100: '≤ 3 لخصم 2%',
      kpiReached100: 'مؤهل لخصم 2%',
      filterSegment: 'الصنف :',
      all: 'الكل',
      filterSort: 'ترتيب :',
      sortCADesc: 'المبيعات (الأعلى أولاً)',
      sortCAAsc: 'المبيعات (الأقل أولاً)',
      sortActDesc: 'نسبة التفعيل % (تنازلي)',
      sortActAsc: 'نسبة التفعيل % (تصاعدي)',
      sortRemAsc: 'المتبقي (الأقرب للهدف)',
      sortNomAsc: 'اسم المحل (أ - ي)',
      smartFilterLabel: 'تصفية سريعة :',
      chipQuickWins: 'فرص سريعة (≤3)',
      chipZero: 'غير مفعّلة (0%)',
      chipMid: 'قيد التفعيل (1% - 50%)',
      chipHigh: 'متقدمة (>50%)',
      chipFull: 'تم تحقيق 100%',
      chipTopCA: 'أعلى 20% مبيعات',
      showing: 'عرض',
      clientsOf: 'محل من أصل',
      btnPrint: 'طباعة / PDF',
      btnCopyWhatsApp: 'ملخص واتساب',
      thCode: 'الرمز',
      thClient: 'اسم المحل / الزبون',
      thSegment: 'الصنف',
      thCA: 'المبيعات (درهم)',
      thActivation: 'تفعيل MSL',
      thRemaining: 'المنتجات المتبقية',
      thDiagnostic: 'التشخيص',
      noResultsTitle: 'لم يتم العثور على أي محل',
      noResultsDesc: 'يرجى تغيير عبارة البحث أو إعادة ضبط التصفية.',
      btnReset: 'إعادة ضبط التصفية',
      btnPrev: 'السابق',
      btnNext: 'التالي',
      leaderboardTitle: 'ترتيب بائعي الوكالة',
      leaderboardDesc: 'مقارنة الأداء الشامل في المبيعات ونسبة تفعيل المنتجات الإلزامية.',
      modalVendor: 'البائع :',
      modalCA: 'المبيعات :',
      modalActivation: 'كوتا التفعيل (MSL)',
      modalRemaining: 'المتبقي (خصم 2%)',
      modalPillarsTitle: 'الأركان الـ 7 الأساسية (MTO)',
      modalPitchTitle: 'أولويات البيع المقترحة',
      modalPitchTag: 'أولويات',
      modalOrderedSkus: 'المشتراة',
      modalMissingSkus: 'غير المشتراة',
      modalSkuSearchPlaceholder: 'ابحث عن منتج...',
      modalNoSkuFound: 'لم يتم العثور على أي مادة',
      modalBtnWhatsApp: 'مشاركة واتساب',
      modalBtnClose: 'إغلاق',
      searchPlaceholder: 'ابحث باسم المحل أو رمز الزبون...',
      vendorSearchPlaceholder: 'اكتب 3 أحرف على الأقل...',
      noVendorFound: 'لم يتم العثور على أي بائع',
      vendorPickerTitle: 'ابحث عن اسمك',
      vendorPickerSubtitle: 'اكتب 3 أحرف على الأقل من اسمك ثم اضغط عليه.',
      sidebarVendorSection: 'حساب البائع',
      btnChangeVendor: 'تغيير البائع',
      sidebarDataSection: 'البيانات والتصدير',
      sidebarPrefsSection: 'الإعدادات',
      themeDark: 'الوضع الداكن',
      themeLight: 'الوضع الفاتح',
      loadingApp: 'جاري التحميل...',
      loadingFile: 'جاري قراءة ملف الإكسيل...',
    },
  };

  const featureExplanations = {
    ca_ttc: {
      fr: {
        title: "Chiffre d'Affaires Réalisé",
        html: () => `
          <p class="pop-lead">Montant total <strong>TTC</strong> généré sur votre tournée pour la période en cours.</p>
          <div class="pop-note">Le <strong>panier moyen</strong> correspond au CA total divisé par le nombre de magasins actifs.</div>
        `,
      },
      ar: {
        title: 'رقم المعاملات المحقق',
        html: () => `
          <p class="pop-lead">المجموع الكلي لمبيعات محلاتك بالدرهم <strong>(شامل للضريبة)</strong> خلال الفترة الحالية.</p>
          <div class="pop-note"><strong>متوسط السلة</strong> يساوي إجمالي المبيعات مقسوماً على عدد المحلات النشطة.</div>
        `,
      },
    },
    msl_rate: {
      fr: {
        title: "Taux d'Activation MSL",
        html: () => `
          <p class="pop-lead">Pourcentage des références obligatoires (<strong>Must Stock List</strong>) achetées par vos clients par rapport à l'objectif total.</p>
          <div class="pop-note pop-note-success">Plus ce taux est élevé, plus la qualité de distribution et votre prime augmentent.</div>
        `,
      },
      ar: {
        title: 'نسبة التفعيل الإلزامي MSL',
        html: () => `
          <p class="pop-lead">نسبة المنتجات الإلزامية التي اشترتها المحلات مقارنة بالهدف المحدد في الجولة.</p>
          <div class="pop-note pop-note-success">كلما ارتفعت هذه النسبة، تحسّنت جودة التوزيع وزادت قيمة المكافأة.</div>
        `,
      },
    },
    portfolio: {
      fr: {
        title: 'Portefeuille Clients',
        html: () => `
          <p class="pop-lead">Nombre total de boutiques rattachées à votre secteur :</p>
          <ul class="pop-bullets">
            <li><strong>Actifs :</strong> clients ayant passé commande sur la période.</li>
            <li><strong>Dormants (0 DH) :</strong> boutiques sans achat, à relancer en priorité.</li>
          </ul>
        `,
      },
      ar: {
        title: 'محفظة الزبناء',
        html: () => `
          <p class="pop-lead">إجمالي المحلات المسجّلة في جولتك التجارية:</p>
          <ul class="pop-bullets">
            <li><strong>المحلات النشطة:</strong> اشترت منتجاً واحداً على الأقل خلال الفترة.</li>
            <li><strong>المحلات الراكدة (0 درهم):</strong> لم تطلب بعد وتحتاج زيارة وتنشيطاً.</li>
          </ul>
        `,
      },
    },
    quick_wins: {
      fr: {
        title: 'Opportunités Remise MSL — 2%',
        html: () => `
          <p class="pop-lead">Magasins très proches de débloquer la <strong>Remise de 2%</strong> : il ne leur manque que <strong>1 à 3 articles</strong> pour atteindre leur quota, ou <strong>au moins 1 pilier MTO</strong> alors que le quota est déjà atteint.</p>
          <div class="pop-note pop-note-success"><strong>Priorité absolue de visite :</strong> un petit complément de commande suffit pour activer la remise sur toute la facture mensuelle.</div>
        `,
      },
      ar: {
        title: 'فرص تأهيل المحلات لخصم 2%',
        html: () => `
          <p class="pop-lead">محلات قريبة جداً من الاستفادة من <strong>خصم 2%</strong>: ينقصها <strong>1 إلى 3 منتجات فقط</strong> لإكمال الكوتا، أو حققت الكوتا وينقصها <strong>ركن MTO واحد على الأقل</strong>.</p>
          <div class="pop-note pop-note-success"><strong>أولوية قصوى للزيارة:</strong> إضافة بسيطة تكفي لتفعيل الخصم على كامل فاتورة الشهر.</div>
        `,
      },
    },
    segments: {
      fr: {
        title: 'Segments et Quotas MSL',
        html: () => `
          <p class="pop-lead">Chaque boutique est classée par taille commerciale (<strong>A, B, C, D</strong>), ce qui détermine son objectif MSL dans votre fichier de suivi :</p>
          <ul class="pop-bullets">
            <li><strong>Segment A & B :</strong> grands et moyens points de vente à quota élevé.</li>
            <li><strong>Segment C & D :</strong> commerces de proximité à quota adapté.</li>
          </ul>
          <div class="pop-note">Le quota exact de chaque client est lu automatiquement depuis votre fichier Excel.</div>
        `,
      },
      ar: {
        title: 'أصناف المحلات وأهداف الكوتا',
        html: () => `
          <p class="pop-lead">يُصنّف كل محل حسب حجمه التجاري (<strong>A, B, C, D</strong>)، وهو ما يحدد هدف الكوتا الإلزامية في ملف التتبع:</p>
          <ul class="pop-bullets">
            <li><strong>الصنفان A و B:</strong> المحلات الكبرى والمتوسطة ذات الكوتا المرتفعة.</li>
            <li><strong>الصنفان C و D:</strong> محلات القرب ذات الكوتا المناسبة لحجمها.</li>
          </ul>
          <div class="pop-note">يُقرأ هدف الكوتا الدقيق لكل محل تلقائياً من ملف الإكسيل.</div>
        `,
      },
    },
    diagnostic: {
      fr: {
        title: 'Diagnostic & Argumentaire',
        html: () => `
          <p class="pop-lead">Ouvre la fiche complète du client pour préparer votre visite :</p>
          <ul class="pop-bullets">
            <li>Vérification des <strong>7 piliers MTO</strong> (Remise 2%).</li>
            <li>Top produits manquants les plus vendus dans le même segment.</li>
          </ul>
        `,
      },
      ar: {
        title: 'تشخيص المحل وفرص البيع',
        html: () => `
          <p class="pop-lead">يفتح البطاقة الكاملة للمحل لمساعدتك أثناء الزيارة:</p>
          <ul class="pop-bullets">
            <li>التحقق من حالة <strong>الأركان الـ 7 وشرط MTO</strong> لخصم 2%.</li>
            <li>أهم المنتجات الناقصة والأكثر طلباً لدى محلات نفس الصنف.</li>
          </ul>
        `,
      },
    },
    leaderboard: {
      fr: {
        title: 'Votre Rang dans le Classement',
        html: () => `
          <p class="pop-lead">Affiche uniquement <strong>votre position réelle</strong> parmi l'ensemble des vendeurs présents dans le fichier, classés par <strong>Chiffre d'Affaires (CA TTC)</strong>.</p>
          <ul class="pop-bullets">
            <li><strong>Rang :</strong> votre classement global sur le total des vendeurs.</li>
            <li><strong>CA TTC & MSL :</strong> vos indicateurs cumulés sur la tournée.</li>
          </ul>
        `,
      },
      ar: {
        title: 'رتبتك في الترتيب العام',
        html: () => `
          <p class="pop-lead">يعرض <strong>ترتيبك الحقيقي</strong> فقط بين جميع البائعين الموجودين في الملف حسب إجمالي <strong>المبيعات (CA TTC)</strong>.</p>
          <ul class="pop-bullets">
            <li><strong>الرتبة:</strong> موقعك الفعلي من أصل مجموع البائعين.</li>
            <li><strong>المبيعات و MSL:</strong> ملخص أدائك الشامل في الجولة.</li>
          </ul>
        `,
      },
    },
    modal_msl_score: {
      fr: {
        title: 'Quota MSL vs Total Commandé',
        html: (ctx) => {
          if (ctx) {
            return `
              <p class="pop-lead">Le catalogue global compte <strong>${ctx.totalCatalog} articles</strong>. Pour ce magasin (<strong>Segment ${ctx.segment}</strong>), le quota obligatoire est de <strong>${ctx.target} articles MSL</strong>.</p>
              <ul class="pop-bullets">
                <li><strong>${ctx.totalBought} commandés au total</strong> dans le catalogue.</li>
                <li><strong>${ctx.mslAct} comptabilisés</strong> dans le quota MSL (<strong>${ctx.taux}%</strong>).</li>
                <li><strong>${ctx.extraBought} hors quota :</strong> augmentent le CA sans compter dans les ${ctx.target} MSL.</li>
              </ul>
              <div class="pop-note pop-note-success">Il reste <strong>${ctx.mslRem} référence(s) obligatoire(s)</strong> pour atteindre 100%.</div>
            `;
          }
          return `
            <p class="pop-lead">Le total commandé peut dépasser le score MSL car le catalogue contient à la fois des articles <strong>obligatoires (MSL)</strong> et des articles <strong>additionnels hors quota</strong>.</p>
            <div class="pop-note">Seuls les articles du quota obligatoire font progresser le pourcentage MSL vers 100%.</div>
          `;
        },
      },
      ar: {
        title: 'الفرق بين كوتا MSL وإجمالي المشتريات',
        html: (ctx) => {
          if (ctx) {
            return `
              <p class="pop-lead">يضم الكتالوج العام <strong>${ctx.totalCatalog} منتجاً</strong>، والكوتا الإلزامية لهذا المحل (<strong>الصنف ${ctx.segment}</strong>) هي <strong>${ctx.target} منتجاً</strong>.</p>
              <ul class="pop-bullets">
                <li><strong>إجمالي المشتريات:</strong> ${ctx.totalBought} منتجاً من الكتالوج.</li>
                <li><strong>داخل كوتا MSL:</strong> ${ctx.mslAct} منتجاً محتسباً (${ctx.taux}%).</li>
                <li><strong>خارج الكوتا:</strong> ${ctx.extraBought} منتجاً تزيد المبيعات لكنها لا تُحتسب في الكوتا.</li>
              </ul>
              <div class="pop-note pop-note-success">المتبقي للوصول إلى 100%: <strong>${ctx.mslRem} منتجاً إلزامياً</strong>.</div>
            `;
          }
          return `
            <p class="pop-lead">قد يختلف عدد المنتجات المشتراة عن كوتا MSL لأن الكتالوج يضم مواداً <strong>إلزامية (MSL)</strong> ومواداً <strong>إضافية خارج الكوتا</strong>.</p>
            <div class="pop-note">فقط المواد الإلزامية هي التي ترفع نسبة التفعيل نحو 100%.</div>
          `;
        },
      },
    },
    pillars_eligibility: {
      fr: {
        title: 'Les 7 Piliers MTO — Remise MSL 2%',
        html: () => `
          <p class="pop-lead">Pour débloquer la <strong>Remise MSL de 2%</strong> sur sa facture mensuelle, le magasin doit atteindre son quota <strong>ET</strong> valider <strong>au moins 1 des 7 piliers</strong> au seuil minimum (<strong>MTO</strong>) du même calibre :</p>
          <ol class="pop-list">
            <li>
              <span class="pop-num">1</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">Huiles de Table (HT)</span><span class="pop-badge">≥ 6 L</span></div>
                <div class="pop-item-sub">Même calibre obligatoire</div>
                <div class="pop-item-warn">Exemple : 5 L ne suffit pas pour valider ce pilier.</div>
              </div>
            </li>
            <li>
              <span class="pop-num">2</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">Huile d'Olive (HO)</span><span class="pop-badge">≥ 3 L</span></div>
                <div class="pop-item-sub">Même calibre</div>
              </div>
            </li>
            <li>
              <span class="pop-num">3</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">Familia</span><span class="pop-badge">≥ 1 Kg</span></div>
                <div class="pop-item-sub">Même calibre</div>
              </div>
            </li>
            <li>
              <span class="pop-num">4</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">LEDDA</span><span class="pop-badge">≥ 1 Kg</span></div>
                <div class="pop-item-sub">Même calibre</div>
              </div>
            </li>
            <li>
              <span class="pop-num">5</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">Taous</span><span class="pop-badge">≥ 900 g</span></div>
                <div class="pop-item-sub">Même calibre et même parfum</div>
              </div>
            </li>
            <li>
              <span class="pop-num">6</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">El Ekef</span><span class="pop-badge">≥ 2,7 Kg</span></div>
                <div class="pop-item-sub">Même calibre et même parfum</div>
              </div>
            </li>
            <li>
              <span class="pop-num">7</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">El Menjel</span><span class="pop-badge">≥ 2,7 Kg</span></div>
                <div class="pop-item-sub">Même calibre</div>
              </div>
            </li>
          </ol>
          <div class="pop-note pop-note-success"><strong>Quota segment + au moins 1 pilier MTO</strong> = <strong>2% de remise</strong> sur tout le CA mensuel du client.</div>
        `,
      },
      ar: {
        title: 'الأركان الـ 7 الأساسية وشرط MTO — خصم 2%',
        html: () => `
          <p class="pop-lead">للاستفادة من <strong>خصم MSL بنسبة 2%</strong> على كامل الفاتورة الشهرية، يجب تحقيق كوتا الصنف <strong>مع</strong> تفعيل <strong>ركن واحد على الأقل من الأركان الـ 7</strong> وفق الحد الأدنى الرسمي (<strong>MTO</strong>) من نفس الصنف:</p>
          <ol class="pop-list">
            <li>
              <span class="pop-num">1</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">زيوت المائدة (HT)</span><span class="pop-badge">≥ 6 لتر</span></div>
                <div class="pop-item-sub">من نفس الصنف</div>
                <div class="pop-item-warn">مثال: شراء 5 لتر فقط لا يُحتسب ولا يؤهّل هذا الركن.</div>
              </div>
            </li>
            <li>
              <span class="pop-num">2</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">زيت الزيتون (HO)</span><span class="pop-badge">≥ 3 لتر</span></div>
                <div class="pop-item-sub">من نفس الصنف</div>
              </div>
            </li>
            <li>
              <span class="pop-num">3</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">فاميليا (Familia)</span><span class="pop-badge">≥ 1 كغ</span></div>
                <div class="pop-item-sub">من نفس الصنف</div>
              </div>
            </li>
            <li>
              <span class="pop-num">4</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">اللذة (LEDDA)</span><span class="pop-badge">≥ 1 كغ</span></div>
                <div class="pop-item-sub">من نفس الصنف</div>
              </div>
            </li>
            <li>
              <span class="pop-num">5</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">طاووس (Taous)</span><span class="pop-badge">≥ 900 غ</span></div>
                <div class="pop-item-sub">من نفس الصنف والعبير</div>
              </div>
            </li>
            <li>
              <span class="pop-num">6</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">الكف (El Ekef)</span><span class="pop-badge">≥ 2.7 كغ</span></div>
                <div class="pop-item-sub">من نفس الصنف والعبير</div>
              </div>
            </li>
            <li>
              <span class="pop-num">7</span>
              <div class="pop-item-body">
                <div class="pop-item-head"><span class="pop-item-title">المنجل (El Menjel)</span><span class="pop-badge">≥ 2.7 كغ</span></div>
                <div class="pop-item-sub">من نفس الصنف</div>
              </div>
            </li>
          </ol>
          <div class="pop-note pop-note-success">تحقيق <strong>كوتا الصنف + ركن واحد على الأقل من MTO</strong> يمنح البقال <strong>خصم 2%</strong> — أقوى حجة تفاوضية للبائع.</div>
        `,
      },
    },
    modal_remaining_score: {
      fr: {
        title: 'Références Restantes — Remise 2%',
        html: (ctx) => `
          <p class="pop-lead">${ctx ? `Il manque encore <strong>${ctx.mslRem} article(s) MSL</strong> à ce magasin pour valider 100% de son quota.` : "Nombre d'articles prioritaires (MSL) restant à commander pour valider 100% du quota."}</p>
          <div class="pop-note pop-note-success">Une fois à 0 restant (avec au moins 1 pilier MTO validé), le client débloque sa <strong>Remise de 2%</strong> sur le mois.</div>
        `,
      },
      ar: {
        title: 'المواد المتبقية لخصم 2%',
        html: (ctx) => `
          <p class="pop-lead">${ctx ? `ينقص هذا المحل <strong>${ctx.mslRem} منتجاً إلزامياً</strong> لإكمال 100% من الكوتا المطلوبة.` : 'عدد المواد الاستراتيجية المتبقية للمحل لتحقيق 100% من الكوتا المطلوبة.'}</p>
          <div class="pop-note pop-note-success">عند الوصول إلى 0 متبقٍ (مع تفعيل ركن MTO واحد على الأقل)، يستفيد البقال من <strong>خصم 2%</strong> على مجموع مشترياته الشهرية.</div>
        `,
      },
    },
    modal_bought_skus: {
      fr: {
        title: 'Articles Commandés (Tonnage Kg)',
        html: (ctx) => `
          <p class="pop-lead">Liste complète des articles achetés par ce magasin avec les volumes livrés en <strong>Kg</strong> :</p>
          ${ctx ? `
          <ul class="pop-bullets">
            <li><strong>${ctx.mslAct} articles</strong> valident directement le quota MSL.</li>
            <li><strong>${ctx.extraBought} articles additionnels</strong> apportent du volume hors quota.</li>
          </ul>` : ''}
        `,
      },
      ar: {
        title: 'المنتجات المشتراة (الحجم بالكيلوغرام)',
        html: (ctx) => `
          <p class="pop-lead">جميع المواد التي اشتراها هذا المحل من الكتالوج مع الكميات المباعة بالكيلوغرام (<strong>Tonnage</strong>):</p>
          ${ctx ? `
          <ul class="pop-bullets">
            <li><strong>${ctx.mslAct} مادة</strong> محتسبة مباشرة ضمن كوتا MSL.</li>
            <li><strong>${ctx.extraBought} مادة إضافية</strong> خارج الكوتا ترفع المبيعات الإجمالية.</li>
          </ul>` : ''}
        `,
      },
    },
    modal_missing_skus: {
      fr: {
        title: 'Articles Non Détenus au Catalogue',
        html: (ctx) => `
          <p class="pop-lead">${ctx ? `<strong>${ctx.totalMissing} articles</strong> du catalogue (${ctx.totalCatalog} au total) n'ont pas encore été commandés par ce client :` : "Articles du catalogue qui n'ont pas encore été commandés par ce client :"}</p>
          ${ctx ? `
          <ul class="pop-bullets">
            <li><strong>${ctx.mslRem} obligatoires</strong> pour atteindre les 100% MSL.</li>
            <li><strong>${ctx.optionalMissing} optionnels</strong> (ventes complémentaires).</li>
          </ul>` : ''}
        `,
      },
      ar: {
        title: 'المنتجات غير المشتراة من الكتالوج',
        html: (ctx) => `
          <p class="pop-lead">${ctx ? `<strong>${ctx.totalMissing} منتجاً</strong> من أصل ${ctx.totalCatalog} في الكتالوج لم يشترها هذا المحل بعد:` : 'المنتجات المتوفرة في الكتالوج والتي لم يشترها هذا المحل بعد:'}</p>
          ${ctx ? `
          <ul class="pop-bullets">
            <li><strong>${ctx.mslRem} مادة إلزامية</strong> لإكمال هدف الـ 100%.</li>
            <li><strong>${ctx.optionalMissing} مادة اختيارية</strong> لزيادة المبيعات.</li>
          </ul>` : ''}
        `,
      },
    },
    modal_pitch: {
      fr: {
        title: 'Articles Recommandés en Priorité',
        html: () => `
          <p class="pop-lead">Sélection automatique des meilleures références à proposer en premier :</p>
          <ul class="pop-bullets">
            <li><strong>Piliers MTO manquants</strong> placés en tête si aucun pilier MTO n'est encore validé pour la Remise 2%.</li>
            <li><strong>Meilleures ventes des confrères</strong> du même segment pour conclure plus vite.</li>
          </ul>
        `,
      },
      ar: {
        title: 'أولويات البيع المقترحة',
        html: () => `
          <p class="pop-lead">اختيار تلقائي لأفضل المنتجات التي يُنصح باقتراحها أولاً:</p>
          <ul class="pop-bullets">
            <li>تقديم <strong>أركان MTO الناقصة</strong> أولاً إذا لم يتم تفعيل أي ركن بعد لتأهيل خصم 2%.</li>
            <li>ترتيب حسب <strong>الأكثر طلباً لدى محلات نفس الصنف</strong> لتسهيل الإقناع.</li>
          </ul>
        `,
      },
    },
  };

  // =========================================================================
  // APPLICATION STATE
  // =========================================================================
  const state = {
    records: [],
    allSkus: [],
    fileName: '',
    vendors: [],
    vendorStats: new Map(),
    activeVendor: null,
    vendorSearchQuery: '',
    vendorPickerMandatory: false,
    pinnedVendor: localStorage.getItem('vento_pinned_vendor') || null,
    activeTab: 'clients',
    theme: localStorage.getItem('vento_theme') || 'dark',
    lang: localStorage.getItem('vento_lang') || 'ar',

    // Client tab filters
    searchQuery: '',
    segmentFilter: 'ALL',
    smartFilter: 'ALL',
    sortKey: 'ca_desc',
    currentPage: 1,
    pageSize: 35,

    // Modal SKU state
    modalSkuTab: 'ordered',
    modalSkuSearchQuery: '',

    selectedClientForModal: null,
    activePopover: null,
  };

  // =========================================================================
  // DOM ELEMENT REFERENCES
  // =========================================================================
  const dom = {
    appLoader: document.getElementById('appLoader'),
    loaderMessage: document.getElementById('loaderMessage'),

    btnToggleSidebar: document.getElementById('btnToggleSidebar'),
    btnCloseSidebar: document.getElementById('btnCloseSidebar'),
    appSidebar: document.getElementById('appSidebar'),
    sidebarBackdrop: document.getElementById('sidebarBackdrop'),
    sidebarNavSection: document.getElementById('sidebarNavSection'),
    sidebarFiltersSection: document.getElementById('sidebarFiltersSection'),
    btnSidebarResetFilters: document.getElementById('btnSidebarResetFilters'),
    btnSidebarChangeVendor: document.getElementById('btnSidebarChangeVendor'),
    btnProfileChangeVendor: document.getElementById('btnProfileChangeVendor'),
    btnMobileOpenFilters: document.getElementById('btnMobileOpenFilters'),
    activeFilterBadge: document.getElementById('activeFilterBadge'),
    activeFilterSummary: document.getElementById('activeFilterSummary'),
    pageHeaderTitle: document.getElementById('pageHeaderTitle'),
    sidebarFooter: document.getElementById('sidebarFooter'),
    sidebarDatasetStats: document.getElementById('sidebarDatasetStats'),

    themeToggle: document.getElementById('themeToggle'),
    themeToggleText: document.getElementById('themeToggleText'),
    themeIconSun: document.getElementById('themeIconSun'),
    themeIconMoon: document.getElementById('themeIconMoon'),
    metaThemeColor: document.getElementById('metaThemeColor'),
    langToggle: document.getElementById('langToggle'),
    langToggleText: document.getElementById('langToggleText'),
    btnInstallPwa: document.getElementById('btnInstallPwa'),

    dropZoneSection: document.getElementById('dropZoneSection'),
    dropZoneArea: document.getElementById('dropZoneArea'),
    excelFileInput: document.getElementById('excelFileInput'),
    excelFileInputDrop: document.getElementById('excelFileInputDrop'),

    mainWorkspace: document.getElementById('mainWorkspace'),
    tabletViewTabs: document.getElementById('tabletViewTabs'),
    btnExportVendorExcel: document.getElementById('btnExportVendorExcel'),

    btnOpenVendorPicker: document.getElementById('btnOpenVendorPicker'),
    activeVendorNameText: document.getElementById('activeVendorNameText'),
    navStarIcon: document.getElementById('navStarIcon'),
    btnSetDefaultVendor: document.getElementById('btnSetDefaultVendor'),
    starBtnText: document.getElementById('starBtnText'),

    vendorPickerModal: document.getElementById('vendorPickerModal'),
    btnCloseVendorPicker: document.getElementById('btnCloseVendorPicker'),
    vendorPickerSearch: document.getElementById('vendorPickerSearch'),
    btnClearVendorPicker: document.getElementById('btnClearVendorPicker'),
    vendorPickerCount: document.getElementById('vendorPickerCount'),
    vendorPickerList: document.getElementById('vendorPickerList'),

    // View tabs
    tabBtns: document.querySelectorAll('.tab-btn'),
    sidebarTabBtns: document.querySelectorAll('.sidebar-tab-btn'),
    bottomTabBtns: document.querySelectorAll('.bottom-tab-btn'),
    mobileBottomNav: document.getElementById('mobileBottomNav'),
    tabPaneClients: document.getElementById('tabContentClients'),
    tabPaneProfile: document.getElementById('tabContentProfile'),
    tabPaneLeaderboard: document.getElementById('tabContentLeaderboard'),

    // Profile & KPIs
    profileVendorName: document.getElementById('profileVendorName'),
    profileAgencyName: document.getElementById('profileAgencyName'),
    profileSegmentBreakdown: document.getElementById('profileSegmentBreakdown'),
    kpiTotalCA: document.getElementById('kpiTotalCA'),
    kpiAvgBasket: document.getElementById('kpiAvgBasket'),
    kpiActivationRate: document.getElementById('kpiActivationRate'),
    kpiSkuCoverage: document.getElementById('kpiSkuCoverage'),
    kpiTotalClients: document.getElementById('kpiTotalClients'),
    kpiActiveClientsBadge: document.getElementById('kpiActiveClientsBadge'),
    kpiInactiveClients: document.getElementById('kpiInactiveClients'),
    kpi100PercentClients: document.getElementById('kpi100PercentClients'),
    kpiQuickWinsCount: document.getElementById('kpiQuickWinsCount'),

    // Client tab controls
    clientSearchInput: document.getElementById('clientSearchInput'),
    btnClearSearch: document.getElementById('btnClearSearch'),
    segmentFilterPills: document.querySelectorAll('#segmentFilterPills .pill-btn'),
    sortSelect: document.getElementById('sortSelect'),
    smartChips: document.querySelectorAll('#smartChipsGroup .sidebar-chip-btn'),
    visibleClientsCount: document.getElementById('visibleClientsCount'),
    totalFilterClientsCount: document.getElementById('totalFilterClientsCount'),
    clientsTableBody: document.getElementById('clientsTableBody'),
    clientsMobileList: document.getElementById('clientsMobileList'),
    noResultsState: document.getElementById('noResultsState'),
    btnResetFilters: document.getElementById('btnResetFilters'),
    paginationInfo: document.getElementById('paginationInfo'),
    btnPrevPage: document.getElementById('btnPrevPage'),
    btnNextPage: document.getElementById('btnNextPage'),

    btnPrintRouteSheet: document.getElementById('btnPrintRouteSheet'),
    btnCopyDailySummary: document.getElementById('btnCopyDailySummary'),

    // Leaderboard
    leaderboardGrid: document.getElementById('leaderboardGrid'),
    agencyBadgeName: document.getElementById('agencyBadgeName'),

    // Client Modal
    clientModal: document.getElementById('clientModal'),
    btnCloseModal: document.getElementById('btnCloseModal'),
    btnCloseModalBottom: document.getElementById('btnCloseModalBottom'),
    modalClientSegBadge: document.getElementById('modalClientSegBadge'),
    modalClientCode: document.getElementById('modalClientCode'),
    modalClientName: document.getElementById('modalClientName'),
    modalClientVendor: document.getElementById('modalClientVendor'),
    modalClientCA: document.getElementById('modalClientCA'),
    modalScoreText: document.getElementById('modalScoreText'),
    modalCatalogBreakdownText: document.getElementById('modalCatalogBreakdownText'),
    modalRemainingText: document.getElementById('modalRemainingText'),
    modalRemainingSubText: document.getElementById('modalRemainingSubText'),
    modalProgressBar: document.getElementById('modalProgressBar'),
    modalPillarsStatusBadge: document.getElementById('modalPillarsStatusBadge'),
    modalPillarsGrid: document.getElementById('modalPillarsGrid'),
    modalPitchRecommendations: document.getElementById('modalPitchRecommendations'),
    modalSkuTabBtns: document.querySelectorAll('.modal-sku-tab'),
    modalActiveSkusCount: document.getElementById('modalActiveSkusCount'),
    modalMissingSkusCount: document.getElementById('modalMissingSkusCount'),
    modalSkuTabSub: document.getElementById('modalSkuTabSub'),
    modalSkuSearch: document.getElementById('modalSkuSearch'),
    modalSkuList: document.getElementById('modalSkuList'),
    btnShareWhatsAppClient: document.getElementById('btnShareWhatsAppClient'),

    // Feature Explanations Popover
    infoPopover: document.getElementById('infoPopover'),
    popoverTitle: document.getElementById('popoverTitle'),
    popoverContent: document.getElementById('popoverContent'),
    btnClosePopover: document.getElementById('btnClosePopover'),

    toastContainer: document.getElementById('toastContainer'),
  };

  // =========================================================================
  // UTILITIES & FORMATTERS
  // =========================================================================
  const fmt = {
    currency: (n) => {
      const num = Number(n) || 0;
      const unit = state.lang === 'ar' ? ' درهم' : ' DH';
      return num.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + unit;
    },
    tonnage: (n) => {
      const num = Number(n) || 0;
      if (num >= 1000) {
        const tonnes = num / 1000;
        const unit = state.lang === 'ar' ? ' طن' : ' T';
        return tonnes.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + unit;
      }
      const unit = state.lang === 'ar' ? ' كغ' : ' Kg';
      return num.toLocaleString('fr-FR', { minimumFractionDigits: num % 1 === 0 ? 0 : 2, maximumFractionDigits: 2 }) + unit;
    },
    int: (n) => {
      const num = Number(n) || 0;
      return num.toLocaleString('fr-FR');
    },
    pct: (n) => {
      const num = Number(n) || 0;
      return num.toFixed(1) + '%';
    },
    stripAccents: (str) => {
      if (!str) return '';
      return str
        .toString()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toLowerCase()
        .trim();
    },
  };

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function copyToClipboard(text) {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      return navigator.clipboard.writeText(text);
    }
    return new Promise((resolve, reject) => {
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.setAttribute('readonly', '');
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand('copy');
        ta.remove();
        if (ok) resolve();
        else reject(new Error('Copy command failed'));
      } catch (err) {
        reject(err);
      }
    });
  }

  // =========================================================================
  // MONOCHROME SVG ICONS (No emojis anywhere)
  // =========================================================================
  const SVG_ICONS = {
    checkCircle: '<svg class="pillar-status-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>',
    alertCircle: '<svg class="pillar-status-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>',
    circle: '<svg class="pillar-status-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><circle cx="12" cy="12" r="9"/></svg>',
    starPinned: '<svg class="icon-xs" style="color:var(--success)" viewBox="0 0 24 24" fill="currentColor" stroke="currentColor" stroke-width="1.5"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>',
  };

  // =========================================================================
  // 7 ESSENTIAL ELIGIBILITY PILLARS & MTO THRESHOLDS
  // =========================================================================
  const SEVEN_PILLARS = [
    {
      id: 'HT',
      brand: 'HT',
      nameFr: 'Huiles de Table',
      nameAr: 'زيوت المائدة',
      mto: 6.0,
      mtoDisplayFr: '6 L',
      mtoDisplayAr: '6 لتر',
      ruleFr: 'Même calibre (≥ 6 L requis)',
      ruleAr: 'نفس الصنف (6 لتر على الأقل)',
      matches: (s) => /CRISTAL|HUILOR|MABROUKA|\b3G\b|FRITURE|H\.T/i.test(s) && !/MAY|MOUTARD/i.test(s),
    },
    {
      id: 'HO',
      brand: 'HO',
      nameFr: "Huile d'Olive",
      nameAr: 'زيت الزيتون',
      mto: 3.0,
      mtoDisplayFr: '3 L',
      mtoDisplayAr: '3 لتر',
      ruleFr: 'Même calibre (≥ 3 L requis)',
      ruleAr: 'نفس الصنف (3 لتر على الأقل)',
      matches: (s) => /ALHORRA/i.test(s),
    },
    {
      id: 'Familia',
      brand: 'Familia',
      nameFr: 'Familia',
      nameAr: 'فاميليا',
      mto: 1.0,
      mtoDisplayFr: '1 Kg',
      mtoDisplayAr: '1 كغ',
      ruleFr: 'Même calibre (≥ 1 Kg requis)',
      ruleAr: 'نفس الصنف (1 كغ على الأقل)',
      matches: (s) => /FAMILIA/i.test(s),
    },
    {
      id: 'LEDDA',
      brand: 'LEDDA',
      nameFr: 'LEDDA',
      nameAr: 'اللذة',
      mto: 1.0,
      mtoDisplayFr: '1 Kg',
      mtoDisplayAr: '1 كغ',
      ruleFr: 'Même calibre (≥ 1 Kg requis)',
      ruleAr: 'نفس الصنف (1 كغ على الأقل)',
      matches: (s) => /LEDDA/i.test(s),
    },
    {
      id: 'Taous',
      brand: 'Taous',
      nameFr: 'Taous',
      nameAr: 'طاووس',
      mto: 0.900,
      mtoDisplayFr: '900 g',
      mtoDisplayAr: '900 غ',
      ruleFr: 'Même calibre et parfum (≥ 900 g requis)',
      ruleAr: 'نفس الصنف والعبير (900 غ على الأقل)',
      matches: (s) => /TAOUS/i.test(s),
    },
    {
      id: 'El Ekef',
      brand: 'El Ekef',
      nameFr: 'El Ekef',
      nameAr: 'الكف',
      mto: 2.7,
      mtoDisplayFr: '2,7 Kg',
      mtoDisplayAr: '2.7 كغ',
      ruleFr: 'Même calibre et parfum (≥ 2,7 Kg requis)',
      ruleAr: 'نفس الصنف والعبير (2.7 كغ على الأقل)',
      matches: (s) => (/KEF|LIQUIDE VAISSELLE/i.test(s)) && !/MENJEL/i.test(s),
    },
    {
      id: 'El Menjel',
      brand: 'El Menjel',
      nameFr: 'El Menjel',
      nameAr: 'المنجل',
      mto: 2.7,
      mtoDisplayFr: '2,7 Kg',
      mtoDisplayAr: '2.7 كغ',
      ruleFr: 'Même calibre (≥ 2,7 Kg requis)',
      ruleAr: 'نفس الصنف (2.7 كغ على الأقل)',
      matches: (s) => /MENJEL/i.test(s),
    },
  ];

  // Official eligibility rule: Quota reached (sku_rem === 0) AND at least 1 of the 7 MTO pillars validated.
  function countValidPillars(client) {
    if (!client) return 0;
    if (typeof client._validPillars === 'number') return client._validPillars;
    const entries = Object.entries(client.skus || {});
    let count = 0;
    for (const pillar of SEVEN_PILLARS) {
      let maxQty = 0;
      for (const [name, qty] of entries) {
        const n = Number(qty);
        if (n > maxQty && pillar.matches(name)) maxQty = n;
      }
      if (maxQty >= pillar.mto) count++;
    }
    client._validPillars = count;
    return count;
  }

  function isClientRemiseEligible(client) {
    return Boolean(client && client.sku_rem === 0 && client.msl_act > 0 && countValidPillars(client) >= 1);
  }

  function isClientQuotaNoPillar(client) {
    return Boolean(client && client.sku_rem === 0 && client.msl_act > 0 && countValidPillars(client) === 0);
  }

  function showToast(message, type = 'info', duration = 3000) {
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.textContent = message;
    dom.toastContainer.appendChild(toast);
    setTimeout(() => {
      toast.style.opacity = '0';
      setTimeout(() => toast.remove(), 250);
    }, duration);
  }

  // =========================================================================
  // SPLASH / LOADING SCREEN & COLLAPSIBLE SIDEBAR
  // =========================================================================
  function showLoader(message) {
    if (!dom.appLoader) return;
    const t = i18n[state.lang] || i18n.fr;
    if (dom.loaderMessage) dom.loaderMessage.textContent = message || t.loadingApp;
    dom.appLoader.classList.remove('loader-hidden');
  }

  function hideLoader() {
    if (!dom.appLoader) return;
    dom.appLoader.classList.add('loader-hidden');
  }

  function openSidebar() {
    if (!dom.appSidebar) return;
    dom.appSidebar.classList.add('open');
    dom.appSidebar.removeAttribute('aria-hidden');
    if (dom.sidebarBackdrop) {
      dom.sidebarBackdrop.classList.remove('hidden');
      requestAnimationFrame(() => dom.sidebarBackdrop.classList.add('open'));
    }
  }

  function closeSidebar() {
    if (!dom.appSidebar) return;
    dom.appSidebar.classList.remove('open');
    if (window.innerWidth <= 1024) {
      dom.appSidebar.setAttribute('aria-hidden', 'true');
    } else {
      dom.appSidebar.removeAttribute('aria-hidden');
    }
    if (dom.sidebarBackdrop) {
      dom.sidebarBackdrop.classList.remove('open');
      setTimeout(() => {
        if (!dom.appSidebar.classList.contains('open')) {
          dom.sidebarBackdrop.classList.add('hidden');
        }
      }, 220);
    }
  }

  window.addEventListener('resize', () => {
    if (dom.appSidebar && window.innerWidth > 1024) {
      dom.appSidebar.removeAttribute('aria-hidden');
    }
  }, { passive: true });

  if (dom.btnToggleSidebar) dom.btnToggleSidebar.addEventListener('click', openSidebar);
  if (dom.btnCloseSidebar) dom.btnCloseSidebar.addEventListener('click', closeSidebar);
  if (dom.sidebarBackdrop) dom.sidebarBackdrop.addEventListener('click', closeSidebar);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (dom.infoPopover && !dom.infoPopover.classList.contains('hidden')) {
        closePopover();
      } else if (dom.clientModal && !dom.clientModal.classList.contains('hidden')) {
        closeClientModal();
      } else if (dom.appSidebar && dom.appSidebar.classList.contains('open')) {
        closeSidebar();
      } else if (dom.vendorPickerModal && !dom.vendorPickerModal.classList.contains('hidden') && !state.vendorPickerMandatory) {
        closeVendorPicker();
      }
    }
  });

  // =========================================================================
  // THEME MANAGEMENT
  // =========================================================================
  function updateThemeToggleLabel() {
    if (!dom.themeToggleText) return;
    const t = i18n[state.lang] || i18n.fr;
    dom.themeToggleText.textContent = state.theme === 'dark' ? t.themeLight : t.themeDark;
  }

  function applyTheme(theme) {
    state.theme = theme;
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('vento_theme', theme);
    if (theme === 'light') {
      dom.themeIconSun.classList.add('hidden');
      dom.themeIconMoon.classList.remove('hidden');
      if (dom.metaThemeColor) dom.metaThemeColor.setAttribute('content', '#ffffff');
    } else {
      dom.themeIconSun.classList.remove('hidden');
      dom.themeIconMoon.classList.add('hidden');
      if (dom.metaThemeColor) dom.metaThemeColor.setAttribute('content', '#121212');
    }
    updateThemeToggleLabel();
  }

  dom.themeToggle.addEventListener('click', (e) => {
    const nextTheme = state.theme === 'dark' ? 'light' : 'dark';
    const rect = dom.themeToggle.getBoundingClientRect();
    const x = e.clientX || (rect.left + rect.width / 2);
    const y = e.clientY || (rect.top + rect.height / 2);
    const endRadius = Math.hypot(
      Math.max(x, window.innerWidth - x),
      Math.max(y, window.innerHeight - y)
    );

    if (typeof document.startViewTransition === 'function') {
      const transition = document.startViewTransition(() => {
        applyTheme(nextTheme);
      });
      transition.ready.then(() => {
        document.documentElement.animate(
          {
            clipPath: [
              `circle(0px at ${x}px ${y}px)`,
              `circle(${endRadius}px at ${x}px ${y}px)`,
            ],
          },
          {
            duration: 500,
            easing: 'cubic-bezier(0.22, 1, 0.36, 1)',
            pseudoElement: '::view-transition-new(root)',
          }
        );
      }).catch(() => {});
    } else {
      // Smooth radial overlay fallback for older browsers
      const ripple = document.createElement('div');
      ripple.className = 'theme-ripple-fallback';
      ripple.style.background = nextTheme === 'light' ? '#ffffff' : '#121212';
      ripple.style.clipPath = `circle(0px at ${x}px ${y}px)`;
      document.body.appendChild(ripple);
      const anim = ripple.animate(
        [
          { clipPath: `circle(0px at ${x}px ${y}px)`, opacity: 0.9 },
          { clipPath: `circle(${endRadius}px at ${x}px ${y}px)`, opacity: 0.9 },
        ],
        { duration: 360, easing: 'cubic-bezier(0.22, 1, 0.36, 1)' }
      );
      anim.onfinish = () => {
        applyTheme(nextTheme);
        ripple.remove();
      };
    }
  });

  // =========================================================================
  // LOCALIZATION SYSTEM (FR / AR)
  // =========================================================================
  function updateSidebarDatasetStats() {
    if (!dom.sidebarDatasetStats || !state.records || state.records.length === 0) return;
    const clientWord = state.lang === 'ar' ? 'محل' : 'clients';
    const vendorWord = state.lang === 'ar' ? 'بائع' : 'vendeurs';
    dom.sidebarDatasetStats.textContent = `${state.records.length.toLocaleString('fr-FR')} ${clientWord} · ${state.vendors.length} ${vendorWord}`;
    if (dom.sidebarFooter) dom.sidebarFooter.classList.remove('hidden');
  }

  function applyLanguage(lang) {
    state.lang = lang;
    localStorage.setItem('vento_lang', lang);
    document.documentElement.setAttribute('lang', lang);
    document.documentElement.setAttribute('dir', lang === 'ar' ? 'rtl' : 'ltr');

    dom.langToggleText.textContent = lang === 'fr' ? 'العربية' : 'Français';

    const t = i18n[lang] || i18n.fr;

    document.querySelectorAll('[data-i18n]').forEach((el) => {
      const key = el.getAttribute('data-i18n');
      if (t[key] !== undefined) {
        el.textContent = t[key];
      }
    });

    updateThemeToggleLabel();

    // Update placeholders
    dom.clientSearchInput.placeholder = t.searchPlaceholder;
    if (dom.vendorPickerSearch) dom.vendorPickerSearch.placeholder = t.vendorSearchPlaceholder;
    if (dom.modalSkuSearch) dom.modalSkuSearch.placeholder = t.modalSkuSearchPlaceholder;

    updatePageHeaderTitle();

    // Re-render views if dataset is loaded
    if (state.records && state.records.length > 0) {
      updateSidebarDatasetStats();
      if (dom.vendorPickerModal && !dom.vendorPickerModal.classList.contains('hidden')) {
        renderVendorPickerList();
      }
      if (state.activeVendor) {
        renderCurrentVendorView();
        updatePinnedVendorButton();
      }
      if (state.selectedClientForModal) {
        openClientModal(state.selectedClientForModal.code);
      }
    }
  }

  dom.langToggle.addEventListener('click', () => {
    applyLanguage(state.lang === 'fr' ? 'ar' : 'fr');
  });

  // =========================================================================
  // FEATURE EXPLANATION POPOVER (CIRCULAR ! BUTTON)
  // =========================================================================
  function setupInfoPopovers() {
    document.addEventListener('click', (e) => {
      const btn = e.target.closest('.info-pop-btn');
      if (btn) {
        e.stopPropagation();
        const key = btn.getAttribute('data-info');
        togglePopover(btn, key);
      } else if (dom.infoPopover && !dom.infoPopover.contains(e.target)) {
        closePopover();
      }
    });

    window.addEventListener('scroll', closePopover, { passive: true });
    window.addEventListener('resize', closePopover, { passive: true });
    if (dom.mainWorkspace) dom.mainWorkspace.addEventListener('scroll', closePopover, { passive: true });
    const modalBody = dom.clientModal ? dom.clientModal.querySelector('.modal-body') : null;
    if (modalBody) modalBody.addEventListener('scroll', closePopover, { passive: true });

    if (dom.btnClosePopover) {
      dom.btnClosePopover.addEventListener('click', (e) => {
        e.stopPropagation();
        closePopover();
      });
    }
  }

  function getPopoverClientContext() {
    const client = state.selectedClientForModal;
    if (!client) return null;
    const target = client.msl_target || (client.msl_act + client.sku_rem);
    const totalCatalog = state.allSkus.length;
    const totalBought = Object.keys(client.skus || {}).length;
    const extraBought = Math.max(0, totalBought - client.msl_act);
    const totalMissing = Math.max(0, totalCatalog - totalBought);
    const optionalMissing = Math.max(0, totalMissing - client.sku_rem);
    return {
      segment: client.segment,
      target,
      mslAct: client.msl_act,
      mslRem: client.sku_rem,
      taux: client.taux_act.toFixed(1),
      totalCatalog,
      totalBought,
      extraBought,
      totalMissing,
      optionalMissing,
    };
  }

  function togglePopover(anchorBtn, key) {
    if (state.activePopover === anchorBtn) {
      closePopover();
      return;
    }

    const exp = featureExplanations[key];
    if (!exp) return;

    const langData = exp[state.lang] || exp.fr;
    const ctx = getPopoverClientContext();
    dom.popoverTitle.textContent = langData.title;
    if (typeof langData.html === 'function') {
      dom.popoverContent.innerHTML = langData.html(ctx);
    } else {
      dom.popoverContent.textContent = langData.desc || '';
    }
    dom.popoverContent.scrollTop = 0;

    // Position popover relative to viewport (since position: fixed)
    const rect = anchorBtn.getBoundingClientRect();
    const isRtl = state.lang === 'ar';

    dom.infoPopover.classList.remove('hidden');
    state.activePopover = anchorBtn;

    // Calculate position
    const popRect = dom.infoPopover.getBoundingClientRect();
    let top = rect.bottom + 8;
    // If popover overflows bottom of viewport, position it above the anchor button
    if (top + popRect.height > window.innerHeight - 12) {
      top = Math.max(12, rect.top - popRect.height - 8);
    }
    // Clamp so it never overflows the bottom edge even on very short viewports
    if (top + popRect.height > window.innerHeight - 12) {
      top = Math.max(12, window.innerHeight - popRect.height - 12);
    }

    let left = isRtl ? (rect.right - popRect.width) : rect.left;

    // Boundary check
    if (left < 12) left = 12;
    if (left + popRect.width > window.innerWidth - 12) {
      left = Math.max(12, window.innerWidth - popRect.width - 12);
    }

    dom.infoPopover.style.top = `${top}px`;
    dom.infoPopover.style.left = `${left}px`;
  }

  function closePopover() {
    if (dom.infoPopover) dom.infoPopover.classList.add('hidden');
    state.activePopover = null;
  }

  // =========================================================================
  // FILE PARSING & DATA NORMALIZATION
  // =========================================================================
  function normalizeHeader(str) {
    if (!str) return '';
    return str
      .toString()
      .trim()
      .toUpperCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
  }

  function parseExcelData(binaryData, fileName = 'Fichier Suivi MSL.xlsx') {
    try {
      if (typeof XLSX === 'undefined') {
        showToast('Erreur: Bibliothèque Excel introuvable.', 'danger');
        return;
      }

      const workbook = XLSX.read(binaryData, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[firstSheetName];
      const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

      if (!rawRows || rawRows.length < 2) {
        showToast('Fichier Excel vide ou non reconnu.', 'warning');
        return;
      }

      const headerRow = rawRows[0];
      const colMap = {};
      const skuIndices = [];

      headerRow.forEach((colName, idx) => {
        const norm = normalizeHeader(colName);
        if (norm === 'AGENCE1') return;
        if (norm === 'AGENCE') colMap.agence = idx;
        else if (norm === 'VENDEUR') colMap.vendeur = idx;
        else if (norm === 'CODE CLIENT' && colMap.codeClient === undefined) colMap.codeClient = idx;
        else if (norm === 'CODE CLIENT') return;
        else if (norm === 'SEGMENT') colMap.segment = idx;
        else if (norm.includes('MSL') && (norm.includes('ACTIVE') || norm.includes('ACT'))) colMap.mslAct = idx;
        else if (norm.includes('TAUX') && norm.includes('ACT')) colMap.tauxAct = idx;
        else if (norm.includes('RESTANT') || norm.includes('SKU RESTANT')) colMap.skuRem = idx;
        else if (norm.includes('CA') && norm.includes('TTC')) colMap.caTTC = idx;
        else if (norm.includes('NOM CLIENT') || norm === 'NOM') colMap.nomClient = idx;
        else {
          if (idx >= 8 && colName && colName.toString().trim()) {
            skuIndices.push({ idx, name: colName.toString().trim() });
          }
        }
      });

      const records = [];
      const allSkusSet = new Set();
      skuIndices.forEach((s) => allSkusSet.add(s.name));

      for (let r = 1; r < rawRows.length; r++) {
        const row = rawRows[r];
        if (!row || row.length === 0) continue;

        const agence = colMap.agence !== undefined ? String(row[colMap.agence] || '').trim() : '';
        const vendeur = colMap.vendeur !== undefined ? String(row[colMap.vendeur] || '').trim() : '';
        const code = colMap.codeClient !== undefined ? String(row[colMap.codeClient] || '').trim() : '';
        const nom = colMap.nomClient !== undefined ? String(row[colMap.nomClient] || '').trim() : '';
        const segment = colMap.segment !== undefined ? String(row[colMap.segment] || '').trim().toUpperCase() : 'C';

        if (!code && !nom && !vendeur) continue;

        const mslAct = colMap.mslAct !== undefined ? Math.round(Number(row[colMap.mslAct]) || 0) : 0;
        const rawSkuRem = colMap.skuRem !== undefined ? Math.round(Number(row[colMap.skuRem]) || 0) : 0;
        const mslTarget = Math.max(0, mslAct + rawSkuRem);
        const skuRem = Math.max(0, rawSkuRem);
        let tauxAct = colMap.tauxAct !== undefined ? Number(row[colMap.tauxAct]) || 0 : 0;
        if (mslTarget > 0) {
          tauxAct = Math.round((mslAct / mslTarget) * 1000) / 10;
        } else if (tauxAct > 0 && tauxAct <= 10) {
          tauxAct = Math.round(tauxAct * 1000) / 10;
        }
        const caTTC = colMap.caTTC !== undefined ? Math.round((Number(row[colMap.caTTC]) || 0) * 100) / 100 : 0;

        const skus = {};
        skuIndices.forEach(({ idx, name }) => {
          const val = row[idx];
          if (val !== undefined && val !== null && val !== '') {
            const num = Number(val);
            if (!isNaN(num) && num > 0) {
              skus[name] = Math.round(num * 100) / 100;
            }
          }
        });

        records.push({
          agence: agence || 'AGENCE',
          vendeur: vendeur || 'Vendeur',
          code: code || `C-${r}`,
          segment: ['A', 'B', 'C', 'D'].includes(segment) ? segment : 'C',
          msl_act: mslAct,
          msl_target: mslTarget,
          taux_act: tauxAct,
          sku_rem: skuRem,
          ca_ttc: caTTC,
          nom: nom || `Client ${code}`,
          skus: skus,
        });
      }

      loadDatasetIntoApp(records, Array.from(allSkusSet), fileName, { isFreshUpload: true });
    } catch (err) {
      console.error('Error parsing excel:', err);
      showToast(state.lang === 'ar' ? 'خطأ في قراءة الملف.' : 'Erreur de lecture du fichier.', 'danger');
    } finally {
      hideLoader();
    }
  }

  function revealWorkspaceForVendor() {
    dom.dropZoneSection.classList.add('hidden');
    dom.mainWorkspace.classList.remove('hidden');
    if (dom.tabletViewTabs) dom.tabletViewTabs.classList.remove('hidden');
    if (dom.mobileBottomNav) dom.mobileBottomNav.classList.remove('hidden');
    if (dom.btnOpenVendorPicker) dom.btnOpenVendorPicker.classList.remove('hidden');
    if (dom.sidebarNavSection) dom.sidebarNavSection.classList.remove('hidden');
    if (dom.sidebarFiltersSection) dom.sidebarFiltersSection.classList.remove('hidden');
    if (dom.btnSidebarChangeVendor) dom.btnSidebarChangeVendor.classList.remove('hidden');
    if (dom.btnExportVendorExcel) dom.btnExportVendorExcel.disabled = false;
    if (dom.btnCopyDailySummary) dom.btnCopyDailySummary.disabled = false;
    if (dom.btnPrintRouteSheet) dom.btnPrintRouteSheet.disabled = false;
  }

  function loadDatasetIntoApp(records, allSkus, fileName, options = {}) {
    const isFreshUpload = Boolean(options.isFreshUpload);

    // Sanitize records (fixes negative sku_rem and >100% taux_act even from previously cached IndexedDB data)
    records.forEach((r) => {
      const mslAct = Math.round(Number(r.msl_act) || 0);
      const rawRem = Math.round(Number(r.sku_rem) || 0);
      const target = r.msl_target !== undefined ? Math.max(0, Math.round(Number(r.msl_target) || 0)) : Math.max(0, mslAct + rawRem);
      r.msl_act = mslAct;
      r.msl_target = target;
      r.sku_rem = Math.max(0, rawRem);
      if (target > 0) {
        r.taux_act = Math.round((mslAct / target) * 1000) / 10;
      }
      delete r._validPillars;
    });

    state.records = records;
    state.allSkus = allSkus;
    state.fileName = fileName;

    // Detect unique vendors
    const vendorMap = new Map();
    records.forEach((r) => {
      const v = r.vendeur;
      if (!vendorMap.has(v)) {
        vendorMap.set(v, { count: 0, ca: 0 });
      }
      const st = vendorMap.get(v);
      st.count++;
      st.ca += r.ca_ttc;
    });

    state.vendorStats = vendorMap;
    state.vendors = Array.from(vendorMap.keys()).sort((a, b) => vendorMap.get(b).ca - vendorMap.get(a).ca);

    if (records[0] && records[0].agence && dom.agencyBadgeName) {
      dom.agencyBadgeName.textContent = records[0].agence.toUpperCase();
    }

    updateSidebarDatasetStats();
    savePersistentDataset({ records, allSkus, fileName });

    // Single-vendor file: enter directly without asking for vendor name
    if (state.vendors.length === 1) {
      state.activeVendor = state.vendors[0];
      state.currentPage = 1;
      state.vendorPickerMandatory = false;
      if (dom.vendorPickerModal) dom.vendorPickerModal.classList.add('hidden');
      revealWorkspaceForVendor();
      updateVendorHeaderUI();
      updatePinnedVendorButton();
      renderCurrentVendorView();
      if (isFreshUpload) {
        showToast(
          state.lang === 'ar' ? `تم تحديث البيانات · ${state.activeVendor}` : `Données mises à jour · ${state.activeVendor}`,
          'success',
          2400
        );
      }
      return;
    }

    // Previously selected or pinned vendor exists in this file: enter directly without asking again
    const rememberedVendor = state.activeVendor || state.pinnedVendor;
    if (rememberedVendor) {
      const exactMatch =
        state.vendors.find((v) => v === rememberedVendor) ||
        state.vendors.find((v) => v.trim().toUpperCase() === rememberedVendor.trim().toUpperCase());
      if (exactMatch) {
        state.activeVendor = exactMatch;
        state.pinnedVendor = exactMatch;
        localStorage.setItem('vento_pinned_vendor', exactMatch);
        state.currentPage = 1;
        state.vendorPickerMandatory = false;
        if (dom.vendorPickerModal) dom.vendorPickerModal.classList.add('hidden');
        revealWorkspaceForVendor();
        updateVendorHeaderUI();
        updatePinnedVendorButton();
        renderCurrentVendorView();
        if (isFreshUpload) {
          showToast(
            state.lang === 'ar' ? `تم تحديث البيانات · ${exactMatch}` : `Données mises à jour · ${exactMatch}`,
            'success',
            2400
          );
        }
        return;
      }
    }

    // No saved vendor match in this file: prompt the user to search and pick their name first
    state.activeVendor = null;
    dom.dropZoneSection.classList.add('hidden');
    openVendorPicker(true);
  }

  // =========================================================================
  // PERSISTENT OFFLINE STORAGE (IndexedDB + localStorage Fallback)
  // =========================================================================
  const DB_NAME = 'VentoOfflineDB';
  const DB_STORE = 'datasets';
  const DB_KEY = 'active_dataset';

  function openOfflineDB() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) {
        reject(new Error('IndexedDB not supported'));
        return;
      }
      const req = window.indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(DB_STORE)) {
          db.createObjectStore(DB_STORE);
        }
      };
      req.onsuccess = (e) => resolve(e.target.result);
      req.onerror = (e) => reject(e.target.error);
    });
  }

  function savePersistentDataset(payload) {
    // 1. Save in IndexedDB for permanent, large-capacity phone storage
    openOfflineDB()
      .then((db) => {
        const tx = db.transaction(DB_STORE, 'readwrite');
        tx.objectStore(DB_STORE).put(payload, DB_KEY);
      })
      .catch(() => {});

    // 2. Fallback to localStorage only for small datasets (IndexedDB handles large ones cleanly)
    if (payload && payload.records && payload.records.length < 1500) {
      try {
        const serialized = JSON.stringify(payload);
        localStorage.setItem('vento_persistent_dataset', serialized);
        sessionStorage.setItem('vento_session_dataset', serialized);
      } catch (e) {
        // Ignore quota errors
      }
    }
  }

  function loadPersistentDataset() {
    return openOfflineDB()
      .then((db) => {
        return new Promise((resolve, reject) => {
          const tx = db.transaction(DB_STORE, 'readonly');
          const req = tx.objectStore(DB_STORE).get(DB_KEY);
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => reject(req.error);
        });
      })
      .catch(() => null)
      .then((idbData) => {
        if (idbData && idbData.records && idbData.records.length > 0) {
          return idbData;
        }
        try {
          const raw = localStorage.getItem('vento_persistent_dataset') || sessionStorage.getItem('vento_session_dataset');
          if (raw) {
            return JSON.parse(raw);
          }
        } catch (e) {
          // Ignore parse errors
        }
        return null;
      });
  }

  // =========================================================================
  // VENDOR PICKER POPUP & PINNING LOGIC (NO "ALL" OPTION — NAMES ONLY)
  // =========================================================================
  function updateVendorHeaderUI() {
    if (!state.activeVendor) return;
    if (dom.activeVendorNameText) dom.activeVendorNameText.textContent = state.activeVendor;
    if (dom.profileVendorName) dom.profileVendorName.textContent = state.activeVendor;
    if (dom.navStarIcon) {
      if (state.pinnedVendor === state.activeVendor) dom.navStarIcon.classList.remove('hidden');
      else dom.navStarIcon.classList.add('hidden');
    }
  }

  function normalizeVendorSearch(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[-_.,/'’]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function phoneticVendorToken(token) {
    return token
      .replace(/ou/g, 'o')
      .replace(/ph/g, 'f')
      .replace(/y/g, 'i')
      .replace(/([a-z])\1+/g, '$1')
      .replace(/e$/g, '');
  }

  function boundedEditDistance(a, b) {
    if (a === b) return 0;
    const m = a.length;
    const n = b.length;
    if (Math.abs(m - n) > 2) return 3;
    const dp = Array.from({ length: n + 1 }, (_, j) => j);
    for (let i = 1; i <= m; i++) {
      let prev = dp[0];
      dp[0] = i;
      for (let j = 1; j <= n; j++) {
        const temp = dp[j];
        dp[j] = a[i - 1] === b[j - 1] ? prev : 1 + Math.min(prev, dp[j], dp[j - 1]);
        prev = temp;
      }
    }
    return dp[n];
  }

  function scoreVendorMatch(vendor, rawQuery) {
    const normQ = normalizeVendorSearch(rawQuery);
    if (!normQ) return 0;
    const normV = normalizeVendorSearch(vendor);
    if (normV === normQ) return 1000;
    if (normV.includes(normQ)) return 900;

    const qTokens = normQ.split(' ').filter(Boolean);
    const vTokens = normV.split(' ').filter(Boolean);
    const compactV = normV.replace(/\s+/g, '');
    const compactQ = normQ.replace(/\s+/g, '');
    if (qTokens.length > 1 && compactV.includes(compactQ)) return 850;

    const vPhonetics = vTokens.map(phoneticVendorToken);
    const compactPhoneticV = phoneticVendorToken(compactV);

    let totalScore = 0;
    for (const qt of qTokens) {
      const qp = phoneticVendorToken(qt);
      let best = 0;

      for (let i = 0; i < vTokens.length; i++) {
        const vt = vTokens[i];
        const vp = vPhonetics[i];
        if (vt === qt) { best = Math.max(best, 100); break; }
        if (vt.startsWith(qt)) { best = Math.max(best, 90); continue; }
        if (vt.includes(qt)) { best = Math.max(best, 80); continue; }
        if (qp.length >= 2 && vp === qp) { best = Math.max(best, 85); continue; }
        if (qp.length >= 2 && vp.startsWith(qp)) { best = Math.max(best, 75); continue; }
        if (qp.length >= 3 && vp.includes(qp)) { best = Math.max(best, 65); continue; }

        const maxDist = qt.length >= 7 ? 2 : qt.length >= 4 ? 1 : 0;
        if (maxDist > 0) {
          const d1 = boundedEditDistance(qt, vt.slice(0, Math.min(vt.length, qt.length + 1)));
          const d2 = boundedEditDistance(qp, vp.slice(0, Math.min(vp.length, qp.length + 1)));
          const d = Math.min(d1, d2);
          if (d <= maxDist) {
            best = Math.max(best, 60 - d * 15);
          }
        }
      }

      if (best === 0 && qTokens.length > 1 && (compactV.includes(qt) || (qp.length >= 3 && compactPhoneticV.includes(qp)))) {
        best = 55;
      }

      if (best === 0) return -1;
      totalScore += best;
    }

    return totalScore / qTokens.length;
  }

  function getFilteredVendors() {
    const q = normalizeVendorSearch(state.vendorSearchQuery);
    if (!q) {
      if (state.pinnedVendor && state.vendors.includes(state.pinnedVendor)) {
        return [state.pinnedVendor, ...state.vendors.filter((v) => v !== state.pinnedVendor)];
      }
      return state.vendors;
    }
    return state.vendors
      .map((v, idx) => ({ v, idx, score: scoreVendorMatch(v, q) }))
      .filter((item) => item.score > 0)
      .sort((a, b) => b.score - a.score || a.idx - b.idx)
      .map((item) => item.v);
  }

  function renderVendorPickerList() {
    if (!dom.vendorPickerList) return;
    dom.vendorPickerList.innerHTML = '';
    const clientWord = state.lang === 'ar' ? 'محل' : 'clients';
    const vendorWord = state.lang === 'ar' ? 'بائع' : 'vendeurs';
    const t = i18n[state.lang] || i18n.fr;
    const trimmed = state.vendorSearchQuery.trim();

    // Require at least 3 characters before displaying any vendor names
    if (trimmed.length < 3) {
      if (dom.vendorPickerCount) dom.vendorPickerCount.textContent = '';
      const promptEl = document.createElement('div');
      promptEl.className = 'vendor-picker-empty';
      promptEl.textContent = t.vendorPickerMinChars;
      dom.vendorPickerList.appendChild(promptEl);
      return;
    }

    const filteredVendors = getFilteredVendors();

    if (dom.vendorPickerCount) {
      dom.vendorPickerCount.textContent = `${filteredVendors.length} ${vendorWord}`;
    }

    if (filteredVendors.length === 0) {
      const emptyEl = document.createElement('div');
      emptyEl.className = 'vendor-picker-empty';
      emptyEl.textContent = t.noVendorFound;
      dom.vendorPickerList.appendChild(emptyEl);
      return;
    }

    filteredVendors.forEach((v) => {
      const vStat = state.vendorStats.get(v) || { count: 0 };
      const isPinned = state.pinnedVendor === v;
      const isActive = state.activeVendor === v;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `vendor-picker-row ${isActive ? 'active' : ''}`;
      btn.innerHTML = `
        <span class="vendor-picker-row-name">
          ${isPinned ? SVG_ICONS.starPinned : ''}
          <span>${escapeHtml(v)}</span>
        </span>
        <span class="vendor-picker-row-count">${vStat.count} ${clientWord}</span>
      `;
      btn.addEventListener('click', () => selectVendorFromPicker(v));
      dom.vendorPickerList.appendChild(btn);
    });
  }

  function openVendorPicker(mandatory = false) {
    if (!dom.vendorPickerModal || state.vendors.length === 0) return;
    state.vendorPickerMandatory = Boolean(mandatory) || !state.activeVendor;
    state.vendorSearchQuery = '';
    if (dom.vendorPickerSearch) dom.vendorPickerSearch.value = '';
    if (dom.btnClearVendorPicker) dom.btnClearVendorPicker.classList.add('hidden');
    if (dom.btnCloseVendorPicker) {
      if (state.vendorPickerMandatory) dom.btnCloseVendorPicker.classList.add('hidden');
      else dom.btnCloseVendorPicker.classList.remove('hidden');
    }
    renderVendorPickerList();
    dom.vendorPickerModal.classList.remove('hidden');
    if (dom.vendorPickerSearch) {
      setTimeout(() => dom.vendorPickerSearch.focus(), 40);
    }
  }

  function closeVendorPicker() {
    if (state.vendorPickerMandatory || !dom.vendorPickerModal) return;
    dom.vendorPickerModal.classList.add('hidden');
  }

  function selectVendorFromPicker(vendorName) {
    state.vendorPickerMandatory = false;
    state.pinnedVendor = vendorName;
    localStorage.setItem('vento_pinned_vendor', vendorName);
    if (dom.vendorPickerModal) dom.vendorPickerModal.classList.add('hidden');
    switchVendor(vendorName);
    showToast(
      state.lang === 'ar' ? `تم اختيار ${vendorName}` : `Profil sélectionné : ${vendorName}`,
      'success',
      2400
    );
  }

  if (dom.btnOpenVendorPicker) {
    dom.btnOpenVendorPicker.addEventListener('click', () => openVendorPicker(false));
  }

  if (dom.btnSidebarChangeVendor) {
    dom.btnSidebarChangeVendor.addEventListener('click', () => {
      closeSidebar();
      openVendorPicker(false);
    });
  }

  if (dom.btnCloseVendorPicker) {
    dom.btnCloseVendorPicker.addEventListener('click', closeVendorPicker);
  }

  if (dom.vendorPickerModal) {
    dom.vendorPickerModal.addEventListener('click', (e) => {
      if (e.target === dom.vendorPickerModal && !state.vendorPickerMandatory) {
        closeVendorPicker();
      }
    });
  }

  if (dom.btnProfileChangeVendor) {
    dom.btnProfileChangeVendor.addEventListener('click', () => openVendorPicker(false));
  }

  if (dom.btnMobileOpenFilters) {
    dom.btnMobileOpenFilters.addEventListener('click', openSidebar);
  }

  if (dom.vendorPickerSearch) {
    dom.vendorPickerSearch.addEventListener('input', (e) => {
      state.vendorSearchQuery = e.target.value;
      if (dom.btnClearVendorPicker) {
        if (state.vendorSearchQuery) dom.btnClearVendorPicker.classList.remove('hidden');
        else dom.btnClearVendorPicker.classList.add('hidden');
      }
      renderVendorPickerList();
    });

    dom.vendorPickerSearch.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && state.vendorSearchQuery.trim().length >= 3) {
        const matches = getFilteredVendors();
        if (matches.length > 0) {
          selectVendorFromPicker(matches[0]);
        }
      }
    });
  }

  if (dom.btnClearVendorPicker) {
    dom.btnClearVendorPicker.addEventListener('click', () => {
      dom.vendorPickerSearch.value = '';
      state.vendorSearchQuery = '';
      dom.btnClearVendorPicker.classList.add('hidden');
      renderVendorPickerList();
      dom.vendorPickerSearch.focus();
    });
  }

  function switchVendor(vendorName) {
    if (!vendorName) return;
    state.activeVendor = vendorName;
    state.currentPage = 1;
    revealWorkspaceForVendor();
    updateVendorHeaderUI();
    updatePinnedVendorButton();
    renderCurrentVendorView();
  }

  function updatePinnedVendorButton() {
    if (!dom.btnSetDefaultVendor || !state.activeVendor) return;
    const isPinned = state.pinnedVendor === state.activeVendor;
    const t = i18n[state.lang] || i18n.fr;

    if (isPinned) {
      dom.btnSetDefaultVendor.classList.add('pinned');
      dom.starBtnText.textContent = t.pinnedProfile;
    } else {
      dom.btnSetDefaultVendor.classList.remove('pinned');
      dom.starBtnText.textContent = t.pinProfile;
    }
    updateVendorHeaderUI();
  }

  dom.btnSetDefaultVendor.addEventListener('click', () => {
    if (!state.activeVendor) return;

    if (state.pinnedVendor === state.activeVendor) {
      state.pinnedVendor = null;
      localStorage.removeItem('vento_pinned_vendor');
      showToast(state.lang === 'ar' ? 'تم إلغاء الحساب الافتراضي.' : 'Profil par défaut effacé.', 'info');
    } else {
      state.pinnedVendor = state.activeVendor;
      localStorage.setItem('vento_pinned_vendor', state.activeVendor);
      showToast(state.lang === 'ar' ? `تم حفظ "${state.activeVendor}" كحسابك الافتراضي!` : `"${state.activeVendor}" mémorisé comme profil !`, 'success');
    }
    updatePinnedVendorButton();
  });

  // =========================================================================
  // FILTERING & AGGREGATION LOGIC
  // =========================================================================
  function getVendorRecords() {
    if (!state.activeVendor) return [];
    return state.records.filter((r) => r.vendeur === state.activeVendor);
  }

  function computeKPIs(vendorRecords) {
    let totalCA = 0;
    let activeClients = 0;
    let mslActSum = 0;
    let mslTargetSum = 0;
    let clients100 = 0;
    let quickWins = 0;

    vendorRecords.forEach((r) => {
      totalCA += r.ca_ttc;
      const target = r.msl_target || (r.msl_act + r.sku_rem);
      mslActSum += Math.min(r.msl_act, target > 0 ? target : r.msl_act);
      mslTargetSum += target;

      if (r.ca_ttc > 0 || r.msl_act > 0) activeClients++;
      if (isClientRemiseEligible(r)) clients100++;
      if ((r.sku_rem > 0 && r.sku_rem <= 3) || isClientQuotaNoPillar(r)) quickWins++;
    });

    const totalClients = vendorRecords.length;
    const inactiveClients = totalClients - activeClients;
    const avgBasket = activeClients > 0 ? totalCA / activeClients : 0;
    const activationRate = mslTargetSum > 0 ? (mslActSum / mslTargetSum) * 100 : 0;

    return {
      totalCA,
      totalClients,
      activeClients,
      inactiveClients,
      avgBasket,
      activationRate,
      mslActSum,
      mslTargetSum,
      clients100,
      quickWins,
    };
  }

  function updateKPIDisplay(kpis) {
    dom.kpiTotalCA.textContent = fmt.currency(kpis.totalCA);
    dom.kpiAvgBasket.textContent = fmt.currency(kpis.avgBasket);

    dom.kpiActivationRate.textContent = fmt.pct(kpis.activationRate);
    dom.kpiSkuCoverage.textContent = `${fmt.int(kpis.mslActSum)} / ${fmt.int(kpis.mslTargetSum)} SKUs`;

    dom.kpiTotalClients.textContent = fmt.int(kpis.totalClients);
    dom.kpiActiveClientsBadge.textContent = `${fmt.int(kpis.activeClients)} ${state.lang === 'ar' ? 'نشط' : 'actifs'}`;
    dom.kpiInactiveClients.textContent = fmt.int(kpis.inactiveClients);

    dom.kpi100PercentClients.textContent = fmt.int(kpis.clients100);
    dom.kpiQuickWinsCount.textContent = fmt.int(kpis.quickWins);
  }

  function updateSmartFilterCounts(vendorRecords) {
    const counts = {
      ALL: vendorRecords.length,
      QUICK_WINS: 0,
      ZERO_ACT: 0,
      MID_ACT: 0,
      HIGH_ACT: 0,
      FULL_100: 0,
      TOP_CA: 0,
    };

    const sortedCA = vendorRecords.map((r) => r.ca_ttc).sort((a, b) => b - a);
    const topThresholdIndex = Math.floor(sortedCA.length * 0.2);
    const caThreshold = sortedCA[topThresholdIndex] || 0;

    vendorRecords.forEach((r) => {
      if ((r.sku_rem > 0 && r.sku_rem <= 3) || isClientQuotaNoPillar(r)) counts.QUICK_WINS++;
      if (r.msl_act === 0) counts.ZERO_ACT++;
      if (r.taux_act > 0 && r.taux_act <= 50) counts.MID_ACT++;
      if (r.taux_act > 50 && !isClientRemiseEligible(r)) counts.HIGH_ACT++;
      if (isClientRemiseEligible(r)) counts.FULL_100++;
      if (r.ca_ttc >= caThreshold && r.ca_ttc > 0) counts.TOP_CA++;
    });

    document.getElementById('chipCountAll').textContent = counts.ALL;
    document.getElementById('chipCountQuickWins').textContent = counts.QUICK_WINS;
    document.getElementById('chipCountZero').textContent = counts.ZERO_ACT;
    document.getElementById('chipCountMid').textContent = counts.MID_ACT;
    document.getElementById('chipCountHigh').textContent = counts.HIGH_ACT;
    document.getElementById('chipCountFull').textContent = counts.FULL_100;
    document.getElementById('chipCountTopCA').textContent = counts.TOP_CA;
  }

  function getFilteredClients(vendorRecords) {
    let list = [...vendorRecords];

    if (state.segmentFilter !== 'ALL') {
      list = list.filter((r) => r.segment === state.segmentFilter);
    }

    if (state.smartFilter !== 'ALL') {
      if (state.smartFilter === 'QUICK_WINS') {
        list = list.filter((r) => (r.sku_rem > 0 && r.sku_rem <= 3) || isClientQuotaNoPillar(r));
      } else if (state.smartFilter === 'ZERO_ACT') {
        list = list.filter((r) => r.msl_act === 0);
      } else if (state.smartFilter === 'MID_ACT') {
        list = list.filter((r) => r.taux_act > 0 && r.taux_act <= 50);
      } else if (state.smartFilter === 'HIGH_ACT') {
        list = list.filter((r) => r.taux_act > 50 && !isClientRemiseEligible(r));
      } else if (state.smartFilter === 'FULL_100') {
        list = list.filter((r) => isClientRemiseEligible(r));
      } else if (state.smartFilter === 'TOP_CA') {
        const sorted = vendorRecords.map((r) => r.ca_ttc).sort((a, b) => b - a);
        const threshold = sorted[Math.floor(sorted.length * 0.2)] || 0;
        list = list.filter((r) => r.ca_ttc >= threshold && r.ca_ttc > 0);
      }
    }

    if (state.searchQuery) {
      const q = fmt.stripAccents(state.searchQuery);
      list = list.filter((r) => fmt.stripAccents(r.nom).includes(q) || fmt.stripAccents(r.code).includes(q));
    }

    list.sort((a, b) => {
      switch (state.sortKey) {
        case 'ca_desc': return b.ca_ttc - a.ca_ttc;
        case 'ca_asc': return a.ca_ttc - b.ca_ttc;
        case 'act_desc': return b.taux_act - a.taux_act;
        case 'act_asc': return a.taux_act - b.taux_act;
        case 'rem_asc': return a.sku_rem - b.sku_rem;
        case 'nom_asc': return a.nom.localeCompare(b.nom);
        default: return b.ca_ttc - a.ca_ttc;
      }
    });

    return list;
  }

  // =========================================================================
  // RENDER: CLIENTS TABLE & PAGINATION
  // =========================================================================
  function renderClientsTable() {
    const vendorRecords = getVendorRecords();
    const filtered = getFilteredClients(vendorRecords);

    dom.totalFilterClientsCount.textContent = vendorRecords.length;
    dom.visibleClientsCount.textContent = filtered.length;

    if (filtered.length === 0) {
      dom.clientsTableBody.innerHTML = '';
      if (dom.clientsMobileList) dom.clientsMobileList.innerHTML = '';
      dom.noResultsState.classList.remove('hidden');
      dom.paginationInfo.textContent = state.lang === 'ar' ? 'صفحة 0 من 0' : 'Page 0 sur 0';
      dom.btnPrevPage.disabled = true;
      dom.btnNextPage.disabled = true;
      return;
    }

    dom.noResultsState.classList.add('hidden');

    const totalPages = Math.ceil(filtered.length / state.pageSize);
    if (state.currentPage > totalPages) state.currentPage = totalPages;
    if (state.currentPage < 1) state.currentPage = 1;

    const startIdx = (state.currentPage - 1) * state.pageSize;
    const pageRecords = filtered.slice(startIdx, startIdx + state.pageSize);

    dom.paginationInfo.textContent = state.lang === 'ar' 
      ? `صفحة ${state.currentPage} من ${totalPages} (${filtered.length} محل)`
      : `Page ${state.currentPage} sur ${totalPages} (${filtered.length} clients)`;
    dom.btnPrevPage.disabled = state.currentPage <= 1;
    dom.btnNextPage.disabled = state.currentPage >= totalPages;

    dom.clientsTableBody.innerHTML = pageRecords
      .map((client) => {
        const isEligible = isClientRemiseEligible(client);
        const isQuotaNoPillar = isClientQuotaNoPillar(client);
        const isQuickWin = (client.sku_rem > 0 && client.sku_rem <= 3) || isQuotaNoPillar;
        const target = client.msl_target || (client.msl_act + client.sku_rem);

        let barClass = 'bar-gray';
        if (isQuotaNoPillar) barClass = 'bar-amber';
        else if (isEligible) barClass = 'bar-green';
        else if (client.taux_act > 50) barClass = 'bar-blue';
        else if (client.taux_act > 0) barClass = 'bar-amber';

        let remBadgeClass = 'rem-badge-normal';
        let remText = state.lang === 'ar' ? `${client.sku_rem} متبقي` : `${client.sku_rem} restants`;
        if (isEligible) {
          remBadgeClass = 'rem-badge-zero';
          remText = state.lang === 'ar' ? 'تم الهدف' : 'Validé';
        } else if (isQuotaNoPillar) {
          remBadgeClass = 'rem-badge-few';
          remText = state.lang === 'ar' ? '0/7 ركن MTO' : '0/7 pilier MTO';
        } else if (isQuickWin) {
          remBadgeClass = 'rem-badge-few';
        }

        const quickWinBadgeText = isQuotaNoPillar
          ? (state.lang === 'ar' ? 'ينقص ركن MTO' : '1 pilier requis')
          : (state.lang === 'ar' ? 'قريب من 100%' : 'Proche 100%');
        const diagnosticBtnText = state.lang === 'ar' ? 'تشخيص' : 'Diagnostic';

        const safeCode = escapeHtml(client.code);
        const safeNom = escapeHtml(client.nom);
        const safeSeg = escapeHtml(client.segment);

        return `
        <tr data-client-code="${safeCode}">
          <td class="client-code-cell">${safeCode}</td>
          <td>
            <div class="client-name-cell">
              <span>${safeNom}</span>
              ${isQuickWin ? `<span class="client-quick-badge">${quickWinBadgeText}</span>` : ''}
              ${isEligible ? `<span class="text-success font-mono" style="font-size:0.7rem">100%</span>` : ''}
            </div>
          </td>
          <td class="text-center">
            <span class="badge-seg badge-seg-${client.segment.toLowerCase()}">${safeSeg}</span>
          </td>
          <td class="text-right font-mono client-ca-cell">
            ${fmt.currency(client.ca_ttc)}
          </td>
          <td>
            <div class="table-act-wrap">
              <div class="table-act-header">
                <span class="table-act-rate ${isQuotaNoPillar ? 'text-warning' : isEligible ? 'text-success' : ''}">${client.taux_act.toFixed(1)}%</span>
                <span class="table-act-skus" dir="ltr">${client.msl_act} / ${target}</span>
              </div>
              <div class="table-progress-track">
                <div class="table-progress-bar ${barClass}" style="width: ${Math.min(100, client.taux_act)}%"></div>
              </div>
            </div>
          </td>
          <td class="text-center">
            <span class="rem-badge ${remBadgeClass}">
              ${remText}
            </span>
          </td>
          <td class="text-center">
            <button class="btn btn-secondary btn-sm btn-open-modal" data-code="${safeCode}" title="Voir diagnostic">
              <span>${diagnosticBtnText}</span>
            </button>
          </td>
        </tr>
      `;
      })
      .join('');

    // Attach click handlers
    dom.clientsTableBody.querySelectorAll('.btn-open-modal').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        openClientModal(btn.getAttribute('data-code'));
      });
    });

    // Row click (Desktop)
    dom.clientsTableBody.querySelectorAll('tr').forEach((tr) => {
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', (e) => {
        if (e.target.closest('button') || e.target.closest('input')) return;
        const code = tr.getAttribute('data-client-code');
        if (code) openClientModal(code);
      });
    });

    // Mobile Native Flat Hairline Rows
    if (dom.clientsMobileList) {
      dom.clientsMobileList.innerHTML = pageRecords
        .map((client) => {
          const isEligible = isClientRemiseEligible(client);
          const isQuotaNoPillar = isClientQuotaNoPillar(client);
          const isQuickWin = (client.sku_rem > 0 && client.sku_rem <= 3) || isQuotaNoPillar;
          const target = client.msl_target || (client.msl_act + client.sku_rem);

          let barClass = 'bar-gray';
          let pctClass = '';
          if (isQuotaNoPillar) { barClass = 'bar-amber'; pctClass = 'text-warning'; }
          else if (isEligible) { barClass = 'bar-green'; pctClass = 'text-success'; }
          else if (client.taux_act > 50) { barClass = 'bar-green'; pctClass = 'text-success'; }
          else if (client.taux_act > 0) { barClass = 'bar-amber'; pctClass = 'text-warning'; }

          let statusLabel = state.lang === 'ar' ? `${client.sku_rem} متبقي` : `${client.sku_rem} restants`;
          if (isEligible) {
            statusLabel = state.lang === 'ar' ? '100% مؤهل' : '100% Validé';
          } else if (isQuotaNoPillar) {
            statusLabel = state.lang === 'ar'
              ? 'الكوتا مكتملة · ينقص ركن MTO'
              : 'Quota OK · 0/7 pilier MTO';
          } else if (isQuickWin) {
            statusLabel = state.lang === 'ar'
              ? `${client.sku_rem} متبقي · فرصة سريعة`
              : `${client.sku_rem} restants · Opportunité`;
          }

          const safeCode = escapeHtml(client.code);
          const safeNom = escapeHtml(client.nom);
          const safeSeg = escapeHtml(client.segment);

          return `
            <div class="m-row" data-client-code="${safeCode}">
              <span class="m-row-seg badge-seg-${client.segment.toLowerCase()}">${safeSeg}</span>
              <div class="m-row-main">
                <div class="m-row-top">
                  <span class="m-row-title">${safeNom}</span>
                  <span class="m-row-value">${fmt.currency(client.ca_ttc)}</span>
                </div>
                <div class="m-row-bar">
                  <div class="table-progress-bar ${barClass}" style="width: ${Math.min(100, client.taux_act)}%"></div>
                </div>
                <div class="m-row-meta">
                  <div class="m-row-stats">
                    <span class="font-mono font-bold ${pctClass}">${client.taux_act.toFixed(0)}%</span>
                    <span>·</span>
                    <span class="${isQuickWin ? 'text-warning' : isEligible ? 'text-success' : ''}">${statusLabel}</span>
                    <span>(${client.msl_act}/${target})</span>
                  </div>
                  <span class="m-row-code">#${safeCode}</span>
                </div>
              </div>
            </div>
          `;
        })
        .join('');

      dom.clientsMobileList.querySelectorAll('.m-row').forEach((row) => {
        row.addEventListener('click', () => {
          const code = row.getAttribute('data-client-code');
          if (code) openClientModal(code);
        });
      });
    }
  }

  // Client Search & Clear
  dom.clientSearchInput.addEventListener('input', (e) => {
    state.searchQuery = e.target.value;
    if (state.searchQuery) dom.btnClearSearch.classList.remove('hidden');
    else dom.btnClearSearch.classList.add('hidden');
    state.currentPage = 1;
    renderClientsTable();
  });

  dom.btnClearSearch.addEventListener('click', () => {
    dom.clientSearchInput.value = '';
    state.searchQuery = '';
    dom.btnClearSearch.classList.add('hidden');
    state.currentPage = 1;
    renderClientsTable();
  });

  function updateActiveFilterUI() {
    const hasFilter = state.segmentFilter !== 'ALL' || state.smartFilter !== 'ALL';
    if (dom.btnSidebarResetFilters) {
      if (hasFilter) dom.btnSidebarResetFilters.classList.remove('hidden');
      else dom.btnSidebarResetFilters.classList.add('hidden');
    }
    if (dom.activeFilterBadge) {
      if (hasFilter) dom.activeFilterBadge.classList.remove('hidden');
      else dom.activeFilterBadge.classList.add('hidden');
    }
    if (dom.activeFilterSummary) {
      if (!hasFilter) {
        dom.activeFilterSummary.classList.add('hidden');
        dom.activeFilterSummary.textContent = '';
      } else {
        const parts = [];
        if (state.segmentFilter !== 'ALL') {
          parts.push(state.lang === 'ar' ? `الصنف ${state.segmentFilter}` : `Seg ${state.segmentFilter}`);
        }
        if (state.smartFilter !== 'ALL') {
          const activeChip = Array.from(dom.smartChips).find((c) => c.getAttribute('data-smart') === state.smartFilter);
          if (activeChip) {
            const labelSpan = activeChip.querySelector('span:first-child');
            if (labelSpan) parts.push(labelSpan.textContent);
          }
        }
        dom.activeFilterSummary.textContent = parts.join(' · ');
        dom.activeFilterSummary.classList.remove('hidden');
      }
    }
  }

  function resetAllClientFilters() {
    state.searchQuery = '';
    dom.clientSearchInput.value = '';
    dom.btnClearSearch.classList.add('hidden');
    state.segmentFilter = 'ALL';
    dom.segmentFilterPills.forEach((p) => {
      if (p.getAttribute('data-seg') === 'ALL') p.classList.add('active');
      else p.classList.remove('active');
    });
    state.smartFilter = 'ALL';
    dom.smartChips.forEach((c) => {
      if (c.getAttribute('data-smart') === 'ALL') c.classList.add('active');
      else c.classList.remove('active');
    });
    state.currentPage = 1;
    updateActiveFilterUI();
    renderClientsTable();
  }

  // Segment Filter Pills (inside Sidebar)
  dom.segmentFilterPills.forEach((pill) => {
    pill.addEventListener('click', () => {
      dom.segmentFilterPills.forEach((p) => p.classList.remove('active'));
      pill.classList.add('active');
      state.segmentFilter = pill.getAttribute('data-seg');
      state.currentPage = 1;
      updateActiveFilterUI();
      if (state.activeTab !== 'clients') switchTab('clients');
      else renderClientsTable();
      if (window.innerWidth <= 1024) closeSidebar();
    });
  });

  // Sort dropdown (inside Sidebar)
  dom.sortSelect.addEventListener('change', (e) => {
    state.sortKey = e.target.value;
    state.currentPage = 1;
    if (state.activeTab !== 'clients') switchTab('clients');
    else renderClientsTable();
    if (window.innerWidth <= 1024) closeSidebar();
  });

  // Smart Action Chips (inside Sidebar)
  dom.smartChips.forEach((chip) => {
    chip.addEventListener('click', () => {
      dom.smartChips.forEach((c) => c.classList.remove('active'));
      chip.classList.add('active');
      state.smartFilter = chip.getAttribute('data-smart');
      state.currentPage = 1;
      updateActiveFilterUI();
      if (state.activeTab !== 'clients') switchTab('clients');
      else renderClientsTable();
      if (window.innerWidth <= 1024) closeSidebar();
    });
  });

  // Pagination buttons
  dom.btnPrevPage.addEventListener('click', () => {
    if (state.currentPage > 1) {
      state.currentPage--;
      renderClientsTable();
    }
  });

  dom.btnNextPage.addEventListener('click', () => {
    state.currentPage++;
    renderClientsTable();
  });

  dom.btnResetFilters.addEventListener('click', resetAllClientFilters);
  if (dom.btnSidebarResetFilters) {
    dom.btnSidebarResetFilters.addEventListener('click', resetAllClientFilters);
  }

  // =========================================================================
  // CLIENT DRILL-DOWN MODAL & RECOMMENDATIONS (Clean, Cardless, Zero Emojis)
  // =========================================================================
  function openClientModal(clientCode) {
    const client = state.records.find((r) => r.code === clientCode);
    if (!client) return;

    state.selectedClientForModal = client;

    // Header info
    dom.modalClientName.textContent = client.nom;
    dom.modalClientCode.textContent = `#${client.code}`;
    dom.modalClientVendor.textContent = client.vendeur;
    dom.modalClientCA.textContent = fmt.currency(client.ca_ttc);

    dom.modalClientSegBadge.textContent = client.segment;
    dom.modalClientSegBadge.className = `badge-seg badge-seg-${client.segment.toLowerCase()}`;

    const target = client.msl_target || (client.msl_act + client.sku_rem);
    const activatedEntries = Object.entries(client.skus || {});
    const totalBoughtCount = activatedEntries.length;
    const mslAct = client.msl_act;
    const extraBought = Math.max(0, totalBoughtCount - mslAct);
    const totalMissingCount = Math.max(0, state.allSkus.length - totalBoughtCount);
    const mslRemaining = Math.max(0, client.sku_rem);
    const nonMslMissing = Math.max(0, totalMissingCount - mslRemaining);
    const surplus = Math.max(0, mslAct - target);

    // 7 Essential Eligibility Pillars & MTO Evaluation (at least 1 valid MTO pillar required with quota)
    const pillarsStatus = SEVEN_PILLARS.map((pillar) => {
      const matchedEntries = Object.entries(client.skus || {}).filter(
        ([name, qty]) => pillar.matches(name) && Number(qty) > 0
      );
      const maxQty = matchedEntries.length > 0 ? Math.max(...matchedEntries.map(([_, q]) => Number(q))) : 0;
      const isMtoReached = maxQty >= pillar.mto;

      let status = 'missing';
      if (isMtoReached) status = 'valid';
      else if (matchedEntries.length > 0) status = 'insufficient';

      return {
        ...pillar,
        status,
        isValid: isMtoReached,
        maxQty,
        matchedCount: matchedEntries.length,
      };
    });

    const validPillarsCount = pillarsStatus.filter((p) => p.isValid).length;
    client._validPillars = validPillarsCount;
    const hasPillarMto = validPillarsCount >= 1;
    const isRemiseUnlocked = mslRemaining === 0 && mslAct > 0 && hasPillarMto;
    const isQuotaOnly = mslRemaining === 0 && mslAct > 0 && !hasPillarMto;
    const nonValidPillars = pillarsStatus.filter((p) => !p.isValid);

    if (state.lang === 'ar') {
      dom.modalScoreText.innerHTML = `<span dir="ltr">${mslAct} / ${target}</span> <span class="${isQuotaOnly ? 'text-warning' : client.taux_act >= 100 ? 'text-success' : ''}">(${client.taux_act.toFixed(1)}%)</span>`;
      if (dom.modalCatalogBreakdownText) {
        dom.modalCatalogBreakdownText.textContent = `تم شراء ${totalBoughtCount} منتج${extraBought > 0 ? ` · ${extraBought} خارج الكوتا` : ''}`;
      }

      if (isRemiseUnlocked) {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-success';
        dom.modalRemainingText.innerHTML = surplus > 0 ? `تم الهدف <span dir="ltr">(+${surplus})</span>` : 'تم تحقيق 100%';
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = 'الكوتا وشرط MTO محققان لخصم 2%';
        }
      } else if (isQuotaOnly) {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-warning';
        dom.modalRemainingText.textContent = 'مطلوب ركن MTO واحد';
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = 'الكوتا مكتملة · فعّل ركناً واحداً على الأقل من MTO لخصم 2%';
        }
      } else {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-warning';
        dom.modalRemainingText.textContent = `${mslRemaining} متبقي`;
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = hasPillarMto
            ? 'لإكمال الكوتا والتأهل لخصم 2%'
            : 'لإكمال الكوتا (+ ركن MTO واحد على الأقل)';
        }
      }

      state.modalOrderedSubText = `${mslAct} ضمن كوتا MSL${extraBought > 0 ? ` · ${extraBought} إضافية` : ''}`;
      state.modalMissingSubText = mslRemaining > 0
        ? `منها ${mslRemaining} إلزامية لإنهاء الكوتا · ${nonMslMissing} اختيارية`
        : `${totalMissingCount} منتج اختياري متاح في الكتالوج`;
    } else {
      dom.modalScoreText.innerHTML = `<span dir="ltr">${mslAct} / ${target}</span> <span class="${isQuotaOnly ? 'text-warning' : client.taux_act >= 100 ? 'text-success' : ''}">(${client.taux_act.toFixed(1)}%)</span>`;
      if (dom.modalCatalogBreakdownText) {
        dom.modalCatalogBreakdownText.textContent = `${totalBoughtCount} commandés${extraBought > 0 ? ` · ${extraBought} hors quota` : ''}`;
      }

      if (isRemiseUnlocked) {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-success';
        dom.modalRemainingText.textContent = surplus > 0 ? `Validé (+${surplus})` : 'Validé (100%)';
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = 'Quota + pilier MTO validés (Remise 2%)';
        }
      } else if (isQuotaOnly) {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-warning';
        dom.modalRemainingText.textContent = '1 pilier MTO requis';
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = 'Quota atteint · validez au moins 1 pilier MTO pour la remise 2%';
        }
      } else {
        dom.modalRemainingText.className = 'scorecard-value font-mono text-warning';
        dom.modalRemainingText.textContent = `${mslRemaining} restant(s)`;
        if (dom.modalRemainingSubText) {
          dom.modalRemainingSubText.textContent = hasPillarMto
            ? 'Pour débloquer la remise 2%'
            : 'Pour atteindre le quota (+ 1 pilier MTO requis)';
        }
      }

      state.modalOrderedSubText = `${mslAct} dans le quota MSL${extraBought > 0 ? ` · ${extraBought} hors quota` : ''}`;
      state.modalMissingSubText = mslRemaining > 0
        ? `dont ${mslRemaining} obligatoires · ${nonMslMissing} optionnels`
        : `${totalMissingCount} articles optionnels au catalogue`;
    }

    dom.modalProgressBar.style.width = `${Math.min(100, client.taux_act)}%`;
    dom.modalProgressBar.className = `progress-bar-fill ${isQuotaOnly ? 'bar-amber' : 'bar-green'}`;

    if (dom.modalPillarsStatusBadge) {
      if (hasPillarMto) {
        dom.modalPillarsStatusBadge.className = 'pillars-status-badge eligible';
        dom.modalPillarsStatusBadge.textContent = state.lang === 'ar'
          ? `${validPillarsCount} / 7 محققة · شرط MTO مكتمل`
          : `${validPillarsCount} / 7 validé(s) · Condition MTO OK`;
      } else {
        const insuffCount = nonValidPillars.filter((p) => p.status === 'insufficient').length;
        dom.modalPillarsStatusBadge.className = 'pillars-status-badge incomplete';
        if (state.lang === 'ar') {
          dom.modalPillarsStatusBadge.textContent = insuffCount > 0
            ? `0 / 7 · ${insuffCount} أقل من MTO · مطلوب ركن واحد`
            : '0 / 7 · مطلوب ركن MTO واحد على الأقل';
        } else {
          dom.modalPillarsStatusBadge.textContent = insuffCount > 0
            ? `0 / 7 · ${insuffCount} sous MTO · 1 pilier requis`
            : '0 / 7 · Au moins 1 pilier MTO requis';
        }
      }
    }

    if (dom.modalPillarsGrid) {
      dom.modalPillarsGrid.innerHTML = pillarsStatus
        .map((p) => {
          const name = state.lang === 'ar' ? p.nameAr : p.nameFr;
          const mtoTag = state.lang === 'ar' ? p.mtoDisplayAr : p.mtoDisplayFr;
          const ruleText = state.lang === 'ar' ? p.ruleAr : p.ruleFr;

          let iconSvg = SVG_ICONS.circle;
          let valText = state.lang === 'ar' ? 'ناقص' : 'Manque';
          if (p.status === 'valid') {
            iconSvg = SVG_ICONS.checkCircle;
            valText = fmt.tonnage(p.maxQty);
          } else if (p.status === 'insufficient') {
            iconSvg = SVG_ICONS.alertCircle;
            valText = `${fmt.tonnage(p.maxQty)} < ${mtoTag}`;
          }

          return `
            <div class="pillar-row ${p.status}" title="${name} — ${ruleText}">
              <div class="pillar-row-left">
                ${iconSvg}
                <div class="pillar-row-text">
                  <span class="pillar-row-name">${name}</span>
                  <span class="pillar-row-mto">≥ ${mtoTag}</span>
                </div>
              </div>
              <span class="pillar-row-val">${valText}</span>
            </div>
          `;
        })
        .join('');
    }

    // Activated & Missing SKUs
    state.currentModalActivatedEntries = activatedEntries.sort((a, b) => b[1] - a[1]);

    const segmentPeers = state.records.filter((r) => r.segment === client.segment && r.code !== client.code);
    const peerSkuPopularity = {};

    segmentPeers.forEach((peer) => {
      Object.keys(peer.skus || {}).forEach((skuName) => {
        peerSkuPopularity[skuName] = (peerSkuPopularity[skuName] || 0) + 1;
      });
    });

    const missingSkus = state.allSkus
      .filter((skuName) => !client.skus[skuName])
      .map((skuName) => {
        const belongsToPillar = nonValidPillars.find((p) => p.matches(skuName));
        return {
          name: skuName,
          belongsToPillar,
          peerBuyerCount: peerSkuPopularity[skuName] || 0,
          peerPenetration: segmentPeers.length > 0 ? ((peerSkuPopularity[skuName] || 0) / segmentPeers.length) * 100 : 0,
        };
      })
      .sort((a, b) => {
        if (!hasPillarMto) {
          if (a.belongsToPillar && !b.belongsToPillar) return -1;
          if (!a.belongsToPillar && b.belongsToPillar) return 1;
        }
        return b.peerBuyerCount - a.peerBuyerCount;
      });

    state.currentModalMissingSkus = missingSkus;

    // Reset modal SKU tab & search
    state.modalSkuTab = 'ordered';
    state.modalSkuSearchQuery = '';
    if (dom.modalSkuSearch) dom.modalSkuSearch.value = '';
    if (dom.modalActiveSkusCount) dom.modalActiveSkusCount.textContent = state.currentModalActivatedEntries.length;
    if (dom.modalMissingSkusCount) dom.modalMissingSkusCount.textContent = state.currentModalMissingSkus.length;
    setModalSkuTab('ordered');

    // Clean Top 3 Priorities (Distinct pillars first so it doesn't repeat the same brand 3x if multiple pillars are missing!)
    const pickedTop = [];
    const seenPillars = new Set();
    for (const sku of missingSkus) {
      if (pickedTop.length >= 3) break;
      if (sku.belongsToPillar && seenPillars.has(sku.belongsToPillar.id)) continue;
      if (sku.belongsToPillar) seenPillars.add(sku.belongsToPillar.id);
      pickedTop.push(sku);
    }
    for (const sku of missingSkus) {
      if (pickedTop.length >= 3) break;
      if (!pickedTop.includes(sku)) pickedTop.push(sku);
    }

    if (pickedTop.length > 0) {
      dom.modalPitchRecommendations.innerHTML = pickedTop
        .map((sku, idx) => {
          const p = sku.belongsToPillar;
          const tagHtml = p
            ? `<span class="pitch-tag">${state.lang === 'ar' ? p.nameAr : p.nameFr} · ≥ ${state.lang === 'ar' ? p.mtoDisplayAr : p.mtoDisplayFr}</span>`
            : `<span class="pitch-tag">${sku.peerPenetration.toFixed(0)}% ${state.lang === 'ar' ? 'الصنف ' + client.segment : 'Seg ' + client.segment}</span>`;
          const subText = p
            ? (!hasPillarMto
                ? (state.lang === 'ar'
                    ? `يُفعّل ركن ${p.nameAr} (يحقق شرط MTO لخصم 2%)`
                    : `Valide le pilier ${p.nameFr} (débloque la condition MTO 2%)`)
                : (state.lang === 'ar'
                    ? `ركن ${p.nameAr} غير مفعّل · فرصة مبيعات إضافية`
                    : `Pilier ${p.nameFr} non détenu · opportunité de volume`))
            : (state.lang === 'ar'
                ? `يشتريه ${sku.peerPenetration.toFixed(0)}% من محلات نفس الصنف`
                : `Commandé par ${sku.peerPenetration.toFixed(0)}% des magasins du segment ${client.segment}`);

          return `
            <div class="pitch-row">
              <span class="pitch-num">${idx + 1}</span>
              <div class="pitch-content">
                <div class="pitch-head">
                  <span class="pitch-name">${escapeHtml(sku.name)}</span>
                  ${tagHtml}
                </div>
                <span class="pitch-sub">${subText}</span>
              </div>
            </div>
          `;
        })
        .join('');
    } else {
      dom.modalPitchRecommendations.innerHTML = `
        <div class="text-success" style="font-size:0.84rem; font-weight:600; padding:8px 0;">
          ${state.lang === 'ar' ? 'هذا المحل حقق جميع المنتجات المقترحة لصنفه.' : "Ce client détient l'ensemble des références de son segment."}
        </div>
      `;
    }

    dom.clientModal.classList.remove('hidden');
  }

  function setModalSkuTab(tab) {
    state.modalSkuTab = tab;
    if (dom.modalSkuTabBtns) {
      dom.modalSkuTabBtns.forEach((btn) => {
        if (btn.getAttribute('data-modal-tab') === tab) btn.classList.add('active');
        else btn.classList.remove('active');
      });
    }
    if (dom.modalSkuTabSub) {
      dom.modalSkuTabSub.textContent = tab === 'ordered' ? (state.modalOrderedSubText || '') : (state.modalMissingSubText || '');
    }
    renderModalSkuList();
  }

  function renderModalSkuList() {
    if (!dom.modalSkuList) return;
    const q = fmt.stripAccents((state.modalSkuSearchQuery || '').toLowerCase());

    if (state.modalSkuTab === 'ordered') {
      let filtered = state.currentModalActivatedEntries || [];
      if (q) filtered = filtered.filter(([name]) => fmt.stripAccents(name.toLowerCase()).includes(q));
      if (filtered.length === 0) {
        const emptyMsg = q
          ? (i18n[state.lang]?.modalNoSkuFound || 'Aucun article trouvé')
          : (state.lang === 'ar' ? 'لم يشترِ هذا المحل أي منتج بعد.' : 'Aucun article commandé.');
        dom.modalSkuList.innerHTML = `<p class="text-muted" style="font-size:0.8rem; padding:12px 2px;">${emptyMsg}</p>`;
      } else {
        dom.modalSkuList.innerHTML = filtered
          .map(([name, amount]) => `
            <div class="sku-card-row">
              <span class="sku-card-name">${escapeHtml(name)}</span>
              <span class="sku-card-val is-ordered">${fmt.tonnage(amount)}</span>
            </div>
          `)
          .join('');
      }
    } else {
      let filtered = state.currentModalMissingSkus || [];
      if (q) filtered = filtered.filter((item) => fmt.stripAccents(item.name.toLowerCase()).includes(q));
      if (filtered.length === 0) {
        const emptyMsg = q
          ? (i18n[state.lang]?.modalNoSkuFound || 'Aucun article trouvé')
          : (state.lang === 'ar' ? 'لا توجد منتجات ناقصة.' : 'Aucun article manquant.');
        dom.modalSkuList.innerHTML = `<p class="text-muted" style="font-size:0.8rem; padding:12px 2px;">${emptyMsg}</p>`;
      } else {
        dom.modalSkuList.innerHTML = filtered
          .map((item) => `
            <div class="sku-card-row">
              <span class="sku-card-name">${escapeHtml(item.name)}</span>
              <span class="sku-card-val">${item.peerPenetration.toFixed(0)}%</span>
            </div>
          `)
          .join('');
      }
    }
  }

  if (dom.modalSkuTabBtns) {
    dom.modalSkuTabBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        setModalSkuTab(btn.getAttribute('data-modal-tab'));
      });
    });
  }

  if (dom.modalSkuSearch) {
    dom.modalSkuSearch.addEventListener('input', (e) => {
      state.modalSkuSearchQuery = e.target.value;
      renderModalSkuList();
    });
  }

  function closeClientModal() {
    dom.clientModal.classList.add('hidden');
    state.selectedClientForModal = null;
  }

  dom.btnCloseModal.addEventListener('click', closeClientModal);
  dom.btnCloseModalBottom.addEventListener('click', closeClientModal);
  dom.clientModal.addEventListener('click', (e) => {
    if (e.target === dom.clientModal) closeClientModal();
  });

  dom.btnShareWhatsAppClient.addEventListener('click', () => {
    if (!state.selectedClientForModal) return;
    const c = state.selectedClientForModal;
    const target = c.msl_target || (c.msl_act + c.sku_rem);
    const validPillars = countValidPillars(c);
    const eligible = isClientRemiseEligible(c);
    const statusFr = eligible ? 'Éligible Remise 2%' : (isClientQuotaNoPillar(c) ? 'Quota OK · 1 pilier MTO requis' : `${c.sku_rem} article(s) manquant(s)`);
    const statusAr = eligible ? 'مؤهل لخصم 2%' : (isClientQuotaNoPillar(c) ? 'الكوتا مكتملة · مطلوب ركن MTO واحد' : `متبقي ${c.sku_rem} منتج`);
    const text = state.lang === 'ar'
      ? `*بيانات المحل - ${c.nom}* (#${c.code})\n` +
        `*الصنف :* ${c.segment} (الهدف ${target} منتج)\n` +
        `*المبيعات :* ${fmt.currency(c.ca_ttc)}\n` +
        `*تفعيل MSL :* ${c.msl_act}/${target} (${c.taux_act.toFixed(1)}%)\n` +
        `*أركان MTO المحققة :* ${validPillars}/7\n` +
        `*حالة الخصم (2%) :* ${statusAr}\n`
      : `*FICHE CLIENT - ${c.nom}* (#${c.code})\n` +
        `*Segment :* ${c.segment} (Objectif ${target} SKUs)\n` +
        `*CA Réalisé :* ${fmt.currency(c.ca_ttc)}\n` +
        `*Activation MSL :* ${c.msl_act}/${target} (${c.taux_act.toFixed(1)}%)\n` +
        `*Piliers MTO validés :* ${validPillars}/7\n` +
        `*Statut Remise 2% :* ${statusFr}\n`;

    copyToClipboard(text)
      .then(() => {
        showToast(state.lang === 'ar' ? 'تم نسخ بيانات المحل لواتساب.' : 'Fiche copiée pour WhatsApp.', 'success');
      })
      .catch(() => {
        showToast(state.lang === 'ar' ? 'تعذر النسخ إلى الحافظة.' : 'Impossible de copier dans le presse-papiers.', 'danger');
      });
  });

  // =========================================================================
  // TAB 2: PROFILE (KPIs & Segment Breakdown for Active Vendor)
  // =========================================================================
  function renderProfileView() {
    const vendorRecords = getVendorRecords();
    const kpis = computeKPIs(vendorRecords);
    updateKPIDisplay(kpis);

    if (dom.profileVendorName) dom.profileVendorName.textContent = state.activeVendor || '—';
    if (dom.profileAgencyName) {
      const agency = vendorRecords[0]?.agence || '';
      dom.profileAgencyName.textContent = agency ? agency.toUpperCase() : '';
    }

    if (!dom.profileSegmentBreakdown) return;
    const segments = ['A', 'B', 'C', 'D'];
    const clientWord = state.lang === 'ar' ? 'محل' : 'clients';
    const segPrefix = state.lang === 'ar' ? 'الصنف' : 'Segment';

    dom.profileSegmentBreakdown.innerHTML = segments
      .map((seg) => {
        const segRecs = vendorRecords.filter((r) => r.segment === seg);
        const segKpis = computeKPIs(segRecs);
        const barClass = segKpis.activationRate >= 50 ? 'bar-green' : segKpis.activationRate > 0 ? 'bar-amber' : 'bar-gray';
        return `
          <div class="profile-seg-row" data-seg="${seg}">
            <div class="profile-seg-left">
              <span class="badge-seg badge-seg-${seg.toLowerCase()}">${seg}</span>
              <div>
                <div class="font-bold" style="font-size:0.86rem">${segPrefix} ${seg}</div>
                <div class="text-muted" style="font-size:0.74rem">${segRecs.length} ${clientWord}</div>
              </div>
            </div>
            <div class="profile-seg-bar-wrap">
              <div class="table-progress-track">
                <div class="table-progress-bar ${barClass}" style="width:${Math.min(100, segKpis.activationRate)}%"></div>
              </div>
            </div>
            <div class="profile-seg-right">
              <span class="font-mono font-bold">${fmt.currency(segKpis.totalCA)}</span>
              <span class="font-mono font-bold ${segKpis.activationRate >= 50 ? 'text-success' : 'text-warning'}">${fmt.pct(segKpis.activationRate)}</span>
            </div>
          </div>
        `;
      })
      .join('');

    dom.profileSegmentBreakdown.querySelectorAll('.profile-seg-row').forEach((row) => {
      row.addEventListener('click', () => {
        const seg = row.getAttribute('data-seg');
        state.segmentFilter = seg;
        dom.segmentFilterPills.forEach((p) => {
          if (p.getAttribute('data-seg') === seg) p.classList.add('active');
          else p.classList.remove('active');
        });
        state.currentPage = 1;
        updateActiveFilterUI();
        switchTab('clients');
      });
    });
  }

  // =========================================================================
  // TAB 3: AGENCY RANK (Shows ONLY the active vendor's row and rank)
  // =========================================================================
  function renderLeaderboard() {
    if (!state.activeVendor) {
      dom.leaderboardGrid.innerHTML = '';
      return;
    }

    const activeRecords = getVendorRecords();
    const activeAgency = activeRecords[0]?.agence || '';
    if (dom.agencyBadgeName && activeAgency) {
      dom.agencyBadgeName.textContent = activeAgency.toUpperCase();
    }

    // Rank among ALL vendors in the dataset (sorted by total CA descending)
    const ranked = state.vendors.map((v) => {
      const recs = state.records.filter((r) => r.vendeur === v);
      return { name: v, ...computeKPIs(recs) };
    });

    ranked.sort((a, b) => b.totalCA - a.totalCA);

    const myIdx = ranked.findIndex((v) => v.name === state.activeVendor);
    if (myIdx === -1) {
      dom.leaderboardGrid.innerHTML = '';
      return;
    }

    const me = ranked[myIdx];
    const totalPeers = ranked.length;
    const rankNum = myIdx + 1;
    let rankClass = 'rank-default';
    if (myIdx === 0) rankClass = 'rank-gold';
    else if (myIdx === 1) rankClass = 'rank-silver';
    else if (myIdx === 2) rankClass = 'rank-bronze';

    const rankOfLabel = state.lang === 'ar'
      ? `الرتبة ${rankNum} من أصل ${totalPeers}`
      : `Rang ${rankNum} sur ${totalPeers}`;

    dom.leaderboardGrid.innerHTML = `
      <div class="leaderboard-row current-vendor" style="cursor:default">
        <div class="leaderboard-left">
          <div class="leaderboard-rank-badge ${rankClass}">#${rankNum}</div>
          <div class="leaderboard-info">
            <div class="leaderboard-vendor-name">
              <span>${escapeHtml(me.name)}</span>
            </div>
            <div class="leaderboard-sub">
              <span>${rankOfLabel}</span>
              <span>·</span>
              <span>${me.totalClients} ${state.lang === 'ar' ? 'محل' : 'clients'}</span>
              <span>·</span>
              <span class="text-success">${me.clients100} (100%)</span>
              <span>·</span>
              <span class="text-warning">${me.quickWins} ≤3</span>
            </div>
          </div>
        </div>
        <div class="leaderboard-metrics">
          <div class="lead-metric">
            <div class="lead-stat-val">${fmt.currency(me.totalCA)}</div>
            <div class="lead-stat-lbl">${state.lang === 'ar' ? 'المبيعات' : 'CA TTC'}</div>
          </div>
          <div class="lead-metric">
            <div class="lead-stat-val text-success">${fmt.pct(me.activationRate)}</div>
            <div class="lead-stat-lbl">MSL</div>
          </div>
        </div>
      </div>
    `;
  }

  // =========================================================================
  // VIEW TABS SWITCHER (Clients / Profile / Agency)
  // =========================================================================
  function updatePageHeaderTitle() {
    if (!dom.pageHeaderTitle) return;
    const t = i18n[state.lang] || i18n.fr;
    if (state.activeTab === 'profile') dom.pageHeaderTitle.textContent = t.navProfileShort;
    else if (state.activeTab === 'leaderboard') dom.pageHeaderTitle.textContent = t.navAgencyShort;
    else dom.pageHeaderTitle.textContent = t.navClientsShort;
  }

  function switchTab(tabId) {
    state.activeTab = tabId;
    updatePageHeaderTitle();

    [dom.tabBtns, dom.sidebarTabBtns, dom.bottomTabBtns].forEach((list) => {
      if (!list) return;
      list.forEach((btn) => {
        if (btn.getAttribute('data-tab') === tabId) btn.classList.add('active');
        else btn.classList.remove('active');
      });
    });

    dom.tabPaneClients.classList.add('hidden');
    if (dom.tabPaneProfile) dom.tabPaneProfile.classList.add('hidden');
    dom.tabPaneLeaderboard.classList.add('hidden');

    if (tabId === 'clients') {
      dom.tabPaneClients.classList.remove('hidden');
      renderClientsTable();
    } else if (tabId === 'profile') {
      if (dom.tabPaneProfile) dom.tabPaneProfile.classList.remove('hidden');
      renderProfileView();
    } else if (tabId === 'leaderboard') {
      dom.tabPaneLeaderboard.classList.remove('hidden');
      renderLeaderboard();
    }

    if (window.innerWidth <= 1024) {
      closeSidebar();
      if (dom.mainWorkspace) dom.mainWorkspace.scrollTop = 0;
      window.scrollTo({ top: 0, behavior: 'instant' });
    }
  }

  [dom.tabBtns, dom.sidebarTabBtns, dom.bottomTabBtns].forEach((list) => {
    if (!list) return;
    list.forEach((btn) => {
      btn.addEventListener('click', () => {
        switchTab(btn.getAttribute('data-tab'));
      });
    });
  });

  // =========================================================================
  // RENDER COMPLETE ACTIVE VENDOR VIEW
  // =========================================================================
  function renderCurrentVendorView() {
    const vendorRecords = getVendorRecords();
    const kpis = computeKPIs(vendorRecords);
    updateKPIDisplay(kpis);
    updateSmartFilterCounts(vendorRecords);
    updateActiveFilterUI();

    if (state.activeTab === 'clients') renderClientsTable();
    else if (state.activeTab === 'profile') renderProfileView();
    else if (state.activeTab === 'leaderboard') renderLeaderboard();
  }

  // =========================================================================
  // EXPORT TO CLEAN MULTI-SHEET VENDOR EXCEL (.XLSX)
  // =========================================================================
  function exportFilteredVendorExcel() {
    const vendorRecords = getVendorRecords();
    if (vendorRecords.length === 0) {
      showToast(state.lang === 'ar' ? 'لا توجد بيانات للتصدير.' : 'Aucune donnée à exporter.', 'warning');
      return;
    }

    if (typeof XLSX === 'undefined') {
      showToast('Bibliothèque Excel indisponible.', 'danger');
      return;
    }

    // Sheet 1: Vendor Summary
    const summaryRows = vendorRecords.map((r) => {
      const target = r.msl_target || (r.msl_act + r.sku_rem);
      const validPillars = countValidPillars(r);
      return {
        'Code Client': r.code,
        'Nom Client': r.nom,
        Segment: r.segment,
        'CA TTC (MAD)': r.ca_ttc,
        'MSL Active': r.msl_act,
        'Taux Activation (%)': r.taux_act,
        'Objectif Segment': target,
        'SKUs Restants': r.sku_rem,
        'Piliers MTO Valides': `${validPillars}/7`,
        'Eligible Remise 2%': isClientRemiseEligible(r) ? 'Oui' : 'Non',
        'Articles Commandes (Kg)': Object.entries(r.skus)
          .map(([k, v]) => `${k} (${fmt.tonnage(v)})`)
          .join(', '),
      };
    });

    // Sheet 2: Detailed MSL Matrix
    const matrixRows = vendorRecords.map((r) => {
      const row = {
        Agence: r.agence,
        Vendeur: r.vendeur,
        'Code Client': r.code,
        SEGMENT: r.segment,
        'Nombre MSL Activé': r.msl_act,
        "Taux d'activation": (r.taux_act / 100).toFixed(4),
        'Nbr Sku restant': r.sku_rem,
        'CA  TTC': r.ca_ttc,
        'Nom Client': r.nom,
      };
      state.allSkus.forEach((sku) => {
        row[sku] = r.skus[sku] !== undefined ? r.skus[sku] : '';
      });
      return row;
    });

    const workbook = XLSX.utils.book_new();

    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(workbook, wsSummary, 'Synthese Vendeur');

    const wsMatrix = XLSX.utils.json_to_sheet(matrixRows);
    XLSX.utils.book_append_sheet(workbook, wsMatrix, 'Matrice Detaillee MSL');

    const cleanVendorName = (state.activeVendor === 'ALL' ? 'Agence_Globale' : state.activeVendor)
      .replace(/\s+/g, '_')
      .replace(/[^a-zA-Z0-9_]/g, '');

    const outFileName = `Suivi_MSL_${cleanVendorName}.xlsx`;
    XLSX.writeFile(workbook, outFileName);
    showToast(state.lang === 'ar' ? `تم تصدير الملف بنجاح : ${outFileName}` : `Fichier exporté avec 2 feuilles : ${outFileName}`, 'success');
  }

  dom.btnExportVendorExcel.addEventListener('click', () => {
    closeSidebar();
    exportFilteredVendorExcel();
  });

  dom.btnPrintRouteSheet.addEventListener('click', () => {
    closeSidebar();
    setTimeout(() => window.print(), 220);
  });

  dom.btnCopyDailySummary.addEventListener('click', () => {
    closeSidebar();
    const vendorRecords = getVendorRecords();
    const kpis = computeKPIs(vendorRecords);
    const vendorName = state.activeVendor || 'Vendeur';

    const summary = state.lang === 'ar'
      ? `*ملخص التتبع التجاري MSL*\n` +
        `*البائع :* ${vendorName}\n` +
        `*المحلات :* ${vendorRecords.length} محل (${kpis.activeClients} نشط)\n` +
        `*المبيعات الكلية :* ${fmt.currency(kpis.totalCA)}\n` +
        `*نسبة MSL :* ${fmt.pct(kpis.activationRate)} (${fmt.int(kpis.mslActSum)}/${fmt.int(kpis.mslTargetSum)} منتج)\n` +
        `*محلات 100% :* ${kpis.clients100} محل\n` +
        `*فرص سريعة (≤3) :* ${kpis.quickWins} محل\n` +
        `\n_Vento MSL_`
      : `*POINT D'ACTIVITÉ SUIVI MSL*\n` +
        `*Vendeur :* ${vendorName}\n` +
        `*Portefeuille :* ${vendorRecords.length} clients (${kpis.activeClients} actifs)\n` +
        `*Chiffre d'Affaires :* ${fmt.currency(kpis.totalCA)}\n` +
        `*Taux MSL :* ${fmt.pct(kpis.activationRate)} (${fmt.int(kpis.mslActSum)}/${fmt.int(kpis.mslTargetSum)} SKUs)\n` +
        `*100% Validés :* ${kpis.clients100} clients\n` +
        `*Opportunités Rapides (≤3 restants) :* ${kpis.quickWins} clients\n` +
        `\n_Vento MSL_`;

    copyToClipboard(summary)
      .then(() => {
        showToast(state.lang === 'ar' ? 'تم نسخ التقرير لواتساب !' : 'Résumé WhatsApp copié !', 'success');
      })
      .catch(() => {
        showToast(state.lang === 'ar' ? 'تعذر النسخ إلى الحافظة.' : 'Impossible de copier dans le presse-papiers.', 'danger');
      });
  });

  // =========================================================================
  // FILE UPLOAD & DRAG AND DROP
  // =========================================================================
  function handleFileInput(file) {
    if (!file) return;
    closeSidebar();
    const t = i18n[state.lang] || i18n.fr;
    showLoader(t.loadingFile);
    const reader = new FileReader();
    reader.onload = function (e) {
      // Yield a paint frame so the loading screen renders smoothly before heavy Excel parsing
      setTimeout(() => {
        parseExcelData(e.target.result, file.name);
      }, 30);
    };
    reader.onerror = function () {
      hideLoader();
      showToast(state.lang === 'ar' ? 'خطأ في قراءة الملف.' : 'Erreur de lecture du fichier.', 'danger');
    };
    reader.readAsArrayBuffer(file);
  }

  dom.excelFileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFileInput(e.target.files[0]);
      e.target.value = '';
    }
  });

  dom.excelFileInputDrop.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFileInput(e.target.files[0]);
      e.target.value = '';
    }
  });

  ['dragenter', 'dragover'].forEach((eventName) => {
    dom.dropZoneArea.addEventListener(eventName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dom.dropZoneArea.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach((eventName) => {
    dom.dropZoneArea.addEventListener(eventName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dom.dropZoneArea.classList.remove('dragover');
    });
  });

  dom.dropZoneArea.addEventListener('drop', (e) => {
    const dt = e.dataTransfer;
    const file = dt.files[0];
    if (file) handleFileInput(file);
  });

  // =========================================================================
  // PWA SERVICE WORKER & PHONE INSTALLATION
  // =========================================================================
  let deferredInstallPrompt = null;

  function setupOfflinePwa() {
    // On localhost, unregister any old Service Worker and clear caches so updates show immediately
    const isLocalhost = window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1';
    if ('serviceWorker' in navigator) {
      if (isLocalhost) {
        navigator.serviceWorker.getRegistrations().then((regs) => {
          regs.forEach((reg) => reg.unregister());
        });
        if ('caches' in window) {
          caches.keys().then((keys) => keys.forEach((k) => caches.delete(k)));
        }
      } else {
        window.addEventListener('load', () => {
          navigator.serviceWorker.register('./sw.js').catch((err) => {
            console.warn('ServiceWorker registration skipped:', err);
          });
        });
      }
    }

    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      window.navigator.standalone === true;

    if (isStandalone) {
      if (dom.btnInstallPwa) dom.btnInstallPwa.classList.add('hidden');
      return;
    }

    // Android / Desktop Chrome native install prompt
    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      deferredInstallPrompt = e;
      if (dom.btnInstallPwa) {
        dom.btnInstallPwa.classList.remove('hidden');
      }
    });

    // iOS Safari detection (shows install helper since iOS uses Share -> Add to Home Screen)
    const isIos = /iphone|ipad|ipod/i.test(window.navigator.userAgent);
    if (isIos && dom.btnInstallPwa) {
      dom.btnInstallPwa.classList.remove('hidden');
    }

    if (dom.btnInstallPwa) {
      dom.btnInstallPwa.addEventListener('click', async () => {
        if (deferredInstallPrompt) {
          deferredInstallPrompt.prompt();
          const { outcome } = await deferredInstallPrompt.userChoice;
          if (outcome === 'accepted') {
            dom.btnInstallPwa.classList.add('hidden');
          }
          deferredInstallPrompt = null;
        } else if (isIos) {
          showToast(
            state.lang === 'ar'
              ? 'لتثبيت التطبيق على آيفون: اضغط على زر المشاركة ثم اختر "إضافة إلى الشاشة الرئيسية"'
              : 'Sur iPhone : appuyez sur Partager puis sur "Sur l\'écran d\'accueil"',
            'info',
            6000
          );
        }
      });
    }

    window.addEventListener('appinstalled', () => {
      deferredInstallPrompt = null;
      if (dom.btnInstallPwa) dom.btnInstallPwa.classList.add('hidden');
      showToast(
        state.lang === 'ar'
          ? 'تم تثبيت التطبيق بنجاح! يعمل الآن بدون إنترنت.'
          : 'Application installée ! Fonctionne désormais sans internet.',
        'success',
        4000
      );
    });
  }

  // =========================================================================
  // INITIALIZATION
  // =========================================================================
  function init() {
    applyTheme(state.theme);
    applyLanguage(state.lang);
    setupInfoPopovers();
    setupOfflinePwa();

    // Restore dataset permanently saved on the phone (IndexedDB / localStorage)
    loadPersistentDataset()
      .then((data) => {
        if (data && data.records && data.records.length > 0) {
          loadDatasetIntoApp(data.records, data.allSkus, data.fileName, { isFreshUpload: false });
        }
      })
      .catch(() => {})
      .finally(() => {
        hideLoader();
      });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
