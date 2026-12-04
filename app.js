(() => {
  "use strict";

  const DATA = window.RDUE_DATA;
  const STORAGE = {
    favorites: "rdue-assistant-favorites-v1",
    history: "rdue-assistant-history-v1",
    compare: "rdue-assistant-compare-v1",
    language: "rdue-assistant-language-v1"
  };
  const $ = (id) => document.getElementById(id);
  const statusEl = $("status");
  let statusTimer;
  const translations = {
    fr: {
      brandSubtitle: "Assistant douanier", languageLabel: "Langue", tabsLabel: "Sections de l'application",
      annexOne: "Annexe I", customsDeclaration: "Déclaration en douane",
      tabProducts: "Produits", tabDocuments: "Codes documentaires", tabFavorites: "Favoris", tabCompare: "Comparaison", tabHistory: "Historique", tabAbout: "À propos",
      searchTitle: "Rechercher un produit", searchSubtitle: "Codes douaniers, désignations et matières premières",
      productSearchLabel: "Rechercher un code ou un produit", productSearchPlaceholder: "Ex. 0901, pneumatiques, bois scié…", enterKey: "Entrée",
      familyLabel: "Matière première", dateLabel: "Date d'application", sortLabel: "Trier par",
      allFamilies: "Toutes les matières", allDates: "Toutes les dates", sortRelevance: "Pertinence", sortCode: "Code", sortFamily: "Famille", sortDate: "Date",
      exOnly: "EX uniquement", conditionsOnly: "Avec exclusions / conditions", reset: "Réinitialiser",
      productResultsHint: "Choisissez une ligne pour consulter sa fiche.", code: "Code", family: "Matière", date: "Date",
      productDesignation: "Désignation française indicative", productCardTitle: "Fiche produit",
      productCardHint: "Saisissez un code (0901, 4011…) ou un mot-clé (café, pneus, bois).", exportCsv: "Exporter les résultats en CSV",
      documentsTitle: "Codes documentaires", documentsSubtitle: "Déclarations et codes libératoires",
      documentSearchLabel: "Rechercher un code documentaire", documentSearchPlaceholder: "Ex. C716, Y129, échantillons, réimportation…",
      typeLabel: "Type", regimeLabel: "Régime", allTypes: "Tous les types", declaration: "Déclaration", release: "Libératoire",
      allRegimes: "Tous les régimes", import: "Importation", export: "Exportation", reimport: "Réimportation",
      documentResultsHint: "Le code à utiliser dépend de la situation réelle.", documentCardTitle: "Code documentaire",
      documentCardHint: "Choisissez un code pour consulter son intitulé et ses conditions d'utilisation.",
      savedLocally: "Enregistrés sur cet appareil", favoritesTitle: "Favoris", favoritesSubtitle: "Les favoris restent dans ce navigateur.",
      upToThree: "Jusqu'à 3 produits", compareTitle: "Comparaison", clearComparison: "Vider la comparaison",
      recentSearches: "20 recherches récentes", historyTitle: "Historique", clearHistory: "Effacer l'historique",
      guidanceAndLimits: "Repères et limites", aboutTitle: "À propos de l'outil", helpTopics: "Rubriques d'aide",
      helpCommodities: "Les 7 matières premières", helpCodes: "Code normal et code EX", helpProcess: "Diligence raisonnable", helpDates: "Dates et vérifications",
      footerDisclaimer: "Outil de recherche documentaire. Il ne détermine pas l'assujettissement d'une marchandise.",
      footerTranslation: "Traductions françaises indicatives, non officielles.",
      datasetSummary: "{products} produits · {documents} codes documentaires",
      resultCount: "{count} résultat{plural} sur {total} lignes", noResults: "Aucun résultat",
      noProductMatches: "Essayez un code ou un mot-clé plus court, ou retirez un filtre.",
      enterProductHint: "Saisissez un code douanier ou un mot-clé, puis ajustez les filtres.",
      noDocuments: "Aucun code trouvé", tryDocumentSearch: "Essayez un code (C716, Y129) ou un autre mot-clé.",
      tryDocumentFilter: "Essayez un code documentaire ou retirez un filtre.",
      removeFavorite: "Retirer des favoris", addFavorite: "Ajouter aux favoris", compare: "Comparer", copy: "Copier", print: "Imprimer",
      exWarning: "Attention : code EX. Vérifiez la composition et les caractéristiques du produit avant de conclure à son assujettissement au RDUE.",
      normalCodeWarning: "Code repris à l'annexe I sans mention EX, sous réserve des conditions applicables. Cet outil ne détermine pas si un produit est assujetti.",
      exclusionsCount: "Exclusions mentionnées pour cette ligne : {count}. Consultez le détail ci-dessous.",
      noExclusions: "Aucune exclusion mentionnée pour cette ligne. Les notes de famille et la note générale (5) restent à vérifier.",
      laterDateWarning: "Date d'application distincte : 30/12/2027. La base source demande de confirmer l'état de l'annexe I.",
      sourceDateWarning: "Date de la source : 30/12/2026. Vérifiez que les textes et dates applicables sont à jour.",
      officialEnglish: "Désignation officielle (annexe I, anglais) [S]", frenchDesignation: "Désignation française [T : traduction indicative]",
      productInfo: "Matière première et code", commodity: "Matière première", annexCode: "Code annexe I", cn8Code: "Code NC à 8 chiffres",
      notSpecified: "Information non précisée dans les documents sources", exMention: "Mention EX",
      exPartial: "Oui (seule une partie des produits de la position peut être concernée)", yes: "Oui", no: "Non",
      scope: "Périmètre RDUE", scopeText: "Ce code figure à l'annexe I. Le fait qu'un produit précis soit concerné dépend de la situation réelle, des exclusions, exemptions et notes applicables. Cet outil ne tranche pas.",
      trade: "Importation / exportation", tradeText: "La source indique que le règlement vise la mise en libre pratique et l'exportation. L'annexe I ne distingue pas ces régimes ligne par ligne ; les conditions réelles restent à vérifier.",
      applicationDate: "Date d'application", laterDateText: "{date} pour cette ligne selon l'annexe source. La date applicable aux micro et petits opérateurs n'est pas précisée pour cette ligne.",
      generalDateText: "Grands opérateurs : {date}.\nMicro et petits opérateurs : 30/06/2027 selon la source du projet.",
      familyNote: "Note de famille", noFamilyNote: "Aucune note de périmètre particulière pour cette famille dans le document source.",
      generalNote: "Note générale (5)", generalNoteText: "La note générale porte notamment sur les échantillons de valeur et quantité négligeables destinés à solliciter des commandes, et les produits destinés à des examens, analyses ou essais (rapprochement indicatif : Y187).",
      specialNotes: "Particularités", noSpecialNotes: "Aucune particularité signalée pour cette ligne dans la source.",
      exclusionsTitle: "Exclusions mentionnées dans la source [S]", noExclusionListed: "Aucune mention « not including » sur cette ligne de l'annexe I.",
      indicativeTranslation: "[T : traduction indicative]", documentaryCodes: "Codes documentaires à examiner [T : indicatif]",
      legalReference: "Référence juridique", legalReferenceText: "Règlement (UE) 2023/1115, annexe I (version consolidée fournie). La source mentionne aussi les règlements (UE) 2025/2650 et (UE) 2026/2102 ; leur état actuel et leur intégration doivent être vérifiés.",
      detailFooter: "Les désignations françaises sont des traductions indicatives non officielles. Confirmez le classement et les exigences auprès des sources juridiques et douanières officielles à jour.",
      noDocInfo: "Information non précisée dans les documents sources", documentTitleOfficial: "Intitulé officiel [S]",
      simpleExplanation: "Explication simple [T : déduction technique]", regimeConcerned: "Régime concerné",
      conditionsRestrictions: "Conditions et restrictions", reminder: "Rappel",
      documentReminder: "L'usage d'un code documentaire dépend de la situation réglementaire réelle ; il ne se déduit pas du seul code douanier.",
      associatedNumber: "Numéro conventionnel associé", regimeNotSpecified: "Non précisé",
      noFavorites: "Aucun favori", addFavoritesHint: "Ajoutez un produit aux favoris depuis sa fiche.",
      open: "Ouvrir", remove: "Retirer", addedFavorite: "Produit ajouté aux favoris.", removedFavorite: "Produit retiré des favoris.",
      alreadyCompared: "Ce produit figure déjà dans la comparaison.", comparisonAdded: "Produit ajouté à la comparaison ({count}/3).",
      noCompare: "Aucun produit à comparer", addCompareHint: "Ouvrez une fiche produit puis cliquez sur « Comparer ».",
      comparisonField: "Champ", notListed: "Aucune mention", upToThreeHint: "Comparez jusqu'à trois produits à la fois.",
      noHistory: "Aucune recherche récente", historyHint: "Les recherches validées avec Entrée ou après avoir quitté le champ apparaissent ici.",
      rerun: "Relancer", noFilters: "Aucun filtre", exOnlyHistory: "EX uniquement", conditionsHistory: "Exclusions / conditions",
      sortPrefix: "Tri : {sort}", sortNames: { relevance: "pertinence", code: "code", family: "matière", date: "date" },
      noCommodityNotes: "Les documents source ne signalent pas de note particulière de périmètre pour le cacao et le soja. La note générale (5) porte notamment sur les échantillons et les produits destinés à des essais (rapprochement indicatif : Y187).",
      helpCommodityIntro: "L'annexe I du règlement (UE) 2023/1115 couvre les bovins, le cacao, le café, l'huile de palme, le caoutchouc, le soja et le bois.",
      helpCode1: "Un code sans la mention « ex » est repris tel quel dans l'annexe I. Avec la mention « ex », seule une partie des produits classés sous la position peut être concernée, selon la désignation et les exclusions de l'annexe.",
      helpCode2: "La présence d'un code EX ne suffit jamais à établir l'assujettissement. Il faut distinguer le code repris dans l'annexe, le produit effectivement concerné, les exclusions ou exemptions, et les situations qui demandent une vérification complémentaire.",
      helpCode3: "La base source ne fournit pas de code NC à 8 chiffres pour la plupart des lignes ; l'application n'en invente aucun.",
      helpProcessTitle: "Diligence raisonnable : repères du document source",
      helpProcess1: "La source décrit un système de diligence raisonnable comprenant le recueil d'informations, l'évaluation du risque et, si nécessaire, son atténuation. Les produits provenant de pays ou parties de pays à risque faible peuvent relever de la diligence simplifiée selon les conditions applicables.",
      helpProcess2: "La déclaration de diligence raisonnable (DDR) est déposée dans TRACES-NT et donne lieu à une référence. Selon la situation, une déclaration simplifiée peut concerner certains micro ou petits opérateurs primaires.",
      helpProcess3: "La référence ou l'identifiant pertinent est obtenu avant la mise en libre pratique ou l'exportation. Les codes C716, C717, C718, C720 et C725 ainsi que les codes Y sont présentés dans l'onglet documentaire ; leur utilisation dépend du cas réel.",
      helpDatesTitle: "Dates et points à vérifier",
      helpDates1: "La base source mentionne le 30/12/2026 pour la plupart des lignes, le 30/06/2027 pour les micro et petits opérateurs, et le 30/12/2027 pour certaines lignes portant une date distincte.",
      helpDates2: "La source fait référence aux règlements (UE) 2025/2650 et (UE) 2026/2102 et signale elle-même des éléments à confirmer, notamment l'intégration de la mise à jour de l'annexe I.",
      helpDates3: "Les références, échéances et textes peuvent évoluer. Vérifiez les informations officielles à jour avant toute décision ou déclaration en douane.",
      informationalTool: "Outil documentaire informatif. Il ne constitue pas un avis juridique ou douanier, ne détermine pas l'assujettissement et ne remplace pas la vérification des textes officiels.",
      noExport: "Aucun résultat à exporter.", exportDone: "{count} résultat(s) exporté(s) en CSV.",
      copied: "Texte copié dans le presse-papiers.", clipboardUnavailable: "Accès au presse-papiers indisponible. Utilisez HTTPS ou localhost.",
      copyFailed: "Copie impossible : {error}", invalidStorage: "Les données enregistrées dans ce navigateur ont un format invalide.",
      readStorageFailed: "Impossible de lire les données enregistrées dans ce navigateur : {error}", saveStorageFailed: "Enregistrement impossible dans ce navigateur : {error}",
      comparisonCleared: "Comparaison vidée.", historyCleared: "Historique effacé.",
      csvHeaders: ["Matière première", "Code", "Mention EX", "Désignation (EN, annexe I)", "Désignation (FR, indicative)", "Exclusions (EN)", "Date d'application", "Particularités"]
    },
    en: {
      brandSubtitle: "Customs Assistant", languageLabel: "Language", tabsLabel: "Application sections",
      annexOne: "Annex I", customsDeclaration: "Customs declaration",
      tabProducts: "Products", tabDocuments: "Document codes", tabFavorites: "Favorites", tabCompare: "Compare", tabHistory: "History", tabAbout: "About",
      searchTitle: "Search products", searchSubtitle: "Customs codes, descriptions and commodities",
      productSearchLabel: "Search a code or product", productSearchPlaceholder: "e.g. 0901, tyres, sawn wood…", enterKey: "Enter",
      familyLabel: "Commodity", dateLabel: "Application date", sortLabel: "Sort by",
      allFamilies: "All commodities", allDates: "All dates", sortRelevance: "Relevance", sortCode: "Code", sortFamily: "Commodity", sortDate: "Date",
      exOnly: "EX only", conditionsOnly: "With exclusions / conditions", reset: "Reset",
      productResultsHint: "Select a row to view its details.", code: "Code", family: "Commodity", date: "Date",
      productDesignation: "Indicative French description", productCardTitle: "Product details",
      productCardHint: "Enter a code (0901, 4011…) or keyword (coffee, tyres, wood).", exportCsv: "Export results as CSV",
      documentsTitle: "Documentary codes", documentsSubtitle: "Declarations and release codes",
      documentSearchLabel: "Search documentary codes", documentSearchPlaceholder: "e.g. C716, Y129, samples, re-import…",
      typeLabel: "Type", regimeLabel: "Procedure", allTypes: "All types", declaration: "Declaration", release: "Release",
      allRegimes: "All procedures", import: "Import", export: "Export", reimport: "Re-import",
      documentResultsHint: "The code to use depends on the actual circumstances.", documentCardTitle: "Documentary code",
      documentCardHint: "Select a code to view its title and conditions of use.",
      savedLocally: "Saved on this device", favoritesTitle: "Favorites", favoritesSubtitle: "Favorites are stored in this browser.",
      upToThree: "Up to 3 products", compareTitle: "Comparison", clearComparison: "Clear comparison",
      recentSearches: "20 recent searches", historyTitle: "Search history", clearHistory: "Clear history",
      guidanceAndLimits: "Guidance and limitations", aboutTitle: "About this tool", helpTopics: "Help topics",
      helpCommodities: "The 7 commodities", helpCodes: "Standard and EX codes", helpProcess: "Due diligence", helpDates: "Dates and checks",
      footerDisclaimer: "Reference search tool. It does not determine whether goods are covered by the Regulation.",
      footerTranslation: "French descriptions are indicative, unofficial translations.",
      datasetSummary: "{products} products · {documents} documentary codes",
      resultCount: "{count} result{plural} of {total} entries", noResults: "No results",
      noProductMatches: "Try a shorter code or keyword, or remove a filter.",
      enterProductHint: "Enter a customs code or keyword, then adjust the filters.",
      noDocuments: "No codes found", tryDocumentSearch: "Try a code (C716, Y129) or another keyword.",
      tryDocumentFilter: "Try a documentary code or remove a filter.",
      removeFavorite: "Remove favorite", addFavorite: "Add to favorites", compare: "Compare", copy: "Copy", print: "Print",
      exWarning: "Warning: EX code. Check the product's composition and characteristics before deciding whether it is covered by the EUDR.",
      normalCodeWarning: "Code listed in Annex I without an EX qualification, subject to applicable conditions. This tool does not determine whether a product is covered.",
      exclusionsCount: "Exclusions listed for this entry: {count}. See the details below.",
      noExclusions: "No exclusions listed for this entry. Family notes and general note (5) should still be checked.",
      laterDateWarning: "Separate application date: 30/12/2027. The source dataset says to confirm the status of Annex I.",
      sourceDateWarning: "Source date: 30/12/2026. Verify that the applicable legislation and dates are up to date.",
      officialEnglish: "Official description (Annex I, English) [S]", frenchDesignation: "French description [T: indicative translation]",
      productInfo: "Commodity and code", commodity: "Commodity", annexCode: "Annex I code", cn8Code: "8-digit CN code",
      notSpecified: "Not specified in the source documents", exMention: "EX qualification",
      exPartial: "Yes (only some products under the heading may be covered)", yes: "Yes", no: "No",
      scope: "EUDR scope", scopeText: "This code appears in Annex I. Whether a specific product is covered depends on the actual circumstances, exclusions, exemptions and applicable notes. This tool does not make that determination.",
      trade: "Import / export", tradeText: "The source indicates that the Regulation applies to release for free circulation and export. Annex I does not distinguish these procedures entry by entry; the actual conditions must be checked.",
      applicationDate: "Application date", laterDateText: "{date} for this entry according to the source Annex. The date applicable to micro and small operators is not specified for this entry.",
      generalDateText: "Large operators: {date}.\nMicro and small operators: 30/06/2027 according to the project source.",
      familyNote: "Commodity note", noFamilyNote: "No specific scope note for this commodity in the source documents.",
      generalNote: "General note (5)", generalNoteText: "The general note covers samples of negligible value and quantity intended to solicit orders, and products intended for examination, analysis or testing (indicative reference: Y187).",
      specialNotes: "Special notes", noSpecialNotes: "No special note for this entry in the source documents.",
      exclusionsTitle: "Exclusions listed in the source [S]", noExclusionListed: "No “not including” exclusion is listed for this Annex I entry.",
      indicativeTranslation: "[T: indicative translation]", documentaryCodes: "Documentary codes to review [T: indicative]",
      legalReference: "Legal reference", legalReferenceText: "Regulation (EU) 2023/1115, Annex I (consolidated version supplied). The source also refers to Regulations (EU) 2025/2650 and (EU) 2026/2102; their current status and integration should be verified.",
      detailFooter: "French descriptions are indicative, unofficial translations. Confirm the classification and requirements against current official legal and customs sources.",
      noDocInfo: "Not specified in the source documents", documentTitleOfficial: "Official title [S]",
      simpleExplanation: "Plain-language explanation [T: technical interpretation]", regimeConcerned: "Applicable procedure",
      conditionsRestrictions: "Conditions and restrictions",       reminder: "Reminder",
      documentReminder: "Use of a documentary code depends on the actual regulatory circumstances; it cannot be determined from the customs code alone.",
      regimeNotSpecified: "Not specified",
      associatedNumber: "Associated reference number", noFavorites: "No favorites",
      addFavoritesHint: "Add a product to your favorites from its details.",
      open: "Open", remove: "Remove", addedFavorite: "Product added to favorites.", removedFavorite: "Product removed from favorites.",
      alreadyCompared: "This product is already in the comparison.", comparisonAdded: "Product added to comparison ({count}/3).",
      noCompare: "No products to compare", addCompareHint: "Open a product record and select “Compare”.",
      comparisonField: "Field", notListed: "Not listed", upToThreeHint: "Compare up to three products at a time.",
      noHistory: "No recent searches", historyHint: "Searches submitted with Enter or after leaving the field appear here.",
      rerun: "Run again", noFilters: "No filters", exOnlyHistory: "EX only", conditionsHistory: "Exclusions / conditions",
      sortPrefix: "Sort: {sort}", sortNames: { relevance: "relevance", code: "code", family: "commodity", date: "date" },
      noCommodityNotes: "The source documents do not provide a specific scope note for cocoa or soya. General note (5) includes samples and products intended for testing (indicative reference: Y187).",
      helpCommodityIntro: "Annex I to Regulation (EU) 2023/1115 covers cattle, cocoa, coffee, oil palm, rubber, soya and wood.",
      helpCode1: "A code without “ex” is listed as-is in Annex I. With “ex”, only some products classified under that heading may be covered, depending on the description and exclusions in the Annex.",
      helpCode2: "An EX code alone never establishes that a product is covered. Distinguish the code listed in the Annex, whether the actual product is covered, exclusions or exemptions, and situations requiring additional checks.",
      helpCode3: "The source dataset does not provide an 8-digit CN code for most entries; the application does not invent one.",
      helpProcessTitle: "Due diligence: source document overview",
      helpProcess1: "The source describes a due diligence system involving information gathering, risk assessment and, where necessary, risk mitigation. Simplified due diligence may apply to products from low-risk countries or parts of countries, subject to the applicable conditions.",
      helpProcess2: "The due diligence statement (DDS) is submitted in TRACES-NT and receives a reference number. Depending on the circumstances, a simplified declaration may be available to certain small primary operators.",
      helpProcess3: "The relevant reference or identifier is obtained before release for free circulation or export. Codes C716, C717, C718, C720 and C725, as well as Y codes, are listed in the documentary-codes section; their use depends on the actual case.",
      helpDatesTitle: "Dates and items to verify",
      helpDates1: "The source dataset lists 30/12/2026 for most entries, 30/06/2027 for micro and small operators, and 30/12/2027 for some entries with a separate date.",
      helpDates2: "The source refers to Regulations (EU) 2025/2650 and (EU) 2026/2102 and itself flags items to confirm, including whether the Annex I update has been incorporated.",
      helpDates3: "References, deadlines and legislation may change. Check current official information before making a decision or customs declaration.",
      informationalTool: "Informational reference tool. It is not legal or customs advice, does not determine whether goods are covered, and does not replace checking official legislation.",
      noExport: "There are no results to export.", exportDone: "{count} result(s) exported to CSV.",
      copied: "Text copied to clipboard.", clipboardUnavailable: "Clipboard access is unavailable. Use HTTPS or localhost.",
      copyFailed: "Copy failed: {error}", invalidStorage: "Saved browser data has an invalid format.",
      readStorageFailed: "Could not read saved browser data: {error}", saveStorageFailed: "Could not save data in this browser: {error}",
      comparisonCleared: "Comparison cleared.", historyCleared: "Search history cleared.",
      csvHeaders: ["Commodity", "Code", "EX qualification", "Description (EN, Annex I)", "Description (FR, indicative)", "Exclusions (EN)", "Application date", "Special notes"]
    }
  };
  const englishFamilies = {
    Bovins: "Cattle", Cacao: "Cocoa", Café: "Coffee", "Huile de palme": "Oil palm",
    Caoutchouc: "Rubber", Soja: "Soya", Bois: "Wood"
  };
  const englishFamilyNotes = {
    Bovins: "Note (1): the Regulation applies only to cattle of the genus Bos and its subgenera (Bos, Bibos, Novibos, Poephagus) under subheadings 0102 21 and 0102 29. It does not apply to buffalo (Syncerus), bison (Bison) or other live bovine animals.",
    "Huile de palme": "Note (2): applies to oil palm Elaeis spp. (including Elaeis guineensis). It does not apply to babassu oil (Attalea spp.) or oils from other palms.",
    Caoutchouc: "Note (3): applies to rubber from Hevea brasiliensis. It does not apply to balata, gutta-percha, guayule, chicle and similar natural gums from other species, or synthetic rubber.",
    Bois: "Note (4): bamboo, rattan and other ligneous materials are outside the scope; the products above are not covered to the extent that they are made from those materials."
  };
  const englishProductNotes = {
    "Bovins|ex 0206 21 00": "Application date 30/12/2027, distinct from other bovine offal (0206 10, 0206 22, 0206 29).",
    "Café|0901": "Coffee extracts, essences and concentrates under code 2101 11 00 have a separate application date: 30/12/2027.",
    "Café|2101 11 00": "Application date differs from coffee (0901): 30/12/2027.",
    "Bois|ex 9403 30 , ex 9403 40 , ex 9403 50 , ex 9403 60 and ex 9403 91": "Grouped entry in the source: five subheadings (9403 30, 40, 50, 60 and 91), not split into separate entries."
  };
  const englishDocuments = {
    C716: {
      type: "Declaration", title: "Due diligence statement submitted for imports/exports under Article 3 of Regulation (EU) 2023/1115 on deforestation and forest degradation.",
      explanation: "Use when a due diligence statement (DDS) has been submitted in TRACES. Obtain its reference before release for free circulation or export.",
      conditions: "DDS reference obtained in advance (source guide, step 3)."
    },
    C717: {
      type: "Declaration", title: "Identifier of the simplified declaration submitted for imports/exports by micro or small primary operators, or made available to them by Member States in the information system, under Article 4a of Regulation (EU) 2023/1115.",
      explanation: "For micro or small primary operators: simplified declaration identifier instead of a DDS reference.",
      conditions: "For a qualifying micro or small primary operator established in a low-risk country that produces and places its own products on the market (source guide)."
    },
    C718: {
      type: "Declaration", title: "Exemption for exports or re-imports of products placed on the EU market during the transitional period, from 30 June 2023 until the date of application, under Article 1(2) of Regulation (EU) 2023/1115.",
      explanation: "Products placed on the EU market during the transitional period: use with the conventional number 99EU9999999999 (source guide).",
      conditions: "Conventional number 99EU9999999999. The source records differing start dates of 29/06/2023 and 30/06/2023; verify."
    },
    C720: {
      type: "Declaration", title: "(Re-import only) Reference number of the due diligence statement, or identifier associated with the product under Article 5(3)(a) of Regulation (EU) 2023/1115, supplied by an upstream operator to a downstream operator other than an SME and recorded in the information system.",
      explanation: "Re-import: DDS reference supplied upstream to a registered downstream operator that is not an SME.",
      conditions: "For re-import only."
    },
    C725: {
      type: "Declaration", title: "(Re-import only) Reference number or identifier of the due diligence statement associated with the product under Article 5(3)(a) of Regulation (EU) 2023/1115, communicated by an upstream operator to a downstream operator that is an SME and is not registered in the information system.",
      explanation: "Re-import: DDS reference communicated to a downstream SME that is not registered in the information system.",
      conditions: "For re-import only."
    },
    Y129: {
      type: "Release", title: "Goods other than those covered by Regulation (EU) 2023/1115 on deforestation and forest degradation.",
      explanation: "Indicate when the goods are classified under an Annex I code but are not actually subject to the Regulation.",
      conditions: "Choose the code based on the actual circumstances; it cannot be inferred from the customs code alone."
    },
    Y132: {
      type: "Release", title: "Exemption under Article 1(2) of Regulation (EU) 2023/1115 for relevant Annex I products produced before 29 June 2023.",
      explanation: "For products listed in Annex I that were produced before 29/06/2023.",
      conditions: "Specific procedure not detailed by code in the source guide."
    },
    Y133: {
      type: "Release", title: "Exemption for used and second-hand products, waste, recovered products and their derivatives, and goods made from materials that have completed their lifecycle and would otherwise have been discarded as waste.",
      explanation: "For used or second-hand products, waste, recovered products and their derivatives.",
      conditions: "Specific procedure not detailed by code in the source guide."
    },
    Y141: {
      type: "Release", title: "Exemption for natural persons, micro-enterprises and small enterprises meeting the definition in Article 38(3) of Regulation (EU) 2023/1115, for which the Regulation applies from 30 June 2027.",
      explanation: "Natural persons and micro or small enterprises for which the Regulation applies from 30/06/2027.",
      conditions: "Qualification assessed as of 31/12/2024; application from 30/06/2027."
    },
    Y142: {
      type: "Release", title: "Exemption for non-commercial activities involving consignments from one private individual to another (C2C), subject to the exclusions in Regulation (EU) 2023/1115.",
      explanation: "For non-commercial consignments between private individuals.",
      conditions: "Specific procedure not detailed by code in the source guide."
    },
    Y187: {
      type: "Release", title: "Exemption for samples of negligible value and quantity that can only be used to solicit orders, and products intended for examination, analysis or testing (Annex I note (5)(a) and (b) to Regulation (EU) 2023/1115).",
      explanation: "Samples of negligible value and quantity; products intended for examination, analysis or testing.",
      conditions: "See Annex I note (5)(a) and (b)."
    },
    Y188: {
      type: "Release", title: "(Export only) Exemption for downstream micro, small and medium-sized enterprises not registered in the information system (Articles 2(15)(b) and 6(4) of Regulation (EU) 2023/1115).",
      explanation: "Export: downstream micro, small or medium-sized enterprises not registered in the information system.",
      conditions: "For export only."
    },
    Y190: {
      type: "Release", title: "Exemption for single-use and reusable packaging used exclusively to support, protect or carry another product presented with it, where specifically indicated in Annex I to Regulation (EU) 2023/1115.",
      explanation: "Packaging used only to support, protect or carry another product, where the Annex I entry specifies this.",
      conditions: "Only where the relevant Annex I entry includes the applicable note."
    },
    Y191: {
      type: "Release", title: "Exemption for products used in manufacturing certain human or veterinary medicinal products, and for correspondence and marketing or information materials exclusively accompanying another product, where specifically indicated in Annex I.",
      explanation: "Products used to manufacture certain medicines, and correspondence or marketing materials accompanying another product, where the Annex I entry specifies this.",
      conditions: "Only where the relevant Annex I entry includes the applicable note."
    },
    Y196: {
      type: "Release", title: "(Export only) Exemption for downstream operators other than micro, small and medium-sized enterprises, registered in the information system (Articles 2(15)(b) and 26(4) of Regulation (EU) 2023/1115).",
      explanation: "Export: downstream operators other than micro, small or medium-sized enterprises, registered in the information system.",
      conditions: "For export only."
    }
  };
  let language = "fr";
  try {
    language = localStorage.getItem(STORAGE.language) === "en" ? "en" : "fr";
  } catch (error) {
    showStatus(t("readStorageFailed", { error: error.message }), true);
  }
  const families = [...new Set(DATA.products.map((product) => product.family))];
  const exclusionInfo = {
    W: {
      english: "not including waste as defined in Article 3, point (1), of Directive 2008/98/EC",
      french: "Déchets au sens de l'article 3, point 1, de la directive 2008/98/CE exclus (rapprochement indicatif : Y133)."
    },
    M: {
      english: "not including products to the extent they are used in the manufacturing of medicinal products for human or veterinary use within the scope of Directive 2001/83/EC, Regulation (EC) No 726/2004 or Regulation (EU) 2019/6",
      french: "Produits utilisés pour fabriquer des médicaments exclus dans la mesure indiquée (rapprochement indicatif : Y191)."
    },
    U: {
      english: "not including used products and second-hand products",
      french: "Produits usagés et d'occasion exclus (rapprochement indicatif : Y133)."
    },
    V: {
      english: "not including recovered (waste and scrap) products and products derived from recovered (waste and scrap) products",
      french: "Produits récupérés (déchets et ferraille) et produits qui en sont dérivés exclus (rapprochement indicatif : Y133)."
    },
    P: {
      english: "not including single use packing material and packing containers used exclusively to support, protect or carry another product made available on the market or exported and presented with that product",
      french: "Emballages à usage unique utilisés exclusivement avec un autre produit exclus (rapprochement indicatif : Y190)."
    },
    R: {
      english: "not including packing material and packing containers clearly suitable for repetitive use used exclusively to support, protect or carry another product made available on the market or exported and presented with that product from the moment they are used for such purpose and onwards",
      french: "Emballages réutilisables utilisés exclusivement avec un autre produit exclus à compter de cet usage (rapprochement indicatif : Y190)."
    },
    C: {
      english: "not including items of correspondence and marketing and information materials exclusively accompanying another product made available on the market or exported, or supplied for marketing or information purposes free of charge",
      french: "Correspondance et supports de marketing ou d'information accompagnant exclusivement un autre produit exclus (rapprochement indicatif : Y191)."
    }
  };
  const familyNotes = {
    Bovins: "Note (1) : le règlement ne s'applique qu'aux bovins du genre Bos et ses sous-genres (Bos, Bibos, Novibos, Poephagus) relevant des sous-positions 0102 21 et 0102 29. Il ne s'applique pas aux buffles (Syncerus), bisons (Bison) ni aux autres bovins vivants.",
    "Huile de palme": "Note (2) : s'applique au palmier à huile Elaeis spp. (dont Elaeis guineensis). Ne s'applique pas à l'huile de babassu (Attalea spp.) ni aux huiles d'autres palmiers.",
    Caoutchouc: "Note (3) : s'applique au caoutchouc d'Hevea brasiliensis. Ne s'applique pas à balata, gutta-percha, guayule, chicle et gommes naturelles similaires d'autres espèces, ni au caoutchouc synthétique.",
    Bois: "Note (4) : ne s'applique pas au bambou, au rotin et aux autres matières de nature ligneuse, donc pas aux produits ci-dessus dans la mesure où ils en sont faits."
  };
  const byProductKey = new Map(DATA.products.map((product) => [productKey(product), product]));
  const synonyms = new Map(DATA.synonyms.map(({ term, equivalents }) => [normalize(term), equivalents]));
  let favorites = readStored(STORAGE.favorites, []);
  let history = readStored(STORAGE.history, []);
  let comparison = readStored(STORAGE.compare, []);
  let productHits = [];
  let selectedProduct = null;
  let documentHits = [];
  let selectedDocument = null;

  const productResults = $("product-results");
  const documentResults = $("document-results");

  function showStatus(message, isError = false) {
    statusEl.textContent = message;
    statusEl.classList.toggle("error", isError);
    statusEl.classList.add("visible");
    clearTimeout(statusTimer);
    statusTimer = setTimeout(() => statusEl.classList.remove("visible"), 3200);
  }

  function t(key, values = {}) {
    const value = translations[language][key] ?? translations.fr[key] ?? key;
    if (typeof value !== "string") return value;
    return value.replace(/\{(\w+)\}/g, (_, name) => values[name] ?? "");
  }

  function familyName(family) {
    return language === "en" ? englishFamilies[family] || family : family;
  }

  function documentType(item) {
    return language === "en" ? englishDocuments[item.code]?.type || item.type : item.type;
  }

  function localizedDocument(item) {
    return language === "en" ? englishDocuments[item.code] || item : item;
  }

  function applyLanguage() {
    document.documentElement.lang = language;
    $("language-select").value = language;
    $("language-select").setAttribute("aria-label", t("languageLabel"));
    document.querySelectorAll("[data-i18n]").forEach((element) => {
      element.textContent = t(element.dataset.i18n);
    });
    document.querySelectorAll("[data-i18n-placeholder]").forEach((element) => {
      element.placeholder = t(element.dataset.i18nPlaceholder);
    });
    document.querySelectorAll("[data-i18n-aria]").forEach((element) => {
      element.setAttribute("aria-label", t(element.dataset.i18nAria));
    });
    $("meta-description").content = language === "en"
      ? "Search product codes in Annex I and EUDR documentary codes."
      : "Recherche locale dans les codes produits de l'annexe I et les codes documentaires RDUE.";
    $("page-title").textContent = language === "en" ? "EUDR | Customs Assistant" : "RDUE | Assistant douanier";
    $("dataset-summary").textContent = t("datasetSummary", { products: DATA.products.length, documents: DATA.documents.length });
    const allFamilyOption = $("family-filter").querySelector("option[value='']");
    if (allFamilyOption) allFamilyOption.textContent = t("allFamilies");
    for (const option of $("family-filter").options) {
      if (option.value) option.textContent = familyName(option.value);
    }

    renderProductResults();
    renderDocumentResults();
    renderFavorites();
    renderComparison();
    renderHistory();
    renderHelp(document.querySelector(".help-choice.active")?.dataset.help || "commodities");
  }

  function readStored(key, fallback) {
    try {
      const value = localStorage.getItem(key);
      if (value === null) return fallback;
      const parsed = JSON.parse(value);
      if (Array.isArray(parsed)) return parsed;
      showStatus(t("invalidStorage"), true);
      return fallback;
    } catch (error) {
      showStatus(t("readStorageFailed", { error: error.message }), true);
      return fallback;
    }
  }

  function saveStored(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch (error) {
      showStatus(t("saveStorageFailed", { error: error.message }), true);
      return false;
    }
  }

  function normalize(value) {
    return String(value ?? "")
      .toLocaleLowerCase(language)
      .replace(/œ/g, "oe")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
  }

  function digits(value) {
    return String(value).replace(/\D/g, "");
  }

  function productKey(product) {
    return `${product.family}|${product.code}`;
  }

  function productHasConditions(product) {
    return product.exclusionFlags.length > 0 || product.date === "30/12/2027";
  }

  function productNote(product) {
    return language === "en" ? englishProductNotes[productKey(product)] || product.note : product.note;
  }

  function productText(product) {
    return normalize(`${product.code} ${product.english} ${product.french} ${productNote(product)}`);
  }

  function tokenScore(token, product, searchText, familyText, exclusionText) {
    if (/^\d+$/.test(token)) return digits(product.code).includes(token) ? 40 : 0;
    if (familyText.includes(token)) return 40;
    if (searchText.includes(token)) return 30;
    if (exclusionText.includes(token)) return 10;

    const candidates = [token, token.endsWith("s") ? token.slice(0, -1) : token];
    for (const candidate of candidates) {
      const equivalentWords = synonyms.get(candidate);
      if (equivalentWords?.some((word) => familyText.includes(word) || searchText.includes(word))) return 25;
    }
    return 0;
  }

  function codeScore(codeDigits, queryDigits) {
    if (codeDigits === queryDigits) return 100;
    if (codeDigits.startsWith(queryDigits)) return 80;
    if (queryDigits.length > codeDigits.length && queryDigits.startsWith(codeDigits)) return 70;
    if (codeDigits.includes(queryDigits)) return 50;
    return 0;
  }

  function searchProducts() {
    const query = normalize($("product-query").value);
    const allTokens = query ? query.split(/\s+/) : [];
    const forceEx = allTokens.includes("ex");
    const tokens = allTokens.filter((token) => token !== "ex" && (token.length > 1 || /^\d+$/.test(token)));
    const onlyNumbers = tokens.length > 0 && tokens.every((token) => /^\d+$/.test(token));
    const queryDigits = onlyNumbers ? tokens.join("") : "";
    const familyFilter = $("family-filter").value;
    const dateFilter = $("date-filter").value;
    const exOnly = $("ex-filter").checked || forceEx;
    const conditionsOnly = $("condition-filter").checked;

    const matches = [];
    for (const product of DATA.products) {
      if (familyFilter && product.family !== familyFilter) continue;
      if (dateFilter && product.date !== dateFilter) continue;
      if (exOnly && !product.isEx) continue;
      if (conditionsOnly && !productHasConditions(product)) continue;

      const familyText = normalize(`${product.family} ${englishFamilies[product.family] || ""}`);
      const searchText = productText(product);
      const exclusions = exclusionTexts(product).join(" ");
      let score = 1;
      if (tokens.length) {
        if (onlyNumbers) {
          score = codeScore(digits(product.code), queryDigits);
          if (!score) continue;
        } else {
          score = 0;
          let foundAll = true;
          for (const token of tokens) {
            const value = tokenScore(token, product, searchText, familyText, normalize(exclusions));
            if (!value) {
              foundAll = false;
              break;
            }
            score += value;
          }
          if (!foundAll) continue;
        }
      }
      matches.push({ product, score });
    }

    const sort = $("product-sort").value;
    matches.sort((a, b) => {
      if (sort === "code") return digits(a.product.code).localeCompare(digits(b.product.code), "fr", { numeric: true }) || a.product.code.localeCompare(b.product.code, "fr");
      if (sort === "family") return familyName(a.product.family).localeCompare(familyName(b.product.family), language) || digits(a.product.code).localeCompare(digits(b.product.code), language, { numeric: true });
      if (sort === "date") return dateSort(a.product.date) - dateSort(b.product.date) || digits(a.product.code).localeCompare(digits(b.product.code), "fr", { numeric: true });
      return b.score - a.score || digits(a.product.code).localeCompare(digits(b.product.code), "fr", { numeric: true });
    });
    productHits = matches.map((match) => match.product);
    renderProductResults();
  }

  function dateSort(date) {
    return date === "30/12/2027" ? 1 : 0;
  }

  function renderProductResults() {
    productResults.replaceChildren();
    $("product-count").textContent = t("resultCount", {
      count: productHits.length,
      plural: productHits.length === 1 ? "" : "s",
      total: DATA.products.length
    });
    if (!productHits.length) {
      productResults.append(makeEmpty(t("noResults"), t("noProductMatches")));
      selectedProduct = null;
      renderProductDetail(null);
      return;
    }

    let active = productHits.find((product) => productKey(product) === productKey(selectedProduct || {}));
    if (!active) active = productHits[0];
    selectedProduct = active;
    for (const product of productHits) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = `product-row product-grid${productKey(product) === productKey(active) ? " selected" : ""}`;
      row.setAttribute("aria-pressed", String(productKey(product) === productKey(active)));
      row.append(
        textSpan(product.code, "row-code"),
        textSpan(familyName(product.family), "row-family"),
        textSpan(product.isEx ? "EX" : "", product.isEx ? "badge" : ""),
        textSpan(product.date, "row-date"),
        textSpan(language === "en" ? product.english : product.french, "row-description")
      );
      row.addEventListener("click", () => selectProduct(product));
      productResults.append(row);
    }
    renderProductDetail(active);
  }

  function selectProduct(product) {
    selectedProduct = product;
    renderProductResults();
  }

  function renderProductDetail(product) {
    const panel = $("product-detail");
    panel.replaceChildren();
    if (!product) {
      panel.append(makeEmpty(t("noResults"), t("enterProductHint")));
      return;
    }
    panel.append(renderProductCard(product));
  }

  function renderProductCard(product) {
    const card = document.createElement("div");
    card.className = "printable";
    const top = document.createElement("div");
    top.className = "detail-top";
    const heading = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = `${product.code}  |  ${familyName(product.family).toLocaleUpperCase(language)}`;
    const subtitle = document.createElement("p");
    subtitle.className = "detail-subtitle";
    subtitle.textContent = language === "en"
      ? `${product.english} [S: official Annex I text]`
      : `${product.french} [T: traduction indicative]`;
    heading.append(title, subtitle);

    const actions = document.createElement("div");
    actions.className = "detail-actions";
    actions.append(
      actionButton(favorites.includes(productKey(product)) ? t("removeFavorite") : t("addFavorite"), () => toggleFavorite(product), favorites.includes(productKey(product)) ? "button" : "button button-primary"),
      actionButton(t("compare"), () => addToComparison(product)),
      actionButton(t("copy"), () => copyText(fullProductText(product))),
      actionButton(t("print"), printProduct)
    );
    top.append(heading, actions);
    card.append(top);

    const notices = document.createElement("div");
    notices.className = "notice-stack";
    if (product.isEx) {
      notices.append(notice(t("exWarning"), "danger"));
    } else {
      notices.append(notice(t("normalCodeWarning"), "info"));
    }
    const exclusionCount = product.exclusionFlags.length;
    notices.append(notice(
      exclusionCount
        ? t("exclusionsCount", { count: exclusionCount })
        : t("noExclusions"),
      exclusionCount ? "" : "info"
    ));
    notices.append(notice(
      product.date === "30/12/2027"
        ? t("laterDateWarning")
        : t("sourceDateWarning")
    ));
    card.append(notices);

    card.append(
      detailSection(t("officialEnglish"), product.english, "source-text"),
      detailSection(t("frenchDesignation"), product.french),
      detailSection(t("productInfo"), `${t("commodity")}: ${familyName(product.family)}\n${t("annexCode")}: ${product.code}\n${t("cn8Code")}: ${digits(product.code).length === 8 ? digits(product.code) : t("notSpecified")}\n${t("exMention")}: ${product.isEx ? t("exPartial") : t("no")}`),
      detailSection(t("scope"), t("scopeText")),
      detailSection(t("trade"), t("tradeText")),
      detailSection(t("applicationDate"), product.date === "30/12/2027"
        ? t("laterDateText", { date: product.date })
        : t("generalDateText", { date: product.date })),
      renderExclusions(product),
      detailSection(t("familyNote"), (language === "en" ? englishFamilyNotes[product.family] : familyNotes[product.family]) || t("noFamilyNote")),
      detailSection(t("generalNote"), t("generalNoteText")),
      detailSection(t("specialNotes"), productNote(product) || t("noSpecialNotes")),
      detailSection(t("documentaryCodes"), suggestedDocCodes(product)),
      detailSection(t("legalReference"), t("legalReferenceText"))
    );

    const footer = document.createElement("div");
    footer.className = "detail-footer";
    footer.textContent = t("detailFooter");
    card.append(footer);
    return card;
  }

  function renderExclusions(product) {
    const section = document.createElement("section");
    section.className = "detail-section";
    const heading = document.createElement("h4");
    heading.textContent = t("exclusionsTitle");
    section.append(heading);
    if (!product.exclusionFlags) {
      section.append(paragraph(t("noExclusionListed")));
      return section;
    }
    const list = document.createElement("ul");
    for (const flag of product.exclusionFlags) {
      const item = document.createElement("li");
      item.append(document.createTextNode(exclusionInfo[flag].english));
      const translation = document.createElement("span");
      translation.textContent = `${t("indicativeTranslation")} ${exclusionInfo[flag].french}`;
      item.append(translation);
      list.append(item);
    }
    section.append(list);
    return section;
  }

  function exclusionTexts(product) {
    return [...product.exclusionFlags].map((flag) => exclusionInfo[flag].english);
  }

  function suggestedDocCodes(product) {
    const codes = language === "en"
      ? ["Y129 (goods outside the Regulation)", "Y187 (samples / testing)"]
      : ["Y129 (marchandises hors règlement)", "Y187 (échantillons / essais)"];
    if (/[WUV]/.test(product.exclusionFlags)) codes.push(language === "en" ? "Y133 (used goods / waste / recovered products)" : "Y133 (usagés / déchets / produits récupérés)");
    if (/[PR]/.test(product.exclusionFlags)) codes.push(language === "en" ? "Y190 (packaging)" : "Y190 (emballages)");
    if (/[MC]/.test(product.exclusionFlags)) codes.push(language === "en" ? "Y191 (medicines / correspondence)" : "Y191 (médicaments / correspondance)");
    return `${codes.join("\n")}\n${language === "en" ? "No code is inferred automatically; use depends on the actual circumstances." : "Aucun code n'est déduit automatiquement ; l'usage dépend de la situation réelle."}`;
  }

  function fullProductText(product) {
    const exclusions = product.exclusionFlags.length
      ? product.exclusionFlags.map((flag) => `- ${exclusionInfo[flag].english}`).join("\n")
      : "Aucune exclusion mentionnée sur cette ligne.";
    return [
      `EUDR | ${product.code} | ${familyName(product.family)}`,
      `${t("officialEnglish")}: ${product.english}`,
      `${t("frenchDesignation")}: ${product.french}`,
      `${t("applicationDate")}: ${product.date}`,
      `${t("exMention")}: ${product.isEx ? t("yes") : t("no")}`,
      `${t("exclusionsTitle")}:\n${exclusions}`,
      `${t("specialNotes")}: ${productNote(product) || t("noSpecialNotes")}`,
      t("detailFooter")
    ].join("\n\n");
  }

  function runDocumentSearch() {
    const query = normalize($("document-query").value);
    const tokens = query ? query.split(/\s+/).filter((token) => token.length > 1) : [];
    const typeFilter = $("document-type").value;
    const regimeFilter = $("document-regime").value;
    const matches = [];

    for (const documentCode of DATA.documents) {
      if (typeFilter && documentCode.type !== typeFilter) continue;
      if (regimeFilter && !documentCode.regimes.includes(regimeFilter)) continue;
      const code = normalize(documentCode.code);
      const english = englishDocuments[documentCode.code];
      const fullText = normalize(`${documentCode.code} ${documentCode.type} ${english?.type || ""} ${documentCode.title} ${documentCode.explanation} ${documentCode.conditions} ${english?.title || ""} ${english?.explanation || ""} ${english?.conditions || ""}`);
      let score = 1;
      if (query) {
        if (code === query) score = 100;
        else if (code.startsWith(query)) score = 80;
        else {
          let foundAll = true;
          score = 0;
          for (const token of tokens) {
            if (!fullText.includes(token)) {
              foundAll = false;
              break;
            }
            score += 20;
          }
          if (!foundAll || score === 0) continue;
        }
      }
      matches.push({ documentCode, score });
    }
    matches.sort((a, b) => b.score - a.score || DATA.documents.indexOf(a.documentCode) - DATA.documents.indexOf(b.documentCode));
    documentHits = matches.map(({ documentCode }) => documentCode);
    renderDocumentResults();
  }

  function renderDocumentResults() {
    documentResults.replaceChildren();
    $("document-count").textContent = language === "en"
      ? `${documentHits.length} code${documentHits.length === 1 ? "" : "s"} of ${DATA.documents.length}`
      : `${documentHits.length} code${documentHits.length === 1 ? "" : "s"} sur ${DATA.documents.length}`;
    if (!documentHits.length) {
      documentResults.append(makeEmpty(t("noDocuments"), t("tryDocumentSearch")));
      selectedDocument = null;
      renderDocumentDetail(null);
      return;
    }
    let active = documentHits.find((item) => item.code === selectedDocument?.code);
    if (!active) active = documentHits[0];
    selectedDocument = active;
    for (const item of documentHits) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = `document-row${item.code === active.code ? " selected" : ""}`;
      row.setAttribute("aria-pressed", String(item.code === active.code));
      row.append(textSpan(item.code, "row-code"), textSpan(documentType(item), "type-badge"), textSpan(regimeLabel(item.regimes), "regime-text"));
      row.addEventListener("click", () => {
        selectedDocument = item;
        renderDocumentResults();
      });
      documentResults.append(row);
    }
    renderDocumentDetail(active);
  }

  function renderDocumentDetail(item) {
    const panel = $("document-detail");
    panel.replaceChildren();
    if (!item) {
      panel.append(makeEmpty(t("noDocuments"), t("tryDocumentFilter")));
      return;
    }
    const top = document.createElement("div");
    top.className = "detail-top";
    const heading = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = `${item.code}  |  ${documentType(item).toLocaleUpperCase(language)}`;
    const subtitle = document.createElement("p");
    subtitle.className = "detail-subtitle";
    subtitle.textContent = regimeLabel(item.regimes);
    heading.append(title, subtitle);
    const actions = document.createElement("div");
    actions.className = "detail-actions";
    actions.append(    actionButton(t("copy"), () => copyText(`${item.code}\n${documentBody(item)}`)));
    top.append(heading, actions);

    const card = document.createElement("div");
    card.className = "printable";
    const localized = localizedDocument(item);
    card.append(
      top,
      detailSection(t("documentTitleOfficial"), localized.title, "source-text"),
      detailSection(t("simpleExplanation"), localized.explanation),
      detailSection(t("regimeConcerned"), regimeLabel(item.regimes)),
      detailSection(t("conditionsRestrictions"), localized.conditions || t("noDocInfo")),
      detailSection(t("reminder"), t("documentReminder"))
    );
    if (item.code === "C718") card.append(detailSection(t("associatedNumber"), "99EU9999999999"));
    panel.append(card);
  }

  function documentBody(item) {
    const localized = localizedDocument(item);
    return [
      `${t("documentTitleOfficial")}\n${localized.title}`,
      `${t("simpleExplanation")}\n${localized.explanation}`,
      `${t("regimeConcerned")}\n${regimeLabel(item.regimes)}`,
      `${t("conditionsRestrictions")}\n${localized.conditions}`,
      t("documentReminder")
    ].join("\n\n");
  }

  function regimeLabel(regimes) {
    const names = [];
    if (regimes.includes("I")) names.push(t("import"));
    if (regimes.includes("E")) names.push(t("export"));
    if (regimes.includes("R")) names.push(t("reimport"));
    return names.join(" / ") || t("regimeNotSpecified");
  }

  function toggleFavorite(product) {
    const key = productKey(product);
    favorites = favorites.includes(key) ? favorites.filter((item) => item !== key) : [key, ...favorites];
    const saved = saveStored(STORAGE.favorites, favorites);
    $("favorite-count").textContent = favorites.length;
    renderProductDetail(product);
    renderFavorites();
    if (saved) showStatus(favorites.includes(key) ? t("addedFavorite") : t("removedFavorite"));
  }

  function renderFavorites() {
    const panel = $("favorite-list");
    panel.replaceChildren();
    $("favorite-count").textContent = favorites.length;
    const savedProducts = favorites.map((key) => byProductKey.get(key)).filter(Boolean);
    if (!savedProducts.length) {
      panel.append(makeEmpty(t("noFavorites"), t("addFavoritesHint")));
      return;
    }
    for (const product of savedProducts) {
      const row = document.createElement("div");
      row.className = "wide-row";
      const open = actionButton(`${product.code} · ${familyName(product.family)}`, () => openProduct(product), "row-open");
      const date = textSpan(product.date, "row-secondary");
      const description = textSpan(language === "en" ? product.english : product.french, "row-description");
      const buttons = document.createElement("div");
      buttons.className = "row-buttons";
      buttons.append(actionButton(t("open"), () => openProduct(product)), actionButton(t("remove"), () => toggleFavorite(product), "button button-quiet button-danger"));
      row.append(open, date, description, buttons);
      panel.append(row);
    }
  }

  function openProduct(product) {
    showPage("search");
    $("product-query").value = product.code;
    $("family-filter").value = "";
    $("date-filter").value = "";
    $("product-sort").value = "relevance";
    $("ex-filter").checked = false;
    $("condition-filter").checked = false;
    searchProducts();
    selectedProduct = productHits.find((item) => productKey(item) === productKey(product)) || product;
    renderProductResults();
  }

  function addToComparison(product) {
    const key = productKey(product);
    if (comparison.includes(key)) {
      showStatus(t("alreadyCompared"));
      return;
    }
    comparison = [...comparison, key].slice(-3);
    const saved = saveStored(STORAGE.compare, comparison);
    renderComparison();
    if (saved) showStatus(t("comparisonAdded", { count: comparison.length }));
  }

  function renderComparison() {
    const panel = $("comparison");
    panel.replaceChildren();
    const items = comparison.map((key) => byProductKey.get(key)).filter(Boolean);
    if (!items.length) {
      panel.append(makeEmpty(t("noCompare"), t("addCompareHint")));
      return;
    }
    const rows = [
      [t("code"), (item) => item.code],
      [t("family"), (item) => familyName(item.family)],
      [t("exMention"), (item) => item.isEx ? t("yes") : t("no")],
      [t("applicationDate"), (item) => item.date],
      [t("officialEnglish"), (item) => item.english],
      [t("frenchDesignation"), (item) => item.french],
      [t("exclusionsTitle"), (item) => item.exclusionFlags.length ? exclusionTexts(item).join("\n") : t("notListed")],
      [t("specialNotes"), (item) => productNote(item) || t("notSpecified")]
    ];
    const table = document.createElement("table");
    table.className = "comparison-table";
    const head = document.createElement("tr");
    head.append(textCell("th", t("comparisonField")));
    for (const item of items) {
      const cell = document.createElement("th");
      const title = document.createElement("div");
      title.textContent = `${item.code} · ${familyName(item.family)}`;
      const remove = actionButton(t("remove"), () => {
        comparison = comparison.filter((key) => key !== productKey(item));
        saveStored(STORAGE.compare, comparison);
        renderComparison();
      }, "button button-quiet");
      remove.style.marginTop = "7px";
      cell.append(title, remove);
      head.append(cell);
    }
    const thead = document.createElement("thead");
    thead.append(head);
    const tbody = document.createElement("tbody");
    for (const [label, valueFor] of rows) {
      const row = document.createElement("tr");
      row.append(textCell("td", label));
      for (const item of items) row.append(textCell("td", valueFor(item)));
      tbody.append(row);
    }
    table.append(thead, tbody);
    panel.append(table);
  }

  function addHistory() {
    const query = $("product-query").value.trim();
    if (query.length < 2) return;
    const entry = {
      query,
      family: $("family-filter").value,
      date: $("date-filter").value,
      ex: $("ex-filter").checked,
      conditions: $("condition-filter").checked,
      sort: $("product-sort").value,
      count: productHits.length
    };
    const signature = historyKey(entry);
    history = [entry, ...history.filter((item) => historyKey(item) !== signature)].slice(0, 20);
    saveStored(STORAGE.history, history);
    renderHistory();
  }

  function historyKey(entry) {
    return [entry.query, entry.family, entry.date, entry.ex, entry.conditions, entry.sort].join("|");
  }

  function renderHistory() {
    const panel = $("history-list");
    panel.replaceChildren();
    if (!history.length) {
      panel.append(makeEmpty(t("noHistory"), t("historyHint")));
      return;
    }
    for (const entry of history) {
      const row = document.createElement("div");
      row.className = "wide-row history-row";
      const open = actionButton(entry.query, () => applyHistory(entry), "row-open");
      const filters = textSpan(historyFilterLabel(entry), "row-secondary");
      const count = textSpan(`${entry.count} résultat${entry.count === 1 ? "" : "s"}`, "row-secondary");
      const buttons = document.createElement("div");
      buttons.className = "row-buttons";
      buttons.append(actionButton(t("rerun"), () => applyHistory(entry)));
      row.append(open, filters, count, buttons);
      panel.append(row);
    }
  }

  function historyFilterLabel(entry) {
    const labels = [];
    if (entry.family) labels.push(familyName(entry.family));
    if (entry.date) labels.push(entry.date);
    if (entry.ex) labels.push(t("exOnlyHistory"));
    if (entry.conditions) labels.push(t("conditionsHistory"));
    if (entry.sort !== "relevance") labels.push(t("sortPrefix", { sort: t("sortNames")[entry.sort] }));
    return labels.join(" · ") || t("noFilters");
  }

  function applyHistory(entry) {
    $("product-query").value = entry.query;
    $("family-filter").value = entry.family || "";
    $("date-filter").value = entry.date || "";
    $("ex-filter").checked = Boolean(entry.ex);
    $("condition-filter").checked = Boolean(entry.conditions);
    $("product-sort").value = entry.sort || "relevance";
    showPage("search");
    searchProducts();
  }

  function renderHelp(topic = "commodities") {
    document.querySelectorAll(".help-choice").forEach((button) => {
      button.classList.toggle("active", button.dataset.help === topic);
      button.setAttribute("aria-pressed", String(button.dataset.help === topic));
    });
    const content = $("help-content");
    content.replaceChildren();
    const sections = {
      commodities: {
        title: t("helpCommodities"),
        paragraphs: [
          t("helpCommodityIntro"),
          (language === "en" ? englishFamilyNotes.Bovins : familyNotes.Bovins),
          (language === "en" ? englishFamilyNotes["Huile de palme"] : familyNotes["Huile de palme"]),
          (language === "en" ? englishFamilyNotes.Caoutchouc : familyNotes.Caoutchouc),
          (language === "en" ? englishFamilyNotes.Bois : familyNotes.Bois),
          t("noCommodityNotes")
        ]
      },
      codes: {
        title: t("helpCodes"),
        paragraphs: [
          t("helpCode1"), t("helpCode2"), t("helpCode3")
        ]
      },
      process: {
        title: t("helpProcessTitle"),
        paragraphs: [
          t("helpProcess1"), t("helpProcess2"), t("helpProcess3")
        ]
      },
      dates: {
        title: t("helpDatesTitle"),
        paragraphs: [
          t("helpDates1"), t("helpDates2"), t("helpDates3")
        ]
      }
    };
    const section = sections[topic] || sections.commodities;
    const heading = document.createElement("h3");
    heading.textContent = section.title;
    content.append(heading);
    for (const item of section.paragraphs) {
      const paragraphEl = document.createElement("p");
      paragraphEl.textContent = item;
      content.append(paragraphEl);
    }
    const caution = document.createElement("div");
    caution.className = "caution-box";
    caution.textContent = t("informationalTool");
    content.append(caution);
  }

  function showPage(name) {
    document.querySelectorAll(".page").forEach((page) => {
      const isActive = page.id === `page-${name}`;
      page.classList.toggle("active", isActive);
      page.hidden = !isActive;
    });
    document.querySelectorAll(".tab").forEach((tab) => {
      const isActive = tab.dataset.page === name;
      tab.classList.toggle("active", isActive);
      tab.setAttribute("aria-current", isActive ? "page" : "false");
    });
    if (name === "favorites") renderFavorites();
    if (name === "compare") renderComparison();
    if (name === "history") renderHistory();
  }

  function exportProducts() {
    if (!productHits.length) {
      showStatus(t("noExport"));
      return;
    }
    const rows = [
      t("csvHeaders"),
      ...productHits.map((product) => [
        familyName(product.family), product.code, product.isEx ? t("yes") : t("no"), product.english, product.french,
        exclusionTexts(product).join(" ; "), product.date, productNote(product)
      ])
    ];
    const csv = `\uFEFF${rows.map((row) => row.map(csvCell).join(";")).join("\r\n")}`;
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "RDUE_resultats.csv";
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showStatus(t("exportDone", { count: productHits.length }));
  }

  function csvCell(value) {
    return `"${String(value ?? "").replace(/"/g, '""')}"`;
  }

  async function copyText(value) {
    try {
      if (!navigator.clipboard?.writeText) throw new Error(t("clipboardUnavailable"));
      await navigator.clipboard.writeText(value);
      showStatus(t("copied"));
    } catch (error) {
      showStatus(t("copyFailed", { error: error.message }), true);
    }
  }

  function printProduct() {
    if (!selectedProduct) return;
    document.body.classList.add("print-detail");
    window.addEventListener("afterprint", () => document.body.classList.remove("print-detail"), { once: true });
    window.print();
  }

  function makeEmpty(title, message) {
    const state = document.createElement("div");
    state.className = "empty-state";
    const heading = document.createElement("h3");
    heading.textContent = title;
    const detail = document.createElement("p");
    detail.textContent = message;
    state.append(heading, detail);
    return state;
  }

  function textSpan(value, className = "") {
    const span = document.createElement("span");
    if (className) span.className = className;
    span.textContent = value;
    return span;
  }

  function textCell(tagName, value) {
    const cell = document.createElement(tagName);
    cell.textContent = value;
    return cell;
  }

  function actionButton(label, action, className = "button") {
    const button = document.createElement("button");
    button.type = "button";
    button.className = className;
    button.textContent = label;
    button.addEventListener("click", action);
    return button;
  }

  function detailSection(title, body, bodyClass = "") {
    const section = document.createElement("section");
    section.className = "detail-section";
    const heading = document.createElement("h4");
    heading.textContent = title;
    const text = paragraph(body);
    if (bodyClass) text.className = bodyClass;
    section.append(heading, text);
    return section;
  }

  function paragraph(body) {
    const element = document.createElement("p");
    element.style.whiteSpace = "pre-line";
    element.textContent = body;
    return element;
  }

  function notice(message, type = "") {
    const element = document.createElement("div");
    element.className = `notice ${type}`.trim();
    element.textContent = message;
    return element;
  }

  function init() {
    const familyFilter = $("family-filter");
    for (const family of families) {
      const option = document.createElement("option");
      option.value = family;
      option.textContent = familyName(family);
      familyFilter.append(option);
    }
    applyLanguage();

    document.querySelectorAll(".tab").forEach((tab) => tab.addEventListener("click", () => showPage(tab.dataset.page)));
    $("language-select").addEventListener("change", (event) => {
      language = event.target.value === "en" ? "en" : "fr";
      try {
        localStorage.setItem(STORAGE.language, language);
      } catch (error) {
        showStatus(t("saveStorageFailed", { error: error.message }), true);
      }
      applyLanguage();
    });
    $("product-query").addEventListener("input", searchProducts);
    $("product-query").addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        addHistory();
        if (productHits.length) {
          selectedProduct = productHits[0];
          renderProductResults();
        }
      }
    });
    $("product-query").addEventListener("blur", addHistory);
    ["family-filter", "date-filter", "product-sort", "ex-filter", "condition-filter"].forEach((id) => {
      $(id).addEventListener("change", searchProducts);
    });
    $("reset-products").addEventListener("click", () => {
      $("product-query").value = "";
      $("family-filter").value = "";
      $("date-filter").value = "";
      $("product-sort").value = "relevance";
      $("ex-filter").checked = false;
      $("condition-filter").checked = false;
      searchProducts();
    });
    $("export-products").addEventListener("click", exportProducts);
    $("document-query").addEventListener("input", runDocumentSearch);
    $("document-type").addEventListener("change", runDocumentSearch);
    $("document-regime").addEventListener("change", runDocumentSearch);
    $("reset-documents").addEventListener("click", () => {
      $("document-query").value = "";
      $("document-type").value = "";
      $("document-regime").value = "";
      runDocumentSearch();
    });
    $("clear-compare").addEventListener("click", () => {
      comparison = [];
      const saved = saveStored(STORAGE.compare, comparison);
      renderComparison();
      if (saved) showStatus(t("comparisonCleared"));
    });
    $("clear-history").addEventListener("click", () => {
      history = [];
      const saved = saveStored(STORAGE.history, history);
      renderHistory();
      if (saved) showStatus(t("historyCleared"));
    });
    document.querySelectorAll(".help-choice").forEach((button) => button.addEventListener("click", () => renderHelp(button.dataset.help)));
    renderHelp();
    searchProducts();
    runDocumentSearch();
    renderFavorites();
    renderComparison();
    renderHistory();
  }

  init();
})();
