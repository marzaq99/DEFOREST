(() => {
  "use strict";

  const DATA = window.RDUE_DATA;
  const STORAGE = {
    favorites: "rdue-assistant-favorites-v1",
    history: "rdue-assistant-history-v1",
    compare: "rdue-assistant-compare-v1"
  };
  const $ = (id) => document.getElementById(id);
  const statusEl = $("status");
  let statusTimer;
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

  function readStored(key, fallback) {
    try {
      const value = localStorage.getItem(key);
      if (value === null) return fallback;
      const parsed = JSON.parse(value);
      if (Array.isArray(parsed)) return parsed;
      showStatus("Les données enregistrées dans ce navigateur ont un format invalide.", true);
      return fallback;
    } catch (error) {
      showStatus(`Impossible de lire les données enregistrées dans ce navigateur : ${error.message}`, true);
      return fallback;
    }
  }

  function saveStored(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch (error) {
      showStatus(`Enregistrement impossible dans ce navigateur : ${error.message}`, true);
      return false;
    }
  }

  function normalize(value) {
    return String(value ?? "")
      .toLocaleLowerCase("fr")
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

  function productText(product) {
    return normalize(`${product.code} ${product.english} ${product.french} ${product.note}`);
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

      const familyText = normalize(product.family);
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
      if (sort === "family") return a.product.family.localeCompare(b.product.family, "fr") || digits(a.product.code).localeCompare(digits(b.product.code), "fr", { numeric: true });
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
    $("product-count").textContent = `${productHits.length} résultat${productHits.length === 1 ? "" : "s"} sur ${DATA.products.length} lignes`;
    if (!productHits.length) {
      productResults.append(makeEmpty("Aucun résultat", "Essayez un code ou un mot-clé plus court, ou retirez un filtre."));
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
        textSpan(product.family, "row-family"),
        textSpan(product.isEx ? "EX" : "", product.isEx ? "badge" : ""),
        textSpan(product.date, "row-date"),
        textSpan(product.french, "row-description")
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
      panel.append(makeEmpty("Aucun résultat", "Saisissez un code douanier ou un mot-clé, puis ajustez les filtres."));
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
    title.textContent = `${product.code}  |  ${product.family.toLocaleUpperCase("fr")}`;
    const subtitle = document.createElement("p");
    subtitle.className = "detail-subtitle";
    subtitle.textContent = `${product.french} [T — traduction indicative]`;
    heading.append(title, subtitle);

    const actions = document.createElement("div");
    actions.className = "detail-actions";
    actions.append(
      actionButton(favorites.includes(productKey(product)) ? "Retirer des favoris" : "Ajouter aux favoris", () => toggleFavorite(product), favorites.includes(productKey(product)) ? "button" : "button button-primary"),
      actionButton("Comparer", () => addToComparison(product)),
      actionButton("Copier", () => copyText(fullProductText(product))),
      actionButton("Imprimer", printProduct)
    );
    top.append(heading, actions);
    card.append(top);

    const notices = document.createElement("div");
    notices.className = "notice-stack";
    if (product.isEx) {
      notices.append(notice("Attention : code EX. Vérifiez la composition et les caractéristiques du produit avant de conclure à son assujettissement au RDUE.", "danger"));
    } else {
      notices.append(notice("Code repris à l'annexe I (sans mention EX), sous réserve des conditions applicables. L'outil ne conclut pas à l'assujettissement.", "info"));
    }
    const exclusionCount = product.exclusionFlags.length;
    notices.append(notice(
      exclusionCount
        ? `Exclusions mentionnées sur cette ligne : ${exclusionCount}. Consultez le détail ci-dessous.`
        : "Aucune exclusion mentionnée sur cette ligne. Les notes de famille et la note générale (5) restent à vérifier.",
      exclusionCount ? "" : "info"
    ));
    notices.append(notice(
      product.date === "30/12/2027"
        ? "Date d'application distincte : 30/12/2027. La base source demande de confirmer l'état de l'annexe I."
        : "Date source : 30/12/2026. Vérifiez que les textes et calendriers en vigueur sont à jour."
    ));
    card.append(notices);

    card.append(
      detailSection("Désignation officielle (annexe I, anglais) [S]", product.english, "source-text"),
      detailSection("Désignation française [T — traduction indicative]", product.french),
      detailSection("Matière première et code", `Matière première : ${product.family}\nCode annexe I : ${product.code}\nCode NC à 8 chiffres : ${digits(product.code).length === 8 ? digits(product.code) : "Information non précisée dans les documents sources"}\nMention EX : ${product.isEx ? "Oui (seule une partie des produits de la position peut être concernée)" : "Non"}`),
      detailSection("Périmètre RDUE", "Le code apparaît dans l'annexe I. Le fait qu'un produit précis soit effectivement concerné dépend de la situation réelle, des exclusions, exemptions et notes applicables. L'outil ne tranche pas."),
      detailSection("Importation / exportation", "La source indique que le règlement vise la mise en libre pratique et l'exportation. L'annexe I ne distingue pas ces régimes ligne par ligne ; les conditions réelles restent à vérifier."),
      detailSection("Date d'application", product.date === "30/12/2027"
        ? `${product.date} pour cette ligne selon l'annexe source. La date applicable aux micro et petits opérateurs n'est pas précisée pour cette ligne.`
        : `Grands opérateurs : ${product.date}.\nMicro et petits opérateurs : 30/06/2027 selon la source du projet.`),
      renderExclusions(product),
      detailSection("Note de famille", familyNotes[product.family] || "Aucune note de périmètre particulière pour cette famille dans le document source."),
      detailSection("Note générale (5)", "La note générale porte notamment sur les échantillons de valeur et quantité négligeables destinés à solliciter des commandes, et les produits destinés à des examens, analyses ou essais (rapprochement indicatif : Y187)."),
      detailSection("Particularités", product.note || "Aucune particularité signalée pour cette ligne dans la source."),
      detailSection("Codes documentaires à examiner [T — indicatif]", suggestedDocCodes(product)),
      detailSection("Référence juridique", "Règlement (UE) 2023/1115, annexe I (version consolidée fournie). La source mentionne également les règlements (UE) 2025/2650 et (UE) 2026/2102 ; leur intégration et leur état à jour doivent être vérifiés.")
    );

    const footer = document.createElement("div");
    footer.className = "detail-footer";
    footer.textContent = "Les désignations françaises sont des traductions indicatives non officielles. Confirmez le classement et les exigences auprès des sources juridiques et douanières applicables.";
    card.append(footer);
    return card;
  }

  function renderExclusions(product) {
    const section = document.createElement("section");
    section.className = "detail-section";
    const heading = document.createElement("h4");
    heading.textContent = "Exclusions mentionnées dans la source [S]";
    section.append(heading);
    if (!product.exclusionFlags) {
      section.append(paragraph("Aucune mention « not including » sur cette ligne de l'annexe I."));
      return section;
    }
    const list = document.createElement("ul");
    for (const flag of product.exclusionFlags) {
      const item = document.createElement("li");
      item.append(document.createTextNode(exclusionInfo[flag].english));
      const translation = document.createElement("span");
      translation.textContent = `[T — traduction indicative] ${exclusionInfo[flag].french}`;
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
    const codes = ["Y129 (marchandises hors règlement)", "Y187 (échantillons / essais)"];
    if (/[WUV]/.test(product.exclusionFlags)) codes.push("Y133 (usagés / déchets / produits récupérés)");
    if (/[PR]/.test(product.exclusionFlags)) codes.push("Y190 (emballages)");
    if (/[MC]/.test(product.exclusionFlags)) codes.push("Y191 (médicaments / correspondance)");
    return `${codes.join("\n")}\nAucun code n'est déduit automatiquement ; l'usage dépend de la situation réelle.`;
  }

  function fullProductText(product) {
    const exclusions = product.exclusionFlags.length
      ? product.exclusionFlags.map((flag) => `- ${exclusionInfo[flag].english}`).join("\n")
      : "Aucune exclusion mentionnée sur cette ligne.";
    return [
      `RDUE | ${product.code} | ${product.family}`,
      `Désignation officielle (anglais) : ${product.english}`,
      `Désignation française indicative : ${product.french}`,
      `Date d'application : ${product.date}`,
      `Mention EX : ${product.isEx ? "Oui" : "Non"}`,
      `Exclusions :\n${exclusions}`,
      `Particularités : ${product.note || "Aucune"}`,
      "Traduction indicative non officielle ; l'outil ne détermine pas l'assujettissement."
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
      const fullText = normalize(`${documentCode.code} ${documentCode.type} ${documentCode.title} ${documentCode.explanation} ${documentCode.conditions}`);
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
    $("document-count").textContent = `${documentHits.length} code${documentHits.length === 1 ? "" : "s"} sur ${DATA.documents.length}`;
    if (!documentHits.length) {
      documentResults.append(makeEmpty("Aucun code trouvé", "Essayez un code (C716, Y129) ou un autre mot-clé."));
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
      row.append(textSpan(item.code, "row-code"), textSpan(item.type, "type-badge"), textSpan(regimeLabel(item.regimes), "regime-text"));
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
      panel.append(makeEmpty("Aucun code trouvé", "Essayez un code documentaire ou retirez un filtre."));
      return;
    }
    const top = document.createElement("div");
    top.className = "detail-top";
    const heading = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = `${item.code}  |  ${item.type.toLocaleUpperCase("fr")}`;
    const subtitle = document.createElement("p");
    subtitle.className = "detail-subtitle";
    subtitle.textContent = regimeLabel(item.regimes);
    heading.append(title, subtitle);
    const actions = document.createElement("div");
    actions.className = "detail-actions";
    actions.append(actionButton("Copier", () => copyText(`${item.code}\n${documentBody(item)}`)));
    top.append(heading, actions);

    const card = document.createElement("div");
    card.className = "printable";
    card.append(
      top,
      detailSection("Intitulé officiel [S]", item.title, "source-text"),
      detailSection("Explication simple [T — déduction technique]", item.explanation),
      detailSection("Régime concerné", regimeLabel(item.regimes)),
      detailSection("Conditions et restrictions", item.conditions || "Information non précisée dans les documents sources"),
      detailSection("Rappel", "L'usage d'un code documentaire dépend de la situation réglementaire réelle ; il ne se déduit pas du seul code douanier.")
    );
    if (item.code === "C718") card.append(detailSection("Numéro conventionnel associé", "99EU9999999999"));
    panel.append(card);
  }

  function documentBody(item) {
    return [
      `INTITULÉ OFFICIEL [S]\n${item.title}`,
      `EXPLICATION SIMPLE [T — déduction technique]\n${item.explanation}`,
      `RÉGIME CONCERNÉ\n${regimeLabel(item.regimes)}`,
      `CONDITIONS ET RESTRICTIONS\n${item.conditions}`,
      "L'usage d'un code documentaire dépend de la situation réglementaire réelle."
    ].join("\n\n");
  }

  function regimeLabel(regimes) {
    const names = [];
    if (regimes.includes("I")) names.push("Importation");
    if (regimes.includes("E")) names.push("Exportation");
    if (regimes.includes("R")) names.push("Réimportation");
    return names.join(" / ") || "Non précisé";
  }

  function toggleFavorite(product) {
    const key = productKey(product);
    favorites = favorites.includes(key) ? favorites.filter((item) => item !== key) : [key, ...favorites];
    const saved = saveStored(STORAGE.favorites, favorites);
    $("favorite-count").textContent = favorites.length;
    renderProductDetail(product);
    renderFavorites();
    if (saved) showStatus(favorites.includes(key) ? "Produit ajouté aux favoris." : "Produit retiré des favoris.");
  }

  function renderFavorites() {
    const panel = $("favorite-list");
    panel.replaceChildren();
    $("favorite-count").textContent = favorites.length;
    const savedProducts = favorites.map((key) => byProductKey.get(key)).filter(Boolean);
    if (!savedProducts.length) {
      panel.append(makeEmpty("Aucun favori", "Ajoutez un produit à vos favoris depuis sa fiche."));
      return;
    }
    for (const product of savedProducts) {
      const row = document.createElement("div");
      row.className = "wide-row";
      const open = actionButton(`${product.code} · ${product.family}`, () => openProduct(product), "row-open");
      const date = textSpan(product.date, "row-secondary");
      const description = textSpan(product.french, "row-description");
      const buttons = document.createElement("div");
      buttons.className = "row-buttons";
      buttons.append(actionButton("Ouvrir", () => openProduct(product)), actionButton("Retirer", () => toggleFavorite(product), "button button-quiet button-danger"));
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
      showStatus("Ce produit figure déjà dans la comparaison.");
      return;
    }
    comparison = [...comparison, key].slice(-3);
    const saved = saveStored(STORAGE.compare, comparison);
    renderComparison();
    if (saved) showStatus(`Produit ajouté à la comparaison (${comparison.length}/3).`);
  }

  function renderComparison() {
    const panel = $("comparison");
    panel.replaceChildren();
    const items = comparison.map((key) => byProductKey.get(key)).filter(Boolean);
    if (!items.length) {
      panel.append(makeEmpty("Aucun produit à comparer", "Ouvrez une fiche produit et sélectionnez « Comparer »."));
      return;
    }
    const rows = [
      ["Code", (item) => item.code],
      ["Matière première", (item) => item.family],
      ["Mention EX", (item) => item.isEx ? "Oui" : "Non"],
      ["Date d'application", (item) => item.date],
      ["Désignation (anglais)", (item) => item.english],
      ["Désignation française indicative", (item) => item.french],
      ["Exclusions", (item) => item.exclusionFlags.length ? exclusionTexts(item).join("\n") : "Aucune mention"],
      ["Particularités", (item) => item.note || "—"]
    ];
    const table = document.createElement("table");
    table.className = "comparison-table";
    const head = document.createElement("tr");
    head.append(textCell("th", "Champ"));
    for (const item of items) {
      const cell = document.createElement("th");
      const title = document.createElement("div");
      title.textContent = `${item.code} · ${item.family}`;
      const remove = actionButton("Retirer", () => {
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
      panel.append(makeEmpty("Aucune recherche récente", "Les recherches lancées avec Entrée ou en quittant le champ apparaîtront ici."));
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
      buttons.append(actionButton("Relancer", () => applyHistory(entry)));
      row.append(open, filters, count, buttons);
      panel.append(row);
    }
  }

  function historyFilterLabel(entry) {
    const labels = [];
    if (entry.family) labels.push(entry.family);
    if (entry.date) labels.push(entry.date);
    if (entry.ex) labels.push("EX uniquement");
    if (entry.conditions) labels.push("Exclusions / conditions");
    if (entry.sort !== "relevance") labels.push(`Tri : ${entry.sort}`);
    return labels.join(" · ") || "Aucun filtre";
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
        title: "Les sept matières premières",
        paragraphs: [
          "L'annexe I du règlement (UE) 2023/1115 couvre les bovins, le cacao, le café, l'huile de palme, le caoutchouc, le soja et le bois.",
          familyNotes.Bovins,
          familyNotes["Huile de palme"],
          familyNotes.Caoutchouc,
          familyNotes.Bois,
          "Les documents source ne signalent pas de note particulière de périmètre pour le cacao et le soja. La note générale (5) porte notamment sur les échantillons et les produits destinés à des essais (rapprochement indicatif : Y187)."
        ]
      },
      codes: {
        title: "Code normal et code EX",
        paragraphs: [
          "Un code sans la mention « ex » est repris tel quel dans l'annexe I. Avec la mention « ex », seule une partie des produits classés sous la position peut être concernée, selon la désignation et les exclusions de l'annexe.",
          "La présence d'un code EX ne suffit jamais à établir l'assujettissement. Il faut distinguer le code repris dans l'annexe, le produit effectivement concerné, les exclusions ou exemptions, et les situations qui demandent une vérification complémentaire.",
          "La base source ne fournit pas de code NC à 8 chiffres pour la plupart des lignes ; l'application n'en invente aucun."
        ]
      },
      process: {
        title: "Diligence raisonnable — repères du document source",
        paragraphs: [
          "La source décrit un système de diligence raisonnable comprenant le recueil d'informations, l'évaluation du risque et, si nécessaire, son atténuation. Les produits provenant de pays ou parties de pays à risque faible peuvent relever de la diligence simplifiée selon les conditions applicables.",
          "La déclaration de diligence raisonnable (DDR) est déposée dans TRACES-NT et donne lieu à une référence. Selon la situation, une déclaration simplifiée peut concerner certains micro ou petits opérateurs primaires.",
          "La référence ou l'identifiant pertinent est obtenu avant la mise en libre pratique ou l'exportation. Les codes C716, C717, C718, C720 et C725 ainsi que les codes Y… sont présentés dans l'onglet documentaire ; leur utilisation dépend du cas réel."
        ]
      },
      dates: {
        title: "Dates et points à vérifier",
        paragraphs: [
          "La base source mentionne le 30/12/2026 pour la plupart des lignes, le 30/06/2027 pour les micro et petits opérateurs, et le 30/12/2027 pour certaines lignes portant une date distincte.",
          "La source fait référence aux règlements (UE) 2025/2650 et (UE) 2026/2102 et signale elle-même des éléments à confirmer, notamment l'intégration de la mise à jour de l'annexe I.",
          "Les références, échéances et textes peuvent évoluer. Vérifiez les informations officielles à jour avant toute décision ou déclaration en douane."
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
    caution.textContent = "Outil documentaire informatif. Il ne constitue pas un avis juridique ou douanier, ne détermine pas l'assujettissement et ne remplace pas la vérification des textes officiels.";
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
      showStatus("Aucun résultat à exporter.");
      return;
    }
    const rows = [
      ["Matière première", "Code", "Mention EX", "Désignation (EN, annexe I)", "Désignation (FR, indicative)", "Exclusions (EN)", "Date d'application", "Particularités"],
      ...productHits.map((product) => [
        product.family, product.code, product.isEx ? "Oui" : "Non", product.english, product.french,
        exclusionTexts(product).join(" ; "), product.date, product.note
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
    showStatus(`${productHits.length} résultat(s) exporté(s) en CSV.`);
  }

  function csvCell(value) {
    return `"${String(value ?? "").replace(/"/g, '""')}"`;
  }

  async function copyText(value) {
    try {
      if (!navigator.clipboard?.writeText) throw new Error("Accès au presse-papiers indisponible. Utilisez HTTPS ou localhost.");
      await navigator.clipboard.writeText(value);
      showStatus("Texte copié dans le presse-papiers.");
    } catch (error) {
      showStatus(`Copie impossible : ${error.message}`, true);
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
    $("dataset-summary").textContent = `${DATA.products.length} produits · ${DATA.documents.length} codes documentaires`;
    const familyFilter = $("family-filter");
    for (const family of families) {
      const option = document.createElement("option");
      option.value = family;
      option.textContent = family;
      familyFilter.append(option);
    }

    document.querySelectorAll(".tab").forEach((tab) => tab.addEventListener("click", () => showPage(tab.dataset.page)));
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
      if (saved) showStatus("Comparaison vidée.");
    });
    $("clear-history").addEventListener("click", () => {
      history = [];
      const saved = saveStored(STORAGE.history, history);
      renderHistory();
      if (saved) showStatus("Historique effacé.");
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
