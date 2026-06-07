/* ==========================================================================
 * Ma Boîte à outils — logique du volet de tâches
 *
 * Comment ajouter un nouvel outil plus tard :
 *   1. Duplique une <section class="tool"> dans taskpane.html
 *   2. Écris une fonction d'initialisation "initMonNouvelOutil()" ici,
 *      sur le même modèle que initShapeToImageTool()
 *   3. Appelle-la depuis Office.onReady (tout en bas de ce fichier)
 *
 * Chaque outil est isolé dans sa propre fonction : tu peux copier-coller
 * tout le bloc, renommer les IDs, et adapter la logique métier au milieu.
 * ========================================================================== */

/* ==========================================================================
 * Mode sombre du PANNEAU lui-même
 *
 * À ne pas confondre avec l'outil "Fond sombre" (qui change le fond des
 * diapos) : ceci change juste l'apparence de ce volet de tâches, et se
 * mémorise d'une session à l'autre via localStorage.
 * ========================================================================== */
const DARK_THEME_STORAGE_KEY = "maBoiteAOutils.panelTheme";

function applyPanelTheme(isDark) {
  document.body.classList.toggle("dark-theme", isDark);
  const btn = document.getElementById("theme-toggle-btn");
  if (btn) {
    btn.textContent = isDark ? "☀️ Mode clair" : "🌙 Mode sombre";
  }
}

function initPanelThemeToggle() {
  const btn = document.getElementById("theme-toggle-btn");

  let savedPreference = null;
  try {
    savedPreference = localStorage.getItem(DARK_THEME_STORAGE_KEY);
  } catch (e) {
    // Stockage indisponible (mode privé, restrictions du host…) — on ignore.
  }
  applyPanelTheme(savedPreference === "dark");

  btn.addEventListener("click", () => {
    const nowDark = !document.body.classList.contains("dark-theme");
    applyPanelTheme(nowDark);
    try {
      localStorage.setItem(DARK_THEME_STORAGE_KEY, nowDark ? "dark" : "light");
    } catch (e) {
      // Pas grave si on ne peut pas mémoriser — le bouton reste fonctionnel.
    }
  });
}


Office.onReady((info) => {
  // Le bouton de thème du panneau fonctionne même hors PowerPoint
  initPanelThemeToggle();

  // Ce complément ne sert qu'à PowerPoint
  if (info.host !== Office.HostType.PowerPoint) {
    document.getElementById("load-message").textContent =
      "Ce complément est conçu pour PowerPoint.";
    return;
  }

  document.getElementById("load-message").classList.add("hidden");
  document.getElementById("app").classList.remove("hidden");

  initShapeToImageTool();
  initDarkPaletteTool();
  initTextStylesTool();
  initCardStylesTool();

  // >>> Prochain outil : appelle ici ta fonction d'init, ex :
  // initMonNouvelOutil();
});


/* ==========================================================================
 * OUTIL 1 — Forme → Zone d'image
 *
 * Remplit directement la (les) forme(s) sélectionnée(s) avec une image,
 * via shape.fill.setImage(). L'image épouse exactement le contour de la
 * forme — pas de bidouille de fusion/intersection nécessaire ici, l'API
 * JS le fait nativement (PowerPointApi 1.8+).
 * ========================================================================== */
function initShapeToImageTool() {
  const fileInput = document.getElementById("shape-image-input");
  const fileNameLabel = document.getElementById("shape-image-filename");
  const urlInput = document.getElementById("shape-image-url");
  const urlBtn = document.getElementById("shape-image-url-btn");
  const pasteZone = document.getElementById("shape-image-paste-zone");
  const previewWrap = document.getElementById("shape-image-preview-wrap");
  const previewImg = document.getElementById("shape-image-preview");
  const previewLabel = document.getElementById("shape-image-preview-label");
  const applyBtn = document.getElementById("apply-image-btn");
  const statusEl = document.getElementById("shape-image-status");

  // Image actuellement sélectionnée, en base64 SANS préfixe "data:...;base64,"
  // — c'est la forme attendue par shape.fill.setImage().
  let selectedImageBase64 = null;

  // ------------------------------------------------------------------
  // Utilitaires partagés par les trois sources d'image ci-dessous
  // ------------------------------------------------------------------

  // Lit un Blob/File et résout sa "data URL" complète
  // (ex: "data:image/png;base64,iVBORw0KG...") — on garde le préfixe ici
  // pour que l'aperçu <img> affiche le bon type d'image.
  function readBlobAsDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error("Lecture du fichier impossible"));
      reader.readAsDataURL(blob);
    });
  }

  function base64FromDataUrl(dataUrl) {
    const commaIndex = dataUrl.indexOf(",");
    return dataUrl.substring(commaIndex + 1);
  }

  // Mémorise l'image choisie (quelle que soit sa source) et met à jour
  // l'aperçu + active le bouton "Remplir".
  function useImage(dataUrl, label) {
    selectedImageBase64 = base64FromDataUrl(dataUrl);
    previewImg.src = dataUrl;
    previewLabel.textContent = label;
    previewWrap.classList.remove("hidden");
    applyBtn.disabled = false;
    setStatus(statusEl, "", "");
  }

  // ------------------------------------------------------------------
  // Source 1 — fichier existant sur le disque
  // ------------------------------------------------------------------
  fileInput.addEventListener("change", async () => {
    const file = fileInput.files && fileInput.files[0];
    if (!file) {
      fileNameLabel.textContent = "Choisir un fichier image…";
      return;
    }
    fileNameLabel.textContent = file.name;
    try {
      const dataUrl = await readBlobAsDataUrl(file);
      useImage(dataUrl, file.name);
    } catch (e) {
      setStatus(statusEl, "Impossible de lire ce fichier image.", "error");
    }
  });

  // ------------------------------------------------------------------
  // Source 2 — URL internet (téléchargée côté navigateur)
  //
  // Limite connue : certains sites n'autorisent pas qu'on récupère leurs
  // images depuis un autre site (restriction CORS). Dans ce cas, on
  // suggère le copier-coller (source 3), qui contourne le problème
  // puisque c'est le système d'exploitation qui gère le transfert.
  // ------------------------------------------------------------------
  urlBtn.addEventListener("click", async () => {
    const url = urlInput.value.trim();
    if (!url) {
      setStatus(statusEl, "Colle d'abord l'URL d'une image.", "error");
      return;
    }

    urlBtn.disabled = true;
    setStatus(statusEl, "Téléchargement de l'image…", "");

    try {
      const response = await fetch(url);
      if (!response.ok) {
        throw new Error("Le serveur a répondu avec le code " + response.status);
      }
      const blob = await response.blob();
      if (!blob.type || !blob.type.startsWith("image/")) {
        throw new Error("Ce lien ne semble pas pointer vers une image.");
      }
      const dataUrl = await readBlobAsDataUrl(blob);
      useImage(dataUrl, url);
    } catch (error) {
      console.error(error);
      setStatus(
        statusEl,
        "Impossible de récupérer cette image directement (le site bloque " +
          "probablement les requêtes externes — restriction CORS). Astuce : " +
          "ouvre l'image dans ton navigateur, fais clic droit → Copier l'image, " +
          "puis colle-la juste en dessous (Ctrl+V).",
        "error"
      );
    } finally {
      urlBtn.disabled = false;
    }
  });

  // ------------------------------------------------------------------
  // Source 3 — copier-coller depuis le presse-papiers
  //
  // Couvre à la fois "image existante" (copiée depuis l'Explorateur/Finder
  // ou une autre appli) et "image trouvée sur internet" (copiée depuis le
  // navigateur) : c'est souvent la méthode la plus fiable des trois.
  // ------------------------------------------------------------------
  pasteZone.addEventListener("paste", async (event) => {
    const items = (event.clipboardData && event.clipboardData.items) || [];
    let imageItem = null;
    for (let i = 0; i < items.length; i++) {
      if (items[i].type && items[i].type.indexOf("image/") === 0) {
        imageItem = items[i];
        break;
      }
    }

    if (!imageItem) {
      setStatus(
        statusEl,
        "Le presse-papiers ne contient pas d'image. Copie une image (clic droit → Copier l'image) puis recolle ici.",
        "error"
      );
      return;
    }

    event.preventDefault();
    const blob = imageItem.getAsFile();
    try {
      const dataUrl = await readBlobAsDataUrl(blob);
      useImage(dataUrl, "Image collée depuis le presse-papiers");
    } catch (e) {
      setStatus(statusEl, "Impossible de lire l'image collée.", "error");
    }
  });

  // Petit confort : un clic sur la zone la met au focus, prête à recevoir Ctrl+V
  pasteZone.addEventListener("click", () => pasteZone.focus());

  // ------------------------------------------------------------------
  // Bouton "Remplir" — commun aux trois sources d'image ci-dessus
  // ------------------------------------------------------------------
  applyBtn.addEventListener("click", async () => {
    if (!selectedImageBase64) {
      setStatus(statusEl, "Choisis d'abord une image.", "error");
      return;
    }

    applyBtn.disabled = true;
    setStatus(statusEl, "Application de l'image en cours…", "");

    try {
      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items");
        await context.sync();

        if (!shapes.items || shapes.items.length === 0) {
          throw new NoShapeSelectedError();
        }

        shapes.items.forEach((shape) => {
          shape.fill.setImage(selectedImageBase64);
        });

        await context.sync();
      });

      const count = "plusieurs";
      setStatus(
        statusEl,
        "✓ Image appliquée à la forme sélectionnée. Sélectionne d'autres formes pour recommencer.",
        "success"
      );
    } catch (error) {
      if (error instanceof NoShapeSelectedError) {
        setStatus(
          statusEl,
          "Sélectionne d'abord une ou plusieurs formes sur le diapo, puis réessaie.",
          "error"
        );
      } else {
        console.error(error);
        setStatus(
          statusEl,
          "Une erreur est survenue : " + (error && error.message ? error.message : error),
          "error"
        );
      }
    } finally {
      applyBtn.disabled = !selectedImageBase64;
    }
  });
}

/* ==========================================================================
 * OUTIL 2 — Fond sombre & palette de couleurs
 *
 * Important : l'API JS de PowerPoint ne permet PAS de réécrire le
 * ThemeColorScheme (contrairement à ta macro VBA Theme_Colors, qui modifie
 * pres.SlideMaster.Theme.ThemeColorScheme(...).RGB — cette propriété est en
 * lecture seule côté complément). On obtient donc le même résultat visuel
 * autrement :
 *   (A) en posant un remplissage uni directement sur le fond des diapos
 *       (slide.background.fill.setSolidFill, PowerPointApi 1.10+)
 *   (B) en appliquant chaque couleur de la palette directement aux formes
 *       nommées "accent 1".."accent 6" sur tout le diaporama — exactement
 *       les formes que ta macro met à jour en plus du thème.
 * ========================================================================== */
function initDarkPaletteTool() {
  // -- Fond sombre --
  const darkColorInput = document.getElementById("dark-bg-color");
  const darkScopeAll = document.getElementById("dark-bg-scope-all");
  const darkApplyBtn = document.getElementById("dark-bg-apply-btn");
  const darkStatus = document.getElementById("dark-bg-status");

  // -- Palette : 6 couleurs, appliquées directement à la sélection courante --
  const paletteInputs = [1, 2, 3, 4, 5, 6].map((i) =>
    document.getElementById("palette-color-" + i)
  );
  const paletteApplyBtns = Array.from(document.querySelectorAll(".swatch-apply-btn"));
  const paletteStatus = document.getElementById("palette-status");

  // ------------------------------------------------------------------
  // (A) Fond sombre — diapo actuelle ou tout le diaporama
  // ------------------------------------------------------------------
  darkApplyBtn.addEventListener("click", async () => {
    const hex = darkColorInput.value;
    const applyToAll = darkScopeAll.checked;

    darkApplyBtn.disabled = true;
    setStatus(darkStatus, "Application du fond en cours…", "");

    try {
      let count = 0;
      await PowerPoint.run(async (context) => {
        const slides = applyToAll
          ? context.presentation.slides
          : context.presentation.getSelectedSlides();
        slides.load("items");
        await context.sync();

        if (!slides.items || slides.items.length === 0) {
          throw new Error("Aucune diapo à modifier (sélectionne une diapo dans le volet de gauche).");
        }

        slides.items.forEach((slide) => {
          slide.background.fill.setSolidFill({ color: hex });
        });
        count = slides.items.length;

        await context.sync();
      });

      setStatus(
        darkStatus,
        "✓ Fond appliqué à " + count + (count > 1 ? " diapos." : " diapo."),
        "success"
      );
    } catch (error) {
      console.error(error);
      setStatus(
        darkStatus,
        "Erreur : " + (error && error.message ? error.message : error) +
          " (nécessite une version récente de PowerPoint — Microsoft 365 à jour ou PowerPoint sur le web).",
        "error"
      );
    } finally {
      darkApplyBtn.disabled = false;
    }
  });

  // ------------------------------------------------------------------
  // (B) Palette — applique directement la couleur choisie aux formes
  // actuellement sélectionnées dans le diaporama. Aucun renommage requis :
  // on agit sur la sélection courante, comme un pot de peinture.
  // ------------------------------------------------------------------
  paletteApplyBtns.forEach((btn) => {
    btn.addEventListener("click", async () => {
      const idx = parseInt(btn.getAttribute("data-index"), 10);
      const hex = paletteInputs[idx - 1].value;

      paletteApplyBtns.forEach((b) => (b.disabled = true));
      setStatus(paletteStatus, "Application de la couleur à la sélection…", "");

      try {
        let count = 0;

        await PowerPoint.run(async (context) => {
          const shapes = context.presentation.getSelectedShapes();
          shapes.load("items");
          await context.sync();

          if (!shapes.items || shapes.items.length === 0) {
            throw new NoShapeSelectedError();
          }

          shapes.items.forEach((shape) => {
            shape.fill.setSolidColor(hex);
          });
          count = shapes.items.length;

          await context.sync();
        });

        setStatus(
          paletteStatus,
          "✓ Couleur appliquée à " + count + (count > 1 ? " formes." : " forme."),
          "success"
        );
      } catch (error) {
        if (error instanceof NoShapeSelectedError) {
          setStatus(
            paletteStatus,
            "Sélectionne une ou plusieurs formes sur le diapo, puis clique à nouveau sur « Appliquer ».",
            "error"
          );
        } else {
          console.error(error);
          setStatus(
            paletteStatus,
            "Erreur : " + (error && error.message ? error.message : error),
            "error"
          );
        }
      } finally {
        paletteApplyBtns.forEach((b) => (b.disabled = false));
      }
    });
  });
}


/* ==========================================================================
 * OUTIL 3 — Styles de texte (Title / Heading / Subheading / Body)
 * ==========================================================================
 * Réglages par défaut par style — ce sont des points de départ, modifiables
 * dans le panneau avant d'appliquer. Au clic sur "Appliquer", on pose la
 * police/taille/gras/italique/couleur/petites-majuscules sur le texte de
 * chaque forme sélectionnée, ET on renomme la forme selon le style — comme
 * le faisait ta macro Text_Styles (qui nommait les zones "Title",
 * "Heading", etc.).
 *
 * Limite plateforme confirmée : l'API PowerPoint JS n'expose pas
 * l'interligne ni l'espacement des caractères en écriture — ni sur
 * TextRange.font, ni sur TextRange.paragraphFormat (seuls
 * bulletFormat / horizontalAlignment / indentLevel y sont exposés).
 * Impossible donc de reproduire cette partie-là de la macro depuis un
 * complément JS ; le menu natif Police/Paragraphe reste la solution.
 * ========================================================================== */
const TEXT_STYLE_PRESETS = {
  Title: { font: "Calibri", size: 40, bold: true, italic: false, color: "#242424", smallCaps: false },
  Heading: { font: "Calibri", size: 28, bold: true, italic: false, color: "#242424", smallCaps: false },
  Subheading: { font: "Calibri", size: 20, bold: false, italic: true, color: "#424242", smallCaps: false },
  Body: { font: "Calibri", size: 16, bold: false, italic: false, color: "#242424", smallCaps: false },
};

function initTextStylesTool() {
  const styleSelect = document.getElementById("text-style-select");
  const fontInput = document.getElementById("text-style-font");
  const sizeInput = document.getElementById("text-style-size");
  const colorInput = document.getElementById("text-style-color");
  const boldInput = document.getElementById("text-style-bold");
  const italicInput = document.getElementById("text-style-italic");
  const smallCapsInput = document.getElementById("text-style-smallcaps");
  const applyBtn = document.getElementById("apply-text-style-btn");
  const statusEl = document.getElementById("text-style-status");

  // Quand on change de style, on précharge ses réglages par défaut —
  // l'utilisateur peut ensuite les ajuster avant d'appliquer.
  function loadPreset(styleName) {
    const preset = TEXT_STYLE_PRESETS[styleName];
    if (!preset) return;
    fontInput.value = preset.font;
    sizeInput.value = preset.size;
    colorInput.value = preset.color;
    boldInput.checked = preset.bold;
    italicInput.checked = preset.italic;
    smallCapsInput.checked = preset.smallCaps;
  }

  styleSelect.addEventListener("change", () => loadPreset(styleSelect.value));
  loadPreset(styleSelect.value); // préremplit avec "Title" au chargement

  applyBtn.addEventListener("click", async () => {
    const styleName = styleSelect.value;
    const fontName = fontInput.value.trim() || "Calibri";
    const fontSize = parseFloat(sizeInput.value) || 18;
    const hexColor = colorInput.value;
    const isBold = boldInput.checked;
    const isItalic = italicInput.checked;
    const isSmallCaps = smallCapsInput.checked;

    applyBtn.disabled = true;
    setStatus(statusEl, "Application du style en cours…", "");

    try {
      let count = 0;

      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items");
        await context.sync();

        if (!shapes.items || shapes.items.length === 0) {
          throw new NoShapeSelectedError();
        }

        shapes.items.forEach((shape) => {
          const textRange = shape.textFrame.textRange;
          textRange.font.name = fontName;
          textRange.font.size = fontSize;
          textRange.font.color = hexColor;
          textRange.font.bold = isBold;
          textRange.font.italic = isItalic;
          textRange.font.smallCaps = isSmallCaps;

          // Renomme la forme selon le style choisi — pratique pour
          // s'y retrouver dans le volet Sélection, et pour réutiliser
          // les autres outils qui pourraient un jour cibler ces noms.
          shape.name = styleName;
        });
        count = shapes.items.length;

        await context.sync();
      });

      setStatus(
        statusEl,
        "✓ Style « " + styleName + " » appliqué et forme(s) renommée(s) (" +
          count + (count > 1 ? " formes)." : " forme)."),
        "success"
      );
    } catch (error) {
      if (error instanceof NoShapeSelectedError) {
        setStatus(
          statusEl,
          "Sélectionne une zone de texte sur le diapo, puis clique à nouveau sur « Appliquer ».",
          "error"
        );
      } else {
        console.error(error);
        setStatus(
          statusEl,
          "Erreur : " + (error && error.message ? error.message : error) +
            " (vérifie que la sélection contient bien une zone de texte).",
          "error"
        );
      }
    } finally {
      applyBtn.disabled = false;
    }
  });
}


/* ==========================================================================
 * OUTIL 4 — Styles de cartes / box (copier remplissage + contour)
 * ==========================================================================
 * Fonctionne en deux temps, comme un pot de peinture :
 *   1. "Récupérer" lit fill.foregroundColor/transparency et
 *      lineFormat.color/weight/dashStyle/style/visible/transparency
 *      sur LA forme de référence sélectionnée, et les garde dans une
 *      variable JS le temps de la session du volet.
 *   2. "Appliquer" repose ces mêmes valeurs sur chaque forme actuellement
 *      sélectionnée via shape.fill.setSolidColor(...) et shape.lineFormat.
 *
 * Pas d'équivalent Office.js au Pick Up/Apply Style natif (confirmé) —
 * on copie donc les propriétés une à une. L'ombre portée n'est pas
 * exposée par l'API PowerPoint JS : impossible de la copier ici.
 * ========================================================================== */
function initCardStylesTool() {
  const captureBtn = document.getElementById("capture-card-style-btn");
  const summaryEl = document.getElementById("card-style-capture-summary");
  const applyBtn = document.getElementById("apply-card-style-btn");
  const statusEl = document.getElementById("card-style-status");

  // Le "presse-papiers de style" — vide tant que rien n'a été récupéré.
  let capturedStyle = null;

  function describeCapturedStyle(style) {
    const fillDesc = style.fillType === "NoFill"
      ? "aucun"
      : (style.fillColor || "—") + " (transparence " + Math.round(style.fillTransparency * 100) + " %)";
    const lineDesc = style.lineVisible === false
      ? "aucun"
      : (style.lineColor || "—") + ", " + (style.lineWeight != null ? style.lineWeight + " pt" : "—") +
        ", " + (style.lineDashStyle || "Solid") + ", " + (style.lineStyle || "Single");

    summaryEl.innerHTML =
      "<strong>Style récupéré</strong><br/>" +
      "Remplissage : " +
      (style.fillColor ? "<span class=\"swatch-dot\" style=\"background:" + style.fillColor + ";\"></span>" : "") +
      fillDesc + "<br/>" +
      "Contour : " +
      (style.lineColor ? "<span class=\"swatch-dot\" style=\"background:" + style.lineColor + ";\"></span>" : "") +
      lineDesc;
    summaryEl.classList.remove("hidden");
  }

  captureBtn.addEventListener("click", async () => {
    captureBtn.disabled = true;
    setStatus(statusEl, "Lecture de la mise en forme…", "");

    try {
      let style = null;

      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items");
        await context.sync();

        if (!shapes.items || shapes.items.length === 0) {
          throw new NoShapeSelectedError();
        }

        const reference = shapes.items[0];
        reference.fill.load("type, foregroundColor, transparency");
        reference.lineFormat.load("color, weight, dashStyle, style, visible, transparency");
        await context.sync();

        style = {
          fillType: reference.fill.type,
          fillColor: reference.fill.type === "NoFill" ? null : reference.fill.foregroundColor,
          fillTransparency: reference.fill.transparency || 0,
          lineVisible: reference.lineFormat.visible,
          lineColor: reference.lineFormat.color,
          lineWeight: reference.lineFormat.weight,
          lineDashStyle: reference.lineFormat.dashStyle,
          lineStyle: reference.lineFormat.style,
          lineTransparency: reference.lineFormat.transparency || 0,
        };
      });

      capturedStyle = style;
      describeCapturedStyle(style);
      applyBtn.disabled = false;
      setStatus(
        statusEl,
        "✓ Style récupéré. Sélectionne maintenant les formes à mettre à jour, puis clique sur « Appliquer ».",
        "success"
      );
    } catch (error) {
      if (error instanceof NoShapeSelectedError) {
        setStatus(
          statusEl,
          "Sélectionne d'abord la forme « modèle » dont tu veux copier la mise en forme.",
          "error"
        );
      } else {
        console.error(error);
        setStatus(
          statusEl,
          "Erreur : " + (error && error.message ? error.message : error),
          "error"
        );
      }
    } finally {
      captureBtn.disabled = false;
    }
  });

  applyBtn.addEventListener("click", async () => {
    if (!capturedStyle) return;

    applyBtn.disabled = true;
    setStatus(statusEl, "Application du style en cours…", "");

    try {
      let count = 0;

      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items");
        await context.sync();

        if (!shapes.items || shapes.items.length === 0) {
          throw new NoShapeSelectedError();
        }

        shapes.items.forEach((shape) => {
          // Remplissage
          if (capturedStyle.fillType === "NoFill") {
            shape.fill.clear();
          } else if (capturedStyle.fillColor) {
            shape.fill.setSolidColor(capturedStyle.fillColor);
            shape.fill.transparency = capturedStyle.fillTransparency;
          }

          // Contour
          shape.lineFormat.visible = capturedStyle.lineVisible;
          if (capturedStyle.lineVisible !== false) {
            if (capturedStyle.lineColor) {
              shape.lineFormat.color = capturedStyle.lineColor;
            }
            if (capturedStyle.lineWeight != null) {
              shape.lineFormat.weight = capturedStyle.lineWeight;
            }
            if (capturedStyle.lineDashStyle) {
              shape.lineFormat.dashStyle = capturedStyle.lineDashStyle;
            }
            if (capturedStyle.lineStyle) {
              shape.lineFormat.style = capturedStyle.lineStyle;
            }
            shape.lineFormat.transparency = capturedStyle.lineTransparency;
          }
        });
        count = shapes.items.length;

        await context.sync();
      });

      setStatus(
        statusEl,
        "✓ Style appliqué à " + count + (count > 1 ? " formes." : " forme."),
        "success"
      );
    } catch (error) {
      if (error instanceof NoShapeSelectedError) {
        setStatus(
          statusEl,
          "Sélectionne une ou plusieurs formes à mettre à jour, puis clique à nouveau sur « Appliquer ».",
          "error"
        );
      } else {
        console.error(error);
        setStatus(
          statusEl,
          "Erreur : " + (error && error.message ? error.message : error),
          "error"
        );
      }
    } finally {
      applyBtn.disabled = false;
    }
  });
}


// Petite erreur dédiée pour distinguer "rien n'est sélectionné"
// des erreurs techniques de l'API.
function NoShapeSelectedError() {
  this.name = "NoShapeSelectedError";
  this.message = "Aucune forme sélectionnée";
}
NoShapeSelectedError.prototype = Object.create(Error.prototype);


/* ==========================================================================
 * Petit utilitaire d'affichage de statut, partagé par tous les outils.
 * ========================================================================== */
function setStatus(element, message, kind) {
  element.textContent = message;
  element.classList.remove("error", "success");
  if (kind) {
    element.classList.add(kind);
  }
}


/* ==========================================================================
 * >>> Prochain outil : écris ta fonction d'init ici, par exemple :
 *
 * function initMonNouvelOutil() {
 *   const btn = document.getElementById("mon-nouvel-outil-btn");
 *   const statusEl = document.getElementById("mon-nouvel-outil-status");
 *
 *   btn.addEventListener("click", async () => {
 *     try {
 *       await PowerPoint.run(async (context) => {
 *         // ... ta logique ...
 *         await context.sync();
 *       });
 *       setStatus(statusEl, "✓ Terminé.", "success");
 *     } catch (error) {
 *       setStatus(statusEl, "Erreur : " + error.message, "error");
 *     }
 *   });
 * }
 * ========================================================================== */
