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

Office.onReady((info) => {
  // Ce complément ne sert qu'à PowerPoint
  if (info.host !== Office.HostType.PowerPoint) {
    document.getElementById("load-message").textContent =
      "Ce complément est conçu pour PowerPoint.";
    return;
  }

  document.getElementById("load-message").classList.add("hidden");
  document.getElementById("app").classList.remove("hidden");

  initShapeToImageTool();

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
