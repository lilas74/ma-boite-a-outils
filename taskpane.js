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
  const applyBtn = document.getElementById("apply-image-btn");
  const statusEl = document.getElementById("shape-image-status");

  // Image choisie, conservée en base64 (sans le préfixe "data:image/...;base64,")
  let selectedImageBase64 = null;

  fileInput.addEventListener("change", () => {
    const file = fileInput.files && fileInput.files[0];
    selectedImageBase64 = null;
    applyBtn.disabled = true;
    setStatus(statusEl, "", "");

    if (!file) {
      fileNameLabel.textContent = "Choisir une image…";
      return;
    }

    fileNameLabel.textContent = file.name;

    const reader = new FileReader();
    reader.onload = () => {
      // reader.result ressemble à "data:image/png;base64,iVBORw0KG..."
      const commaIndex = reader.result.indexOf(",");
      selectedImageBase64 = reader.result.substring(commaIndex + 1);
      applyBtn.disabled = false;
    };
    reader.onerror = () => {
      setStatus(statusEl, "Impossible de lire ce fichier image.", "error");
    };
    reader.readAsDataURL(file);
  });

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
