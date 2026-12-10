/* global Office, Word, PhotoLayouts, NefPreview */
(function () {
  "use strict";

  var MM_TO_PT = 72 / 25.4;
  var THUMB_EDGE = 96;
  var MO = 1024 * 1024;
  var RAW_RE = /\.(nef|nrw)$/i;

  var photos = [];

  var els = {};

  function showFatal(message) {
    try {
      setStatus(String(message).substring(0, 300), "error");
    } catch (e) { /* rien */ }
  }

  window.addEventListener("error", function (event) {
    showFatal("Erreur JS : " + (event.message || "inconnue") +
      (event.filename ? " (" + event.filename.split("/").pop() + ":" + event.lineno + ")" : ""));
  });
  window.addEventListener("unhandledrejection", function (event) {
    var reason = event.reason && (event.reason.message || event.reason);
    showFatal("Promesse rejetée : " + reason);
  });

  Office.onReady(function () {
    if (typeof PhotoLayouts === "undefined" || typeof NefPreview === "undefined") {
      setStatus("Script interne non chargé (layouts.js / nef-preview.js). Rechargez le volet " +
        "ou vérifiez le serveur local.", "error");
      return;
    }
    els.fileInput = document.getElementById("file-input");
    els.folderInput = document.getElementById("folder-input");
    els.photoList = document.getElementById("photo-list");
    els.photoSummary = document.getElementById("photo-summary");
    els.insertButton = document.getElementById("insert-button");
    els.clearButton = document.getElementById("clear-button");
    els.status = document.getElementById("status");
    els.autoHelp = document.getElementById("auto-help");
    els.manualHelp = document.getElementById("manual-help");
    els.layoutPicker = document.getElementById("layout-picker");
    els.layoutSelect = document.getElementById("layout-select");
    els.planCard = document.getElementById("preview-plan");
    els.planContent = document.getElementById("plan-content");
    els.optLandscape = document.getElementById("opt-landscape");
    els.optBorder = document.getElementById("opt-border");
    els.optOrder = document.getElementById("opt-order");

    PhotoLayouts.LAYOUTS.forEach(function (layout) {
      var option = document.createElement("option");
      option.value = layout.id;
      option.textContent = layout.label + " — " + layout.capacity + " photos / page";
      els.layoutSelect.appendChild(option);
    });
    els.layoutSelect.value = "grid8";

    els.fileInput.addEventListener("change", onFilesPicked);
    els.folderInput.addEventListener("change", onFolderPicked);
    document.querySelectorAll('input[name="mode"]').forEach(function (radio) {
      radio.addEventListener("change", onModeChange);
    });
    els.layoutSelect.addEventListener("change", updateUi);
    els.optOrder.addEventListener("change", function () {
      if (els.optOrder.checked) sortPhotosBySelection();
      updateUi();
    });
    els.insertButton.addEventListener("click", insertIntoWord);
    els.diagnosticButton = document.getElementById("diagnostic-button");
    if (els.diagnosticButton) {
      els.diagnosticButton.addEventListener("click", runDiagnostics);
    }
    els.clearButton.addEventListener("click", function () {
      photos = [];
      updateUi();
      setStatus("", "");
    });

    updateUi();
  });

  function onModeChange() {
    var manual = document.querySelector('input[name="mode"]:checked').value === "manual";
    els.layoutPicker.classList.toggle("hidden", !manual);
    els.autoHelp.classList.toggle("hidden", manual);
    els.manualHelp.classList.toggle("hidden", !manual);
    updateUi();
  }

  function mode() {
    return document.querySelector('input[name="mode"]:checked').value;
  }

  function isImageFile(file) {
    return /^image\//.test(file.type) || RAW_RE.test(file.name);
  }

  function onFilesPicked(event) {
    Array.prototype.slice.call(event.target.files || [])
      .filter(isImageFile)
      .forEach(addPhoto);
    event.target.value = "";
  }

  function onFolderPicked(event) {
    var files = Array.prototype.slice.call(event.target.files || []).filter(isImageFile);
    if (files.length === 0) {
      setStatus("Aucune image dans ce dossier. Si votre navigateur ne gère pas le choix " +
        "de dossier, utilisez « Choisir des photos… ».", "error");
      return;
    }
    files.sort(function (a, b) {
      var pa = a.webkitRelativePath || a.name;
      var pb = b.webkitRelativePath || b.name;
      return pa.localeCompare(pb, "fr", { numeric: true });
    });
    photos = [];
    files.forEach(addPhoto);
    event.target.value = "";
  }

  function addPhoto(file) {
    setStatus("Lecture de " + file.name + "…", "");
    var prepare = RAW_RE.test(file.name) ? prepareRaw(file) : prepareRaster(file);
    prepare
      .then(function (info) {
        photos.push({
          name: file.name,
          sourceBytes: file.size,
          raw: RAW_RE.test(file.name),
          content: info.content,
          width: info.width,
          height: info.height,
          isPortrait: info.height > info.width,
          thumb: info.thumb,
          order: photos.length
        });
        setStatus("", "");
        updateUi();
      })
      .catch(function (error) {
        setStatus(file.name + " ignoré : " + (error.message || error), "error");
      });
  }

  function prepareRaster(file) {
    return loadImage(file).then(function (image) {
      return { content: file, width: image.width, height: image.height, thumb: makeThumb(image) };
    });
  }

  /* NEF/NRW : extraction de l'aperçu JPEG intégré (pleine résolution sur la plupart
   * des boîtiers Nikon récents) ; le raw lui-même ne peut pas être rendu dans Word. */
  function prepareRaw(file) {
    return file.arrayBuffer().then(function (buffer) {
      var preview = NefPreview.findPreview(buffer);
      if (!preview) {
        throw new Error("pas d'aperçu JPEG intégré trouvé dans ce NEF — convertissez-le en JPEG");
      }
      var blob = new Blob([buffer.slice(preview.offset, preview.offset + preview.length)], {
        type: "image/jpeg"
      });
      return loadImage(blob).then(function (image) {
        return { content: blob, width: image.width, height: image.height, thumb: makeThumb(image) };
      });
    });
  }

  function loadImage(file) {
    if (window.createImageBitmap) {
      return createImageBitmap(file, { imageOrientation: "from-image" })
        .catch(function () {
          return loadImageViaElement(file);
        });
    }
    return loadImageViaElement(file);
  }

  function loadImageViaElement(file) {
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file);
      var image = new Image();
      image.onload = function () {
        URL.revokeObjectURL(url);
        resolve(image);
      };
      image.onerror = function () {
        URL.revokeObjectURL(url);
        reject(new Error("format non pris en charge"));
      };
      image.src = url;
    });
  }

  function drawScaled(image, edge) {
    var scale = Math.min(1, edge / Math.max(image.width, image.height));
    var w = Math.max(1, Math.round(image.width * scale));
    var h = Math.max(1, Math.round(image.height * scale));
    var canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    var context = canvas.getContext("2d");
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, w, h);
    context.drawImage(image, 0, 0, w, h);
    return canvas;
  }

  function makeThumb(image) {
    return drawScaled(image, THUMB_EDGE).toDataURL("image/jpeg", 0.7);
  }

  function readAsBase64(blob) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        var result = String(reader.result);
        resolve(result.substring(result.indexOf(",") + 1));
      };
      reader.onerror = function () {
        reject(new Error("lecture du fichier impossible"));
      };
      reader.readAsDataURL(blob);
    });
  }

  function removePhoto(index) {
    photos.splice(index, 1);
    updateUi();
  }

  function sortPhotosBySelection() {
    photos.sort(function (a, b) { return a.order - b.order; });
  }

  function currentPlan() {
    if (photos.length === 0) return null;
    return PhotoLayouts.buildPlan(photos, mode(), els.layoutSelect.value);
  }

  function updateUi() {
    els.photoList.innerHTML = "";
    photos.forEach(function (photo, index) {
      var thumb = document.createElement("div");
      thumb.className = "photo-thumb";
      var img = document.createElement("img");
      img.src = photo.thumb;
      img.alt = photo.name;
      img.title = photo.name + (photo.isPortrait ? " (portrait)" : " (paysage)") +
        (photo.raw ? " [NEF → aperçu JPEG intégré]" : "");
      var badge = document.createElement("span");
      badge.className = "badge";
      badge.textContent = photo.isPortrait ? "P" : "L";
      var remove = document.createElement("button");
      remove.className = "remove";
      remove.textContent = "×";
      remove.setAttribute("aria-label", "Retirer " + photo.name);
      remove.addEventListener("click", function () { removePhoto(index); });
      thumb.appendChild(img);
      thumb.appendChild(badge);
      thumb.appendChild(remove);
      els.photoList.appendChild(thumb);
    });

    var portraitCount = photos.filter(function (p) { return p.isPortrait; }).length;
    var rawCount = photos.filter(function (p) { return p.raw; }).length;
    var totalSource = photos.reduce(function (sum, p) { return sum + p.sourceBytes; }, 0);
    var summary;
    if (photos.length === 0) {
      summary = "Aucune photo sélectionnée.";
    } else {
      summary = photos.length + " photo(s) — " + portraitCount + " portrait(s), " +
        (photos.length - portraitCount) + " paysage(s)" +
        (rawCount > 0 ? " dont " + rawCount + " NEF (aperçu JPEG intégré)" : "") +
        ". Poids total : " + (totalSource / MO).toFixed(1) +
        " Mo — qualité d'origine, aucune compression.";
    }
    els.photoSummary.textContent = summary;

    els.insertButton.disabled = photos.length === 0;
    els.clearButton.classList.toggle("hidden", photos.length === 0);
    renderPlan();
  }

  function renderPlan() {
    var plan = currentPlan();
    if (!plan) {
      els.planCard.classList.add("hidden");
      return;
    }
    els.planCard.classList.remove("hidden");

    var html = "<table><tr><th>Page</th><th>Modèle</th><th>Photos</th><th>Cellule</th></tr>";
    plan.pages.forEach(function (page, index) {
      var cell = PhotoLayouts.cellSize(page.layout);
      html += "<tr><td>" + (index + 1) + "</td><td>" + page.layout.label + "</td><td>" +
        page.photoIndexes.length + "</td><td>" + cell[0].toFixed(0) + " × " + cell[1].toFixed(0) +
        " mm</td></tr>";
    });
    html += "</table>";
    if (plan.overflow) {
      html += '<p class="small" style="color:#b42318">⚠ Plus de ' + PhotoLayouts.MAX_PAGES +
        " pages A4 avec ce nombre de photos.</p>";
    } else {
      html += '<p class="small muted">' + plan.pages.length + " page(s) A4 paysage.</p>";
    }
    els.planContent.innerHTML = html;
  }

  function setStatus(message, kind) {
    els.status.textContent = message;
    els.status.className = "status " + (kind || "");
  }

  function insertIntoWord() {
    var plan = currentPlan();
    if (!plan || plan.pages.length === 0) return;
    if (plan.overflow) {
      setStatus("Trop de photos : le plan dépasse " + PhotoLayouts.MAX_PAGES +
        " pages A4. Réduisez la sélection ou choisissez un modèle plus dense.", "error");
      return;
    }

    els.insertButton.disabled = true;

    prepareBase64s()
      .then(function () {
        setStatus("Insertion dans Word…", "");
        return applyLandscapeA4Separate().then(function () {
          return Word.run(async function (context) {
            var body = context.document.body;

            var useTables = true;
            for (var pageIndex = 0; pageIndex < plan.pages.length; pageIndex++) {
              var page = plan.pages[pageIndex];
              if (pageIndex > 0) {
                var breakParagraph = body.insertParagraph("", Word.InsertLocation.end);
                breakParagraph.insertBreak(Word.BreakType.page, Word.InsertLocation.after);
              }
              var pagePhotos = page.photoIndexes.map(function (i) { return photos[i]; });
              try {
                if (useTables) {
                  await insertPageTable(context, body, page, pagePhotos);
                } else {
                  await insertPageParagraphs(context, body, page, pagePhotos);
                }
              } catch (pageError) {
                if (useTables && /ApiNotFound/i.test(String(pageError && pageError.message))) {
                  useTables = false;
                  setStatus("Tableaux indisponibles ici : insertion en mode paragraphes…", "");
                  await insertPageParagraphs(context, body, page, pagePhotos);
                } else {
                  throw pageError;
                }
              }
            }

            try {
              body.insertParagraph("", Word.InsertLocation.end);
            } catch (scrollError) {
              console.warn("Paragraphe final impossible : ", scrollError);
            }

            await context.sync();
            var totalMo = photos.reduce(function (sum, p) { return sum + p.sourceBytes; }, 0) / MO;
            setStatus(plan.pages.length + " page(s) insérée(s) à la fin du document — " +
              photos.length + " photos (" + totalMo.toFixed(1) + " Mo). " +
              "Effacez le volet avant la série suivante.", "ok");
            els.insertButton.disabled = false;
          });
        });
      })
      .catch(function (error) {
        setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
        els.insertButton.disabled = false;
        console.error(error);
      });
  }

  /* Mise en page A4 paysage dans un Word.run séparé : un échec (version de Word
   * sans section.pageSetup) n'empêche pas l'insertion des photos. */
  function applyLandscapeA4Separate() {
    if (!els.optLandscape.checked) return Promise.resolve();
    return Word.run(function (context) {
      var section = context.document.sections.getFirst();
      var setup = section.pageSetup;
      setup.orientation = Word.PageOrientation.landscape;
      setup.width = PhotoLayouts.PAGE_W * MM_TO_PT;
      setup.height = PhotoLayouts.PAGE_H * MM_TO_PT;
      setup.leftMargin = PhotoLayouts.MARGIN * MM_TO_PT;
      setup.rightMargin = PhotoLayouts.MARGIN * MM_TO_PT;
      setup.topMargin = PhotoLayouts.MARGIN * MM_TO_PT;
      setup.bottomMargin = PhotoLayouts.MARGIN * MM_TO_PT;
      return context.sync();
    }).catch(function (error) {
      console.warn("Mise en page A4 paysage non appliquée : ", error);
      setStatus("Mise en page A4 paysage non appliquée automatiquement : réglez-la " +
        "manuellement (Mise en page > Orientation > Paysage, Taille > A4).", "error");
    });
  }

  function runDiagnostics() {
    var lines = [];
    function add(label, value) { lines.push(label + " : " + value); }
    try {
      add("Volet chargé depuis", window.location.href);
      add("Hôte Office", (Office.context.host || "?") + " / " + (Office.context.platform || "?"));
      add("Version Office", (Office.context.diagnostics && Office.context.diagnostics.version) || "?");
      ["1.1", "1.3", "1.5", "1.8"].forEach(function (v) {
        add("WordApi " + v, Office.context.requirements.isSetSupported("WordApi", v) ? "oui" : "non");
      });
      add("Choix de dossier (webkitdirectory)", "webkitdirectory" in els.folderInput ? "oui" : "NON");
      add("createImageBitmap", typeof window.createImageBitmap === "function" ? "oui" : "NON");
      add("File.arrayBuffer", File.prototype.arrayBuffer ? "oui" : "NON");
      add("Photos chargées", photos.length);
      var canvas = document.createElement("canvas");
      canvas.width = 10;
      canvas.height = 10;
      canvas.getContext("2d").fillRect(0, 0, 10, 10);
      try {
        canvas.toDataURL("image/jpeg");
        add("canvas.toDataURL", "ok");
      } catch (canvasError) {
        add("canvas.toDataURL", "ÉCHEC " + canvasError.message);
      }
    } catch (diagError) {
      lines.push("Diagnostic interrompu : " + (diagError.message || diagError));
    }
    els.planCard.classList.remove("hidden");
    els.planContent.innerHTML = "<pre style=\"white-space:pre-wrap;margin:0;font-size:12px\">" +
      lines.join("\n") + "</pre>";
  }

  async function prepareBase64s() {
    for (var i = 0; i < photos.length; i++) {
      setStatus("Préparation " + (i + 1) + "/" + photos.length + " (" + photos[i].name + ")…", "");
      photos[i].base64 = await readAsBase64(photos[i].content);
    }
  }

  async function insertPageTable(context, body, page, pagePhotos) {
    var layout = page.layout;
    var cell = PhotoLayouts.cellSize(layout);
    var cellW = cell[0];
    var cellH = cell[1];

    var values = [];
    for (var r = 0; r < layout.rows; r++) {
      var rowValues = [];
      for (var c = 0; c < layout.cols; c++) rowValues.push("");
      values.push(rowValues);
    }

    var table;
    try {
      table = body.insertTable(layout.rows, layout.cols, Word.InsertLocation.end, values);
      table.rows.load("items");
      await context.sync();
    } catch (error) {
      throw new Error("[création du tableau] " + describeError(error));
    }

    try {
      table.autoFitBehavior(Word.AutoFitBehavior.fixedSize);
      for (var r2 = 0; r2 < layout.rows; r2++) {
        for (var c2 = 0; c2 < layout.cols; c2++) {
          table.getCell(r2, c2).columnWidth = cellW * MM_TO_PT;
        }
      }
      table.rows.items.forEach(function (row) {
        row.setHeight(cellH * MM_TO_PT, Word.RowHeightRule.exactly);
      });
      await context.sync();
    } catch (error) {
      throw new Error("[dimensions] " + describeError(error));
    }

    try {
      if (els.optBorder.checked) {
        table.styleBuiltIn = Word.BuiltInStyleName.tableGrid;
      } else {
        for (var br = 0; br < layout.rows; br++) {
          for (var bc = 0; bc < layout.cols; bc++) {
            var borderedCell = table.getCell(br, bc);
            [Word.BorderLocation.top, Word.BorderLocation.left,
              Word.BorderLocation.bottom, Word.BorderLocation.right]
              .forEach(function (side) {
                borderedCell.getBorder(side).type = Word.BorderType.none;
              });
          }
        }
      }
      await context.sync();
    } catch (error) {
      throw new Error("[bordures] " + describeError(error));
    }

    for (var index = 0; index < pagePhotos.length; index++) {
      var photo = pagePhotos[index];
      var row = Math.floor(index / layout.cols);
      var col = index % layout.cols;
      try {
        var cellBody = table.getCell(row, col).body;
        var size = PhotoLayouts.fitInCell(
          cellW - PhotoLayouts.GAP,
          cellH - PhotoLayouts.GAP,
          photo.width,
          photo.height
        );
        cellBody.insertInlinePictureFromBase64(photo.base64, Word.InsertLocation.replace);
        cellBody.paragraphs.getFirst().alignment = Word.Alignment.centered;
        var pictures = cellBody.inlinePictures;
        pictures.getFirst().width = size[0] * MM_TO_PT;
        pictures.getFirst().height = size[1] * MM_TO_PT;
        await context.sync();
      } catch (error) {
        throw new Error("[photo " + (index + 1) + " : " + photo.name + "] " + describeError(error));
      }
    }
  }

  /* Secours Word Online : pas de tableau (API indisponible), chaque rangée de la grille
   * devient un paragraphe centré contenant les photos côte à côte (APIs WordApi 1.1). */
  async function insertPageParagraphs(context, body, page, pagePhotos) {
    var layout = page.layout;
    var cell = PhotoLayouts.cellSize(layout);

    for (var r = 0; r < layout.rows; r++) {
      body.insertParagraph("", Word.InsertLocation.end).alignment = Word.Alignment.centered;
      for (var c = 0; c < layout.cols; c++) {
        var index = r * layout.cols + c;
        if (index >= pagePhotos.length) break;
        var photo = pagePhotos[index];
        var size = PhotoLayouts.fitInCell(
          cell[0] - PhotoLayouts.GAP,
          cell[1] - PhotoLayouts.GAP,
          photo.width,
          photo.height
        );
        var picture = body.insertInlinePictureFromBase64(photo.base64, Word.InsertLocation.end);
        picture.width = size[0] * MM_TO_PT;
        picture.height = size[1] * MM_TO_PT;
      }
      await context.sync();
      if (r < layout.rows - 1) {
        body.insertParagraph("", Word.InsertLocation.end);
        await context.sync();
      }
    }
  }

  function describeError(error) {
    return (error && (error.message || error)) || "erreur inconnue";
  }
})();
