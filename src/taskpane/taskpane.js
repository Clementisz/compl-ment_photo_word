/* global Office, Word, PhotoLayouts, NefPreview */
(function () {
  "use strict";

  var MM_TO_PT = 72 / 25.4;   // points
  var MM_TO_EMU = 3600;       // DrawingML
  var THUMB_EDGE = 96;
  var MO = 1024 * 1024;
  var RAW_RE = /\.(nef|nrw)$/i;

  var photos = [];
  var docPrSeed = 1000 + Math.floor(Math.random() * 900000);
  var floatingSupported = true;
  var lastFloatingError = "";
  var lastFloatingOoxml = "";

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
    els.optLarge = document.getElementById("opt-large");
    els.optOrder = document.getElementById("opt-order");
    els.diagnosticButton = document.getElementById("diagnostic-button");

    var layoutOptions = PhotoLayouts.LAYOUTS.map(function (layout) {
      return { id: layout.id, label: layout.label + " — " + PhotoLayouts.layoutCapacity(layout) + " photos / page" };
    }).concat([
      { id: "pele2", label: "Pèle-mêle sur 2 pages" },
      { id: "pele3", label: "Pèle-mêle sur 3 pages" }
    ]);
    layoutOptions.forEach(function (option) {
      var element = document.createElement("option");
      element.value = option.id;
      element.textContent = option.label;
      els.layoutSelect.appendChild(element);
    });
    els.layoutSelect.value = "grid8";

    els.fileInput.addEventListener("change", onFilesPicked);
    els.folderInput.addEventListener("change", onFolderPicked);
    document.querySelectorAll('input[name="mode"]').forEach(function (radio) {
      radio.addEventListener("change", onModeChange);
    });
    els.layoutSelect.addEventListener("change", updateUi);
    els.optLarge.addEventListener("change", updateUi);
    els.optOrder.addEventListener("change", function () {
      if (els.optOrder.checked) sortPhotosBySelection();
      updateUi();
    });
    els.insertButton.addEventListener("click", insertIntoWord);
    els.clearButton.addEventListener("click", function () {
      photos = [];
      updateUi();
      setStatus("", "");
    });
    if (els.diagnosticButton) {
      els.diagnosticButton.addEventListener("click", runDiagnostics);
    }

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
    return PhotoLayouts.buildPlan(photos, mode(), els.layoutSelect.value, {
      largeAsHalfPage: !els.optLarge || els.optLarge.checked
    });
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
        (photo.sourceBytes > PhotoLayouts.LARGE_PHOTO_BYTES ? " [plus de 10 Mo : demi-page]" : "") +
        (photo.raw ? " [NEF → aperçu JPEG intégré]" : "");
      var badge = document.createElement("span");
      badge.className = "badge";
      badge.textContent = photo.sourceBytes > PhotoLayouts.LARGE_PHOTO_BYTES ? "GF" :
        (photo.isPortrait ? "P" : "H");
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
    var largeCount = els.optLarge && els.optLarge.checked
      ? photos.filter(function (p) { return p.sourceBytes > PhotoLayouts.LARGE_PHOTO_BYTES; }).length
      : 0;
    var summary;
    if (photos.length === 0) {
      summary = "Aucune photo sélectionnée.";
    } else {
      summary = photos.length + " photo(s) — " + portraitCount + " portrait(s), " +
        (photos.length - portraitCount) + " paysage(s)" +
        (rawCount > 0 ? " dont " + rawCount + " NEF (aperçu JPEG intégré)" : "") +
        (largeCount > 0 ? " dont " + largeCount + " en demi-page (> 10 Mo)" : "") +
        ". Poids total : " + (photos.reduce(function (s, p) { return s + p.sourceBytes; }, 0) / MO).toFixed(1) +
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

    var html = "<table><tr><th>Page</th><th>Modèle</th><th>Photos</th></tr>";
    plan.pages.forEach(function (page, index) {
      html += "<tr><td>" + (index + 1) + "</td><td>" + page.layout.label + "</td><td>" +
        page.photoIndexes.length + "</td></tr>";
    });
    html += "</table>";
    html += '<p class="small muted">' + plan.pages.length + " page(s) A4 paysage — photos flottantes " +
      "derrière le texte, alignées sur une grille de " + PhotoLayouts.GRID + " mm.</p>";
    els.planContent.innerHTML = html;
  }

  function setStatus(message, kind) {
    els.status.textContent = message;
    els.status.className = "status " + (kind || "");
  }

  function insertIntoWord() {
    var plan = currentPlan();
    if (!plan || plan.pages.length === 0) return;

    els.insertButton.disabled = true;

    prepareBase64s()
      .then(function () {
        setStatus("Insertion dans Word…", "");
        return applyLandscapeA4Separate().then(function () {
          return Word.run(async function (context) {
            var body = context.document.body;

            for (var pageIndex = 0; pageIndex < plan.pages.length; pageIndex++) {
              var page = plan.pages[pageIndex];
              if (pageIndex > 0) {
                var breakParagraph = body.insertParagraph("", Word.InsertLocation.end);
                breakParagraph.insertBreak(Word.BreakType.page, Word.InsertLocation.after);
              }
              var pagePhotos = page.photoIndexes.map(function (i) { return photos[i]; });
              setStatus("Insertion page " + (pageIndex + 1) + "/" + plan.pages.length + "…", "");
              await insertFloatingPage(context, body, page, pagePhotos, pageIndex);
            }

            var totalMo = photos.reduce(function (sum, p) { return sum + p.sourceBytes; }, 0) / MO;
            setStatus(plan.pages.length + " page(s) insérée(s) à la fin du document — " +
              photos.length + " photos (" + totalMo.toFixed(1) + " Mo). " +
              (floatingSupported
                ? "Photos flottantes, déplaçables derrière le texte."
                : "Attention : transformation flottante refusée par Word — photos en ligne.") + " " +
              "Effacez le volet avant la série suivante.", floatingSupported ? "ok" : "error");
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

  async function prepareBase64s() {
    for (var i = 0; i < photos.length; i++) {
      setStatus("Préparation " + (i + 1) + "/" + photos.length + " (" + photos[i].name + ")…", "");
      photos[i].base64 = await readAsBase64(photos[i].content);
    }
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

  function snapToGrid(value) {
    return Math.round(value / PhotoLayouts.GRID) * PhotoLayouts.GRID;
  }

  /* Calcule les positions absolues (mm, page) des photos d'une page. */
  function planPlacements(page, pagePhotos) {
    var layout = page.layout;
    var placements = [];
    for (var i = 0; i < pagePhotos.length; i++) {
      var photo = pagePhotos[i];
      var rect = PhotoLayouts.cellRect(layout, i);
      var size = PhotoLayouts.fitInCell(rect.w, rect.h, photo.width, photo.height);
      var x = PhotoLayouts.MARGIN + rect.x + (rect.w - size[0]) / 2;
      var y = PhotoLayouts.MARGIN + rect.y + (rect.h - size[1]) / 2;
      x = snapToGrid(x);
      y = snapToGrid(y);
      x = Math.min(Math.max(x, PhotoLayouts.MARGIN),
        PhotoLayouts.PAGE_W - PhotoLayouts.MARGIN - size[0]);
      y = Math.min(Math.max(y, PhotoLayouts.MARGIN),
        PhotoLayouts.PAGE_H - PhotoLayouts.MARGIN - size[1]);
      placements.push({ photo: photo, x: x, y: y, w: size[0], h: size[1] });
    }
    return placements;
  }

  /* Insère une page : images flottantes (habillage derrière le texte), ancrées dans un
   * paragraphe porteur, positions absolues sur la page. Les images sont d'abord
   * insérées en ligne (crée les relations d'images), puis l'OOXML **renvoyé par Word
   * lui-même** est transformé en place : <wp:inline> devient <wp:anchor>, ce qui
   * conserve l'enveloppe et les espaces de noms exacts de Word. Si Word refuse la
   * transformation, les photos restent en ligne (repli) plutôt que d'échouer. */
  async function insertFloatingPage(context, body, page, pagePhotos, pageIndex) {
    var placements = planPlacements(page, pagePhotos);
    var anchorParagraph = body.insertParagraph("", Word.InsertLocation.end);
    for (var q = 0; q < placements.length; q++) {
      anchorParagraph.insertInlinePictureFromBase64(placements[q].photo.base64, Word.InsertLocation.end);
    }
    await context.sync();

    if (!floatingSupported) return;

    var anchorRange = anchorParagraph.getRange();
    var ooxmlResult = anchorRange.getOoxml();
    await context.sync();
    var original = ooxmlResult.value || "";
    var inlines = original.match(/<wp:inline[\s\S]*?<\/wp:inline>/g) || [];
    if (inlines.length !== placements.length) {
      console.warn("Transformation flottante impossible (" + inlines.length + "/" +
        placements.length + " images trouvées) : images laissées en ligne.");
      return;
    }
    var docPrBase = docPrSeed + pageIndex * 1000 + 1;
    var patched = patchInlineToAnchors(original, inlines, placements, docPrBase);
    var attempts = [];
    var noProlog = patched.replace(/<\?xml[\s\S]*?\?>\s*/i, "");
    attempts.push(noProlog);
    var inner = extractInnerBody(noProlog);
    if (inner) attempts.push(wrapGenericBody(inner));
    for (var attempt = 0; attempt < attempts.length; attempt++) {
      try {
        anchorRange.insertOoxml(attempts[attempt], Word.InsertLocation.replace);
        await context.sync();
        return;
      } catch (error) {
        lastFloatingError = "tentative " + (attempt + 1) + "/" + attempts.length + " : " +
          ((error && (error.code || error.message)) || error);
        if (attempt === attempts.length - 1) {
          floatingSupported = false;
          lastFloatingOoxml = original;
          console.warn("Transformation flottante refusée par Word. Début du OOXML reçu :",
            original.substring(0, 1500), error);
          setStatus("Word a refusé la transformation en images flottantes : les photos " +
            "restent insérées en ligne (redimensionnées), mais sans déplacement libre.", "error");
        }
      }
    }
  }

  /* Remplace chaque <wp:inline> par un <wp:anchor> positionné, dans le OOXML exact
   * renvoyé par Word (l'enveloppe et les espaces de noms restent ceux de Word). */
  function patchInlineToAnchors(ooxml, inlines, placements, docPrBase) {
    var updated = ooxml;
    for (var index = 0; index < inlines.length; index++) {
      var anchorXml = anchorFromInline(inlines[index], placements[index], docPrBase + index);
      updated = updated.replace(inlines[index], function () { return anchorXml; });
    }
    return updated;
  }

  function extractInnerBody(ooxml) {
    var open = ooxml.match(/<w:body[^>]*>/);
    var close = ooxml.lastIndexOf("</w:body>");
    if (open && close > open.index) {
      return ooxml.substring(open.index + open[0].length, close);
    }
    return null;
  }

  function wrapGenericBody(inner) {
    return '<w:body' +
      ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
      ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"' +
      ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' +
      ' xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"' +
      ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
      ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"' +
      ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
      ' xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"' +
      ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
      ' mc:Ignorable="w14 wp14 a14">' + inner + '</w:body>';
  }

  function anchorFromInline(inlineXml, placement, docPrId) {
    var docPrMatch = inlineXml.match(/<wp:docPr\b[^>]*(?:\/>|>[\s\S]*?<\/wp:docPr>)/);
    var docPr = docPrMatch ? docPrMatch[0] : '<wp:docPr id="' + docPrId + '" name="Photo ' + docPrId + '"/>';
    docPr = docPr
      .replace(/id="\d+"/, 'id="' + docPrId + '"')
      .replace(/name="[^"]*"/, 'name="Photo ' + docPrId + '"');
    var framePrMatch = inlineXml.match(/<wp:cNvGraphicFramePr\b[^>]*(?:\/>|>[\s\S]*?<\/wp:cNvGraphicFramePr>)/);
    var framePr = framePrMatch ? framePrMatch[0] : "<wp:cNvGraphicFramePr/>";
    var graphicStart = inlineXml.indexOf("<a:graphic");
    var graphicEnd = inlineXml.indexOf("</a:graphic>");
    var graphic = graphicStart >= 0 && graphicEnd > graphicStart
      ? inlineXml.substring(graphicStart, graphicEnd + "</a:graphic>".length)
      : "";
    var x = Math.round(placement.x * MM_TO_EMU);
    var y = Math.round(placement.y * MM_TO_EMU);
    var cx = Math.round(placement.w * MM_TO_EMU);
    var cy = Math.round(placement.h * MM_TO_EMU);
    graphic = graphic.replace(/(<a:ext cx=")\d+(" cy=")\d+("\/>)/, "$1" + cx + "$2" + cy + "$3");
    return '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"' +
      ' relativeHeight="' + (251658240 + docPrId) + '" behindDoc="1" locked="0"' +
      ' layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="page"><wp:posOffset>' + x + '</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="page"><wp:posOffset>' + y + '</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:wrapNone/>' +
      docPr +
      framePr +
      graphic +
      '</wp:anchor>';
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
      if (lastFloatingError) add("Transformation flottante", "ÉCHEC — " + lastFloatingError);
      if (lastFloatingOoxml) {
        add("Début du OOXML refusé", "\n" +
          lastFloatingOoxml.substring(0, 900).replace(/</g, "\n<"));
      }
    } catch (diagError) {
      lines.push("Diagnostic interrompu : " + (diagError.message || diagError));
    }
    els.planCard.classList.remove("hidden");
    els.planContent.innerHTML = "<pre style=\"white-space:pre-wrap;margin:0;font-size:12px\">" +
      lines.join("\n") + "</pre>";
  }
})();
