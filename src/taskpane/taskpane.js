/* global Office, Word, PhotoLayouts, NefPreview */
(function () {
  "use strict";

  var MM_TO_PT = 72 / 25.4;   // points
  var THUMB_EDGE = 96;
  var MO = 1024 * 1024;
  var RAW_RE = /\.(nef|nrw)$/i;
  var SPACE_MM = 0.9;         // largeur approx. d'une espace (police Normal 11 pt)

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
    els.optLarge = document.getElementById("opt-large");
    els.optOrder = document.getElementById("opt-order");
    els.diagnosticButton = document.getElementById("diagnostic-button");

    var layoutOptions = PhotoLayouts.LAYOUTS.map(function (layout) {
      var n = PhotoLayouts.layoutCapacity(layout);
      var prefix = PhotoLayouts.layoutHasOrient(layout) ? "p" : "a";
      return {
        id: layout.id,
        label: prefix + ". " + n + " photos : " + PhotoLayouts.layoutPattern(layout)
      };
    }).concat([
      { id: "pele2", label: "a. pèle-mêle sur 2 pages" },
      { id: "pele3", label: "a. pèle-mêle sur 3 pages" }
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
    els.toolPage = document.getElementById("tool-page");
    els.pageHint = document.getElementById("page-hint");
    [
      ["tool-h-min", function () { toolUniform("h-min"); }],
      ["tool-h-max", function () { toolUniform("h-max"); }],
      ["tool-w-min", function () { toolUniform("w-min"); }],
      ["tool-w-max", function () { toolUniform("w-max"); }],
      ["tool-uni-min", function () { toolUniform("uni-min"); }],
      ["tool-uni-max", function () { toolUniform("uni-max"); }],
      ["tool-align-left", function () { toolAlign("left"); }],
      ["tool-align-center", function () { toolAlign("center"); }],
      ["tool-align-right", function () { toolAlign("right"); }],
      ["tool-valign-top", function () { toolVAlign("top"); }],
      ["tool-valign-bottom", function () { toolVAlign("bottom"); }],
      ["tool-even-h", toolEvenSpacing],
      ["tool-even-v", function () { toolVAlign("even"); }],
      ["tool-reorganize", toolReorganize]
    ].forEach(function (pair) {
      var button = document.getElementById(pair[0]);
      if (button) button.addEventListener("click", pair[1]);
    });
    refreshPageHint();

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
          isPortrait: info.height >= info.width,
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
      badge.textContent = photo.sourceBytes > PhotoLayouts.LARGE_PHOTO_BYTES
        ? (photo.isPortrait ? "GF-P" : "GF-L")
        : (photo.isPortrait ? "P" : "L");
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
    html += '<p class="small muted">' + plan.pages.length + " page(s) A4 paysage — photos " +
      "alignées par rangées, redimensionnées case par case ; habillage modifiable " +
      "après coup dans Word.</p>";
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
                breakParagraph.font.size = 2;
                breakParagraph.font.color = "FFFFFF";
                breakParagraph.spaceBefore = 0;
                breakParagraph.spaceAfter = 0;
                breakParagraph.lineSpacing = 12;
                breakParagraph.insertText("\u00A0" + (pageIndex + 1), Word.InsertLocation.end);
              }
              setStatus("Insertion page " + (pageIndex + 1) + "/" + plan.pages.length + "…", "");
              await insertInlinePage(context, body, page);
            }

            var totalMo = photos.reduce(function (sum, p) { return sum + p.sourceBytes; }, 0) / MO;
            setStatus(plan.pages.length + " page(s) insérée(s) à la fin du document — " +
              photos.length + " photos (" + totalMo.toFixed(1) + " Mo). " +
              "Pour déplacer une photo librement : clic droit > Habillage du texte > " +
              "Derrière le texte. Effacez le volet avant la série suivante.", "ok");
            refreshPageHint();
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
      setup.leftMargin = PhotoLayouts.MARGIN_LR * MM_TO_PT;
      setup.rightMargin = PhotoLayouts.MARGIN_LR * MM_TO_PT;
      setup.topMargin = PhotoLayouts.MARGIN_TB * MM_TO_PT;
      setup.bottomMargin = PhotoLayouts.MARGIN_TB * MM_TO_PT;
      return context.sync();
    }).catch(function (error) {
      console.warn("Mise en page A4 paysage non appliquée : ", error);
      setStatus("Mise en page A4 paysage non appliquée automatiquement : réglez-la " +
        "manuellement (Mise en page > Orientation > Paysage, Taille > A4).", "error");
    });
  }

  /* Nombre d'espaces pour un espacement voulu (mm) entre images d'une rangée. */
  function spacerForGap(gapMm) {
    if (gapMm < SPACE_MM / 2) return 1;
    return Math.max(1, Math.min(100, Math.round(gapMm / SPACE_MM)));
  }

  /* Crée un paragraphe de rangée : images côte à côte (espacement calculé),
   * centré, interligne simple, espace vertical restant réparti haut/bas.
   * createPara() retourne un nouveau paragraphe inséré au bon endroit. */
  function addRowParagraph(createPara, sizes, gapMm, rowH) {
    var paragraph = createPara();
    paragraph.alignment = Word.Alignment.centered;
    paragraph.lineSpacing = 12;
    paragraph.spaceBefore = 0;
    paragraph.spaceAfter = 0;
    var maxH = 0;
    var sumW = 0;
    sizes.forEach(function (s) {
      if (s.h > maxH) maxH = s.h;
      sumW += s.w;
    });
    var spacer = new Array(spacerForGap(gapMm) + 1).join(" ");
    var hasHtml = false;
    sizes.forEach(function (s, i) {
      if (s.base64) {
        var picture = paragraph.insertInlinePictureFromBase64(s.base64, Word.InsertLocation.end);
        picture.width = s.w * MM_TO_PT;
        picture.height = s.h * MM_TO_PT;
      } else if (s.html) {
        paragraph.getRange().insertHtml(s.html, Word.InsertLocation.end);
        hasHtml = true;
      }
      if (i < sizes.length - 1) {
        paragraph.insertText(spacer, Word.InsertLocation.end);
      }
    });
    var leftover = Math.max(0, (rowH - maxH) / 2 - 2);
    paragraph.spaceBefore = leftover * MM_TO_PT;
    paragraph.spaceAfter = leftover * MM_TO_PT;
    paragraph.hasHtmlPics = hasHtml;
    return paragraph;
  }

  /* Tailles (mm) des photos d'une page du plan, dans l'ordre des cases. */
  function pageSizes(layout, photoIndexes, photoDims) {
    var sizes = [];
    for (var i = 0; i < photoIndexes.length; i++) {
      var rect = PhotoLayouts.cellRect(layout, i);
      var dims = photoDims[photoIndexes[i]];
      var size = PhotoLayouts.fitInCell(rect.w, rect.h, dims.width, dims.height);
      sizes.push({ base64: dims.base64, w: size[0], h: size[1] });
    }
    return sizes;
  }

  function rowGapMm(sizes) {
    if (sizes.length < 2) return 0;
    var sumW = sizes.reduce(function (s, size) { return s + size.w; }, 0);
    return Math.max(0, (PhotoLayouts.CONTENT_W - sumW) / (sizes.length - 1));
  }

  /* Insère une page : une rangée = un paragraphe centré contenant les photos côte à
   * côte, chacune redimensionnée exactement à sa case du plan, avec un espacement
   * équitable entre elles. L'espace vertical restant de la rangée est réparti
   * au-dessus/en-dessous (espacements en points) pour respecter la géométrie du plan. */
  async function insertInlinePage(context, body, page) {
    var layout = page.layout;
    var dims = photos.map(function (p) {
      return { base64: p.base64, width: p.width, height: p.height };
    });
    for (var r = 0; r < layout.rows.length; r++) {
      var row = layout.rows[r];
      var offset = layout.rows.slice(0, r).reduce(function (s, prev) { return s + prev.cells.length; }, 0);
      var sizes = pageSizes(layout, page.photoIndexes.slice(offset, offset + row.cells.length), dims);
      addRowParagraph(function () {
        return body.insertParagraph("", Word.InsertLocation.end);
      }, sizes, rowGapMm(sizes), row.h * PhotoLayouts.CONTENT_H);
    }
    await context.sync();
  }

  /* Découpage du document en pages : les sauts de page insérés par le complément
   * portent un marqueur invisible (n° de page en 2 pt blanc, précédé d'un espace
   * insécable que Word peut renvoyer tel quel ou en espace simple). Une « rangée »
   * est un paragraphe sans texte visible ; ses images sont chargées. */
  function collectPageData(context) {
    var paras = context.document.body.paragraphs;
    paras.load("items/text,items/font/size");
    return context.sync().then(function () {
      var rows = [];
      var markers = [];
      var page = 1;
      paras.items.forEach(function (para) {
        var text = para.text || "";
        var size = para.font ? para.font.size : null;
        /* Marqueur = paragraphe rédui à un numéro. L'espace insécable que nous
         * insérons identifie le nôtre à coup sûr (Word peut renvoyer la taille de
         * police null sur ces paragraphes) ; à défaut, un numéro seul en ≤ 4 pt. */
        var hasNbsp = text.indexOf("\u00A0") !== -1;
        var isMarker = /^\s*\d+\s*$/.test(text) &&
          (hasNbsp || (size !== null && size !== undefined && size <= 4));
        if (isMarker) {
          var target = parseInt(text, 10);
          markers.push({ para: para, page: target });
          page = target;
          return;
        }
        if (text.trim() === "") rows.push({ para: para, page: page, pics: [] });
      });
      rows.forEach(function (r) { r.para.inlinePictures.load("items/width,items/height"); });
      return context.sync().then(function () {
        rows.forEach(function (r) { r.pics = r.para.inlinePictures.items; });
        return { rows: rows, markers: markers };
      });
    });
  }

  function rowsForScope(data, scope) {
    if (scope === "all") return data.rows;
    return data.rows.filter(function (r) { return r.page === scope; });
  }

  /* Résumé des pages détectées avec leur nombre d'images, pour les messages
   * de statut : « p.1 (5 img), p.2 (4 img) ». */
  function describePages(data) {
    var counts = {};
    data.rows.forEach(function (r) {
      if (r.pics.length > 0) counts[r.page] = (counts[r.page] || 0) + r.pics.length;
    });
    var parts = Object.keys(counts).sort(function (a, b) { return a - b; }).map(function (p) {
      return "p." + p + " (" + counts[p] + " img)";
    });
    return parts.length > 0 ? parts.join(", ") : "aucune image détectée";
  }

  function scopeLabel(scope) {
    return scope === "all" ? "tout le document" : "page " + scope;
  }

  function currentScope() {
    var value = els.toolPage ? String(els.toolPage.value || "").trim() : "";
    var n = parseInt(value, 10);
    return (value !== "" && !isNaN(n) && n >= 1) ? n : "all";
  }

  function refreshPageHint() {
    Word.run(function (context) {
      return collectPageData(context).then(function (data) {
        els.pageHint.textContent = "Pages détectées : " + describePages(data) +
          " (insérez une série pour activer le découpage par page).";
      });
    }).catch(function (error) {
      console.warn("Détection des pages impossible : ", error);
    });
  }

  /* A — Redimensionnement groupé proportionnel des images de la portée choisie.
   * - "*-min" : référence = la plus petite image (réduction) ;
   * - "*-max" : référence = la plus grande (agrandissement, limité à la zone utile) ;
   * - h/w/uniform : même hauteur / même largeur / taille identique. */
  function toolUniform(mode) {
    var scope = currentScope();
    Word.run(function (context) {
      return collectPageData(context).then(function (data) {
        var pics = rowsForScope(data, scope).reduce(function (acc, r) {
          return acc.concat(r.pics);
        }, []);
        if (pics.length === 0) {
          setStatus("Aucune image dans la portée choisie (pages détectées : " +
            describePages(data) + ").", "error");
          return;
        }
        var heights = pics.map(function (p) { return p.height; });
        var widths = pics.map(function (p) { return p.width; });
        var maxWPt = (PhotoLayouts.CONTENT_W - 2) * MM_TO_PT;
        var maxHPt = (PhotoLayouts.CONTENT_H - 2) * MM_TO_PT;
        var factor;
        if (mode === "h-min") {
          var refH = Math.min.apply(null, heights);
          factor = function (p) { return refH / p.height; };
        } else if (mode === "w-min") {
          var refW = Math.min.apply(null, widths);
          factor = function (p) { return refW / p.width; };
        } else if (mode === "uni-min") {
          var refSmall = pics.reduce(function (a, b) {
            return (a.width * a.height <= b.width * b.height) ? a : b;
          });
          factor = function (p) {
            return Math.min(refSmall.width / p.width, refSmall.height / p.height);
          };
        } else if (mode === "h-max") {
          var refHMax = Math.max.apply(null, heights);
          factor = function (p) { return refHMax / p.height; };
        } else if (mode === "w-max") {
          var refWMax = Math.max.apply(null, widths);
          factor = function (p) { return refWMax / p.width; };
        } else {
          var refBig = pics.reduce(function (a, b) {
            return (a.width * a.height >= b.width * b.height) ? a : b;
          });
          factor = function (p) {
            return Math.max(refBig.width / p.width, refBig.height / p.height);
          };
        }
        /* Garde-fou : « sur la plus petite » ne fait que réduire, « sur la plus
         * grande » ne fait qu'agrandir — même si la portée détectée est plus
         * large que prévu, aucune image ne change dans l'autre sens. */
        var neverEnlarge = mode.indexOf("-min") !== -1;
        var capped = false;
        var changed = 0;
        pics.forEach(function (p) {
          var f = factor(p);
          f = neverEnlarge ? Math.min(f, 1) : Math.max(f, 1);
          var fc = Math.min(f, maxWPt / p.width, maxHPt / p.height);
          if (fc < f - 0.001) capped = true;
          if (Math.abs(fc - 1) > 0.001) changed++;
          p.width = Math.round(p.width * fc * 100) / 100;
          p.height = Math.round(p.height * fc * 100) / 100;
        });
        return context.sync().then(function () {
          if (changed === 0) {
            setStatus("Portée : " + scopeLabel(scope) + " (" + pics.length +
              " image(s)) — images déjà à la taille cible, aucun changement.", "ok");
            return;
          }
          setStatus("Redimensionnement appliqué (" + scopeLabel(scope) + " — " +
            pics.length + " image(s), " + changed + " modifiée(s)" +
            (capped ? ", agrandissement limité à la zone utile" : "") + ").", "ok");
        });
      });
    }).catch(function (error) {
      setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
      console.error(error);
    });
  }

  /* B — Alignement horizontal des rangées de la portée : un paragraphe sans texte
   * visible est aligné ; les paragraphes de texte existants ne sont pas touchés. */
  function toolAlign(alignment) {
    var scope = currentScope();
    var wordAlignment = alignment === "left" ? Word.Alignment.left :
      alignment === "right" ? Word.Alignment.right : Word.Alignment.centered;
    Word.run(function (context) {
      return collectPageData(context).then(function (data) {
        var touched = 0;
        rowsForScope(data, scope).forEach(function (r) {
          if (r.pics.length > 0) {
            r.para.alignment = wordAlignment;
            touched++;
          }
        });
        return context.sync().then(function () {
          setStatus("Alignement appliqué (" + touched + " rangée(s)).", "ok");
        });
      });
    }).catch(function (error) {
      setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
      console.error(error);
    });
  }

  /* B — Alignements et espacements verticaux, page par page : l'espace restant
   * sous les rangées est soit collé en haut, soit collé en bas, soit réparti
   * équitablement (au-dessus, entre les rangées, en dessous). */
  function toolVAlign(kind) {
    var scope = currentScope();
    Word.run(function (context) {
      return collectPageData(context).then(function (data) {
        var byPage = {};
        rowsForScope(data, scope).forEach(function (r) {
          if (r.pics.length === 0) return;
          if (!byPage[r.page]) byPage[r.page] = [];
          byPage[r.page].push(r);
        });
        var pages = Object.keys(byPage);
        if (pages.length === 0) {
          setStatus("Aucune rangée d'images dans la portée choisie (pages détectées : " +
            describePages(data) + ").", "error");
          return;
        }
        var spacerJobs = [];
        pages.forEach(function (p) {
          var rows = byPage[p];
          var rowHeights = rows.map(function (r) {
            return Math.max.apply(null, r.pics.map(function (pic) { return pic.height; }));
          });
          var used = rowHeights.reduce(function (s, h) { return s + h; }, 0);
          var leftover = Math.max(0, PhotoLayouts.CONTENT_H * MM_TO_PT - used);
          if (kind === "top") {
            rows.forEach(function (r) { r.para.spaceBefore = 0; });
          } else if (kind === "bottom") {
            rows.forEach(function (r) { r.para.spaceBefore = 0; r.para.spaceAfter = 0; });
            rows[0].para.spaceBefore = leftover;
          } else {
            /* "even" : marges blanches uniformes sur toute la page — le même espace
             * en haut, entre les images d'une ligne, entre les lignes et en bas.
             * Les images sont recalées (ratio conservé, hauteur commune par ligne)
             * pour rendre l'égalité possible, puis les espaces horizontaux sont
             * alignés sur la même valeur. */
            var R = rows.length;
            var ratios = rows.map(function (r) {
              return r.pics.reduce(function (s, pic) {
                return s + pic.width / pic.height;
              }, 0);
            });
            var counts = rows.map(function (r) { return r.pics.length; });
            var sumInv = 0;
            var sumN1 = 0;
            for (var i = 0; i < R; i++) {
              sumInv += 1 / ratios[i];
              sumN1 += (counts[i] - 1) / ratios[i];
            }
            var denom = (R + 1) - sumN1;
            var g = (PhotoLayouts.CONTENT_H - PhotoLayouts.CONTENT_W * sumInv) / denom;
            if (!isFinite(g) || g < 2) g = 2;
            var totalH = 0;
            var rowHs = ratios.map(function (S, i) {
              var h = (PhotoLayouts.CONTENT_W - (counts[i] - 1) * g) / S;
              var cap = PhotoLayouts.CONTENT_H - (R + 1) * g;
              if (h > cap) h = cap;
              if (h < 10) h = 10;
              totalH += h;
              return h;
            });
            var leftoverMm = Math.max(0,
              PhotoLayouts.CONTENT_H - totalH - (R + 1) * g - 1);
            g += leftoverMm / (R + 1);
            rows.forEach(function (r, i) {
              r.pics.forEach(function (pic) {
                var ratio = pic.width / pic.height;
                pic.height = Math.round(rowHs[i] * MM_TO_PT * 100) / 100;
                pic.width = Math.round(rowHs[i] * ratio * MM_TO_PT * 100) / 100;
              });
              r.para.lineSpacing = 12;
              r.para.spaceBefore = i === 0 ? g * MM_TO_PT : 0;
              r.para.spaceAfter = g * MM_TO_PT;
              var spacer = new Array(spacerForGap(g) + 1).join(" ");
              var found = r.para.getRange().search(" {1,}", { matchWildcards: true });
              found.load("items");
              spacerJobs.push({ found: found, spacer: spacer });
            });
          }
        });
        return context.sync().then(function () {
          return spacerJobs.reduce(function (chain, job) {
            return chain.then(function () {
              job.found.items.forEach(function (match) {
                match.insertText(job.spacer, Word.InsertLocation.replace);
              });
              return context.sync();
            });
          }, Promise.resolve());
        }).then(function () {
          setStatus("Positionnement vertical appliqué (" + pages.length + " page(s)).", "ok");
        });
      });
    }).catch(function (error) {
      setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
      console.error(error);
    });
  }

  /* B — Espacement horizontal équitable : dans chaque rangée de la portée, remplace
   * les séparateurs par un nombre d'espaces calculé pour répartir les images sur
   * la largeur de la zone de contenu. */
  function toolEvenSpacing() {
    var scope = currentScope();
    Word.run(function (context) {
      return collectPageData(context).then(function (data) {
        var targets = rowsForScope(data, scope).filter(function (r) { return r.pics.length >= 2; });
        if (targets.length === 0) {
          setStatus("Rien à ajuster (moins de 2 images par rangée dans la portée).", "error");
          return;
        }
        return targets.reduce(function (chain, row) {
          return chain.then(function () {
            var sumW = row.pics.reduce(function (s, pic) { return s + pic.width; }, 0) / MM_TO_PT;
            var gapMm = (PhotoLayouts.CONTENT_W - sumW) / (row.pics.length - 1);
            if (gapMm < SPACE_MM / 2) return null;
            var spacer = new Array(spacerForGap(gapMm) + 1).join(" ");
            var found = row.para.getRange().search(" {1,}", { matchWildcards: true });
            found.load("items");
            return context.sync().then(function () {
              found.items.forEach(function (match) {
                match.insertText(spacer, Word.InsertLocation.replace);
              });
              return context.sync();
            });
          });
        }, Promise.resolve()).then(function () {
          setStatus("Espacement horizontal appliqué sur " + targets.length + " rangée(s).", "ok");
        });
      });
    }).catch(function (error) {
      setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
      console.error(error);
    });
  }

  /* C — Réorganise la page choisie : lit les images de la page (HTML → base64),
   * recalcule le placement avec le modèle sélectionné dans la liste, supprime les
   * rangées existantes et reconstruit la page au même endroit. */
  /* Extrait une image d'un fragment HTML renvoyé par Word : base64 intégré si
   * disponible, sinon la balise <img> telle quelle (réinsertion par HTML). */
  function extractImageFromHtml(html) {
    var patterns = [
      /src="data:image\/[^;"]+;base64,([A-Za-z0-9+\/=]+)"/,
      /src='data:image\/[^;']+;base64,([A-Za-z0-9+\/=]+)'/,
      /data:image\/[^"' ]+;base64,([A-Za-z0-9+\/=]{200,})/
    ];
    for (var i = 0; i < patterns.length; i++) {
      var m = html.match(patterns[i]);
      if (m) return { base64: m[1] };
    }
    var tag = html.match(/<img[^>]*>/i);
    if (tag) return { html: tag[0] };
    return null;
  }

  function toolReorganize() {
    var scope = currentScope();
    if (scope === "all") {
      setStatus("Choisissez d'abord une page dans « Appliquer à » : la réorganisation " +
        "s'applique à une seule page.", "error");
      return;
    }
    var pageNum = parseInt(scope, 10);
    var layoutId = els.layoutSelect.value;
    Word.run(function (context) {
      var body = context.document.body;
      return collectPageData(context).then(function (data) {
        var pageRows = data.rows.filter(function (r) {
          return r.page === pageNum && r.pics.length > 0;
        });
        var pics = pageRows.reduce(function (acc, r) { return acc.concat(r.pics); }, []);
        if (pics.length === 0) {
          setStatus("Page " + pageNum + " : aucune image détectée. Pages détectées : " +
            describePages(data) + ". Si votre document vient d'une insertion ancienne, " +
            "réinsérez la série pour activer le découpage par page.", "error");
          return;
        }
        var htmlResults = pics.map(function (pic) { return pic.getRange().getHtml(); });
        return context.sync().then(function () {
          var images = [];
          var missing = 0;
          for (var i = 0; i < pics.length; i++) {
            var html = htmlResults[i].value || "";
            var extracted = extractImageFromHtml(html);
            if (!extracted) {
              missing++;
              console.warn("Réorganisation : HTML non exploitable pour l'image " + (i + 1) +
                " : " + html.substring(0, 400));
              continue;
            }
            images.push({
              base64: extracted.base64 || null,
              html: extracted.html || null,
              width: pics[i].width / MM_TO_PT,
              height: pics[i].height / MM_TO_PT
            });
          }
          if (missing > 0) {
            setStatus("Impossible d'exploiter " + missing + " image(s) de la page " +
              pageNum + " (détails en console F12). " +
              (images.length > 0 ? "Les autres peuvent être réorganisées." :
                "Réinsérez la série pour réessayer."), "error");
            if (images.length === 0) return;
          }
          var photoObjs = images.map(function (im) {
            return {
              isPortrait: im.height >= im.width,
              sourceBytes: 0,
              width: im.width,
              height: im.height
            };
          });
          var isPele = layoutId === "pele2" || layoutId === "pele3";
          var plan = PhotoLayouts.buildPlan(photoObjs,
            isPele ? "auto" : "manual", isPele ? null : layoutId,
            { largeAsHalfPage: !els.optLarge || els.optLarge.checked });
          if (plan.pages.length !== 1) {
            setStatus("Le modèle choisi donne " + plan.pages.length + " page(s) pour " +
              images.length + " photo(s) : choisissez un modèle de capacité suffisante " +
              "pour une seule page.", "error");
            return;
          }
          var layout = plan.pages[0].layout;
          pageRows.forEach(function (r) { r.para.delete(); });
          var anchor = null;
          data.markers.forEach(function (m) {
            if (m.page === pageNum + 1) anchor = m.para;
          });
          var createPara = anchor
            ? function () { return anchor.insertParagraph("", Word.InsertLocation.before); }
            : function () { return body.insertParagraph("", Word.InsertLocation.end); };
          var builtRows = [];
          var cellIndex = 0;
          layout.rows.forEach(function (row) {
            var dims = [];
            for (var c = 0; c < row.cells.length; c++) {
              var rect = PhotoLayouts.cellRect(layout, cellIndex);
              var im = images[plan.pages[0].photoIndexes[cellIndex]];
              cellIndex++;
              var size = PhotoLayouts.fitInCell(rect.w, rect.h, im.width, im.height);
              dims.push({
                base64: im.base64 || null,
                html: im.html || null,
                w: size[0],
                h: size[1]
              });
            }
            builtRows.push({
              paragraph: addRowParagraph(createPara, dims, rowGapMm(dims),
                row.h * PhotoLayouts.CONTENT_H),
              sizes: dims
            });
          });
          return context.sync().then(function () {
            var htmlRows = builtRows.filter(function (br) { return br.paragraph.hasHtmlPics; });
            htmlRows.forEach(function (br) {
              br.paragraph.inlinePictures.load("items/width,items/height");
            });
            return context.sync().then(function () {
              htmlRows.forEach(function (br) {
                br.paragraph.inlinePictures.items.forEach(function (pic, i) {
                  if (br.sizes[i]) {
                    pic.width = br.sizes[i].w * MM_TO_PT;
                    pic.height = br.sizes[i].h * MM_TO_PT;
                  }
                });
              });
              return context.sync().then(function () {
                setStatus("Page " + pageNum + " réorganisée (" + images.length +
                  " photo(s), modèle « " + layout.id + " »)" +
                  (missing > 0 ? " — " + missing + " image(s) non récupérable(s) omise(s)." : "."),
                  missing > 0 ? "error" : "ok");
                refreshPageHint();
              });
            });
          });
        });
      });
    }).catch(function (error) {
      setStatus("Erreur : " + ((error && (error.message || error)) || "inconnue"), "error");
      console.error(error);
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
    } catch (diagError) {
      lines.push("Diagnostic interrompu : " + (diagError.message || diagError));
    }
    els.planCard.classList.remove("hidden");
    els.planContent.innerHTML = "<pre style=\"white-space:pre-wrap;margin:0;font-size:12px\">" +
      lines.join("\n") + "</pre>";
  }
})();
