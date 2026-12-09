/* Catalogue de dispositions A4 paysage et algorithme de placement.
 * Module autonome (global PhotoLayouts), testable sous Node sans Office.js.
 */
(function (global) {
  "use strict";

  // A4 paysage en mm
  var PAGE_W = 297;
  var PAGE_H = 210;
  var MARGIN = 10;
  var GAP = 3;
  var CONTENT_W = PAGE_W - 2 * MARGIN;
  var CONTENT_H = PAGE_H - 2 * MARGIN;

  // Modèles de page : grille lignes x colonnes remplie dans la zone utile.
  var LAYOUTS = [
    { id: "full1",   label: "1 photo pleine page",        rows: 1, cols: 1, capacity: 1,  bestFor: "paysage" },
    { id: "stack2",  label: "2 photos paysage (empilées)", rows: 2, cols: 1, capacity: 2,  bestFor: "paysage" },
    { id: "pair2",   label: "2 photos portrait (côte à côte)", rows: 1, cols: 2, capacity: 2, bestFor: "portrait" },
    { id: "grid4",   label: "4 photos (2 x 2)",           rows: 2, cols: 2, capacity: 4,  bestFor: "paysage" },
    { id: "grid6",   label: "6 photos (2 x 3)",           rows: 2, cols: 3, capacity: 6,  bestFor: "paysage" },
    { id: "grid8",   label: "8 photos (2 lignes de 4)",   rows: 2, cols: 4, capacity: 8,  bestFor: "paysage" },
    { id: "grid12",  label: "12 photos (3 x 4)",          rows: 3, cols: 4, capacity: 12, bestFor: "paysage" },
    { id: "grid16",  label: "16 photos (4 x 4)",          rows: 4, cols: 4, capacity: 16, bestFor: "paysage" }
  ];

  var MAX_PAGES = 3;

  function layoutById(id) {
    for (var i = 0; i < LAYOUTS.length; i++) {
      if (LAYOUTS[i].id === id) return LAYOUTS[i];
    }
    return null;
  }

  // Dimensions (mm) de la cellule [w, h] pour un modèle donné.
  function cellSize(layout) {
    return [
      (CONTENT_W - (layout.cols - 1) * GAP) / layout.cols,
      (CONTENT_H - (layout.rows - 1) * GAP) / layout.rows
    ];
  }

  // Surface (mm²) d'une photo (ratio 4:3 paysage / 3:4 portrait) placée dans un modèle.
  function fittedArea(layout, isPortrait) {
    var cs = cellSize(layout);
    var w = cs[0] - GAP;
    var h = cs[1] - GAP;
    var imgAR = isPortrait ? 0.75 : 4 / 3;
    var fw = Math.min(w, h * imgAR);
    var fh = fw / imgAR;
    return fw * fh;
  }

  /* Choisit une combinaison de modèles (1 à MAX_PAGES pages) couvrant count photos.
   * Priorités : 1) tenir dans MAX_PAGES ; 2) aucune case vide quand c'est évitable ;
   * 3) nombre de pages minimal ; 4) plus grandes photos possibles (cellules vastes).
   * Retourne [] si count dépasse la capacité de MAX_PAGES pages. */
  function chooseLandscapePages(count) {
    if (count <= 0) return [];
    var byCap = LAYOUTS.slice().sort(function (a, b) { return a.capacity - b.capacity; });
    var best = null;

    function evaluate(pages) {
      var total = 0;
      for (var i = 0; i < pages.length; i++) total += pages[i].capacity;
      if (total < count) return;
      var remaining = count;
      var area = 0;
      for (var j = 0; j < pages.length; j++) {
        var used = Math.min(pages[j].capacity, remaining);
        remaining -= used;
        area += fittedArea(pages[j], false) * used;
      }
      var score = [total - count === 0 ? 0 : 1, pages.length, -Math.round(area / count), total - count];
      if (!best || compareScores(score, best.score) < 0) {
        best = { pages: pages.slice(), score: score };
      }
    }

    function recurse(remaining, startIdx, pages) {
      if (pages.length > 0) evaluate(pages);
      if (pages.length === MAX_PAGES) return;
      for (var i = startIdx; i < byCap.length; i++) {
        pages.push(byCap[i]);
        recurse(remaining - byCap[i].capacity, i, pages);
        pages.pop();
      }
    }

    recurse(count, 0, []);
    return best ? best.pages : [];
  }

  function compareScores(a, b) {
    for (var i = 0; i < Math.max(a.length, b.length); i++) {
      var d = (a[i] || 0) - (b[i] || 0);
      if (d !== 0) return d;
    }
    return 0;
  }

  /* Plan complet pour une liste de photos [{isPortrait: bool}].
   * Mode auto : les portraits vont d'abord par paires dans des pages 2 portrait,
   * le reste est réparti sur des pages paysage. Chaque page porte son modèle,
   * le nombre de photos et la liste des indices (renvois vers photos[]).
   * Mode manuel : modèle unique, toutes photos, pages = plafond(count / capacité). */
  function buildPlan(photos, mode, manualLayoutId) {
    var pages = [];
    var idx, i;

    if (mode === "manual") {
      var layout = layoutById(manualLayoutId) || LAYOUTS[5];
      for (i = 0; i < photos.length; i += layout.capacity) {
        var slice = [];
        for (var k = i; k < Math.min(i + layout.capacity, photos.length); k++) slice.push(k);
        pages.push({ layout: layout, photoIndexes: slice });
      }
      return { pages: pages, overflow: pages.length > MAX_PAGES };
    }

    var portraits = [];
    var landscapes = [];
    for (i = 0; i < photos.length; i++) {
      (photos[i].isPortrait ? portraits : landscapes).push(i);
    }

    while (portraits.length >= 2) {
      pages.push({
        layout: layoutById("pair2"),
        photoIndexes: [portraits.shift(), portraits.shift()]
      });
    }
    if (portraits.length === 1) landscapes.push(portraits.shift());

    var combo = chooseLandscapePages(landscapes.length);
    var overflow = false;
    if (combo.length === 0 && landscapes.length > 0) {
      var biggest = layoutById("grid16");
      while (landscapes.length > 0) {
        var cap = Math.min(biggest.capacity, landscapes.length);
        pages.push({ layout: biggest, photoIndexes: landscapes.splice(0, cap) });
      }
      overflow = true;
    }
    var cursor = 0;
    for (i = 0; i < combo.length; i++) {
      var slice2 = [];
      for (var k2 = cursor; k2 < Math.min(cursor + combo[i].capacity, landscapes.length); k2++) slice2.push(landscapes[k2]);
      cursor += combo[i].capacity;
      pages.push({ layout: combo[i], photoIndexes: slice2 });
    }

    return { pages: pages, overflow: overflow };
  }

  // Taille d'affichage (mm) d'une photo w x h dans une cellule donnée.
  function fitInCell(cellW, cellH, imgW, imgH) {
    var scale = Math.min(cellW / imgW, cellH / imgH);
    return [imgW * scale, imgH * scale];
  }

  var api = {
    PAGE_W: PAGE_W,
    PAGE_H: PAGE_H,
    MARGIN: MARGIN,
    GAP: GAP,
    MAX_PAGES: MAX_PAGES,
    LAYOUTS: LAYOUTS,
    layoutById: layoutById,
    cellSize: cellSize,
    fittedArea: fittedArea,
    chooseLandscapePages: chooseLandscapePages,
    buildPlan: buildPlan,
    fitInCell: fitInCell
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    global.PhotoLayouts = api;
  }
})(typeof window !== "undefined" ? window : this);
