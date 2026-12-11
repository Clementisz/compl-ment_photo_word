/* Modèles de page A4 paysage et algorithme de placement.
 * Chaque modèle décrit des rangées : hauteur relative + largeurs relatives des cellules.
 * Le placement final est calculé en positions absolues (photos flottantes derrière le
 * texte, alignées sur une grille magnétique).
 * Module autonome (global PhotoLayouts), testable sous Node sans Office.js.
 */
(function (global) {
  "use strict";

  // A4 paysage en mm — marges : gauche/droite 2 cm, haut/bas 1 cm
  var PAGE_W = 297;
  var PAGE_H = 210;
  var MARGIN_LR = 20;       // marges gauche et droite (mm)
  var MARGIN_TB = 10;       // marges haute et basse (mm)
  var GAP = 3;              // espace entre photos
  var GRID = 5;             // grille magnétique (mm)
  var CONTENT_W = PAGE_W - 2 * MARGIN_LR;
  var CONTENT_H = PAGE_H - 2 * MARGIN_TB;
  var LARGE_PHOTO_BYTES = 10 * 1024 * 1024; // > 10 Mo : grand format 1/2 page
  var BIG_CELL_RATIO = 0.35; // case « demi-page » : ≥ 35 % de la zone de contenu

  function uniformGrid(nRows, nCols) {
    var out = [];
    for (var r = 0; r < nRows; r++) {
      var cells = [];
      for (var c = 0; c < nCols; c++) cells.push(1 / nCols);
      out.push({ h: 1 / nRows, cells: cells });
    }
    return out;
  }

  var LAYOUTS = [
    { id: "full1",  label: "1 photo pleine page",             rows: [{ h: 1, cells: [1] }] },
    { id: "stack2", label: "2 photos (1/2 page chacune)",      rows: [{ h: 0.5, cells: [1] }, { h: 0.5, cells: [1] }] },
    { id: "pair2",  label: "2 photos portrait (côte à côte)",  rows: [{ h: 1, cells: [0.5, 0.5] }] },
    { id: "grid3",  label: "3 photos (1 + 2)",                 rows: [{ h: 0.55, cells: [1] }, { h: 0.45, cells: [0.5, 0.5] }] },
    { id: "grid4",  label: "4 photos (2 x 2)",                 rows: uniformGrid(2, 2) },
    { id: "grid5",  label: "5 photos (2 + 3)",                 rows: [{ h: 0.5, cells: [0.5, 0.5] }, { h: 0.5, cells: [1 / 3, 1 / 3, 1 / 3] }] },
    { id: "grid6",  label: "6 photos (2 x 3)",                 rows: uniformGrid(2, 3) },
    { id: "grid8",  label: "8 photos (2 lignes de 4)",         rows: uniformGrid(2, 4) },
    { id: "grid12", label: "12 photos (3 x 4)",                rows: uniformGrid(3, 4) },
    { id: "grid16", label: "16 photos (4 x 4)",                rows: uniformGrid(4, 4) },
    { id: "c_alt4", label: "Perso : portrait+paysage / paysage+portrait",
      rows: [{ h: 0.5, cells: [{ w: 0.5, o: "P" }, { w: 0.5, o: "H" }] },
             { h: 0.5, cells: [{ w: 0.5, o: "H" }, { w: 0.5, o: "P" }] }] },
    { id: "c_h4",   label: "Perso : 4 paysages (2 + 2)",
      rows: orientRows([0.5, 0.5], [2, 2], "H") },
    { id: "c_p3",   label: "Perso : 3 portraits",
      rows: orientRows([1], [3], "P") },
    { id: "c_h9",   label: "Perso : 9 paysages (3 x 3)",
      rows: orientRows([1 / 3, 1 / 3, 1 / 3], [3, 3, 3], "H") },
    { id: "c_mix8", label: "Perso : 3 portraits / 2 paysages / 3 portraits",
      rows: orientRows([1 / 3, 1 / 3, 1 / 3], [3, 2, 3], ["P", "H", "P"]) },
    { id: "c_h5",   label: "Perso : 2 paysages / 1 paysage / 2 paysages",
      rows: orientRows([0.3, 0.4, 0.3], [2, 1, 2], "H") }
  ];

  /* Rangées à orientation imposée : hauteurs (fractions), nombre de cellules par
   * rangée, orientation "P" (portrait) / "H" (paysage) par rangée ou par rangée
   * individuelle. Les cellules sont des objets {w, o} ; les cellules des anciens
   * modèles restent de simples fractions (aucune orientation imposée). */
  function orientRows(heights, counts, orients) {
    return heights.map(function (h, r) {
      var o = Array.isArray(orients) ? orients[r] : orients;
      var cells = [];
      for (var c = 0; c < counts[r]; c++) cells.push({ w: 1 / counts[r], o: o });
      return { h: h, cells: cells };
    });
  }

  function cellFraction(cell) {
    return typeof cell === "number" ? cell : cell.w;
  }

  function cellOrient(cell) {
    return typeof cell === "number" ? null : (cell.o || null);
  }

  function layoutHasOrient(layout) {
    return layout.rows.some(function (row) {
      return row.cells.some(function (cell) { return cellOrient(cell) !== null; });
    });
  }

  /* Motif d'un modèle pour les libellés : lettres P/L par case pour les modèles à
   * orientation imposée ("P+L / L+P"), nombre de photos par ligne sinon ("4+4"). */
  function layoutPattern(layout) {
    return layout.rows.map(function (row) {
      var hasOrient = row.cells.some(function (cell) { return cellOrient(cell) !== null; });
      if (hasOrient) {
        return row.cells.map(function (cell) {
          return cellOrient(cell) === "P" ? "P" : "L";
        }).join("+");
      }
      return String(row.cells.length);
    }).join(" / ");
  }

  /* Surface (mm²) de la case d'index donné (rectangle brut, sans orientation photo). */
  function cellArea(layout, index) {
    var rect = cellRect(layout, index);
    return rect ? rect.w * rect.h : 0;
  }

  /* Nombre de cases « demi-page » (≥ BIG_CELL_RATIO de la zone de contenu). */
  function bigCellSlots(layout) {
    var n = 0;
    for (var i = 0; i < layoutCapacity(layout); i++) {
      if (cellArea(layout, i) >= BIG_CELL_RATIO * CONTENT_W * CONTENT_H) n++;
    }
    return n;
  }

  function layoutById(id) {
    for (var i = 0; i < LAYOUTS.length; i++) {
      if (LAYOUTS[i].id === id) return LAYOUTS[i];
    }
    return null;
  }

  function layoutCapacity(layout) {
    var total = 0;
    layout.rows.forEach(function (row) { total += row.cells.length; });
    return total;
  }

  // Rectangle (mm) d'une cellule, relatif à la zone de contenu.
  function cellRect(layout, index) {
    var y = 0;
    var count = 0;
    for (var r = 0; r < layout.rows.length; r++) {
      var row = layout.rows[r];
      var rowH = row.h * CONTENT_H;
      var x = 0;
      for (var c = 0; c < row.cells.length; c++) {
        var cellW = cellFraction(row.cells[c]) * CONTENT_W;
        if (count === index) {
          return {
            x: x + GAP / 2,
            y: y + GAP / 2,
            w: Math.max(1, cellW - GAP),
            h: Math.max(1, rowH - GAP)
          };
        }
        x += cellW;
        count++;
      }
      y += rowH;
    }
    return null;
  }

  // Surface (mm²) d'une photo (ratio 4:3 paysage / 3:4 portrait) dans une cellule.
  function fittedArea(layout, isPortrait) {
    var rect = cellRect(layout, 0);
    var imgAR = isPortrait ? 0.75 : 4 / 3;
    var fw = Math.min(rect.w, rect.h * imgAR);
    var fh = fw / imgAR;
    return fw * fh;
  }

  // Taille d'affichage (mm) d'une photo w x h dans une cellule donnée.
  function fitInCell(cellW, cellH, imgW, imgH) {
    var scale = Math.min(cellW / imgW, cellH / imgH);
    return [imgW * scale, imgH * scale];
  }

  function compareScores(a, b) {
    for (var i = 0; i < Math.max(a.length, b.length); i++) {
      var d = (a[i] || 0) - (b[i] || 0);
      if (d !== 0) return d;
    }
    return 0;
  }

  /* Meilleure répartition (priorités : aucune case vide, puis le moins de pages,
   * puis les plus grandes photos) — programmation dynamique, sans limite de pages. */
  function bestPlan(count) {
    if (count <= 0) return [];
    var dp = new Array(count + 1);
    dp[0] = { pages: [], empties: 0, area: 0, score: [0, 0, 0] };
    for (var c = 1; c <= count; c++) {
      var best = null;
      for (var i = 0; i < LAYOUTS.length; i++) {
        var layout = LAYOUTS[i];
        if (layoutHasOrient(layout)) continue; // dispositions perso : manuel uniquement
        var cap = layoutCapacity(layout);
        var cand;
        if (cap >= c) {
          cand = {
            pages: [layout],
            empties: cap - c,
            area: fittedArea(layout, false) * c
          };
        } else {
          var sub = dp[c - cap];
          cand = {
            pages: sub.pages.concat([layout]),
            empties: sub.empties,
            area: sub.area + fittedArea(layout, false) * cap
          };
        }
        cand.score = [cand.empties, cand.pages.length, -cand.area];
        if (!best || compareScores(cand.score, best.score) < 0) best = cand;
      }
      dp[c] = best;
    }
    return dp[count].pages;
  }

  /* Répartition sur exactement k pages (pèle-mêle) : minimise les cases vides, puis
   * le nombre de photos > 10 Mo sans case demi-page, puis maximise la surface.
   * Retourne null si count dépasse la capacité. */
  function choosePagesExact(count, k, largesCount) {
    if (count <= 0 || k <= 0) return null;
    var best = null;
    function evaluate(pages, capsSum) {
      var empties = capsSum - count;
      var remaining = count;
      var area = 0;
      var slots = 0;
      for (var j = 0; j < pages.length; j++) {
        var used = Math.min(layoutCapacity(pages[j]), remaining);
        remaining -= used;
        area += fittedArea(pages[j], false) * used;
        slots += bigCellSlots(pages[j]);
      }
      var misfits = Math.max(0, (largesCount || 0) - slots);
      var score = [empties, misfits, -Math.round(area / count)];
      if (!best || compareScores(score, best.score) < 0) {
        best = { pages: pages.slice(), score: score };
      }
    }
    function recurse(startIdx, pages, capsSum) {
      if (pages.length === k) {
        if (capsSum >= count) evaluate(pages, capsSum);
        return;
      }
      for (var i = startIdx; i < LAYOUTS.length; i++) {
        if (layoutHasOrient(LAYOUTS[i])) continue; // dispositions perso : manuel uniquement
        pages.push(LAYOUTS[i]);
        recurse(i, pages, capsSum + layoutCapacity(LAYOUTS[i]));
        pages.pop();
      }
    }
    recurse(0, [], 0);
    return best ? best.pages : null;
  }

  function pagesFromLayouts(layouts, indexes) {
    var pages = [];
    var cursor = 0;
    for (var i = 0; i < layouts.length; i++) {
      var cap = layoutCapacity(layouts[i]);
      var slice = indexes.slice(cursor, cursor + cap);
      cursor += cap;
      pages.push({ layout: layouts[i], photoIndexes: slice });
    }
    return pages;
  }

  /* Pages pour un modèle à orientation imposée : les portraits vont dans les cases
   * "P", les paysages dans les cases "H" (ordre des cases respecté) ; les photos
   * restantes remplissent les cases encore libres. */
  function pagesFromOrientLayout(layout, photos, indexes) {
    var cap = layoutCapacity(layout);
    var remaining = indexes.slice();
    var pages = [];
    while (remaining.length > 0) {
      var assigned = new Array(cap);
      var cellIdx = 0;
      layout.rows.forEach(function (row) {
        row.cells.forEach(function (cell) {
          var o = cellOrient(cell);
          if (o) {
            for (var i = 0; i < remaining.length; i++) {
              if ((o === "P") === !!photos[remaining[i]].isPortrait) {
                assigned[cellIdx] = remaining.splice(i, 1)[0];
                break;
              }
            }
          }
          cellIdx++;
        });
      });
      for (var k = 0; k < cap; k++) {
        if (assigned[k] === undefined && remaining.length > 0) {
          assigned[k] = remaining.shift();
        }
      }
      pages.push({
        layout: layout,
        photoIndexes: assigned.filter(function (v) { return v !== undefined; })
      });
    }
    return pages;
  }

  /* Construit les pages du pèle-mêle en respectant la règle du grand format :
   * chaque page reçoit au plus autant de photos > 10 Mo qu'elle a de cases
   * demi-page (≥ BIG_CELL_RATIO de la zone de contenu), placées dans ces cases ;
   * les autres photos remplissent le reste, dans l'ordre. */
  function pelePages(layouts, photos, indexes) {
    var remaining = indexes.slice();
    var pages = [];
    layouts.forEach(function (layout) {
      if (remaining.length === 0) return;
      var cap = layoutCapacity(layout);
      var bigCells = [];
      for (var i = 0; i < cap; i++) {
        if (cellArea(layout, i) >= BIG_CELL_RATIO * CONTENT_W * CONTENT_H) bigCells.push(i);
      }
      bigCells.sort(function (a, b) { return cellArea(layout, b) - cellArea(layout, a); });
      var take = Math.min(cap, remaining.length);
      var larges = remaining.filter(function (i) { return photos[i].sourceBytes > LARGE_PHOTO_BYTES; });
      var smalls = remaining.filter(function (i) { return photos[i].sourceBytes <= LARGE_PHOTO_BYTES; });
      var nLarges = Math.min(bigCells.length, larges.length, take);
      var chosenLarges = larges.slice(0, nLarges);
      var chosenRest = smalls.slice(0, take - nLarges);
      if (chosenRest.length < take - nLarges) {
        chosenRest = chosenRest.concat(larges.slice(nLarges,
          nLarges + (take - nLarges - chosenRest.length)));
      }
      var chosen = chosenLarges.concat(chosenRest);
      chosen.forEach(function (i) { remaining.splice(remaining.indexOf(i), 1); });
      var assigned = new Array(cap);
      chosenLarges.forEach(function (i, k) { assigned[bigCells[k]] = i; });
      var rest = chosenRest.slice();
      for (var c = 0; c < cap; c++) {
        if (assigned[c] === undefined && rest.length > 0) assigned[c] = rest.shift();
      }
      pages.push({
        layout: layout,
        photoIndexes: assigned.filter(function (v) { return v !== undefined; })
      });
    });
    return pages;
  }

  /* Plan complet pour une liste de photos [{isPortrait, sourceBytes}].
   * - automatique : photos > 10 Mo en pages 1/2 page (2 par page) sauf si
   *   options.largeAsHalfPage est false, portraits par paires en pages
   *   « côte à côte », le reste réparti au mieux (pages illimitées).
   * - manuel : soit un modèle unique pour toutes les photos, soit pèle-mêle sur
   *   2 ou 3 pages (pele2 / pele3). */
  function buildPlan(photos, mode, manualLayoutId, options) {
    var largeAsHalf = !(options && options.largeAsHalfPage === false);
    var indexes = [];
    for (var i = 0; i < photos.length; i++) indexes.push(i);

    if (mode === "manual") {
      if (manualLayoutId === "pele2" || manualLayoutId === "pele3") {
        var k = manualLayoutId === "pele2" ? 2 : 3;
        var largesCount = indexes.filter(function (i) {
          return photos[i].sourceBytes > LARGE_PHOTO_BYTES;
        }).length;
        var layouts = choosePagesExact(photos.length, k, largesCount);
        if (layouts) {
          return { pages: pelePages(layouts, photos, indexes) };
        }
        // capacité insuffisante : retombe sur l'automatique
      } else {
        var layout = layoutById(manualLayoutId) || LAYOUTS[4];
        if (layoutHasOrient(layout)) {
          return { pages: pagesFromOrientLayout(layout, photos, indexes) };
        }
        return { pages: pagesFromLayouts(new Array(Math.ceil(photos.length / layoutCapacity(layout))).fill(layout), indexes) };
      }
    }

    // automatique
    var pages = [];
    var larges = [];
    var normals = [];
    for (var p = 0; p < indexes.length; p++) {
      var photo = photos[indexes[p]];
      (largeAsHalf && photo.sourceBytes > LARGE_PHOTO_BYTES ? larges : normals).push(indexes[p]);
    }
    while (largeAsHalf && larges.length >= 2) {
      pages.push({ layout: layoutById("stack2"), photoIndexes: [larges.shift(), larges.shift()] });
    }
    if (larges.length === 1) normals.push(larges.shift());

    var remainingLayouts = bestPlan(normals.length);
    pages = pages.concat(pagesFromLayouts(remainingLayouts, normals));
    return { pages: pages };
  }

  var api = {
    PAGE_W: PAGE_W,
    PAGE_H: PAGE_H,
    MARGIN: MARGIN_LR,
    MARGIN_LR: MARGIN_LR,
    MARGIN_TB: MARGIN_TB,
    GAP: GAP,
    GRID: GRID,
    CONTENT_W: CONTENT_W,
    CONTENT_H: CONTENT_H,
    LARGE_PHOTO_BYTES: LARGE_PHOTO_BYTES,
    LAYOUTS: LAYOUTS,
    layoutById: layoutById,
    layoutCapacity: layoutCapacity,
    layoutHasOrient: layoutHasOrient,
    layoutPattern: layoutPattern,
    cellRect: cellRect,
    fittedArea: fittedArea,
    fitInCell: fitInCell,
    bestPlan: bestPlan,
    choosePagesExact: choosePagesExact,
    buildPlan: buildPlan
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    global.PhotoLayouts = api;
  }
})(typeof window !== "undefined" ? window : this);
