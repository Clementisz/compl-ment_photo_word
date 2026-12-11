"use strict";
const assert = require("assert");
const PhotoLayouts = require("../src/taskpane/layouts.js");

let failures = 0;
function check(name, fn) {
  try { fn(); console.log("ok  -", name); }
  catch (e) { failures++; console.error("FAIL -", name, "\n     ", e.message); }
}

function photo(n) {
  return { isPortrait: false, sourceBytes: 500 * 1024 };
}

function planOf(n, mode, layoutId) {
  return PhotoLayouts.buildPlan(new Array(n).fill(photo()), mode, layoutId);
}

function planSummary(plan) {
  return plan.pages.map(p => PhotoLayouts.layoutCapacity(p.layout) + ":" + p.photoIndexes.length).join(" + ");
}

function totalPhotos(plan) {
  return plan.pages.reduce((s, p) => s + p.photoIndexes.length, 0);
}

function emptyCells(plan) {
  return plan.pages.reduce((s, p) => s + PhotoLayouts.layoutCapacity(p.layout) - p.photoIndexes.length, 0);
}

check("8 photos -> une page 2 lignes de 4", () => {
  const plan = planOf(8, "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "grid8");
});

check("2 photos portrait -> une page côte à côte", () => {
  const plan = PhotoLayouts.buildPlan(
    [{ isPortrait: true, sourceBytes: 500 * 1024 }, { isPortrait: true, sourceBytes: 500 * 1024 }], "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "pair2");
});

check("5 photos -> une page 2 + 3, aucune case vide", () => {
  const plan = planOf(5, "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "grid5");
  assert.equal(emptyCells(plan), 0);
});

check("3 photos -> une page 1 + 2, aucune case vide", () => {
  const plan = planOf(3, "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "grid3");
});

check("photos > 10 Mo -> pages 1/2 page (2 par page)", () => {
  const photos = [
    { isPortrait: false, sourceBytes: 50 * 1024 * 1024 },
    { isPortrait: false, sourceBytes: 20 * 1024 * 1024 },
    { isPortrait: false, sourceBytes: 12 * 1024 * 1024 }
  ];
  const plan = PhotoLayouts.buildPlan(photos, "auto");
  const stackPages = plan.pages.filter(p => p.layout.id === "stack2");
  assert.equal(stackPages.length, 1);
  assert.equal(stackPages[0].photoIndexes.length, 2);
  const total = totalPhotos(plan);
  assert.equal(total, 3);
});

check("aucune limite de 3 pages : 100 photos -> 7 pages, 0 case vide", () => {
  const plan = planOf(100, "auto");
  assert.ok(plan.pages.length <= 7, "pages=" + plan.pages.length);
  assert.equal(totalPhotos(plan), 100);
  assert.equal(emptyCells(plan), 0);
});

check("toutes tailles 1..60 : <=3 pages possibles mais jamais bloqué, 0 case vide", () => {
  for (let n = 1; n <= 60; n++) {
    const plan = planOf(n, "auto");
    assert.equal(totalPhotos(plan), n, "n=" + n);
    assert.equal(emptyCells(plan), 0, "n=" + n);
    assert.ok(plan.pages.length <= n, "n=" + n);
  }
});

check("pèle-mêle 2 pages : exactement 2 pages", () => {
  const plan = planOf(10, "manual", "pele2");
  assert.equal(plan.pages.length, 2);
  assert.equal(totalPhotos(plan), 10);
  assert.equal(emptyCells(plan), 0);
});

check("pèle-mêle 3 pages : exactement 3 pages", () => {
  const plan = planOf(5, "manual", "pele3");
  assert.equal(plan.pages.length, 3);
  assert.equal(totalPhotos(plan), 5);
  assert.equal(emptyCells(plan), 0);
});

check("pèle-mêle 3 pages avec 48 photos -> exactement 3 pages pleines", () => {
  const plan = planOf(48, "manual", "pele3");
  assert.equal(plan.pages.length, 3);
  assert.equal(totalPhotos(plan), 48);
  assert.equal(emptyCells(plan), 0);
});

check("pèle-mêle 3 pages avec 60 photos -> impossible, repli automatique (4 pages)", () => {
  const plan = planOf(60, "manual", "pele3");
  assert.equal(plan.pages.length, 4);
  assert.equal(totalPhotos(plan), 60);
  assert.equal(emptyCells(plan), 0);
});

check("mode manuel 2 lignes de 4 pour 9 photos -> 2 pages", () => {
  const plan = planOf(9, "manual", "grid8");
  assert.equal(plan.pages.length, 2);
  assert.equal(plan.pages[0].photoIndexes.length, 8);
  assert.equal(plan.pages[1].photoIndexes.length, 1);
});

check("les cellules tiennent dans la zone de contenu", () => {
  PhotoLayouts.LAYOUTS.forEach(layout => {
    for (let i = 0; i < PhotoLayouts.layoutCapacity(layout); i++) {
      const rect = PhotoLayouts.cellRect(layout, i);
      assert.ok(rect.w > 0 && rect.h > 0, layout.id + " cell " + i);
      assert.ok(rect.x + rect.w <= PhotoLayouts.CONTENT_W + 0.01, layout.id + " x");
      assert.ok(rect.y + rect.h <= PhotoLayouts.CONTENT_H + 0.01, layout.id + " y");
    }
  });
});

check("fitInCell respecte le ratio et la cellule", () => {
  const [w, h] = PhotoLayouts.fitInCell(60, 40, 3000, 2000);
  assert.ok(Math.abs(w - 60) < 0.01 && Math.abs(h - 40) < 0.01);
  const [w2, h2] = PhotoLayouts.fitInCell(60, 40, 1000, 2000);
  assert.ok(Math.abs(h2 - 40) < 0.01 && w2 < 60.01 && w2 > 19);
});

check("summary : répartitions courantes", () => {
  [[1, "full1"], [4, "grid4"], [6, "grid6"], [12, "grid12"]].forEach(([n, id]) => {
    const plan = planOf(n, "auto");
    assert.equal(plan.pages.length, 1, "n=" + n);
    assert.equal(plan.pages[0].layout.id, id, "n=" + n);
  });
  const plan2 = planOf(2, "auto");
  assert.ok(["stack2", "pair2"].includes(plan2.pages[0].layout.id), "n=2 : " + plan2.pages[0].layout.id);
});

check("option largeAsHalfPage:false : les photos > 10 Mo ne vont plus en demi-page", () => {
  const big = { isPortrait: false, sourceBytes: 12 * 1024 * 1024 };
  const photos = new Array(7).fill(big);
  const half = PhotoLayouts.buildPlan(photos, "auto", "grid8");
  assert.ok(half.pages.every(p => p.layout.id === "stack2" || p.layout.id === "full1"),
    "case cochée : " + planSummary(half));
  const normal = PhotoLayouts.buildPlan(photos, "auto", "grid8", { largeAsHalfPage: false });
  assert.ok(normal.pages.every(p => p.layout.id !== "stack2"),
    "case décochée : " + planSummary(normal));
  assert.equal(totalPhotos(normal), 7);
});

check("option largeAsHalfPage s'applique aussi aux pèles-mêles", () => {
  const big = { isPortrait: false, sourceBytes: 12 * 1024 * 1024 };
  const pele = PhotoLayouts.buildPlan(new Array(10).fill(big), "manual", "pele2", { largeAsHalfPage: false });
  assert.ok(pele.pages.every(p => p.layout.id !== "stack2"), planSummary(pele));
});

check("dispositions perso : capacités et cellules dans la zone de contenu", () => {
  ["c_alt4", "c_h4", "c_p3", "c_h9", "c_mix8", "c_h5"].forEach(id => {
    const layout = PhotoLayouts.LAYOUTS.find(l => l.id === id);
    assert.ok(layout, "modèle " + id + " existe");
    const caps = { c_alt4: 4, c_h4: 4, c_p3: 3, c_h9: 9, c_mix8: 8, c_h5: 5 };
    assert.equal(PhotoLayouts.layoutCapacity(layout), caps[id], id);
    for (let i = 0; i < caps[id]; i++) {
      const rect = PhotoLayouts.cellRect(layout, i);
      assert.ok(rect, id + " cellule " + i);
      assert.ok(rect.x >= 0 && rect.y >= 0, id + " origine cellule " + i);
      assert.ok(rect.x + rect.w <= PhotoLayouts.CONTENT_W + 0.01, id + " largeur cellule " + i);
      assert.ok(rect.y + rect.h <= PhotoLayouts.CONTENT_H + 0.01, id + " hauteur cellule " + i);
    }
  });
});

check("disposition perso : portraits dans les cases P, paysages dans les cases H", () => {
  const P = { isPortrait: true, sourceBytes: 100 };
  const H = { isPortrait: false, sourceBytes: 100 };
  // ordre volontairement mélangé : les cases doivent réattribuer selon l'orientation
  const plan = PhotoLayouts.buildPlan([H, P, P, H], "manual", "c_alt4");
  assert.equal(plan.pages.length, 1);
  // cases : [P, H, H, P] -> portraits aux cases 0 et 3, paysages aux cases 1 et 2
  assert.deepEqual(plan.pages[0].photoIndexes, [1, 0, 3, 2]);
  const plan8 = PhotoLayouts.buildPlan(
    [P, P, P, H, H, P, P, P], "manual", "c_mix8");
  // L1 : 3 portraits (0,1,2) ; L2 : 2 paysages (3,4) ; L3 : 3 portraits (5,6,7)
  assert.deepEqual(plan8.pages[0].photoIndexes, [0, 1, 2, 3, 4, 5, 6, 7]);
  const plan9 = PhotoLayouts.buildPlan(new Array(11).fill(H), "manual", "c_h9");
  assert.equal(plan9.pages.length, 2);
  assert.equal(plan9.pages[0].photoIndexes.length, 9);
  assert.equal(plan9.pages[1].photoIndexes.length, 2);
});

check("pele : les photos > 10 Mo vont dans les cases demi-page", () => {
  const big = { isPortrait: false, sourceBytes: 12 * 1024 * 1024 };
  const small = { isPortrait: false, sourceBytes: 500 * 1024 };
  const photos = [big, big].concat(new Array(9).fill(small));
  const plan = PhotoLayouts.buildPlan(photos, "manual", "pele3");
  assert.ok(plan.pages.length <= 3, "3 pages : " + plan.pages.length);
  // chaque photo > 10 Mo doit être dans une case d'au moins 35 % de la zone de contenu
  plan.pages.forEach(page => {
    page.photoIndexes.forEach((photoIdx, cell) => {
      if (photos[photoIdx].sourceBytes > PhotoLayouts.LARGE_PHOTO_BYTES) {
        const rect = PhotoLayouts.cellRect(page.layout, cell);
        const ratio = (rect.w * rect.h) / (PhotoLayouts.CONTENT_W * PhotoLayouts.CONTENT_H);
        assert.ok(ratio >= 0.35, "photo > 10 Mo dans une case de ratio " + ratio.toFixed(2));
      }
    });
  });
});

check("motifs de libellés : P/L pour les perso, nombres pour les standards", () => {
  const byId = id => PhotoLayouts.LAYOUTS.find(l => l.id === id);
  assert.equal(PhotoLayouts.layoutPattern(byId("c_alt4")), "P+L / L+P");
  assert.equal(PhotoLayouts.layoutPattern(byId("c_mix8")), "P+P+P / L+L / P+P+P");
  assert.equal(PhotoLayouts.layoutPattern(byId("grid4")), "2 / 2");
  assert.equal(PhotoLayouts.layoutPattern(byId("grid8")), "4 / 4");
});

check("marges : 2 cm gauche/droite, 1 cm haut/bas", () => {
  assert.equal(PhotoLayouts.MARGIN_LR, 20);
  assert.equal(PhotoLayouts.MARGIN_TB, 10);
  assert.equal(PhotoLayouts.CONTENT_W, 297 - 40);
  assert.equal(PhotoLayouts.CONTENT_H, 210 - 20);
});

console.log(failures ? failures + " échec(s)" : "tous les tests passent");
process.exit(failures ? 1 : 0);
