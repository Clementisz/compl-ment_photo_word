"use strict";
const assert = require("assert");
const PhotoLayouts = require("../src/taskpane/layouts.js");

function isPortraitSet(photos) { return photos.map(p => p.isPortrait); }

let failures = 0;
function check(name, fn) {
  try { fn(); console.log("ok  -", name); }
  catch (e) { failures++; console.error("FAIL -", name, "\n     ", e.message); }
}

check("8 photos paysage -> une page 2x4", () => {
  const plan = PhotoLayouts.buildPlan(new Array(8).fill({ isPortrait: false }), "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "grid8");
  assert.equal(plan.pages[0].photoIndexes.length, 8);
  assert.ok(!plan.overflow);
});

check("2 photos portrait -> une page 2 portrait", () => {
  const plan = PhotoLayouts.buildPlan([{ isPortrait: true }, { isPortrait: true }], "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].layout.id, "pair2");
});

check("1 portrait + 2 paysage -> pages pleines, aucune case vide", () => {
  const plan = PhotoLayouts.buildPlan(
    [{ isPortrait: true }, { isPortrait: false }, { isPortrait: false }], "auto");
  assert.ok(plan.pages.length <= 3);
  const empties = plan.pages.reduce((s, p) => s + p.layout.capacity - p.photoIndexes.length, 0);
  assert.equal(empties, 0);
  const total = plan.pages.reduce((s, p) => s + p.photoIndexes.length, 0);
  assert.equal(total, 3);
});

check("portrait impair -> joint le lot paysage", () => {
  const plan = PhotoLayouts.buildPlan(
    [{ isPortrait: true }, { isPortrait: false }, { isPortrait: false }, { isPortrait: false }], "auto");
  assert.equal(plan.pages.length, 1);
  assert.equal(plan.pages[0].photoIndexes.length, 4);
});

check("10 photos -> 6 + 4, jamais plus de 3 pages", () => {
  const plan = PhotoLayouts.buildPlan(new Array(10).fill({ isPortrait: false }), "auto");
  assert.ok(plan.pages.length <= 3);
  const caps = plan.pages.map(p => p.layout.capacity).sort().join(",");
  assert.ok(caps === "4,6" || caps === "2,8", "caps=" + caps);
});

check("toutes tailles 1..40 tiennent en 3 pages max (paysage)", () => {
  for (let n = 1; n <= 40; n++) {
    const plan = PhotoLayouts.buildPlan(new Array(n).fill({ isPortrait: false }), "auto");
    assert.ok(plan.pages.length <= 3, "n=" + n);
    const total = plan.pages.reduce((s, p) => s + p.photoIndexes.length, 0);
    assert.equal(total, n, "n=" + n);
  }
});

check("48 photos -> exactement 3 pages de 16", () => {
  const plan = PhotoLayouts.buildPlan(new Array(48).fill({ isPortrait: false }), "auto");
  assert.equal(plan.pages.length, 3);
  assert.ok(plan.pages.every(p => p.layout.id === "grid16"));
});

check("49 photos -> signalé en dépassement", () => {
  const plan = PhotoLayouts.buildPlan(new Array(49).fill({ isPortrait: false }), "auto");
  assert.ok(plan.overflow);
});

check("mode manuel 2 lignes de 4 pour 9 photos -> 2 pages", () => {
  const plan = PhotoLayouts.buildPlan(new Array(9).fill({ isPortrait: false }), "manual", "grid8");
  assert.equal(plan.pages.length, 2);
  assert.equal(plan.pages[0].photoIndexes.length, 8);
  assert.equal(plan.pages[1].photoIndexes.length, 1);
  assert.ok(!plan.overflow);
});

check("mode manuel 30 photos en 2 lignes de 4 -> 4 pages, dépassement signalé", () => {
  const plan = PhotoLayouts.buildPlan(new Array(30).fill({ isPortrait: false }), "manual", "grid8");
  assert.equal(plan.pages.length, 4);
  assert.ok(plan.overflow);
});

check("fitInCell respecte le ratio et la cellule", () => {
  const [w, h] = PhotoLayouts.fitInCell(60, 40, 3000, 2000);
  assert.ok(Math.abs(w - 60) < 0.01 && Math.abs(h - 40) < 0.01);
  const [w2, h2] = PhotoLayouts.fitInCell(60, 40, 1000, 2000);
  assert.ok(Math.abs(h2 - 40) < 0.01 && w2 < 60 + 0.01 && w2 > 19);
});

console.log(failures ? failures + " échec(s)" : "tous les tests passent");
process.exit(failures ? 1 : 0);
