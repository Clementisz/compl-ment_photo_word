"use strict";
const assert = require("assert");
const NefPreview = require("../src/taskpane/nef-preview.js");

let failures = 0;
function check(name, fn) {
  try { fn(); console.log("ok  -", name); }
  catch (e) { failures++; console.error("FAIL -", name, "\n     ", e.message); }
}

/* Écritureur binaire big endian avec résolution d'offsets différée. */
class Writer {
  constructor() { this.bytes = []; }
  u16(v) { this.bytes.push((v >> 8) & 0xFF, v & 0xFF); }
  u32(v) { this.bytes.push((v >>> 24) & 0xFF, (v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF); }
  here() { return this.bytes.length; }
  patch32(at, value) {
    this.bytes[at] = (value >>> 24) & 0xFF;
    this.bytes[at + 1] = (value >> 16) & 0xFF;
    this.bytes[at + 2] = (value >> 8) & 0xFF;
    this.bytes[at + 3] = value & 0xFF;
  }
  ifd(entries) {
    const start = this.here();
    this.u16(entries.length);
    entries.forEach(([tag, type, count, value]) => {
      this.u16(tag); this.u16(type); this.u32(count); this.u32(value);
    });
    this.u32(0);
    return start;
  }
  buffer() { return new Uint8Array(this.bytes).buffer; }
}

const JPEG_SMALL = [0xFF, 0xD8].concat(new Array(1024).fill(0x77), [0xFF, 0xD9]);
const JPEG_BIG = [0xFF, 0xD8].concat(new Array(2048).fill(0x88), [0xFF, 0xD9]);

check("JPEG direct dans IFD0 -> trouvé", () => {
  const w = new Writer();
  w.bytes.push(0x4D, 0x4D); w.u16(42);
  const ifd0Patch = w.here();
  w.u32(0); // IFD0 offset, patché après
  const jpegOff = w.here();
  JPEG_SMALL.forEach(b => w.bytes.push(b));
  w.patch32(ifd0Patch, w.ifd([
    [0x0201, 4, 1, jpegOff],
    [0x0202, 4, 1, JPEG_SMALL.length]
  ]));
  const result = NefPreview.findPreview(w.buffer());
  assert.ok(result);
  assert.equal(result.length, JPEG_SMALL.length);
});

check("plus grand JPEG parmi les subIFDs -> retenu", () => {
  const w = new Writer();
  w.bytes.push(0x4D, 0x4D); w.u16(42);
  const ifd0Patch = w.here();
  w.u32(0);
  const subIfdsPatch = w.here();
  w.u32(0); w.u32(0); // offsets des 2 subIFDs, patchés après
  const jpegSmallOff = w.here();
  JPEG_SMALL.forEach(b => w.bytes.push(b));
  const jpegBigOff = w.here();
  JPEG_BIG.forEach(b => w.bytes.push(b));
  const sub1 = w.ifd([
    [0x0201, 4, 1, jpegSmallOff],
    [0x0202, 4, 1, JPEG_SMALL.length]
  ]);
  const sub2 = w.ifd([
    [0x0201, 4, 1, jpegBigOff],
    [0x0202, 4, 1, JPEG_BIG.length]
  ]);
  w.patch32(ifd0Patch, w.ifd([[0x014A, 4, 2, subIfdsPatch]]));
  w.patch32(subIfdsPatch, sub1);
  w.patch32(subIfdsPatch + 4, sub2);
  const result = NefPreview.findPreview(w.buffer());
  assert.ok(result);
  assert.equal(result.length, JPEG_BIG.length);
});

check("pas de JPEG (raw seul) -> null", () => {
  const w = new Writer();
  w.bytes.push(0x4D, 0x4D); w.u16(42);
  const ifd0Patch = w.here();
  w.u32(0);
  w.patch32(ifd0Patch, w.ifd([[0x0111, 4, 1, 8]]));
  assert.equal(NefPreview.findPreview(w.buffer()), null);
});

check("fichier non TIFF -> null", () => {
  assert.equal(NefPreview.findPreview(new Uint8Array([0, 1, 2, 3, 4, 5, 6, 7, 8]).buffer), null);
});

check("buffer trop court -> null", () => {
  assert.equal(NefPreview.findPreview(new Uint8Array([0x4D, 0x4D]).buffer), null);
});

console.log(failures ? failures + " échec(s)" : "tous les tests passent");
process.exit(failures ? 1 : 0);
