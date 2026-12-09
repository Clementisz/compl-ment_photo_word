/* Extraction de l'aperçu JPEG intégré dans un fichier NEF (structure TIFF).
 * Module autonome (global NefPreview), testable sous Node sans navigateur.
 * Les boîtiers Nikon embarquent dans le NEF un ou plusieurs JPEG (vignette et,
 * le plus souvent, un aperçu pleine résolution). On retourne le plus grand.
 */
(function (global) {
  "use strict";

  var MAX_IFD_ENTRIES = 512;
  var MAX_IFD_DEPTH = 3;
  var MIN_JPEG_BYTES = 1024;

  // Lit une valeur de champ TIFF (type SHORT ou LONG, count >= 1) => tableau de nombres.
  function readValues(view, le, entry) {
    var type = view.getUint16(entry + 2, le);
    var count = view.getUint32(entry + 4, le);
    var field = entry + 8;
    var width = type === 3 ? 2 : type === 4 ? 4 : 0;
    if (!width || count === 0 || count > 4096) return null;
    var total = width * count;
    var base = total <= 4 ? field : view.getUint32(field, le);
    if (base + total > view.byteLength) return null;
    var values = [];
    for (var i = 0; i < count; i++) {
      values.push(width === 2 ? view.getUint16(base + i * 2, le) : view.getUint32(base + i * 4, le));
    }
    return values;
  }

  // Lit une IFD : retourne { jpeg: {offset, length} | null, subIfds: [offsets] }.
  function readIFD(view, le, offset) {
    if (offset <= 0 || offset + 2 > view.byteLength) return null;
    var count = view.getUint16(offset, le);
    if (count === 0 || count > MAX_IFD_ENTRIES) return null;
    if (offset + 2 + count * 12 + 4 > view.byteLength) return null;
    var jpegOffset = null;
    var jpegLength = null;
    var subIfds = [];
    for (var i = 0; i < count; i++) {
      var entry = offset + 2 + i * 12;
      var tag = view.getUint16(entry, le);
      if (tag === 0x0201) {
        var values = readValues(view, le, entry);
        if (values && values.length === 1) jpegOffset = values[0];
      } else if (tag === 0x0202) {
        var values2 = readValues(view, le, entry);
        if (values2 && values2.length === 1) jpegLength = values2[0];
      } else if (tag === 0x014A) {
        var values3 = readValues(view, le, entry);
        if (values3) subIfds = subIfds.concat(values3);
      }
    }
    var jpeg = jpegOffset !== null && jpegLength !== null &&
      jpegOffset > 0 && jpegLength > 0 && jpegOffset + jpegLength <= view.byteLength
      ? { offset: jpegOffset, length: jpegLength }
      : null;
    return { jpeg: jpeg, subIfds: subIfds };
  }

  function isJpegStart(view, offset) {
    return offset + 1 < view.byteLength &&
      view.getUint8(offset) === 0xFF && view.getUint8(offset + 1) === 0xD8;
  }

  /* Retourne { offset, length } du plus grand JPEG embarqué, ou null. */
  function findPreview(arrayBuffer) {
    var view = new DataView(arrayBuffer);
    if (arrayBuffer.byteLength < 8) return null;
    var byteOrder = view.getUint16(0);
    if (byteOrder !== 0x4949 && byteOrder !== 0x4D4D) return null;
    var le = byteOrder === 0x4949;
    if (view.getUint16(2, le) !== 42) return null;
    var best = null;

    function walk(offset, depth) {
      if (depth > MAX_IFD_DEPTH) return;
      var ifd = readIFD(view, le, offset);
      if (!ifd) return;
      if (ifd.jpeg && ifd.jpeg.length >= MIN_JPEG_BYTES && isJpegStart(view, ifd.jpeg.offset) &&
        (!best || ifd.jpeg.length > best.length)) {
        best = ifd.jpeg;
      }
      ifd.subIfds.forEach(function (sub) { walk(sub, depth + 1); });
    }

    walk(view.getUint32(4, le), 0);
    return best;
  }

  var api = { findPreview: findPreview };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    global.NefPreview = api;
  }
})(typeof window !== "undefined" ? window : this);
