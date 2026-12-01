/*
 * QMess web – logique indépendante d'Outlook (nommage des fichiers et création du ZIP).
 * Reprend les règles de QDI_QMess 1.0.3 (VSTO).
 */
(function (root) {
  "use strict";

  // Mêmes remplacements que FuncReplaceCharsForFileName du complément VSTO.
  var ILLEGAL = ["*", ":", "?", "\\", "/", '"', "<", ">", "|", "\t", "\r\n", "\r", "\n"];
  var MAP = {
    "é": "e", "É": "E", "à": "a", "À": "A", "è": "e", "È": "E", "ù": "u", "Ù": "U",
    "â": "a", "Â": "A", "ê": "e", "Ê": "E", "î": "i", "Î": "I", "ô": "o", "Ô": "O",
    "û": "u", "Û": "U", "ë": "e", "Ë": "E", "ï": "i", "Ï": "I", "ü": "u", "Ü": "U",
    "ç": "c", "Ç": "C", "œ": "oe", "Œ": "OE", "«": "", "»": "", "€": "E", "$": "S",
    "®": " R", "©": " c", "™": " TM", "@": "A"
  };

  function sanitize(text, replacement) {
    var s = String(text == null ? "" : text);
    ILLEGAL.forEach(function (c) { s = s.split(c).join(replacement); });
    Object.keys(MAP).forEach(function (c) { s = s.split(c).join(MAP[c]); });
    // Ajout par rapport au VSTO : retire les caractères de contrôle restants.
    return s.replace(/[\u0000-\u001f]/g, "");
  }

  function pad(n) { return (n < 10 ? "0" : "") + n; }

  function stamp(d) {
    return "" + d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + " " +
      pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
  }

  // AAAAMMJJ HHMMSS_Sujet(35)_Expéditeur(25).eml
  function buildFileName(date, subject, sender) {
    var subj = sanitize(subject, "-").substring(0, 35).trim();
    var from = sanitize(String(sender == null ? "" : sender).substring(0, 25).trim(), "-");
    return stamp(date) + "_" + subj + "_" + from + ".eml";
  }

  function zipName(d) {
    return "QMess_" + stamp(d).replace(" ", "_") + ".zip";
  }

  function base64ToBytes(b64) {
    var bin = atob(b64);
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  // ---- ZIP sans compression (méthode « store ») ----
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    var c = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }

  function ZipBuilder() {
    this.parts = [];
    this.central = [];
    this.offset = 0;
    this.count = 0;
  }

  ZipBuilder.prototype.add = function (name, bytes, date) {
    var nameBytes = new TextEncoder().encode(name);
    var d = date || new Date();
    var time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    var day = ((Math.max(d.getFullYear(), 1980) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    var crc = crc32(bytes);

    var local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // noms en UTF-8
    local.setUint16(8, 0, true);      // sans compression
    local.setUint16(10, time, true);
    local.setUint16(12, day, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, bytes.length, true);
    local.setUint32(22, bytes.length, true);
    local.setUint16(26, nameBytes.length, true);
    local.setUint16(28, 0, true);

    var cen = new DataView(new ArrayBuffer(46));
    cen.setUint32(0, 0x02014b50, true);
    cen.setUint16(4, 20, true);
    cen.setUint16(6, 20, true);
    cen.setUint16(8, 0x0800, true);
    cen.setUint16(10, 0, true);
    cen.setUint16(12, time, true);
    cen.setUint16(14, day, true);
    cen.setUint32(16, crc, true);
    cen.setUint32(20, bytes.length, true);
    cen.setUint32(24, bytes.length, true);
    cen.setUint16(28, nameBytes.length, true);
    cen.setUint32(42, this.offset, true);

    this.parts.push(new Uint8Array(local.buffer), nameBytes, bytes);
    this.central.push(new Uint8Array(cen.buffer), nameBytes);
    this.offset += 30 + nameBytes.length + bytes.length;
    this.count++;
  };

  ZipBuilder.prototype.finish = function () {
    var size = 0;
    this.central.forEach(function (p) { size += p.length; });
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, this.count, true);
    end.setUint16(10, this.count, true);
    end.setUint32(12, size, true);
    end.setUint32(16, this.offset, true);
    return this.parts.concat(this.central, [new Uint8Array(end.buffer)]);
  };

  var api = {
    sanitize: sanitize, buildFileName: buildFileName, zipName: zipName,
    base64ToBytes: base64ToBytes, crc32: crc32, ZipBuilder: ZipBuilder
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.QMessCore = api;
})(typeof self !== "undefined" ? self : this);
