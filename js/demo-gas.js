/* Mode demo rihlana — backend Apps Script berjalan di peramban.
   Data contoh tersimpan di localStorage perangkat ini saja. */
(function () {
  var GAS = {};
  GAS.console = window.console;
/* Emulator Google Apps Script — cukup untuk menjalankan backend .gs di peramban/Node.
   Data disimpan di memori, bisa diserialkan ke localStorage. */
(function (root) {
  'use strict';
  var DBX = { ss: {}, prop: { script: {}, user: {}, doc: {} }, cache: {}, seq: 0 };
  function uid(p) { DBX.seq++; return (p || 'id') + '-' + Date.now().toString(36) + '-' + DBX.seq; }
  function colToNum(a) { var n = 0; for (var i = 0; i < a.length; i++) n = n * 26 + (a.charCodeAt(i) - 64); return n; }
  function parseA1(a1) {
    var m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(String(a1).toUpperCase().replace(/\$/g, ''));
    if (!m) return null;
    var c1 = colToNum(m[1]), r1 = +m[2];
    var c2 = m[3] ? colToNum(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
    return { row: r1, col: c1, nr: r2 - r1 + 1, nc: c2 - c1 + 1 };
  }
  function grow(sh, rows, cols) {
    while (sh._v.length < rows) sh._v.push([]);
    for (var i = 0; i < sh._v.length; i++) while (sh._v[i].length < cols) sh._v[i].push('');
  }

  // Pembungkus: metode yang tidak dikenal menjadi no-op berantai, agar panggilan
  // format/tata letak apa pun tidak menghentikan backend.
  var LEWAT = { then: 1, inspect: 1, toJSON: 1, constructor: 1, length: 1, name: 1 };
  function bungkus(obj) {
    if (typeof Proxy === 'undefined' || !obj || obj.__w) return obj;
    var pr = new Proxy(obj, {
      get: function (t, k) {
        if (typeof k === 'symbol' || LEWAT[k]) return t[k];
        if (k === '__w') return true;
        if (k in t) return t[k];
        if (/^(get|is|has)[A-Z]/.test(k)) return function () { return null; };
        return function () { return pr; };
      }
    });
    return pr;
  }

  function Range(sh, row, col, nr, nc) {
    this._s = sh; this._r = row; this._c = col; this._nr = nr || 1; this._nc = nc || 1;
  }
  Range.prototype = {
    getRow: function () { return this._r; }, getColumn: function () { return this._c; },
    getNumRows: function () { return this._nr; }, getNumColumns: function () { return this._nc; },
    getLastRow: function () { return this._r + this._nr - 1; },
    getLastColumn: function () { return this._c + this._nc - 1; },
    getA1Notation: function () { return 'R' + this._r + 'C' + this._c; },
    getValues: function () {
      grow(this._s, this._r + this._nr - 1, this._c + this._nc - 1);
      var out = [];
      for (var i = 0; i < this._nr; i++) {
        var row = [];
        for (var j = 0; j < this._nc; j++) { var v = this._s._v[this._r - 1 + i][this._c - 1 + j]; row.push(v === undefined ? '' : v); }
        out.push(row);
      }
      return out;
    },
    getValue: function () { return this.getValues()[0][0]; },
    getDisplayValues: function () { return this.getValues().map(function (r) { return r.map(function (v) { return v === null || v === undefined ? '' : String(v); }); }); },
    getDisplayValue: function () { return String(this.getValue() == null ? '' : this.getValue()); },
    setValues: function (vals) {
      grow(this._s, this._r + vals.length - 1, this._c + (vals[0] ? vals[0].length : 1) - 1);
      for (var i = 0; i < vals.length; i++) for (var j = 0; j < vals[i].length; j++) this._s._v[this._r - 1 + i][this._c - 1 + j] = vals[i][j];
      return this;
    },
    setValue: function (v) { return this.setValues([[v]]); },
    clearContent: function () {
      grow(this._s, this._r + this._nr - 1, this._c + this._nc - 1);
      for (var i = 0; i < this._nr; i++) for (var j = 0; j < this._nc; j++) this._s._v[this._r - 1 + i][this._c - 1 + j] = '';
      return this;
    },
    clear: function () { return this.clearContent(); },
    getNumberFormats: function () { var o = []; for (var i = 0; i < this._nr; i++) { var r = []; for (var j = 0; j < this._nc; j++) r.push(''); o.push(r); } return o; },
    getNumberFormat: function () { return ''; },
    offset: function (dr, dc, nr, nc) { return bungkus(new Range(this._s, this._r + dr, this._c + dc, nr || this._nr, nc || this._nc)); }
  };
  ['setNumberFormat','setNumberFormats','setBackground','setBackgrounds','setFontWeight','setFontColor','setFontColors','setFontSize','setFontFamily','setHorizontalAlignment','setVerticalAlignment','setWrap','setBorder','setDataValidation','setDataValidations','clearDataValidations','setNote','setNotes','merge','breakApart','sort','setFontStyle','setFontLine','clearFormat','setBackgroundRGB','setTextDirection','setShowHyperlink']
    .forEach(function (m) { Range.prototype[m] = function () { return this; }; });
  Range.prototype.protect = function () { return { setDescription: function () { return this; }, removeEditors: function () { return this; }, addEditors: function () { return this; }, setWarningOnly: function () { return this; }, getEditors: function(){return [];}, canDomainEdit: function(){return false;} }; };
  Range.prototype.createDeveloperMetadataFinder = function () { return { find: function () { return []; } }; };

  function Sheet(ss, name) { this._ss = ss; this._n = name; this._v = []; this._frozen = 0; }
  Sheet.prototype = {
    getName: function () { return this._n; },
    setName: function (n) { delete this._ss._sheets[this._n]; this._n = n; this._ss._sheets[n] = this; return this; },
    getParent: function () { return this._ss; },
    getSheetId: function () { return Math.abs(this._n.split('').reduce(function (a, c) { return a * 31 + c.charCodeAt(0) | 0; }, 7)); },
    getIndex: function () { return this._ss._order.indexOf(this._n) + 1; },
    getLastRow: function () { for (var i = this._v.length - 1; i >= 0; i--) { if (this._v[i].some(function (c) { return c !== '' && c !== null && c !== undefined; })) return i + 1; } return 0; },
    getLastColumn: function () { var m = 0; for (var i = 0; i < this._v.length; i++) for (var j = this._v[i].length - 1; j >= 0; j--) { if (this._v[i][j] !== '' && this._v[i][j] != null) { if (j + 1 > m) m = j + 1; break; } } return m; },
    getMaxRows: function () { return Math.max(this._v.length, 1000); },
    getMaxColumns: function () { return Math.max(this.getLastColumn(), 26); },
    getRange: function (a, b, c, d) {
      if (typeof a === 'string') { var p = parseA1(a.indexOf('!') >= 0 ? a.split('!')[1] : a); return bungkus(new Range(this, p.row, p.col, p.nr, p.nc)); }
      return bungkus(new Range(this, a, b, c === undefined ? 1 : c, d === undefined ? 1 : d));
    },
    getDataRange: function () { return bungkus(new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1))); },
    getRangeList: function (a1s) { var me = this; var rs = (a1s || []).map(function (a) { return me.getRange(a); });
      return bungkus({ getRanges: function () { return rs; }, setNumberFormat: function(){return this;}, clearContent: function(){ rs.forEach(function(r){r.clearContent();}); return this; } }); },
    getSheetValues: function (r, c, nr, nc) { return this.getRange(r, c, nr, nc).getValues(); },
    appendRow: function (arr) { var r = this.getLastRow() + 1; this.getRange(r, 1, 1, arr.length).setValues([arr]); return this; },
    insertRowsAfter: function (r, n) { for (var i = 0; i < (n || 1); i++) this._v.splice(r, 0, []); return this; },
    insertRowsBefore: function (r, n) { for (var i = 0; i < (n || 1); i++) this._v.splice(r - 1, 0, []); return this; },
    insertRowAfter: function (r) { return this.insertRowsAfter(r, 1); },
    deleteRow: function (r) { this._v.splice(r - 1, 1); return this; },
    deleteRows: function (r, n) { this._v.splice(r - 1, n || 1); return this; },
    deleteColumn: function () { return this; },
    clear: function () { this._v = []; return this; },
    clearContents: function () { this._v = []; return this; },
    getFilter: function () { return null; },
    sort: function () { return this; },
    copyTo: function (ss) { var s = ss.insertSheet(this._n + ' Copy'); s._v = JSON.parse(JSON.stringify(this._v)); return s; }
  };
  ['setFrozenRows','setFrozenColumns','autoResizeColumn','autoResizeColumns','setColumnWidth','setColumnWidths','setRowHeight','hideSheet','showSheet','hideColumns','showColumns','setTabColor','activate','setConditionalFormatRules','clearConditionalFormatRules','setHiddenGridlines']
    .forEach(function (m) { Sheet.prototype[m] = function () { return this; }; });
  Sheet.prototype.protect = function () { return { setDescription: function () { return this; }, removeEditors: function () { return this; }, addEditors: function () { return this; }, setWarningOnly: function () { return this; }, setUnprotectedRanges: function () { return this; }, getEditors: function(){return [];}, remove: function(){}, canDomainEdit: function(){return false;} }; };
  Sheet.prototype.getProtections = function () { return []; };
  Sheet.prototype.getConditionalFormatRules = function () { return []; };

  function Spreadsheet(id, name) { this._id = id; this._name = name; this._sheets = {}; this._order = []; }
  Spreadsheet.prototype = {
    getId: function () { return this._id; }, getName: function () { return this._name; },
    setName: function (n) { this._name = n; return this; },
    getUrl: function () { return 'https://docs.google.com/spreadsheets/d/' + this._id + '/edit'; },
    getSheetByName: function (n) { return this._sheets[n] || null; },
    getSheets: function () { var me = this; return this._order.map(function (n) { return me._sheets[n]; }); },
    insertSheet: function (n) { n = n || ('Sheet' + (this._order.length + 1)); if (this._sheets[n]) return this._sheets[n]; var s = bungkus(new Sheet(this, n)); this._sheets[n] = s; this._order.push(n); return s; },
    deleteSheet: function (s) { var n = s.getName ? s.getName() : s; delete this._sheets[n]; var i = this._order.indexOf(n); if (i >= 0) this._order.splice(i, 1); return this; },
    getActiveSheet: function () { return this.getSheets()[0] || this.insertSheet('Sheet1'); },
    setActiveSheet: function (s) { return s; },
    getSpreadsheetTimeZone: function () { return 'Asia/Jakarta'; },
    setSpreadsheetTimeZone: function () { return this; },
    addEditor: function () { return this; }, addViewer: function () { return this; },
    removeEditor: function () { return this; }, getEditors: function () { return []; },
    getRangeByName: function () { return null; }, setNamedRange: function () { return this; },
    toast: function () {}, rename: function (n) { this._name = n; return this; }
  };

  var SpreadsheetApp = {
    create: function (name) { var id = uid('ss'); var ss = bungkus(new Spreadsheet(id, name)); ss.insertSheet('Sheet1'); DBX.ss[id] = ss; return ss; },
    openById: function (id) { if (!DBX.ss[id]) throw new Error('Tidak ditemukan spreadsheet: ' + id); return DBX.ss[id]; },
    openByUrl: function (u) { var m = /\/d\/([^/]+)/.exec(u); return SpreadsheetApp.openById(m ? m[1] : u); },
    open: function (f) { return SpreadsheetApp.openById(f.getId ? f.getId() : f); },
    getActive: function () { var k = Object.keys(DBX.ss); return k.length ? DBX.ss[k[0]] : null; },
    getActiveSpreadsheet: function () { return SpreadsheetApp.getActive(); },
    flush: function () {}, newDataValidation: function () { var o = bungkus({ requireValueInList: function () { return o; }, setAllowInvalid: function () { return o; }, requireNumberBetween: function () { return o; }, requireDate: function(){return o;}, setHelpText: function(){return o;}, build: function () { return {}; } }); return o; },
    newConditionalFormatRule: function () { var o = bungkus({ whenTextEqualTo: function(){return o;}, whenFormulaSatisfied: function(){return o;}, setBackground: function(){return o;}, setFontColor: function(){return o;}, setRanges: function(){return o;}, build: function(){return {};} }); return o; },
    BorderStyle: { SOLID: 'SOLID' }, ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' }
  };

  function propStore(bag) {
    return {
      getProperty: function (k) { return bag[k] === undefined ? null : bag[k]; },
      setProperty: function (k, v) { bag[k] = String(v); return this; },
      deleteProperty: function (k) { delete bag[k]; return this; },
      getProperties: function () { var o = {}; for (var k in bag) o[k] = bag[k]; return o; },
      setProperties: function (o) { for (var k in o) bag[k] = String(o[k]); return this; },
      getKeys: function () { return Object.keys(bag); },
      deleteAllProperties: function () { for (var k in bag) delete bag[k]; return this; }
    };
  }
  var PropertiesService = {
    getScriptProperties: function () { return propStore(DBX.prop.script); },
    getUserProperties: function () { return propStore(DBX.prop.user); },
    getDocumentProperties: function () { return propStore(DBX.prop.doc); }
  };
  function cacheStore() {
    return {
      get: function (k) { var e = DBX.cache[k]; if (!e) return null; if (e.exp < Date.now()) { delete DBX.cache[k]; return null; } return e.v; },
      put: function (k, v, s) { DBX.cache[k] = { v: String(v), exp: Date.now() + (s || 600) * 1000 }; },
      remove: function (k) { delete DBX.cache[k]; },
      getAll: function (ks) { var o = {}; (ks || []).forEach(function (k) { var v = this.get(k); if (v !== null) o[k] = v; }, this); return o; },
      putAll: function (o, s) { for (var k in o) this.put(k, o[k], s); },
      removeAll: function (ks) { (ks || []).forEach(function (k) { delete DBX.cache[k]; }); }
    };
  }
  var CacheService = { getScriptCache: cacheStore, getUserCache: cacheStore, getDocumentCache: cacheStore };
  function lock() { return { tryLock: function () { return true; }, waitLock: function () { return true; }, releaseLock: function () {}, hasLock: function () { return true; } }; }
  var LockService = { getScriptLock: lock, getUserLock: lock, getDocumentLock: lock };

  function pad(n, w) { n = String(n); while (n.length < (w || 2)) n = '0' + n; return n; }
  var Utilities = {
    getUuid: function () { return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) { var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 0x3 | 0x8)).toString(16); }); },
    sleep: function () {},
    formatDate: function (d, tz, fmt) {
      d = d instanceof Date ? d : new Date(d);
      var map = { yyyy: d.getFullYear(), yy: pad(d.getFullYear() % 100), MM: pad(d.getMonth() + 1), dd: pad(d.getDate()), HH: pad(d.getHours()), mm: pad(d.getMinutes()), ss: pad(d.getSeconds()) };
      return String(fmt).replace(/yyyy|yy|MM|dd|HH|mm|ss/g, function (k) { return map[k]; });
    },
    formatString: function (f) { var a = Array.prototype.slice.call(arguments, 1), i = 0; return String(f).replace(/%[sd]/g, function () { return a[i++]; }); },
    base64Encode: function (s) { var b = typeof s === 'string' ? _utf8(s) : s; return _b64(b); },
    base64EncodeWebSafe: function (s) { return Utilities.base64Encode(s).replace(/\+/g, '-').replace(/\//g, '_'); },
    base64Decode: function (s) { return _unb64(String(s).replace(/-/g, '+').replace(/_/g, '/')); },
    base64DecodeWebSafe: function (s) { return Utilities.base64Decode(s); },
    newBlob: function (data, type, name) { return bungkus({ getBytes: function () { return typeof data === 'string' ? _utf8(data) : data; }, getDataAsString: function () { return typeof data === 'string' ? data : _str(data); }, setName: function () { return this; }, getName: function () { return name || 'blob'; }, getContentType: function () { return type || 'application/octet-stream'; }, copyBlob: function(){return this;}, setContentType: function(){return this;} }); },
    computeDigest: function (alg, val) { return _sha(typeof val === 'string' ? _utf8(val) : val); },
    computeHmacSha256Signature: function (val, key) { return _sha(_utf8(String(val) + '|' + String(key))); },
    computeHmacSignature: function (alg, val, key) { return Utilities.computeHmacSha256Signature(val, key); },
    DigestAlgorithm: { SHA_256: 'SHA_256', MD5: 'MD5', SHA_1: 'SHA_1' },
    MacAlgorithm: { HMAC_SHA_256: 'HMAC_SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    zip: function (blobs, name) { return Utilities.newBlob('zip', 'application/zip', name || 'arsip.zip'); },
    unzip: function () { return []; },
    parseCsv: function (s) { return String(s).split(/\r?\n/).map(function (l) { return l.split(','); }); },
    gzip: function (b) { return b; }, ungzip: function (b) { return b; }
  };
  function _utf8(s) { var o = [], i, c; for (i = 0; i < s.length; i++) { c = s.charCodeAt(i); if (c < 128) o.push(c); else if (c < 2048) { o.push(192 | c >> 6, 128 | c & 63); } else { o.push(224 | c >> 12, 128 | (c >> 6) & 63, 128 | c & 63); } } return o; }
  function _str(b) { var s = ''; for (var i = 0; i < b.length; i++) s += String.fromCharCode(b[i] & 255); return s; }
  var B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  function _b64(b) { var o = '', i; for (i = 0; i < b.length; i += 3) { var n = (b[i] & 255) << 16 | ((b[i + 1] || 0) & 255) << 8 | ((b[i + 2] || 0) & 255); o += B64[n >> 18 & 63] + B64[n >> 12 & 63] + (i + 1 < b.length ? B64[n >> 6 & 63] : '=') + (i + 2 < b.length ? B64[n & 63] : '='); } return o; }
  function _unb64(s) { s = s.replace(/=+$/, ''); var o = [], n = 0, bits = 0; for (var i = 0; i < s.length; i++) { n = n << 6 | B64.indexOf(s[i]); bits += 6; if (bits >= 8) { bits -= 8; o.push(n >> bits & 255); } } return o; }
  function _sha(bytes) { var h = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a]; for (var i = 0; i < bytes.length; i++) { var k = i & 3; h[k] = (h[k] ^ bytes[i]) >>> 0; h[k] = (Math.imul(h[k], 16777619)) >>> 0; } var out = []; for (var j = 0; j < 4; j++) { out.push(h[j] >>> 24 & 255, h[j] >>> 16 & 255, h[j] >>> 8 & 255, h[j] & 255); } while (out.length < 32) out = out.concat(out.slice(0, Math.min(32 - out.length, out.length))); return out.slice(0, 32).map(function (v) { return v > 127 ? v - 256 : v; }); }

  var Session = {
    getActiveUser: function () { return { getEmail: function () { return 'demo@contoh.id'; } }; },
    getEffectiveUser: function () { return Session.getActiveUser(); },
    getScriptTimeZone: function () { return 'Asia/Jakarta'; },
    getTemporaryActiveUserKey: function () { return 'demo-key'; }
  };
  var ScriptApp = {
    getService: function () { return { getUrl: function () { return 'https://demo.local/exec'; } }; },
    newTrigger: function () { var o = bungkus({ timeBased: function () { return o; }, everyMinutes: function () { return o; }, everyHours: function () { return o; }, everyDays: function () { return o; }, atHour: function () { return o; }, nearMinute: function () { return o; }, onFormSubmit: function(){return o;}, forSpreadsheet: function(){return o;}, create: function () { return { getUniqueId: function () { return 'trg'; } }; } }); return o; },
    getProjectTriggers: function () { return []; },
    deleteTrigger: function () {},
    getScriptId: function () { return 'demo-script'; },
    AuthMode: { FULL: 'FULL', LIMITED: 'LIMITED', NONE: 'NONE' },
    WeekDay: { SUNDAY:'SUNDAY', MONDAY:'MONDAY', TUESDAY:'TUESDAY', WEDNESDAY:'WEDNESDAY', THURSDAY:'THURSDAY', FRIDAY:'FRIDAY', SATURDAY:'SATURDAY' },
    EventType: { CLOCK: 'CLOCK', ON_EDIT: 'ON_EDIT' }, TriggerSource: { CLOCK: 'CLOCK' }
  };
  function textOut(s) { var o = bungkus({ _t: s, setMimeType: function () { return o; }, getContent: function () { return o._t; }, append: function (x) { o._t += x; return o; }, downloadAsFile: function(){return o;} }); return o; }
  var ContentService = { createTextOutput: function (s) { return textOut(s || ''); }, MimeType: { JSON: 'JSON', TEXT: 'TEXT', JAVASCRIPT: 'JAVASCRIPT' } };
  function htmlOut(s) { var o = bungkus({ _h: s, setTitle: function () { return o; }, setXFrameOptionsMode: function () { return o; }, getContent: function () { return o._h; }, addMetaTag: function(){return o;}, setWidth: function(){return o;}, setHeight: function(){return o;}, evaluate: function(){return o;} }); return o; }
  var HtmlService = {
    createHtmlOutput: htmlOut, createTemplateFromFile: function () { return { evaluate: function () { return htmlOut(''); } }; },
    createHtmlOutputFromFile: function () { return htmlOut(''); },
    XFrameOptionsMode: { ALLOWALL: 'ALLOWALL', DEFAULT: 'DEFAULT' }
  };
  function makeFile(name, type) {
    var f = bungkus({
      getId: function () { return uid('file'); }, getName: function () { return name; }, setName: function (n) { name = n; return f; },
      getUrl: function () { return 'https://drive.google.com/file/d/' + f.getId() + '/view'; },
      getDownloadUrl: function () { return f.getUrl(); }, getMimeType: function () { return type || 'application/pdf'; },
      getBlob: function () { return Utilities.newBlob('', type, name); }, setSharing: function () { return f; },
      setTrashed: function () { return f; }, getSize: function () { return 1024; }, getDateCreated: function () { return new Date(); },
      makeCopy: function () { return makeFile(name, type); }, moveTo: function () { return f; }, setDescription: function(){return f;}, getLastUpdated: function(){return new Date();}, setContent: function(){return f;}, getAs: function(){return Utilities.newBlob('', type, name);}, getSharingAccess: function(){return 'PRIVATE';}, getSharingPermission: function(){return 'VIEW';}, removeViewer: function(){return f;}, addEditor: function(){return f;}, isTrashed: function(){return false;}, getThumbnail: function(){return null;}, getParents: function () { return iter([]); }, addViewer: function(){return f;}, getOwner: function(){return {getEmail:function(){return 'demo@contoh.id';}};}
    });
    return f;
  }
  function iter(a) { var i = 0; return { hasNext: function () { return i < a.length; }, next: function () { return a[i++]; } }; }
  function makeFolder(name) {
    var fo = bungkus({
      getId: function () { return uid('folder'); }, getName: function () { return name; }, getUrl: function () { return 'https://drive.google.com/drive/folders/x'; },
      createFolder: function (n) { return makeFolder(n); }, getFoldersByName: function () { return iter([]); },
      getFilesByName: function () { return iter([]); }, createFile: function (a, b, c) { return makeFile(typeof a === 'string' ? a : (a.getName ? a.getName() : 'berkas'), c); },
      setSharing: function () { return fo; }, getFiles: function () { return iter([]); }, getFolders: function () { return iter([]); }, addViewer: function(){return fo;}, setTrashed: function(){return fo;}, moveTo: function(){return fo;}, getParents: function(){return iter([]);}, addEditor: function(){return fo;}, createShortcut: function(){return makeFile('pintasan');}, getDateCreated: function(){return new Date();}, searchFiles: function(){return iter([]);}, searchFolders: function(){return iter([]);}
    });
    return fo;
  }
  var DriveApp = {
    createFolder: function (n) { return makeFolder(n); },
    getFolderById: function () { return makeFolder('Demo'); },
    getFoldersByName: function () { return iter([]); },
    getFileById: function () { return makeFile('berkas.pdf'); },
    getFilesByName: function () { return iter([]); },
    getRootFolder: function () { return makeFolder('My Drive'); },
    createFile: function (a, b, c) { return makeFile(typeof a === 'string' ? a : 'berkas', c); },
    Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', PRIVATE: 'PRIVATE', DOMAIN_WITH_LINK: 'DOMAIN_WITH_LINK' },
    Permission: { VIEW: 'VIEW', NONE: 'NONE', EDIT: 'EDIT' }
  };
  function kalEvent(j) { return bungkus({ getId: function(){return uid('evt');}, getTitle: function(){return j||'Acara';},
    setTitle: function(){return this;}, setDescription: function(){return this;}, setLocation: function(){return this;},
    deleteEvent: function(){}, getStartTime: function(){return new Date();}, getEndTime: function(){return new Date();},
    addGuest: function(){return this;}, setTag: function(){return this;}, getTag: function(){return '';} }); }
  var CalendarApp = {
    createCalendar: function (n) { return kalendar(n); },
    getCalendarById: function () { return kalendar('Demo'); },
    getCalendarsByName: function () { return []; },
    getDefaultCalendar: function () { return kalendar('Default'); },
    getAllCalendars: function () { return []; },
    Color: { BLUE: 'BLUE', GREEN: 'GREEN', ORANGE: 'ORANGE', RED: 'RED', YELLOW: 'YELLOW' },
    EventColor: { PALE_BLUE: '1', PALE_GREEN: '2' },
    Weekday: { SUNDAY:'SUNDAY', MONDAY:'MONDAY', TUESDAY:'TUESDAY', WEDNESDAY:'WEDNESDAY', THURSDAY:'THURSDAY', FRIDAY:'FRIDAY', SATURDAY:'SATURDAY' },
    Visibility: { DEFAULT: 'DEFAULT', PRIVATE: 'PRIVATE' },
    GuestStatus: { YES: 'YES', NO: 'NO' }
  };
  function kalendar(n) { var id = uid('cal'); return bungkus({
    getId: function(){return id;}, getName: function(){return n||'Kalender Demo';}, setName: function(){return this;},
    createEvent: function(j){return kalEvent(j);}, createAllDayEvent: function(j){return kalEvent(j);},
    getEvents: function(){return [];}, getEventsForDay: function(){return [];}, getEventById: function(){return null;},
    setTimeZone: function(){return this;}, getTimeZone: function(){return 'Asia/Jakarta';},
    setColor: function(){return this;}, setSelected: function(){return this;}, deleteCalendar: function(){},
    setDescription: function(){return this;}, isOwnedByMe: function(){return true;} }); }
  var MailApp = { sendEmail: function () {}, getRemainingDailyQuota: function () { return 100; } };
  var GmailApp = { sendEmail: function () {}, search: function () { return []; } };
  var UrlFetchApp = {
    fetch: function () { return { getResponseCode: function () { return 200; }, getContentText: function () { return '{"status":true,"detail":"mode demo"}'; }, getBlob: function () { return Utilities.newBlob('', 'text/plain', 'x'); }, getAllHeaders: function(){return {};} }; },
    fetchAll: function (reqs) { return (reqs || []).map(function () { return UrlFetchApp.fetch(); }); }
  };
  function docBody() { var b = { appendParagraph: function () { return b; }, replaceText: function () { return b; }, getText: function () { return ''; }, clear: function(){return b;}, getParagraphs: function(){return [];}, appendTable: function(){return b;}, getTables: function(){return [];}, editAsText: function(){return b;}, getNumChildren: function(){return 0;}, removeChild: function(){return b;}, getChild: function(){return b;} }; return b; }
  var DocumentApp = {
    create: function (n) { return { getId: function () { return uid('doc'); }, getBody: docBody, saveAndClose: function () {}, getName: function () { return n; }, getUrl: function(){return 'https://docs.google.com/document/d/x/edit';}, getHeader: docBody, getFooter: docBody }; },
    openById: function () { return DocumentApp.create('Dokumen'); },
    openByUrl: function () { return DocumentApp.create('Dokumen'); },
    ElementType: { PARAGRAPH: 'PARAGRAPH', TABLE: 'TABLE' }, ParagraphHeading: { HEADING1: 'H1', NORMAL: 'NORMAL' }
  };
  var People = { People: { getBatchGet: function () { return { responses: [] }; }, Connections: { list: function () { return { connections: [] }; } } } };
  var Logger = { log: function () {}, clear: function () {}, getLog: function () { return ''; } };

  var api = { SpreadsheetApp: SpreadsheetApp, PropertiesService: PropertiesService, CacheService: CacheService,
    LockService: LockService, Utilities: Utilities, Session: Session, ScriptApp: ScriptApp, ContentService: ContentService,
    HtmlService: HtmlService, DriveApp: DriveApp, MailApp: MailApp, GmailApp: GmailApp, UrlFetchApp: UrlFetchApp,
    DocumentApp: DocumentApp, CalendarApp: CalendarApp, People: People, Logger: Logger, console: root.console, __DBX: DBX };
  for (var k in api) if (!(k in root) || k === 'console') root[k] = api[k];
  root.__GAS_DUMP = function () { var o = { ss: {}, prop: DBX.prop }; for (var id in DBX.ss) { var ss = DBX.ss[id]; o.ss[id] = { name: ss._name, order: ss._order, sheets: {} }; ss._order.forEach(function (n) { o.ss[id].sheets[n] = ss._sheets[n]._v; }); } return JSON.stringify(o); };
  root.__GAS_LOAD = function (json) { var o = JSON.parse(json); DBX.prop = o.prop || DBX.prop; DBX.ss = {}; for (var id in o.ss) { var d = o.ss[id]; var ss = bungkus(new Spreadsheet(id, d.name)); d.order.forEach(function (n) { var s = bungkus(new Sheet(ss, n)); s._v = d.sheets[n] || []; ss._sheets[n] = s; ss._order.push(n); }); DBX.ss[id] = ss; } };
})(GAS);

  with (GAS) {
/* ===== 00_Konfig.gs ===== */
/* =====================================================================
 * Rihlana Ecosystem Movement — Backend REST API (Google Apps Script)
 * 00_Konfig.gs : versi, skema database, daftar pilihan bawaan
 * ---------------------------------------------------------------------
 * Semua ID (spreadsheet, folder) & rahasia ada di Script Properties.
 * Jangan menulis token/sandi di berkas ini.
 * ===================================================================== */
const APP_VERSI = '2.3.1';
const APP_NAMA = 'Rihlana Ecosystem Movement';
const TZ = 'Asia/Jakarta';
const SESI_JAM = 12;

/* Skema: nama sheet → daftar kolom (urutan saat sheet dibuat).
 * Kolom dibaca berdasarkan NAMA judul, bukan posisi (aman bila ada kolom baru). */
const SKEMA = {
  Profil: ['id', 'nama', 'namaAyah', 'jk', 'nik', 'tempatLahir', 'tglLahir', 'alamat', 'kabupaten', 'provinsi', 'hp', 'email',
    'kewarganegaraan', 'statusNikah', 'pendidikan', 'pekerjaan', 'paspor', 'pasporKota', 'pasporTerbit', 'pasporHabis', 'bpjs',
    'fotoId', 'fotoKecilId', 'fotoSumber', 'label', 'anggotaMajelis', 'agen', 'pj', 'diajakOleh', 'catatan', 'berkasAda',
    'statusData', 'skor', 'kontakId', 'kontakFoto', 'folderId', 'arsip', 'gabungKe', 'dibuat', 'dibuatOleh', 'diubah', 'diubahOleh', 'versi',
    'berkasTanda', 'optOut'],
  Hubungan: ['id', 'profilId', 'jenis', 'terkaitId', 'keterangan', 'dibuat', 'oleh', 'diubah'],
  Grup: ['id', 'tahun', 'tanggal', 'tanggalPulang', 'nama', 'jenisPaket', 'maskapai', 'penerbangan', 'hotel', 'pic', 'linkOneDrive',
    'folderId', 'berkasAda', 'catatan', 'arsip', 'dibuat', 'diubah', 'diubahOleh', 'versi',
    'hotelMakkah', 'hotelMadinah', 'tourLeader', 'muthawwif', 'berkasTanda', 'penerbanganTabel', 'hotelTabel'],
  Peserta: ['id', 'grupId', 'profilId', 'peran', 'paket', 'kamar', 'hubungan', 'visaNo', 'visaTgl', 'siskopatuh', 'polis', 'icv',
    'diajakOleh', 'hadir', 'bagasi', 'kabin', 'keterangan', 'imporId', 'dibuat', 'diubah'],
  Berkas: ['id', 'pemilik', 'pemilikId', 'jenis', 'nama', 'fileId', 'mime', 'ukuran', 'versi', 'aktif', 'keterangan', 'dibuat', 'oleh', 'diubah'],
  Impor: ['id', 'berkas', 'sheet', 'grupId', 'petaKolom', 'ringkasan', 'status', 'dibuat', 'oleh', 'dibatalkan', 'diubah'],
  ImporJejak: ['imporId', 'aksi', 'tabel', 'refId', 'lama', 'waktu'],
  PerluDicek: ['id', 'profilId', 'grupId', 'prioritas', 'kategori', 'masalah', 'nilai', 'data', 'status', 'imporId', 'dibuat',
    'selesaiOleh', 'selesaiPada', 'diubah'],
  Log: ['waktu', 'user', 'peran', 'aksi', 'entitas', 'entitasId', 'ringkasan', 'lama', 'baru'],
  Pengaturan: ['kunci', 'nilai', 'keterangan', 'diubah'],
  Pengguna: ['username', 'nama', 'peran', 'profilId', 'hash', 'salt', 'aktif', 'wajibGanti', 'terakhirMasuk', 'dibuat', 'diubah'],
  Hapus: ['tabel', 'id', 'waktu'],
  TugasSelesai: ['kunci', 'user', 'waktu', 'diubah'],
  AntrianNotif: ['id', 'kanal', 'tujuan', 'nama', 'pesan', 'refId', 'status', 'percobaan', 'respon', 'dibuat', 'dikirim', 'oleh', 'jadwal'],
  /* Rilis 4–6: keanggotaan, layanan, majelis, poin, portal */
  Anggota: ['kodeIti', 'profilId', 'jenis', 'status', 'rekeningBsi', 'tanggalAktif', 'dibuat', 'diubah',
    'pengajuanId', 'oleh', 'catatan', 'riwayat', 'kode', 'kodeLama', 'kodeQr', 'nomorLama'],
  Pengajuan: ['id', 'profilId', 'jenis', 'dataPemohon', 'buktiBayarId', 'status', 'verifikator', 'catatan', 'dibuat', 'diubah',
    'sumber', 'oleh', 'nominal', 'diverifikasiPada', 'kodeIti'],
  Setoran: ['id', 'profilId', 'jenis', 'tanggal', 'nominal', 'buktiId', 'status', 'dibuat', 'oleh', 'diubah',
    'keterangan', 'imporId', 'alasanBatal'],
  FollowUp: ['id', 'profilId', 'tanggal', 'cara', 'status', 'alasan', 'catatan', 'jadwalBerikutnya', 'oleh', 'diubah', 'dibuat', 'prospekId'],
  /* database mentah / cold prospek: calon yang belum menjadi jamaah */
  Prospek: ['id', 'nama', 'hp', 'kota', 'sumber', 'minat', 'catatan', 'status', 'oleh', 'profilId', 'arsip',
    'dibuat', 'dibuatOleh', 'diubah', 'imporId'],
  Agenda: ['id', 'jenis', 'nama', 'waktu', 'lat', 'lng', 'radius', 'jamBuka', 'jamTutup', 'diubah',
    'tanggal', 'lokasi', 'kunci', 'catatan', 'status', 'dibuat', 'oleh', 'seri'],
  Kehadiran: ['id', 'agendaId', 'profilId', 'waktu', 'cara', 'jarak', 'fotoId', 'status', 'diubah',
    'hp', 'dataTamu', 'akurasi', 'oleh', 'catatan', 'sumber', 'pengajak'],
  Poin: ['id', 'profilId', 'sumber', 'jumlah', 'status', 'tanggal', 'refId', 'diubah', 'keterangan', 'aktifPada', 'oleh'],
  AkunPortal: ['profilId', 'hp', 'hash', 'salt', 'aktif', 'wajibGanti', 'terakhirMasuk', 'dibuat', 'oleh', 'diubah'],
  /* v2.3.0: magic link & kartu NFC, tugas poin, pustaka materi, klaim poin, aktivitas anggota */
  TautanPortal: ['profilId', 'versi', 'sidik', 'status', 'kartu', 'kartuPada', 'terakhirDipakai', 'dibuat', 'oleh', 'diubah'],
  Tugas: ['id', 'judul', 'jenis', 'deskripsi', 'poin', 'mulai', 'selesai', 'kuota', 'batasAnggota', 'kategori', 'bukti', 'tautan',
    'otomatis', 'status', 'urutan', 'dibuat', 'oleh', 'diubah'],
  TugasKirim: ['id', 'tugasId', 'profilId', 'data', 'fotoId', 'poin', 'status', 'alasan', 'verifikator', 'diverifikasiPada', 'dibuat', 'diubah'],
  Materi: ['id', 'judul', 'jenis', 'kategori', 'caption', 'fileId', 'tautan', 'mime', 'ukuran', 'akses', 'terbit', 'berakhir', 'sematkan',
    'status', 'dibuat', 'oleh', 'diubah'],
  Hadiah: ['id', 'nama', 'jenis', 'deskripsi', 'syarat', 'poin', 'nilaiRp', 'stok', 'kategori', 'batasAnggota', 'mulai', 'selesai', 'gambarId',
    'otomatis', 'masaVoucher', 'status', 'urutan', 'dibuat', 'oleh', 'diubah'],
  Klaim: ['id', 'profilId', 'hadiahId', 'namaHadiah', 'jenis', 'poin', 'nilaiRp', 'status', 'cara', 'alamat', 'resi', 'voucher', 'voucherSampai',
    'dipakaiPada', 'dipakaiGrup', 'buktiId', 'catatan', 'alasan', 'riwayat', 'dibuat', 'oleh', 'diubah'],
  Aktivitas: ['id', 'waktu', 'profilId', 'jenis', 'ket', 'perangkat'],
  /* v2.3.0: monitoring (ringkasan per aksi per hari & galat terbaru) */
  Kinerja: ['kunci', 'tanggal', 'aksi', 'jumlah', 'totalMs', 'maksMs', 'galat', 'lambat', 'diubah'],
  GalatSistem: ['waktu', 'aksi', 'kode', 'pesan', 'peran', 'versi'],
  /* Doc engine (dokumen ber-QR) */
  DE_Template: ['id', 'kode', 'nama', 'engine', 'fileId', 'bidang', 'versi', 'aktif', 'diperbarui'],
  DE_Dokumen: ['id', 'templateId', 'versi', 'nomor', 'status', 'profilId', 'grupId', 'samarkan', 'kunciData', 'kodeVerifikasi',
    'hashPdf', 'fileId', 'dibuat', 'oleh', 'diubah'],
  DE_Nomor: ['kode', 'tahun', 'urut']
};

/* kolom angka (disimpan sebagai teks agar tidak diubah Sheets, dibaca kembali sebagai angka) */
const KOLOM_ANGKA = { diubah: 1, versi: 1, skor: 1, ukuran: 1, prioritas: 1, urut: 1, nominal: 1, jumlah: 1, jarak: 1, radius: 1, akurasi: 1,
  poin: 1, kuota: 1, batasAnggota: 1, urutan: 1, nilaiRp: 1, masaVoucher: 1, totalMs: 1, maksMs: 1, galat: 1, lambat: 1 };

/* tabel yang disalin ke perangkat staf (sinkron delta) */
const TABEL_SYNC = ['Profil', 'Grup', 'Peserta', 'Hubungan', 'PerluDicek', 'Pengguna', 'Pengaturan', 'TugasSelesai', 'Impor',
  'Anggota', 'Pengajuan', 'Setoran', 'FollowUp', 'Agenda', 'Kehadiran', 'Poin', 'AkunPortal', 'Prospek',
  'TautanPortal', 'Tugas', 'TugasKirim', 'Materi', 'Hadiah', 'Klaim'];
/* kolom yang TIDAK pernah dikirim ke perangkat */
const KOLOM_RAHASIA = { Pengguna: { hash: 1, salt: 1 }, AkunPortal: { hash: 1, salt: 1 }, TautanPortal: { sidik: 1 } };

const PERAN = { OP: 'OPERATIONAL', RM: 'RM', DIR: 'DIREKTUR', AGT: 'ANGGOTA', PAN: 'PANITIA' };
const SESI_ANGGOTA_JAM = 24 * 7; /* sesi Portal Anggota: 7 hari */
const SEMUA_PERAN = ['OPERATIONAL', 'RM', 'DIREKTUR'];
const PERAN_AKUN = SEMUA_PERAN.concat('PANITIA'); /* PANITIA hanya bisa membuka Meja Resepsionis */

/* Pengaturan bawaan (sheet Pengaturan). Nilai JSON disimpan sebagai teks. */
const PENGATURAN_BAWAAN = {
  namaAplikasi: ['Rihlana Ecosystem', 'Nama aplikasi di judul dan halaman masuk'],
  batasPasporBulan: ['6', 'Peringatan bila paspor habis kurang dari N bulan dari tanggal berangkat'],
  ucapanUltah: ["Assalamu'alaikum warahmatullahi wabarakatuh, {sapaan} {nama}.\n\nSelamat milad yang ke-{usia}. Semoga Allah Subhanahu wa Ta'ala senantiasa melimpahkan kesehatan, keberkahan usia, dan rezeki yang halal, serta dimudahkan langkahnya untuk kembali beribadah ke Tanah Suci.\n\nSalam hangat penuh cinta dari keluarga besar Rihlana.", 'Teks ucapan ulang tahun WhatsApp'],
  sapaanWa: ["Assalamu'alaikum warahmatullahi wabarakatuh, {sapaan} {nama}.\n\n", 'Sapaan pembuka pesan WhatsApp'],
  emailUltahAktif: ['TIDAK', 'Kirim ringkasan ulang tahun harian ke email kantor (YA/TIDAK)'],
  emailKantor: ['', 'Email penerima ringkasan harian'],
  urlAplikasi: ['', 'Alamat App Kantor (GitHub Pages), dipakai untuk tautan verifikasi QR'],
  waAktif: ['TIDAK', 'Kirim otomatis WhatsApp lewat Fonnte (YA/TIDAK)'],
  petaKolom: ['{}', 'Judul kolom Excel yang pernah ditanyakan saat impor'],
  petaSiskopatuh: ['{}', 'Pemetaan kolom template SISKOPATUH'],
  tampilan: ['{}', 'Pengaturan tampilan (warna, huruf, identitas, tata letak)'],
  pilihan: [JSON.stringify({
    statusNikah: ['Belum menikah', 'Menikah', 'Cerai hidup', 'Cerai mati'],
    pendidikan: ['SD/MI', 'SMP/MTs', 'SMA/SMK/MA', 'D1/D2/D3', 'S1/D4', 'S2', 'S3', 'Tidak sekolah'],
    jenisPaket: [], maskapai: [], hotel: [],
    kewarganegaraan: ['Indonesia']
  }), 'Daftar pilihan isian'],
  aset: ['{}', 'ID berkas Drive untuk logo, favicon, latar, font, template'],
  keanggotaan: [JSON.stringify({
    syarat: { nik: false, hp: false, bsi: false }, syaratLain: [],
    biayaTravelpreneur: 0, agenBayar: false, rekeningTujuan: { bank: '', nomor: '', atasNama: '' },
    daftarLuarAktif: true, kartu: { kode: 'QR', catatan: 'Kartu ini milik pemegang yang namanya tercantum. Bila menemukan kartu ini, mohon hubungi Rihlana.' }
  }), 'Aturan keanggotaan, biaya Travelpreneur, dan ID Card'],
  followup: [JSON.stringify({ target: { dihubungi: 40, aktif: 5 }, perUser: {} }), 'Target bulanan Relationship Manager'],
  poin: [JSON.stringify({ hadir: 10, menabung: 1, referal: 50, repeat: 100, tabunganKelipatan: 100000, tabunganDasar: 'SEMUA',
    pengali: { MEMBERSHIP: 1, TRAVELPRENEUR: 1 }, hangus: { aktif: false, bulan: 12, mulai: '' }, periode: [], papan: 'semua' }), 'Nilai poin loyalitas, pengali kategori, poin hangus, dan periode leaderboard'],
  majelis: [JSON.stringify({ radius: 100, lokasi: [], panitia: { sebelum: 1, sesudah: 1, samarHp: true } }), 'Radius bawaan, titik lokasi majelis, dan batas akses Panitia'],
  berkasGrup: ['{}', 'Kartu berkas Grup Keberangkatan: tampil/sembunyi, judul, keterangan, isian yang dihitung wajib'],
  dokumen: ['{}', 'Susunan dokumen: Lembar Profil, Lembar Grup, Laporan Follow Up'],
  beranda: [JSON.stringify({ paspor: 90, kurang: 60 }), 'Tugas di Beranda: tampil mulai berapa hari sebelum berangkat'],
  kartuAnggota: ['{}', 'Template ID Card: posisi nomor dan QR, huruf, ukuran, warna'],
  ultahWa: [JSON.stringify({ aktif: false, jam: 8, penerima: 'SEMUA', label: [], jedaMin: 5, jedaMaks: 20, template: [] }), 'Ucapan ulang tahun otomatis lewat Fonnte'],
  portal: [JSON.stringify({ tautanAktif: true, retensiAktivitas: 12 }), 'Magic link, kartu NFC, dan catatan aktivitas Portal Anggota'],
  klaim: [JSON.stringify({ aktif: true, persetujuan: true, cara: ['AMBIL', 'KIRIM', 'DIGITAL'], batasBulan: 0, notifWa: false, nilaiPoin: 0 }), 'Aturan klaim poin'],
  monitor: [JSON.stringify({ email: true, wa: false, nomorWa: '', galatPerJam: 20, persen: 80 }), 'Ambang dan penerima peringatan Monitoring'],
  hijriah: ['{}', 'Awal bulan Hijriah yang diisi atau diganti admin (selebihnya mengikuti tabel Kemenag di aplikasi)']
};
/* kunci pengaturan yang boleh diubah lewat aplikasi (allowlist) */
const PENGATURAN_BOLEH = ['namaAplikasi', 'batasPasporBulan', 'ucapanUltah', 'sapaanWa', 'emailUltahAktif', 'emailKantor', 'urlAplikasi',
  'waAktif', 'petaKolom', 'petaSiskopatuh', 'tampilan', 'pilihan', 'keanggotaan', 'followup', 'poin', 'majelis', 'berkasGrup', 'dokumen', 'beranda', 'hijriah',
  'kartuAnggota', 'ultahWa', 'portal', 'klaim', 'monitor'];

/* folder Drive (dibuat saat setup, ID di Script Properties FOLDER_*) */
const FOLDER = { ROOT: 'RIHLANA ECOSYSTEM', PROFIL: 'Profil', GRUP: 'Grup', PENGAJUAN: 'Pengajuan', ABSENSI: 'Absensi',
  TAMPILAN: 'Tampilan', BACKUP: 'Backup', DOKUMEN: 'Dokumen', TEMPLATE: 'Template', KECIL: 'Foto Kecil', SETORAN: 'Setoran',
  TUGAS: 'Bukti Tugas', MATERI: 'Pustaka Materi', HADIAH: 'Hadiah', KLAIM: 'Bukti Klaim' };

const BATAS_BERKAS = 10 * 1024 * 1024; /* 10 MB */
const MIME_BOLEH = { 'image/jpeg': 'jpg', 'image/png': 'png', 'application/pdf': 'pdf' };

/* ===== 01_Inti.gs ===== */
/* =====================================================================
 * 01_Inti.gs — pintu masuk REST API (doGet/doPost), dispatcher, galat
 * Format respons: { ok:true, data, ms, v }  |  { ok:false, error:{code,message,fields}, ms, v }
 * Frontend WAJIB mengirim POST dengan Content-Type text/plain (tanpa preflight CORS).
 * ===================================================================== */

/* Daftar aksi. Dibuat saat dipanggil (bukan di tingkat atas) agar urutan berkas .gs tidak berpengaruh.
 * publik  : tanpa sesi      | peran : peran yang boleh
 * tulis   : dijalankan di dalam LockService
 * get     : boleh lewat GET  | gantiOk : boleh saat wajib ganti sandi */
function daftarAksi_() {
  const OP = ['OPERATIONAL'], OPDIR = ['OPERATIONAL', 'DIREKTUR'], SEMUA = SEMUA_PERAN, OPRM = ['OPERATIONAL', 'RM'], AKUN = PERAN_AKUN, OPPAN = ['OPERATIONAL', 'PANITIA'], AGT = ['ANGGOTA'];
  return {
    'sistem.ping': { publik: true, get: true, fn: function () { return { nama: APP_NAMA, versi: APP_VERSI, waktu: Date.now() }; } },
    'publik.tampilan': { publik: true, get: true, fn: publikTampilan_ },
    'publik.font': { publik: true, get: true, fn: publikFont_ },
    'verifikasi.cek': { publik: true, get: true, fn: verifikasiCek_ },
    'auth.masuk': { publik: true, fn: authMasuk_ },
    /* publik: Halaman Absensi, Formulir Travelpreneur, Portal Anggota */
    'absen.info': { publik: true, get: true, fn: absenInfo_ },
    'absen.kirim': { publik: true, skema: true, fn: absenKirim_ },
    'publik.infoDaftar': { publik: true, get: true, fn: publikInfoDaftar_ },
    'publik.daftar': { publik: true, skema: true, fn: publikDaftar_ },
    'publik.status': { publik: true, fn: publikStatus_ },
    'portal.masuk': { publik: true, skema: true, fn: portalMasuk_ },
    'portal.saya': { peran: AGT, gantiOk: true, fn: portalSaya_ },
    'portal.gantiSandi': { peran: AGT, gantiOk: true, tulis: true, fn: portalGantiSandi_ },
    'portal.ajukan': { peran: AGT, fn: portalAjukan_ },
    /* v2.3.0: magic link & kartu NFC, leaderboard, tugas, materi, tukar poin */
    'portal.tautan': { publik: true, skema: true, fn: portalTautan_ },
    'portal.buka': { peran: AGT, fn: portalBuka_ },
    'portal.papan': { peran: AGT, fn: portalPapan_ },
    'portal.aset': { peran: AGT, fn: portalAset_ },
    'portal.catat': { peran: AGT, fn: portalCatat_ },
    'portal.tugas': { peran: AGT, fn: portalTugas_ },
    'portal.tugasKirim': { peran: AGT, fn: portalTugasKirim_ },
    'portal.materi': { peran: AGT, fn: portalMateri_ },
    'portal.hadiah': { peran: AGT, fn: portalHadiah_ },
    'portal.klaim': { peran: AGT, fn: portalKlaim_ },
    'portal.klaimBatal': { peran: AGT, fn: portalKlaimBatal_ },

    'auth.saya': { peran: AKUN, gantiOk: true, fn: authSaya_ },
    'auth.keluar': { peran: AKUN, gantiOk: true, fn: authKeluar_ },
    'auth.gantiSandi': { peran: AKUN, gantiOk: true, tulis: true, fn: authGantiSandi_ },

    'sync.tarik': { peran: SEMUA, fn: syncTarik_ },

    'profil.simpan': { peran: OP, tulis: true, fn: profilSimpan_ },
    'profil.arsip': { peran: OP, tulis: true, fn: profilArsip_ },
    'profil.hapus': { peran: OP, tulis: true, fn: profilHapus_ },
    'profil.gabung': { peran: OP, tulis: true, fn: profilGabung_ },
    'profil.hp': { peran: OPRM, tulis: true, fn: profilHp_ },
    'hubungan.tambah': { peran: OP, tulis: true, fn: hubunganTambah_ },
    'hubungan.hapus': { peran: OP, tulis: true, fn: hubunganHapus_ },

    'grup.simpan': { peran: OP, tulis: true, fn: grupSimpan_ },
    'grup.arsip': { peran: OP, tulis: true, fn: grupArsip_ },
    'grup.hapus': { peran: OP, tulis: true, fn: grupHapus_ },
    'peserta.tambah': { peran: OP, tulis: true, fn: pesertaTambah_ },
    'peserta.simpan': { peran: OP, tulis: true, fn: pesertaSimpan_ },
    'peserta.hapus': { peran: OP, tulis: true, fn: pesertaHapus_ },

    'berkas.daftar': { peran: SEMUA, fn: berkasDaftar_ },
    'berkas.terbaru': { peran: OPDIR, fn: berkasTerbaru_ },
    'berkas.unggah': { peran: OP, fn: berkasUnggah_ },           /* kunci diambil di dalam, setelah Drive selesai */
    'berkas.ambil': { peran: SEMUA, fn: berkasAmbil_ },
    'berkas.nonaktif': { peran: OP, tulis: true, fn: berkasNonaktif_ },
    'berkas.tandai': { peran: OP, tulis: true, fn: berkasTandai_ },
    'foto.ambil': { peran: SEMUA, fn: fotoAmbil_ },

    'impor.mulai': { peran: OP, tulis: true, fn: imporMulai_ },
    'impor.kirim': { peran: OP, tulis: true, fn: imporKirim_ },
    'impor.selesai': { peran: OP, tulis: true, fn: imporSelesai_ },
    'impor.batal': { peran: OP, tulis: true, fn: imporBatal_ },

    'kontak.muat': { peran: OPRM, fn: kontakMuat_ },
    'kontak.terapkan': { peran: OPRM, fn: kontakTerapkan_ },
    'kontak.sinkronFoto': { peran: OP, fn: kontakSinkronFoto_ },

    'cek.simpan': { peran: OP, tulis: true, fn: cekSimpan_ },
    'cek.masukkan': { peran: OP, tulis: true, fn: cekMasukkan_ },

    'tugas.tandai': { peran: SEMUA, tulis: true, fn: tugasTandai_ },
    'log.daftar': { peran: OPDIR, fn: logDaftar_ },

    'pengaturan.simpan': { peran: OP, tulis: true, fn: pengaturanSimpan_ },
    'aset.unggah': { peran: OP, fn: asetUnggah_ },
    'aset.ambil': { peran: SEMUA, fn: asetAmbil_ },
    'pengguna.simpan': { peran: OP, tulis: true, fn: penggunaSimpan_ },
    'pengguna.resetSandi': { peran: OP, tulis: true, fn: penggunaResetSandi_ },
    'rahasia.status': { peran: OP, fn: rahasiaStatus_ },
    'rahasia.simpan': { peran: OP, tulis: true, fn: rahasiaSimpan_ },
    'ultah.uji': { peran: OP, fn: ultahUji_ },

    'wa.kirim': { peran: OPRM, tulis: true, fn: waKirim_ },
    'wa.uji': { peran: OP, fn: waUji_ },

    'dokumen.lembarProfil': { peran: OPDIR, fn: dokLembarProfil_ },
    'dokumen.grupMulai': { peran: OPDIR, fn: dokGrupMulai_ },
    'dokumen.grupLanjut': { peran: OPDIR, fn: dokGrupLanjut_ },
    'dokumen.template': { peran: OPDIR, fn: dokTemplateInfo_ },
    'dokumen.templateBaru': { peran: OP, tulis: true, fn: dokTemplateBaru_ },
    'dokumen.lembarGrup': { peran: OPDIR, fn: dokLembarGrup_ },
    'dokumen.laporanFu': { peran: OPDIR, fn: dokLaporanFu_ },

    /* Rilis 4: keanggotaan, pengajuan, setoran, follow up */
    'anggota.aktifkan': { peran: OP, tulis: true, fn: anggotaAktifkan_ },
    'anggota.simpan': { peran: OP, tulis: true, fn: anggotaSimpan_ },
    'pengajuan.buat': { peran: OPRM, tulis: true, fn: pengajuanBuat_ },
    'pengajuan.calon': { peran: OP, fn: pengajuanCalon_ },
    'pengajuan.setujui': { peran: OP, tulis: true, fn: pengajuanSetujui_ },
    'pengajuan.tolak': { peran: OP, tulis: true, fn: pengajuanTolak_ },
    'bukti.ambil': { peran: OPDIR, fn: buktiAmbil_ },
    'setoran.simpan': { peran: OP, fn: setoranSimpan_ },            /* kunci diambil di dalam, setelah bukti tersimpan */
    'setoran.batal': { peran: OP, tulis: true, fn: setoranBatal_ },
    'setoran.impor': { peran: OP, tulis: true, fn: setoranImpor_ },
    'followup.catat': { peran: OPRM, tulis: true, fn: followupCatat_ },
    'followup.hapus': { peran: OP, tulis: true, fn: followupHapus_ },
    'kinerja.tim': { peran: OPDIR, fn: kinerjaTim_ },
    /* Rilis 7: database mentah / cold prospek */
    'prospek.simpan': { peran: OPRM, tulis: true, fn: prospekSimpan_ },
    'prospek.impor': { peran: OPRM, tulis: true, fn: prospekImpor_ },
    'prospek.hapus': { peran: OP, tulis: true, fn: prospekHapus_ },
    'prospek.konversi': { peran: OPRM, tulis: true, fn: prospekKonversi_ },
    'portalAkun.buat': { peran: OP, tulis: true, fn: portalAkunBuat_ },
    'portalAkun.status': { peran: OP, tulis: true, fn: portalAkunStatus_ },
    /* Rilis 5: majelis, kehadiran, poin */
    'agenda.simpan': { peran: OP, tulis: true, fn: agendaSimpan_ },
    'agenda.status': { peran: OP, tulis: true, fn: agendaStatus_ },
    'hadir.catat': { peran: OP, tulis: true, fn: hadirCatat_ },
    'hadir.batal': { peran: OP, tulis: true, fn: hadirBatal_ },
    'hadir.cocokkan': { peran: OP, tulis: true, fn: hadirCocokkan_ },
    'poin.hitung': { peran: OP, tulis: true, fn: poinHitung_ },
    /* v2.3.0 */
    'anggota.massal': { peran: OP, tulis: true, fn: anggotaMassal_ },
    'kode.pratinjau': { peran: OP, fn: kodePratinjau_ },
    'kode.terapkan': { peran: OP, tulis: true, fn: kodeTerapkan_ },
    'poin.sesuaikan': { peran: OP, tulis: true, fn: poinSesuaikan_ },
    'poin.papan': { peran: OPDIR, fn: poinPapan_ },
    'majelis.mangkir': { peran: SEMUA, fn: majelisMangkir_ },
    'resepsi.data': { peran: OPPAN, fn: resepsiData_ },
    'resepsi.catat': { peran: OPPAN, tulis: true, fn: resepsiCatat_ },
    'resepsi.cari': { peran: OPPAN, fn: resepsiCari_ },
    'ultahWa.info': { peran: SEMUA, fn: ultahWaInfo_ },
    'ultahWa.uji': { peran: OP, fn: ultahWaUji_ },
    'wa.riwayat': { peran: OPDIR, fn: waRiwayat_ },
    'wa.ulang': { peran: OP, tulis: true, fn: waUlang_ },
    'dokumen.laporanHadir': { peran: OPDIR, fn: dokLaporanHadir_ },
    'tautan.buat': { peran: OP, tulis: true, fn: tautanBuat_ },
    'tautan.salin': { peran: OP, fn: tautanSalin_ },
    'tautan.ganti': { peran: OP, tulis: true, fn: tautanGanti_ },
    'tautan.cabut': { peran: OP, tulis: true, fn: tautanCabut_ },
    'tautan.kartu': { peran: OP, tulis: true, fn: tautanKartu_ },
    'tugasPoin.simpan': { peran: OP, tulis: true, fn: tugasSimpan_ },
    'tugasPoin.hapus': { peran: OP, tulis: true, fn: tugasHapus_ },
    'tugasPoin.putuskan': { peran: OP, tulis: true, fn: tugasPutuskan_ },
    'materi.simpan': { peran: OP, fn: materiSimpan_ },               /* kunci diambil di dalam, setelah berkas tersimpan */
    'materi.hapus': { peran: OP, tulis: true, fn: materiHapus_ },
    'hadiah.simpan': { peran: OP, fn: hadiahSimpan_ },
    'hadiah.hapus': { peran: OP, tulis: true, fn: hadiahHapus_ },
    'klaim.ubah': { peran: OP, fn: klaimUbah_ },
    'klaim.voucher': { peran: OP, tulis: true, fn: klaimVoucher_ },
    'aktivitas.daftar': { peran: OPDIR, fn: aktivitasDaftar_ },
    'aktivitas.ringkas': { peran: OPDIR, fn: aktivitasRingkas_ },
    'monitor.status': { peran: OPDIR, fn: monitorStatus_ },
    'monitor.uji': { peran: OP, fn: monitorUji_ }
  };
}

let _AKSI = null;
function aksi_(nama) { if (!_AKSI) _AKSI = daftarAksi_(); return _AKSI[nama]; }

/* ---------------- galat ---------------- */
function galat_(code, message, fields) {
  const e = new Error(message);
  e.code = code; if (fields) e.fields = fields;
  return e;
}
function resGalat_(err) {
  const kode = err && err.code ? err.code : 'SERVER';
  let pesan = tanpaRahasia_(err && err.message ? err.message : err);
  if (kode === 'SERVER') {
    console.error('[SERVER] ' + pesan + (err && err.stack ? '\n' + tanpaRahasia_(err.stack) : ''));
    /* jangan bocorkan detail teknis panjang ke pengguna */
    if (/Exception|is not defined|Cannot read|undefined/i.test(pesan)) pesan = 'Terjadi kendala di server. Silakan coba lagi. (' + pesan.slice(0, 120) + ')';
  }
  return { ok: false, error: { code: kode, message: pesan, fields: err && err.fields ? err.fields : undefined } };
}

/* ---------------- pintu masuk ---------------- */
function doGet(e) {
  const t0 = Date.now(), p = (e && e.parameter) || {};
  let res;
  try {
    const nama = p.action || 'sistem.ping', def = aksi_(nama);
    if (!def || !def.publik || !def.get) throw galat_('NOT_FOUND', 'Aksi tidak dikenal.');
    res = { ok: true, data: def.fn(p, null) };
    monAksi_(nama, '', Date.now() - t0);
  } catch (err) { res = resGalat_(err); monAksi_('publik ' + (aksi_(p.action || 'sistem.ping') ? p.action || 'sistem.ping' : 'tidak dikenal'), '', Date.now() - t0, err); }
  monSimpan_();
  return keluaran_(res, t0);
}

function doPost(e) {
  const t0 = Date.now();
  let res, body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    res = jalankan_(body.action, body.payload || {}, body.token);
  } catch (err) { res = resGalat_(err); }
  if (res.ok === true && Date.now() - t0 > 8000) console.warn('[LAMBAT] ' + body.action + ' ' + (Date.now() - t0) + ' ms');
  monSimpan_();                                  /* v2.3.0: angka kecepatan & galat (bukan isi permintaan) */
  return keluaran_(res, t0);
}

function keluaran_(res, t0) {
  res.ms = Date.now() - t0;
  res.v = APP_VERSI;
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* menjalankan satu aksi (atau batch) dengan pemeriksaan sesi & peran di server */
function jalankan_(nama, payload, token) {
  if (nama === 'batch') {
    const calls = (payload && payload.calls) || [];
    if (calls.length > 12) throw galat_('VALIDATION', 'Terlalu banyak permintaan dalam satu batch.');
    return { ok: true, data: calls.map(function (c) {
      if (c.action === 'batch') return { ok: false, error: { code: 'VALIDATION', message: 'Batch bersarang tidak diizinkan.' } };
      try { return jalankan_(c.action, c.payload || {}, token); } catch (err) { return resGalat_(err); }
    }) };
  }
  const def = aksi_(nama), t0 = Date.now(), ukur = {};
  if (!def) throw galat_('NOT_FOUND', 'Aksi tidak dikenal: ' + nama);
  try { const r = jalankanSatu_(def, payload, token, ukur); monAksi_(nama, ukur.peran, Date.now() - t0); return r; }
  catch (err) { monAksi_(nama, ukur.peran, Date.now() - t0, err); throw err; }
}
function jalankanSatu_(def, payload, token, ukur) {
  let sesi = null;
  if (!def.publik) {
    sesi = verifyToken_(token);
    if (!sesi) throw galat_('AUTH', 'Sesi Anda berakhir. Silakan masuk kembali.');
    if (sesi.g && !def.gantiOk) throw galat_('GANTI_SANDI', 'Silakan ganti password terlebih dahulu.');
    if (def.peran && def.peran.indexOf(sesi.peran) < 0) throw galat_('FORBIDDEN', 'Peran Anda tidak memiliki akses untuk tindakan ini.');
    ukur.peran = sesi.peran; monPengguna_(sesi);
  }
  if (sesi || def.skema) { try { pastikanSkema_(); } catch (e) { console.error('pastikanSkema_: ' + e.message); } }
  const data = def.tulis ? denganKunci_(function () { return def.fn(payload, sesi); }) : def.fn(payload, sesi);
  return { ok: true, data: data };
}

/* kunci tulis: menjaga dua staf tidak menimpa data yang sama bersamaan */
let _ADA_KUNCI = false;
function denganKunci_(fn) {
  if (_ADA_KUNCI) return fn();                 /* sudah di dalam kunci (aksi bersarang) */
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(28000)) throw galat_('SIBUK', 'Server sedang memproses data lain. Silakan coba lagi sebentar.');
  _ADA_KUNCI = true;
  try { return fn(); } finally { _ADA_KUNCI = false; lock.releaseLock(); }
}

/* ---------------- utilitas umum ---------------- */
function sekarang_() { return Date.now(); }
function stempel_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function wajib_(v, pesan) { if (v === undefined || v === null || String(v).trim() === '') throw galat_('VALIDATION', pesan); return v; }
function jsonAman_(t, cadangan) { try { return t ? JSON.parse(t) : cadangan; } catch (e) { return cadangan; } }
function bolehLihatProfil_(sesi, profil, riwayat) {
  if (sesi.peran !== 'RM') return true;
  const label = Bersama.labelProfil(profil, riwayat);
  return label.indexOf('ALUMNI') > -1 || label.indexOf('TAKLIM') > -1;
}

/* ===== 02_Rahasia.gs ===== */
/* =====================================================================
 * 02_Rahasia.gs — Script Properties satu pintu, hash sandi, sesi HMAC
 * Aturan: token/sandi/secret HANYA di Script Properties. Tidak di Sheets,
 * tidak di log, tidak dikirim mentah ke browser.
 * ===================================================================== */
let _PROP_MEMO = null;
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k, d) {
  if (!_PROP_MEMO) _PROP_MEMO = props_().getProperties();
  const v = _PROP_MEMO[k];
  return v === undefined || v === null || v === '' ? (d === undefined ? '' : d) : v;
}
function setProp_(k, v) { props_().setProperty(k, String(v)); if (_PROP_MEMO) _PROP_MEMO[k] = String(v); }
function setProps_(o) { props_().setProperties(o); if (_PROP_MEMO) Object.keys(o).forEach(function (k) { _PROP_MEMO[k] = String(o[k]); }); }
function delProp_(k) { props_().deleteProperty(k); if (_PROP_MEMO) delete _PROP_MEMO[k]; }
function segarkanProp_() { _PROP_MEMO = null; }

/* ---------------- kriptografi ---------------- */
function acak_(n, huruf) {
  huruf = huruf || 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  let s = '';
  while (s.length < n) {
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now())
      .forEach(function (b) { if (s.length < n) s += huruf[(b & 0xff) % huruf.length]; });
  }
  return s;
}
function sandiAcak_(n) { const s = acak_(n || 12); return /\d/.test(s) && /[A-Za-z]/.test(s) ? s : sandiAcak_(n); }
function hashPass_(pass, salt) {
  let h = String(pass);
  for (let i = 0; i < 300; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, salt));
  return h;
}
function samaAman_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
function samarkan_(v) { v = String(v || ''); return !v ? '' : v.length <= 8 ? '••••••' : v.slice(0, 4) + '••••••' + v.slice(-3); }
function sha256Hex_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

/* ---------------- sesi HMAC stateless ---------------- */
function secret_() {
  let s = prop_('SESSION_SECRET');
  if (!s) { s = acak_(64); setProp_('SESSION_SECRET', s); }
  return s;
}
function hmac_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())).replace(/=+$/, ''); }
function signToken_(p) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(p)).replace(/=+$/, '');
  return body + '.' + hmac_(body);
}
function buatSesi_(u) {
  const now = Date.now();
  return signToken_({ u: u.username, p: u.peran, n: u.nama || '', f: u.profilId || '', i: now, x: now + (u.jam || SESI_JAM) * 3600e3, g: u.wajibGanti ? 1 : 0, d: u.darurat ? 1 : 0, l: u.tautan || 0, w: u.lewat || '' });
}
function verifyToken_(t) {
  try {
    const parts = String(t || '').split('.');
    if (parts.length !== 2 || !samaAman_(hmac_(parts[0]), parts[1])) return null;
    let b = parts[0]; while (b.length % 4) b += '=';
    const p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
    if (!p.x || p.x < Date.now()) return null;
    const rev = Number(CacheService.getScriptCache().get('rev_' + p.u) || prop_('REV_' + p.u) || 0);
    if (p.i < rev) return null;                          /* sesi dicabut (reset sandi / nonaktif) */
    return { username: p.u, peran: p.p, nama: p.n || '', profilId: p.f || '', exp: p.x, g: !!p.g, darurat: !!p.d, tautan: p.l || 0, lewat: p.w || '' };
  } catch (e) { return null; }
}
function revokeAll_(username) {
  const t = String(Date.now());
  setProp_('REV_' + username, t);
  CacheService.getScriptCache().put('rev_' + username, t, 21600);
}

/* ---------------- akses darurat (akun di luar sheet Pengguna) ---------------- */
function setupRahasia_() {
  secret_();
  if (!prop_('EMERGENCY_PASS_HASH')) {
    const sandi = sandiAcak_(16), salt = Utilities.getUuid();
    setProps_({ EMERGENCY_USER: 'darurat', EMERGENCY_SALT: salt, EMERGENCY_PASS_HASH: hashPass_(sandi, salt) });
    Logger.log('🔐 AKSES DARURAT (catat sekarang, hanya tampil sekali): username "darurat", password "' + sandi + '"');
  }
}
/* Jalankan manual dari editor bila sandi darurat lupa */
function resetAksesDarurat() {
  const p = sandiAcak_(16), salt = Utilities.getUuid();
  setProps_({ EMERGENCY_USER: 'darurat', EMERGENCY_SALT: salt, EMERGENCY_PASS_HASH: hashPass_(p, salt) });
  revokeAll_('darurat');
  Logger.log('🔐 Akses darurat baru: username "darurat", password "' + p + '"');
}
/* Jalankan manual bila diduga ada sesi bocor: semua pengguna harus masuk ulang */
function rotasiSecretSesi() {
  setProp_('SESSION_SECRET', acak_(64));
  Logger.log('✅ SESSION_SECRET diganti. Semua sesi aktif berakhir.');
}

/* ---------------- rahasia pihak ketiga (allowlist) ---------------- */
const RAHASIA_BOLEH = { FONNTE_TOKEN: 'Token Fonnte (WhatsApp)' };
function rahasiaStatus_() {
  return Object.keys(RAHASIA_BOLEH).map(function (k) { return { kunci: k, label: RAHASIA_BOLEH[k], ada: !!prop_(k), tersamar: samarkan_(prop_(k)) }; });
}
function rahasiaSimpan_(p, sesi) {
  const k = String(p.kunci || '');
  if (!RAHASIA_BOLEH[k]) throw galat_('FORBIDDEN', 'Kunci tidak diizinkan.');
  const v = String(p.nilai || '').trim();
  if (!v) return rahasiaStatus_();                     /* kosong = tidak berubah */
  if (v === '__HAPUS__') delProp_(k); else setProp_(k, v);
  catat_(sesi, 'RAHASIA_UBAH', 'Rahasia', k, RAHASIA_BOLEH[k] + (v === '__HAPUS__' ? ' dihapus' : ' diperbarui'));
  return rahasiaStatus_();
}

/* redaksi kunci rahasia sebelum ditulis ke Log */
const POLA_RAHASIA = /(token|password|passwd|sandi|secret|rahasia|credential|api[_-]?key|apikey|hash|salt|authorization|otp|pin)/i;
function redaksi_(o, d) {
  d = d || 0;
  if (o === null || typeof o !== 'object' || d > 4) return o;
  if (Array.isArray(o)) return o.map(function (x) { return redaksi_(x, d + 1); });
  const out = {};
  Object.keys(o).forEach(function (k) { out[k] = POLA_RAHASIA.test(k) ? '[DISAMARKAN]' : redaksi_(o[k], d + 1); });
  return out;
}
/* buang nilai rahasia dari sebuah teks (pesan galat) sebelum masuk log, sheet, atau balasan */
function tanpaRahasia_(s) {
  let t = String(s === undefined || s === null ? '' : s);
  try { ['FONNTE_TOKEN', 'SESSION_SECRET', 'MAGIC_SECRET', 'EMERGENCY_PASS_HASH', 'EMERGENCY_SALT'].forEach(function (k) { const v = prop_(k); if (v) t = t.split(v).join('[DISAMARKAN]'); }); } catch (e) { }
  return t;
}

/* ===== 03_Db.gs ===== */
/* =====================================================================
 * 03_Db.gs — lapisan Google Sheets
 * - Kolom dibaca berdasarkan nama judul (baris 1).
 * - Semua sel berformat teks (@) agar NIK/HP/tanggal tidak diubah Sheets.
 * - Baca sekali (getValues), olah di memori, tulis per blok (setValues).
 * - Setiap tulis menaikkan revisi tabel (REVT_*) untuk sinkron delta.
 * ===================================================================== */
const _DB = { ss: null, sh: {}, hdr: {} };

function ss_() {
  if (!_DB.ss) {
    const id = prop_('SPREADSHEET_ID');
    if (!id) throw galat_('SETUP', 'Aplikasi belum disiapkan. Jalankan setupAppEnvironment() di editor Apps Script.');
    _DB.ss = SpreadsheetApp.openById(id);
  }
  return _DB.ss;
}
function sh_(nama) {
  if (!_DB.sh[nama]) {
    const sh = ss_().getSheetByName(nama);
    if (!sh) throw galat_('SETUP', 'Sheet "' + nama + '" tidak ada. Jalankan setupAppEnvironment() lagi.');
    _DB.sh[nama] = sh;
  }
  return _DB.sh[nama];
}
function hdr_(nama) {
  if (!_DB.hdr[nama]) {
    const sh = sh_(nama), lc = Math.max(1, sh.getLastColumn());
    const list = sh.getRange(1, 1, 1, lc).getValues()[0].map(function (x) { return String(x).trim(); });
    const idx = {}; list.forEach(function (k, i) { if (k) idx[k] = i; });
    _DB.hdr[nama] = { list: list, idx: idx };
  }
  return _DB.hdr[nama];
}

/* nilai sel → teks/angka bersih */
function nilaiSel_(v, kolom) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    const jam = Utilities.formatDate(v, TZ, 'HH:mm:ss');
    return Utilities.formatDate(v, TZ, jam === '00:00:00' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
  }
  if (kolom && KOLOM_ANGKA[kolom]) return v === '' ? 0 : Number(v) || 0;
  if (typeof v === 'number') return String(v);
  if (typeof v === 'boolean') return v ? 'YA' : '';
  return String(v);
}
function keObj_(h, row, r) {
  const o = {};
  h.list.forEach(function (k, i) { if (k) o[k] = nilaiSel_(row[i], k); });
  if (r) o._r = r;
  return o;
}
function keBaris_(h, o, lama) {
  return h.list.map(function (k, i) {
    if (!k) return lama ? lama[i] : '';
    let v = o[k];
    if (v === undefined) return lama ? lama[i] : '';
    if (v === null) return '';
    if (typeof v === 'boolean') return v ? 'YA' : '';
    if (typeof v === 'object') return JSON.stringify(v);
    return String(v);
  });
}

function jumlahBaris_(nama) { return Math.max(0, sh_(nama).getLastRow() - 1); }

/* semua baris → objek (dengan _r = nomor baris sheet) */
function bacaSemua_(nama) {
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama);
  if (!n) return [];
  const v = sh.getRange(2, 1, n, h.list.length).getValues();
  const out = [];
  for (let i = 0; i < v.length; i++) { if (v[i][0] === '' && v[i].join('') === '') continue; out.push(keObj_(h, v[i], i + 2)); }
  return out;
}
/* baca beberapa kolom saja (hemat untuk tabel besar) → array objek {kolom..., _r} */
function bacaKolom_(nama, kolom) {
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama);
  if (!n) return [];
  const data = {};
  kolom.forEach(function (k) {
    const ci = h.idx[k]; if (ci === undefined) return;
    data[k] = sh.getRange(2, ci + 1, n, 1).getValues();
  });
  const out = [];
  for (let i = 0; i < n; i++) {
    const o = { _r: i + 2 };
    kolom.forEach(function (k) { o[k] = data[k] ? nilaiSel_(data[k][i][0], k) : ''; });
    out.push(o);
  }
  return out;
}
/* cari nomor baris dengan TextFinder (cepat untuk tabel besar) */
function cariBaris_(nama, kolom, nilai) {
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama), ci = h.idx[kolom];
  if (!n || ci === undefined || nilai === '' || nilai == null) return 0;
  const sel = sh.getRange(2, ci + 1, n, 1).createTextFinder(String(nilai)).matchEntireCell(true).matchCase(true).findNext();
  return sel ? sel.getRow() : 0;
}
function cariSemuaBaris_(nama, kolom, nilai) {
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama), ci = h.idx[kolom];
  if (!n || ci === undefined || nilai === '' || nilai == null) return [];
  return sh.getRange(2, ci + 1, n, 1).createTextFinder(String(nilai)).matchEntireCell(true).matchCase(true).findAll()
    .map(function (s) { return s.getRow(); });
}
function bacaBaris_(nama, r) {
  const h = hdr_(nama);
  return keObj_(h, sh_(nama).getRange(r, 1, 1, h.list.length).getValues()[0], r);
}
/* ambil satu baris berdasarkan kolom kunci (bawaan: kolom pertama) */
function ambil_(nama, id, kolom) {
  const k = kolom || hdr_(nama).list[0];
  const r = cariBaris_(nama, k, id);
  return r ? bacaBaris_(nama, r) : null;
}
function ambilBanyak_(nama, kolom, nilai) {
  return cariSemuaBaris_(nama, kolom, nilai).map(function (r) { return bacaBaris_(nama, r); });
}

/* tambah banyak baris sekaligus (satu setValues) */
function tambah_(nama, objs) {
  if (!objs || !objs.length) return [];
  const sh = sh_(nama), h = hdr_(nama), awal = sh.getLastRow() + 1;
  const rg = sh.getRange(awal, 1, objs.length, h.list.length);
  rg.setNumberFormat('@');                   /* NIK/HP/tanggal tetap teks, tidak diubah Sheets */
  rg.setValues(objs.map(function (o) { return keBaris_(h, o); }));
  objs.forEach(function (o, i) { o._r = awal + i; });
  bumpRev_(nama);
  return objs;
}
/* tulis ulang satu baris (o._r wajib). Kolom yang tidak ada di o tetap seperti semula. */
function perbarui_(nama, o) {
  const sh = sh_(nama), h = hdr_(nama), rg = sh.getRange(o._r, 1, 1, h.list.length);
  rg.setValues([keBaris_(h, o, rg.getValues()[0])]);
  bumpRev_(nama);
  return o;
}
/* tulis banyak baris: blok kontigu bila rapat, per baris bila tersebar */
function perbaruiBanyak_(nama, objs) {
  if (!objs.length) return;
  const sh = sh_(nama), h = hdr_(nama);
  const min = Math.min.apply(null, objs.map(function (o) { return o._r; }));
  const max = Math.max.apply(null, objs.map(function (o) { return o._r; }));
  if (max - min + 1 <= Math.max(objs.length * 4, 40)) {
    const rg = sh.getRange(min, 1, max - min + 1, h.list.length), v = rg.getValues();
    objs.forEach(function (o) { v[o._r - min] = keBaris_(h, o, v[o._r - min]); });
    rg.setValues(v);
  } else {
    objs.forEach(function (o) { const rg = sh.getRange(o._r, 1, 1, h.list.length); rg.setValues([keBaris_(h, o, rg.getValues()[0])]); });
  }
  bumpRev_(nama);
}
/* hapus baris berdasarkan kunci: baca semua → saring → tulis ulang (jauh lebih cepat dari deleteRow berulang) */
function hapusBanyak_(nama, kolom, nilaiList) {
  const set = {}; (nilaiList || []).forEach(function (x) { if (x !== '' && x != null) set[String(x)] = 1; });
  if (!Object.keys(set).length) return 0;
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama), ci = h.idx[kolom];
  if (!n || ci === undefined) return 0;
  const v = sh.getRange(2, 1, n, h.list.length).getValues();
  const sisa = v.filter(function (r) { return !set[String(r[ci])]; });
  const dibuang = v.length - sisa.length;
  if (!dibuang) return 0;
  if (sisa.length) sh.getRange(2, 1, sisa.length, h.list.length).setValues(sisa);
  sh.getRange(2 + sisa.length, 1, dibuang, h.list.length).clearContent();
  if (TABEL_SYNC.indexOf(nama) > -1 && kolom === h.list[0]) catatHapus_(nama, Object.keys(set));
  bumpRev_(nama);
  return dibuang;
}
function catatHapus_(nama, ids) {
  const now = Date.now();
  tambah_('Hapus', ids.map(function (id) { return { tabel: nama, id: id, waktu: now }; }));
}

/* ---------------- revisi tabel & nomor urut ---------------- */
function bumpRev_(nama) {
  const k = 'REVT_' + nama, lama = Number(prop_(k, 0));
  setProp_(k, Math.max(Date.now(), lama + 1));
}
function revTabel_() {
  const o = {};
  TABEL_SYNC.forEach(function (t) { o[t] = Number(prop_('REVT_' + t, 0)); });
  return o;
}
/* nomor urut aman (dipanggil di dalam kunci): JMH-0001, GRP-0001, ... */
function seq_(kode, awalan, digit) {
  const k = 'SEQ_' + kode, n = Number(prop_(k, 0)) + 1;
  setProp_(k, n);
  let t = String(n); while (t.length < (digit || 4)) t = '0' + t;
  return awalan + t;
}
function uid_(awalan) { return (awalan || '') + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase(); }

/* ---------------- sinkron delta ----------------
 * Mengembalikan baris yang diubah sesudah 'sejak' (ms). sejak=0 → semua baris. */
function deltaTabel_(nama, sejak) {
  const sh = sh_(nama), h = hdr_(nama), n = jumlahBaris_(nama), lebar = h.list.length;
  const rahasia = KOLOM_RAHASIA[nama] || {};
  const pakai = h.list.map(function (k, i) { return k && !rahasia[k] ? i : -1; }).filter(function (i) { return i > -1; });
  const kolom = pakai.map(function (i) { return h.list[i]; });
  if (!n) return { kolom: kolom, baris: [] };
  const ci = h.idx.diubah;
  let rows = [];
  if (!sejak || ci === undefined) {
    rows = sh.getRange(2, 1, n, lebar).getValues();
  } else {
    const dv = sh.getRange(2, ci + 1, n, 1).getValues(), pilih = [];
    for (let i = 0; i < n; i++) if (Number(dv[i][0]) > sejak) pilih.push(i);
    if (pilih.length) {
      /* kelompokkan baris berurutan; bila terlalu tersebar, baca sekaligus */
      const runs = []; let a = pilih[0], b = pilih[0];
      for (let j = 1; j < pilih.length; j++) { if (pilih[j] === b + 1) b = pilih[j]; else { runs.push([a, b]); a = b = pilih[j]; } }
      runs.push([a, b]);
      if (runs.length > 25 || pilih.length > n * 0.3) {
        const all = sh.getRange(2, 1, n, lebar).getValues();
        rows = pilih.map(function (i) { return all[i]; });
      } else {
        runs.forEach(function (r) { rows = rows.concat(sh.getRange(2 + r[0], 1, r[1] - r[0] + 1, lebar).getValues()); });
      }
    }
  }
  const baris = [];
  rows.forEach(function (r) {
    if (r.join('') === '') return;
    baris.push(pakai.map(function (i) { return nilaiSel_(r[i], h.list[i]); }));
  });
  return { kolom: kolom, baris: baris };
}
function hapusSejak_(sejak) {
  if (!jumlahBaris_('Hapus')) return {};
  const out = {};
  bacaSemua_('Hapus').forEach(function (x) {
    if (Number(x.waktu) > (sejak || 0)) (out[x.tabel] = out[x.tabel] || []).push(x.id);
  });
  return out;
}

/* ===== 04_Auth.gs ===== */
/* =====================================================================
 * 04_Auth.gs — masuk, ganti sandi, akun staf, sinkron data ke perangkat
 * ===================================================================== */
function authMasuk_(p) {
  const u = String(p.username || '').trim().toLowerCase(), pw = String(p.password || '');
  if (!u || !pw) throw galat_('VALIDATION', 'Username dan password wajib diisi.');
  const c = CacheService.getScriptCache(), kGagal = 'gagal_' + u, gagal = Number(c.get(kGagal) || 0);
  if (gagal >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan gagal. Akun dikunci 15 menit.');

  let user = null;
  if (u === prop_('EMERGENCY_USER', 'darurat') && prop_('EMERGENCY_PASS_HASH')) {
    if (samaAman_(hashPass_(pw, prop_('EMERGENCY_SALT')), prop_('EMERGENCY_PASS_HASH'))) {
      user = { username: u, nama: 'Akses Darurat', peran: 'OPERATIONAL', darurat: true };
    }
  } else {
    const row = ambil_('Pengguna', u);
    if (row && row.aktif === 'YA' && row.hash && samaAman_(hashPass_(pw, row.salt), row.hash)) {
      user = { username: u, nama: row.nama, peran: row.peran, profilId: row.profilId, wajibGanti: row.wajibGanti === 'YA', _row: row };
    } else if (!row) hashPass_(pw, 'samaran');           /* samakan waktu proses agar username tidak bisa ditebak */
  }
  if (!user) {
    c.put(kGagal, String(gagal + 1), 900);
    const sisa = 5 - gagal - 1;
    throw galat_('AUTH_GAGAL', 'Username atau password salah.' + (sisa <= 2 && sisa > 0 ? ' Sisa percobaan: ' + sisa + '.' : sisa <= 0 ? ' Akun dikunci 15 menit.' : ''));
  }
  c.remove(kGagal);
  if (user._row) {
    denganKunci_(function () {
      const r = ambil_('Pengguna', u);
      if (r) { r.terakhirMasuk = stempel_(); sh_('Pengguna').getRange(r._r, hdr_('Pengguna').idx.terakhirMasuk + 1).setValue(r.terakhirMasuk); }
    });
    catat_({ username: u, peran: user.peran }, 'MASUK', 'Pengguna', u, 'Masuk ke aplikasi');
  } else catat_({ username: u, peran: user.peran }, 'MASUK_DARURAT', 'Pengguna', u, 'Masuk dengan akses darurat');
  return { token: buatSesi_(user), pengguna: infoPengguna_(user) };
}
function infoPengguna_(u) {
  return { username: u.username, nama: u.nama, peran: u.peran, profilId: u.profilId || '', wajibGanti: !!(u.wajibGanti || u.g), darurat: !!u.darurat };
}
function authSaya_(p, sesi) { return { pengguna: infoPengguna_(sesi), versi: APP_VERSI }; }
function authKeluar_(p, sesi) { catat_(sesi, 'KELUAR', 'Pengguna', sesi.username, 'Keluar dari aplikasi'); return { ok: true }; }

function cekSandiBaru_(baru, lama) {
  if (baru.length < 8) throw galat_('VALIDATION', 'Password baru minimal 8 karakter.', { baru: 'Minimal 8 karakter.' });
  if (!/[A-Za-z]/.test(baru) || !/\d/.test(baru)) throw galat_('VALIDATION', 'Password baru harus berisi huruf dan angka.', { baru: 'Gunakan huruf dan angka.' });
  if (lama && baru === lama) throw galat_('VALIDATION', 'Password baru harus berbeda dari password lama.', { baru: 'Harus berbeda dari password lama.' });
}
function authGantiSandi_(p, sesi) {
  if (sesi.darurat) throw galat_('FORBIDDEN', 'Password akses darurat hanya bisa diganti dari editor Apps Script (resetAksesDarurat).');
  const lama = String(p.lama || ''), baru = String(p.baru || '');
  const row = ambil_('Pengguna', sesi.username);
  if (!row || row.aktif !== 'YA') throw galat_('AUTH', 'Akun tidak aktif.');
  if (!samaAman_(hashPass_(lama, row.salt), row.hash)) throw galat_('VALIDATION', 'Password lama tidak sesuai.', { lama: 'Password lama tidak sesuai.' });
  cekSandiBaru_(baru, lama);
  row.salt = Utilities.getUuid(); row.hash = hashPass_(baru, row.salt); row.wajibGanti = ''; row.diubah = Date.now();
  perbarui_('Pengguna', row);
  revokeAll_(sesi.username);
  Utilities.sleep(5);
  catat_(sesi, 'GANTI_SANDI', 'Pengguna', sesi.username, 'Password diganti');
  const u = { username: row.username, nama: row.nama, peran: row.peran, profilId: row.profilId, wajibGanti: false };
  return { token: buatSesi_(u), pengguna: infoPengguna_(u) };
}

/* ---------------- akun staf (Operational) ---------------- */
function penggunaSimpan_(p, sesi) {
  const d = p.data || {}, u = String(d.username || '').trim().toLowerCase();
  if (!/^[a-z0-9._]{3,24}$/.test(u)) throw galat_('VALIDATION', 'Username 3–24 karakter: huruf kecil, angka, titik, atau garis bawah.', { username: 'Format username tidak sah.' });
  if (u === prop_('EMERGENCY_USER', 'darurat')) throw galat_('VALIDATION', 'Username ini dipakai sistem.', { username: 'Pilih username lain.' });
  if (PERAN_AKUN.indexOf(d.peran) < 0) throw galat_('VALIDATION', 'Peran tidak dikenal.', { peran: 'Pilih peran.' });
  wajib_(d.nama, 'Nama wajib diisi.');
  let row = ambil_('Pengguna', u), sandi = '';
  const aktif = d.aktif === false || d.aktif === 'TIDAK' ? 'TIDAK' : 'YA';
  if (row) {
    if (d.baru) throw galat_('VALIDATION', 'Username sudah dipakai.', { username: 'Username sudah dipakai.' });
    if (u === sesi.username && (aktif !== 'YA' || d.peran !== 'OPERATIONAL')) throw galat_('VALIDATION', 'Anda tidak bisa menonaktifkan atau menurunkan peran akun sendiri.');
    if (row.peran === 'OPERATIONAL' && (aktif !== 'YA' || d.peran !== 'OPERATIONAL')) {
      const opLain = bacaSemua_('Pengguna').filter(function (x) { return x.username !== u && x.peran === 'OPERATIONAL' && x.aktif === 'YA'; });
      if (!opLain.length) throw galat_('VALIDATION', 'Minimal harus ada satu akun Operational aktif.');
    }
    const berubahAkses = row.aktif !== aktif || row.peran !== d.peran;
    row.nama = String(d.nama).trim(); row.peran = d.peran; row.aktif = aktif; row.profilId = d.profilId || ''; row.diubah = Date.now();
    perbarui_('Pengguna', row);
    if (berubahAkses) revokeAll_(u);
    catat_(sesi, 'PENGGUNA_UBAH', 'Pengguna', u, row.nama + ' (' + row.peran + (aktif === 'YA' ? '' : ', nonaktif') + ')');
  } else {
    sandi = sandiAcak_(10);
    const salt = Utilities.getUuid();
    row = { username: u, nama: String(d.nama).trim(), peran: d.peran, profilId: d.profilId || '', hash: hashPass_(sandi, salt), salt: salt,
      aktif: aktif, wajibGanti: 'YA', terakhirMasuk: '', dibuat: stempel_(), diubah: Date.now() };
    tambah_('Pengguna', [row]);
    catat_(sesi, 'PENGGUNA_BARU', 'Pengguna', u, row.nama + ' (' + row.peran + ')');
  }
  return { username: u, sandiSementara: sandi };
}
function penggunaResetSandi_(p, sesi) {
  const u = String(p.username || '').toLowerCase(), row = ambil_('Pengguna', u);
  if (!row) throw galat_('NOT_FOUND', 'Akun tidak ditemukan.');
  const sandi = sandiAcak_(10);
  row.salt = Utilities.getUuid(); row.hash = hashPass_(sandi, row.salt); row.wajibGanti = 'YA'; row.diubah = Date.now();
  perbarui_('Pengguna', row);
  revokeAll_(u);
  catat_(sesi, 'PENGGUNA_RESET', 'Pengguna', u, 'Password direset');
  return { username: u, sandiSementara: sandi };
}

/* ---------------- sinkron data ke perangkat ----------------
 * Klien mengirim revisi & waktu sinkron terakhir per tabel.
 * Bila revisi sama → jawaban cepat {sama:true} tanpa membaca Sheets. */
function syncTarik_(p, sesi) {
  const rev = revTabel_(), klien = p.rev || {}, sejak = p.sejak || {}, now = Date.now();
  let ubah = TABEL_SYNC.filter(function (t) { return !(t in klien) || Number(klien[t]) !== rev[t]; });
  const out = { rev: rev, waktu: now, tabel: {}, hapus: {} };
  if (!ubah.length) { out.sama = true; return out; }

  const rm = sesi.peran === 'RM', TERKAIT = ['Profil', 'Peserta', 'Grup', 'Hubungan', 'PerluDicek'];
  if (rm && ubah.some(function (t) { return TERKAIT.indexOf(t) > -1; })) {
    TERKAIT.forEach(function (t) { if (ubah.indexOf(t) < 0) ubah.push(t); });
  }
  let minSejak = Infinity;
  ubah.forEach(function (t) {
    let s = Number(sejak[t] || 0);
    if (s) s -= 120000;                                   /* margin 2 menit untuk tulis yang bersamaan */
    if (rm && TERKAIT.indexOf(t) > -1) s = 0;
    minSejak = Math.min(minSejak, s);
    const d = deltaTabel_(t, s);
    d.penuh = !s;
    out.tabel[t] = d;
  });
  if (rm) saringUntukRm_(out.tabel);
  if (minSejak > 0 && minSejak !== Infinity) out.hapus = hapusSejak_(minSejak);
  return out;
}
/* Relationship Manager hanya melihat Alumni & Taklim */
function saringUntukRm_(tabel) {
  /* tabel yang tidak boleh dilihat RM sama sekali */
  ['Setoran', 'Kehadiran', 'AkunPortal', 'TautanPortal', 'Tugas', 'TugasKirim', 'Materi', 'Hadiah', 'Klaim'].forEach(function (t) { if (tabel[t]) tabel[t].baris = []; });
  let boleh = null;
  const P = tabel.Profil;
  if (P) {
    const S = tabel.Peserta, G = tabel.Grup;
    const ip = indeksKolom_(P.kolom), is = indeksKolom_(S.kolom), ig = indeksKolom_(G.kolom);
    const tgl = {}; G.baris.forEach(function (g) { tgl[g[ig.id]] = g[ig.tanggal]; });
    const riw = {};
    S.baris.forEach(function (s) { (riw[s[is.profilId]] = riw[s[is.profilId]] || []).push({ tanggal: tgl[s[is.grupId]] || '', peran: s[is.peran] }); });
    boleh = {};
    P.baris = P.baris.filter(function (r) {
      const o = {}; P.kolom.forEach(function (k, i) { o[k] = r[i]; });
      const lab = Bersama.labelProfil(o, riw[o.id] || []);
      const ok = o.arsip !== 'YA' && (lab.indexOf('ALUMNI') > -1 || lab.indexOf('TAKLIM') > -1);
      if (ok) boleh[o.id] = 1;
      return ok;
    });
    void ip;
    S.baris = S.baris.filter(function (r) { return boleh[r[is.profilId]]; });
    const ih = indeksKolom_(tabel.Hubungan.kolom);
    tabel.Hubungan.baris = tabel.Hubungan.baris.filter(function (r) { return boleh[r[ih.profilId]] && boleh[r[ih.terkaitId]]; });
    const ic = indeksKolom_(tabel.PerluDicek.kolom);
    tabel.PerluDicek.baris = tabel.PerluDicek.baris.filter(function (r) { return boleh[r[ic.profilId]]; });
  }
  /* Rilis 4–6: keanggotaan, follow up, pengajuan, poin hanya untuk Alumni & Taklim */
  const lain = ['Anggota', 'FollowUp', 'Pengajuan', 'Poin'].filter(function (t) { return tabel[t]; });
  if (!lain.length) return;
  if (!boleh) boleh = bolehRm_();
  lain.forEach(function (t) {
    const ix = indeksKolom_(tabel[t].kolom);
    tabel[t].baris = tabel[t].baris.filter(function (r) { return boleh[r[ix.profilId]]; });
    if (t === 'Pengajuan' && ix.dataPemohon !== undefined) tabel[t].baris.forEach(function (r) { r[ix.dataPemohon] = ''; });
  });
}
/* daftar profil Alumni & Taklim (untuk menyaring tabel lain saat Profil tidak ikut dikirim) */
function bolehRm_() {
  const tgl = {}; bacaKolom_('Grup', ['id', 'tanggal']).forEach(function (g) { tgl[g.id] = g.tanggal; });
  const riw = {}; bacaKolom_('Peserta', ['profilId', 'grupId', 'peran']).forEach(function (s) { (riw[s.profilId] = riw[s.profilId] || []).push({ tanggal: tgl[s.grupId] || '', peran: s.peran }); });
  const boleh = {};
  bacaKolom_('Profil', ['id', 'label', 'anggotaMajelis', 'arsip']).forEach(function (o) {
    const lab = Bersama.labelProfil(o, riw[o.id] || []);
    if (o.arsip !== 'YA' && (lab.indexOf('ALUMNI') > -1 || lab.indexOf('TAKLIM') > -1)) boleh[o.id] = 1;
  });
  return boleh;
}
function indeksKolom_(kolom) { const o = {}; kolom.forEach(function (k, i) { o[k] = i; }); return o; }

/* tugas di Beranda yang ditandai selesai (mis. ucapan ulang tahun sudah dikirim) */
function tugasTandai_(p, sesi) {
  const k = String(p.kunci || '').slice(0, 120);
  if (!k) throw galat_('VALIDATION', 'Kunci tugas kosong.');
  const kunciPenuh = k + '|' + sesi.username;
  if (p.batal) { hapusBanyak_('TugasSelesai', 'kunci', [kunciPenuh]); return { kunci: kunciPenuh, batal: true }; }
  if (!ambil_('TugasSelesai', kunciPenuh)) tambah_('TugasSelesai', [{ kunci: kunciPenuh, user: sesi.username, waktu: stempel_(), diubah: Date.now() }]);
  return { kunci: kunciPenuh };
}

/* ===== 05_Profil.gs ===== */
/* =====================================================================
 * 05_Profil.gs — profil jamaah: simpan, arsip, gabung, nomor HP, keluarga
 * ===================================================================== */
const ISIAN_PROFIL = ['nama', 'namaAyah', 'jk', 'nik', 'tempatLahir', 'tglLahir', 'alamat', 'kabupaten', 'provinsi', 'hp', 'email',
  'kewarganegaraan', 'statusNikah', 'pendidikan', 'pekerjaan', 'paspor', 'pasporKota', 'pasporTerbit', 'pasporHabis', 'bpjs',
  'label', 'anggotaMajelis', 'agen', 'pj', 'diajakOleh', 'catatan', 'optOut'];

/* rapikan isian dari klien/impor ke bentuk simpan */
function rapikanProfil_(d) {
  const o = {};
  ISIAN_PROFIL.forEach(function (k) { if (d[k] !== undefined) o[k] = d[k] == null ? '' : String(d[k]).trim(); });
  if (o.nama !== undefined) o.nama = o.nama.replace(/\s+/g, ' ');
  if (o.nik !== undefined) o.nik = Bersama.normNik(o.nik);
  if (o.paspor !== undefined) o.paspor = Bersama.normPaspor(o.paspor);
  if (o.hp !== undefined) o.hp = o.hp ? (Bersama.normHp(o.hp) || o.hp) : '';
  if (o.jk !== undefined) o.jk = Bersama.normJk(o.jk);
  ['tglLahir', 'pasporTerbit'].forEach(function (k) { if (o[k] !== undefined) o[k] = Bersama.parseTanggal(o[k]) || (o[k] ? o[k] : ''); });
  if (o.pasporHabis !== undefined) o.pasporHabis = Bersama.parseTanggal(o.pasporHabis, true) || o.pasporHabis;
  if (o.label !== undefined) o.label = o.label.split(',').map(function (x) { return x.trim().toUpperCase(); })
    .filter(function (x) { return Bersama.LABEL_MANUAL.indexOf(x) > -1; }).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(',');
  if (o.anggotaMajelis !== undefined) o.anggotaMajelis = /^(YA|Y|TRUE|1)$/i.test(o.anggotaMajelis) ? 'YA' : '';
  if (o.optOut !== undefined) o.optOut = /^(YA|Y|TRUE|1)$/i.test(o.optOut) ? 'YA' : '';
  if (o.email !== undefined) o.email = o.email.toLowerCase();
  return o;
}

function jumlahCekTerbuka_(profilId) {
  return ambilBanyak_('PerluDicek', 'profilId', profilId).filter(function (c) { return c.status === 'TERBUKA'; }).length;
}
/* adaGrup: pernah/sudah masuk grup keberangkatan (kosong = diperiksa di sini) */
function hitungStatus_(p, jumlahCek, adaGrup) {
  const perlu = Bersama.kebutuhan(p, adaGrup === undefined ? !!(p.id && cariBaris_('Peserta', 'profilId', p.id)) : adaGrup);
  p.skor = Bersama.hitungSkor(p, perlu);
  p.statusData = Bersama.statusData(p, jumlahCek, perlu);
  return p;
}
function bersihkan_(o) { const x = {}; Object.keys(o).forEach(function (k) { if (k !== '_r') x[k] = o[k]; }); return x; }

/* NIK / paspor tidak boleh ganda */
function cekGanda_(p, kecualiId) {
  const fields = {};
  if (p.nik) {
    cariSemuaBaris_('Profil', 'nik', p.nik).forEach(function (r) {
      const x = bacaBaris_('Profil', r);
      if (x.id !== kecualiId) fields.nik = 'NIK sudah dipakai ' + x.id + ' ' + x.nama + (x.arsip === 'YA' ? ' (diarsipkan)' : '') + '.';
    });
  }
  if (p.paspor) {
    cariSemuaBaris_('Profil', 'paspor', p.paspor).forEach(function (r) {
      const x = bacaBaris_('Profil', r);
      if (x.id !== kecualiId) fields.paspor = 'Nomor paspor sudah dipakai ' + x.id + ' ' + x.nama + (x.arsip === 'YA' ? ' (diarsipkan)' : '') + '.';
    });
  }
  if (Object.keys(fields).length) throw galat_('VALIDATION', fields.nik || fields.paspor, fields);
}

function profilSimpan_(p, sesi) {
  const d = rapikanProfil_(p.data || {}), id = String((p.data || {}).id || '');
  let lama = null, baru;
  if (id) {
    lama = ambil_('Profil', id);
    if (!lama) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
    if (p.versi != null && Number(p.versi) !== Number(lama.versi)) {
      throw galat_('CONFLICT', 'Profil ini baru saja diubah oleh ' + (lama.diubahOleh || 'staf lain') + '. Muat ulang lalu ulangi perubahan Anda.');
    }
    baru = Object.assign({}, lama, d);
  } else {
    baru = Object.assign({ kewarganegaraan: 'Indonesia' }, d);
  }
  const v = Bersama.validasiProfil(baru);
  if (!v.sah) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', v.galat);
  cekGanda_(baru, id);
  if (baru.diajakOleh) {
    if (baru.diajakOleh === id) throw galat_('VALIDATION', 'Jamaah tidak bisa mengajak dirinya sendiri.', { diajakOleh: 'Pilih orang lain.' });
    if (!ambil_('Profil', baru.diajakOleh)) throw galat_('VALIDATION', 'Profil pengajak tidak ditemukan.', { diajakOleh: 'Profil tidak ditemukan.' });
  }
  if (!baru.kabupaten || !baru.provinsi) {
    const w = Bersama.wilayah(baru.alamat, baru.nik);
    if (!baru.kabupaten) baru.kabupaten = w.kabupaten;
    if (!baru.provinsi) baru.provinsi = w.provinsi;
  }
  const now = Date.now();
  baru.diubah = now; baru.diubahOleh = sesi.username; baru.versi = (Number(lama ? lama.versi : 0) || 0) + 1;
  if (!lama) {
    baru.id = seq_('JMH', 'JMH-', 4);
    baru.dibuat = stempel_(); baru.dibuatOleh = sesi.username; baru.arsip = '';
  }
  /* temuan otomatis (JK/tanggal tidak sesuai NIK, dll.) */
  const cekBerubah = sinkronTemuanOtomatis_(baru.id, v.temuan, sesi);
  hitungStatus_(baru, jumlahCekTerbuka_(baru.id));
  if (lama) perbarui_('Profil', baru); else tambah_('Profil', [baru]);
  if (lama && lama.nama !== baru.nama && baru.folderId) {
    try { DriveApp.getFolderById(baru.folderId).setName(baru.id + ' ' + baru.nama.toUpperCase()); } catch (e) { }
  }
  catat_(sesi, lama ? 'PROFIL_UBAH' : 'PROFIL_BARU', 'Profil', baru.id, baru.nama, lama ? selisih_(lama, baru, ISIAN_PROFIL) : null);
  return { profil: bersihkan_(baru), cek: cekBerubah.map(bersihkan_) };
}

/* hanya kolom yang berubah, untuk Log */
function selisih_(a, b, kolom) {
  const lama = {}, baru = {};
  kolom.forEach(function (k) { if (String(a[k] || '') !== String(b[k] || '')) { lama[k] = a[k] || ''; baru[k] = b[k] || ''; } });
  return Object.keys(baru).length ? { lama: lama, baru: baru } : null;
}

function profilArsip_(p, sesi) {
  const x = ambil_('Profil', wajib_(p.id, 'ID profil kosong.'));
  if (!x) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  const arsip = p.arsip !== false;
  if (!arsip && x.gabungKe) throw galat_('VALIDATION', 'Profil ini sudah digabung ke ' + x.gabungKe + ' dan tidak bisa dipulihkan.');
  x.arsip = arsip ? 'YA' : ''; x.diubah = Date.now(); x.diubahOleh = sesi.username; x.versi = Number(x.versi || 0) + 1;
  perbarui_('Profil', x);
  catat_(sesi, arsip ? 'PROFIL_ARSIP' : 'PROFIL_PULIH', 'Profil', x.id, x.nama);
  return { profil: bersihkan_(x) };
}

/* gabung profil ganda: riwayat, keluarga, berkas & temuan pindah ke profil utama */
/* hapus permanen (Operational): profil beserta berkas, keanggotaan, dan catatan yang menempel padanya.
 * Dipakai untuk membetulkan salah input. Isi data yang dihapus dicatat di Log. */
const TABEL_IKUT_PROFIL = ['Peserta', 'Hubungan', 'PerluDicek', 'FollowUp', 'Setoran', 'Pengajuan', 'Poin', 'Kehadiran', 'AkunPortal', 'Anggota',
  'TautanPortal', 'TugasKirim', 'Klaim', 'Aktivitas'];
function profilHapus_(p, sesi) {
  const x = ambil_('Profil', wajib_(p.id, 'ID profil kosong.'));
  if (!x) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  const agt = ambil_('Anggota', x.id, 'profilId');
  if (agt && agt.status === 'AKTIF' && !p.ikutAnggota) throw galat_('VALIDATION', x.nama + ' masih terdaftar sebagai anggota aktif (' + Bersama.kodeAnggota(agt) + '). Setujui penghapusan keanggotaannya terlebih dahulu.');
  if (bacaKolom_('Pengguna', ['username', 'profilId']).some(function (u) { return u.profilId === x.id; })) throw galat_('VALIDATION', 'Profil ini terhubung ke akun pengguna aplikasi. Nonaktifkan akunnya dahulu.');
  const ikut = {};
  TABEL_IKUT_PROFIL.forEach(function (t) {
    const rows = ambilBanyak_(t, 'profilId', x.id);
    if (!rows.length) return;
    ikut[t] = rows.length;
    hapusBanyak_(t, hdr_(t).list[0], rows.map(function (r) { return r[hdr_(t).list[0]]; }));
  });
  /* hubungan tempat profil ini menjadi pihak kedua */
  const hub2 = ambilBanyak_('Hubungan', 'terkaitId', x.id);
  if (hub2.length) { ikut.Hubungan = (ikut.Hubungan || 0) + hub2.length; hapusBanyak_('Hubungan', 'id', hub2.map(function (h) { return h.id; })); }
  const bk = ambilBanyak_('Berkas', 'pemilikId', x.id).filter(function (b) { return b.pemilik === 'PROFIL'; });
  bk.forEach(function (b) { try { DriveApp.getFileById(b.fileId).setTrashed(true); } catch (e) { } });
  if (bk.length) { ikut.Berkas = bk.length; hapusBanyak_('Berkas', 'id', bk.map(function (b) { return b.id; })); }
  if (x.folderId) { try { DriveApp.getFolderById(x.folderId).setTrashed(true); } catch (e) { } }
  hapusBanyak_('Profil', 'id', [x.id]);
  catat_(sesi, 'PROFIL_HAPUS', 'Profil', x.id, x.nama + ' dihapus permanen', { lama: { profil: bersihkan_(x), ikut: ikut } });
  return { id: x.id, ikut: ikut };
}

function profilGabung_(p, sesi) {
  const U = ambil_('Profil', p.utamaId), G = ambil_('Profil', p.gandaId);
  if (!U || !G) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (U.id === G.id) throw galat_('VALIDATION', 'Pilih dua profil yang berbeda.');
  if (G.gabungKe) throw galat_('VALIDATION', G.id + ' sudah pernah digabung.');
  const now = Date.now(), agtU = anggotaProfil_(U.id), agtG = anggotaProfil_(G.id);
  if (agtU && agtG) throw galat_('VALIDATION', 'Keduanya punya keanggotaan (' + Bersama.kodeAnggota(agtU) + ' dan ' + Bersama.kodeAnggota(agtG) + '). Hapus salah satu keanggotaan dulu sebelum menggabung.');
  /* isi kolom kosong di profil utama dari profil ganda */
  ISIAN_PROFIL.concat(['fotoId', 'fotoKecilId', 'fotoSumber', 'kontakId', 'kontakFoto']).forEach(function (k) {
    if (!String(U[k] || '').trim() && String(G[k] || '').trim()) U[k] = G[k];
  });
  U.berkasAda = Bersama.berkasAda(U).concat(Bersama.berkasAda(G)).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(',');
  const tandaU = Bersama.berkasTanda(U), tandaG = Bersama.berkasTanda(G);
  Object.keys(tandaG).forEach(function (j) { if (!tandaU[j]) tandaU[j] = tandaG[j]; });
  U.berkasTanda = Object.keys(tandaU).length ? JSON.stringify(tandaU) : '';
  /* peserta grup */
  const grupU = {}; ambilBanyak_('Peserta', 'profilId', U.id).forEach(function (s) { grupU[s.grupId] = 1; });
  const pindah = [], buang = [];
  ambilBanyak_('Peserta', 'profilId', G.id).forEach(function (s) {
    if (grupU[s.grupId]) buang.push(s.id); else { s.profilId = U.id; s.diubah = now; pindah.push(s); }
  });
  if (pindah.length) perbaruiBanyak_('Peserta', pindah);
  if (buang.length) hapusBanyak_('Peserta', 'id', buang);
  /* keluarga */
  const hub = bacaSemua_('Hubungan'), hubUbah = [], hubBuang = [], pasangan = {};
  hub.forEach(function (h) { if (h.profilId !== G.id && h.terkaitId !== G.id) pasangan[[h.profilId, h.terkaitId].sort().join('|')] = 1; });
  hub.forEach(function (h) {
    if (h.profilId !== G.id && h.terkaitId !== G.id) return;
    if (h.profilId === G.id) h.profilId = U.id;
    if (h.terkaitId === G.id) h.terkaitId = U.id;
    const kunci = [h.profilId, h.terkaitId].sort().join('|');
    if (h.profilId === h.terkaitId || pasangan[kunci]) hubBuang.push(h.id);
    else { pasangan[kunci] = 1; h.diubah = now; hubUbah.push(h); }
  });
  if (hubUbah.length) perbaruiBanyak_('Hubungan', hubUbah);
  if (hubBuang.length) hapusBanyak_('Hubungan', 'id', hubBuang);
  /* berkas, temuan, pengajak */
  const bk = ambilBanyak_('Berkas', 'pemilikId', G.id).filter(function (b) { return b.pemilik === 'PROFIL'; });
  bk.forEach(function (b) { b.pemilikId = U.id; b.diubah = now; });
  if (bk.length) perbaruiBanyak_('Berkas', bk);
  const ck = ambilBanyak_('PerluDicek', 'profilId', G.id);
  ck.forEach(function (c) { c.profilId = U.id; c.diubah = now; });
  if (ck.length) perbaruiBanyak_('PerluDicek', ck);
  const ajak = ambilBanyak_('Profil', 'diajakOleh', G.id);
  ajak.forEach(function (x) { if (x.id !== U.id) { x.diajakOleh = U.id; x.diubah = now; } });
  if (ajak.length) perbaruiBanyak_('Profil', ajak.filter(function (x) { return x.id !== U.id; }));
  pindahCatatanProfil_(G.id, U.id, now);
  /* simpan */
  U.diubah = now; U.diubahOleh = sesi.username; U.versi = Number(U.versi || 0) + 1;
  hitungStatus_(U, jumlahCekTerbuka_(U.id));
  perbarui_('Profil', U);
  const G2 = ambil_('Profil', G.id);
  G2.arsip = 'YA'; G2.gabungKe = U.id; G2.diubah = now; G2.diubahOleh = sesi.username; G2.versi = Number(G2.versi || 0) + 1;
  perbarui_('Profil', G2);
  catat_(sesi, 'PROFIL_GABUNG', 'Profil', U.id, G.id + ' ' + G.nama + ' digabung ke ' + U.id + ' ' + U.nama);
  return { utama: bersihkan_(U), ganda: bersihkan_(G2) };
}

/* keanggotaan, poin, setoran, kehadiran, dan catatan lain ikut pindah saat dua profil digabung */
function pindahCatatanProfil_(dari, ke, now) {
  const hadirKe = {}; ambilBanyak_('Kehadiran', 'profilId', ke).forEach(function (k) { if (k.status !== 'BATAL') hadirKe[k.agendaId] = 1; });
  ambilBanyak_('Kehadiran', 'profilId', dari).forEach(function (k) {
    if (k.status !== 'SAH' || !hadirKe[k.agendaId]) return;
    k.status = 'BATAL'; k.catatan = 'Ganda setelah profil digabung'; k.diubah = now; perbarui_('Kehadiran', k); poinBatalRef_('HADIR|' + k.id);
  });
  ['Anggota', 'AkunPortal', 'TautanPortal'].forEach(function (t) {
    const x = ambil_(t, dari, 'profilId'); if (!x || ambil_(t, ke, 'profilId')) return;
    if (hdr_(t).list[0] === 'profilId') hapusBanyak_(t, 'profilId', [dari]);       /* kuncinya ID profil: baris lama dihapus, ditulis lagi dengan ID baru */
    x.profilId = ke; x.diubah = now;
    /* token terikat ID profil: tautan & kartu lama tidak berlaku, yang baru tinggal disalin/ditulis */
    if (t === 'TautanPortal') { x.versi = Number(x.versi) + 1; x.sidik = sidikTautan_(tokenTautan_(ke, x.versi)); if (x.kartu === 'AKTIF') x.kartu = 'DICABUT'; }
    if (hdr_(t).list[0] === 'profilId') { delete x._r; tambah_(t, [x]); } else perbarui_(t, x);
  });
  ['Poin', 'Setoran', 'FollowUp', 'Pengajuan', 'Kehadiran', 'TugasKirim', 'Klaim', 'Aktivitas'].forEach(function (t) {
    const rows = ambilBanyak_(t, 'profilId', dari); if (!rows.length) return;
    rows.forEach(function (x) { x.profilId = ke; x.diubah = now; });
    perbaruiBanyak_(t, rows);
  });
  const ajak = ambilBanyak_('Kehadiran', 'pengajak', dari); if (ajak.length) { ajak.forEach(function (k) { k.pengajak = ke; k.diubah = now; }); perbaruiBanyak_('Kehadiran', ajak); }
  poinTurunan_([dari, ke]);
}

/* Relationship Manager boleh melengkapi nomor HP Alumni & Taklim */
function profilHp_(p, sesi) {
  const x = ambil_('Profil', wajib_(p.id, 'ID profil kosong.'));
  if (!x) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (sesi.peran === 'RM' && !bolehLihatProfil_(sesi, x, riwayatProfil_(x.id))) throw galat_('FORBIDDEN', 'Profil ini di luar Alumni dan Taklim.');
  const hp = Bersama.normHp(p.hp);
  if (String(p.hp || '').trim() && !hp) throw galat_('VALIDATION', 'Nomor HP tidak sah. Contoh: 0812 3456 7890.', { hp: 'Nomor HP tidak sah.' });
  const lama = x.hp;
  x.hp = hp; x.diubah = Date.now(); x.diubahOleh = sesi.username; x.versi = Number(x.versi || 0) + 1;
  hitungStatus_(x, jumlahCekTerbuka_(x.id));
  perbarui_('Profil', x);
  catat_(sesi, 'PROFIL_HP', 'Profil', x.id, x.nama, { lama: { hp: lama }, baru: { hp: hp } });
  return { profil: bersihkan_(x) };
}
/* riwayat keberangkatan satu profil (label, poin, portal); grup yang diarsipkan dilewati */
function riwayatProfil_(profilId) {
  const ps = ambilBanyak_('Peserta', 'profilId', profilId);
  if (!ps.length) return [];
  const g = {}; bacaKolom_('Grup', ['id', 'tanggal', 'arsip']).forEach(function (x) { g[x.id] = x; });
  return ps.filter(function (s) { return !g[s.grupId] || g[s.grupId].arsip !== 'YA'; })
    .map(function (s) { return { tanggal: (g[s.grupId] || {}).tanggal || '', peran: s.peran, grupId: s.grupId, pesertaId: s.id }; });
}

/* ---------------- keluarga ----------------
 * baris (profilId=A, jenis=J, terkaitId=B): "B adalah J dari A". Kebalikan dihitung saat tampil. */
function hubunganTambah_(p, sesi) {
  const a = ambil_('Profil', p.profilId), b = ambil_('Profil', p.terkaitId);
  if (!a || !b) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (a.id === b.id) throw galat_('VALIDATION', 'Pilih orang lain.');
  if (Bersama.HUBUNGAN.indexOf(p.jenis) < 0) throw galat_('VALIDATION', 'Jenis hubungan tidak dikenal.', { jenis: 'Pilih hubungan.' });
  const ada = ambilBanyak_('Hubungan', 'profilId', a.id).concat(ambilBanyak_('Hubungan', 'profilId', b.id))
    .some(function (h) { return (h.profilId === a.id && h.terkaitId === b.id) || (h.profilId === b.id && h.terkaitId === a.id); });
  if (ada) throw galat_('VALIDATION', 'Hubungan antara keduanya sudah tercatat.');
  const row = { id: uid_('HUB-'), profilId: a.id, jenis: p.jenis, terkaitId: b.id, keterangan: String(p.keterangan || '').slice(0, 120),
    dibuat: stempel_(), oleh: sesi.username, diubah: Date.now() };
  tambah_('Hubungan', [row]);
  catat_(sesi, 'KELUARGA_TAUT', 'Profil', a.id, b.nama + ' adalah ' + p.jenis + ' dari ' + a.nama);
  return { hubungan: bersihkan_(row) };
}
function hubunganHapus_(p, sesi) {
  const h = ambil_('Hubungan', wajib_(p.id, 'ID hubungan kosong.'));
  if (!h) throw galat_('NOT_FOUND', 'Hubungan tidak ditemukan.');
  hapusBanyak_('Hubungan', 'id', [h.id]);
  catat_(sesi, 'KELUARGA_LEPAS', 'Profil', h.profilId, 'Hubungan ' + h.jenis + ' dengan ' + h.terkaitId + ' dilepas');
  return { id: h.id };
}

/* ===== 06_Grup.gs ===== */
/* =====================================================================
 * 06_Grup.gs — grup keberangkatan & peserta
 * ===================================================================== */
const ISIAN_GRUP = ['nama', 'tanggal', 'tanggalPulang', 'jenisPaket', 'maskapai', 'penerbangan', 'hotelMakkah', 'hotelMadinah', 'tourLeader', 'muthawwif', 'linkOneDrive', 'catatan', 'penerbanganTabel', 'hotelTabel'];
const ISIAN_GRUP_LAMA = ['hotel', 'pic'];   /* kolom v1.0: disimpan apa adanya, tidak diubah dari formulir baru */

/* Tour Leader / Muthawwif: daftar {id (profil jamaah, boleh kosong), nama, hp} disimpan sebagai JSON */
function bacaPetugas_(v, label, f, k) {
  if (v === undefined) return undefined;
  let a = v;
  if (typeof a === 'string') { if (!a.trim()) return ''; try { a = JSON.parse(a); } catch (e) { f[k] = label + ' tidak terbaca.'; return ''; } }
  if (!Array.isArray(a)) { f[k] = label + ' tidak terbaca.'; return ''; }
  if (a.length > 6) { f[k] = label + ' maksimal 6 orang.'; return ''; }
  const out = [];
  a.forEach(function (x) {
    x = x || {};
    const id = String(x.id || '').trim(), hpMentah = String(x.hp || '').trim(), hp = hpMentah ? Bersama.normHp(hpMentah) : '';
    let nama = String(x.nama || '').replace(/\s+/g, ' ').trim().slice(0, 80);
    if (id) {
      const prof = ambil_('Profil', id);
      if (!prof) { f[k] = 'Profil ' + id + ' tidak ditemukan.'; return; }
      nama = prof.nama;
    }
    if (!nama) return;
    if (hpMentah && !Bersama.hpValid(hpMentah)) { f[k] = 'Nomor HP ' + nama + ' tidak valid.'; return; }
    out.push(id ? { id: id, nama: nama } : { nama: nama.toUpperCase(), hp: hp });
  });
  return out.length ? JSON.stringify(out) : '';
}
/* Jadwal penerbangan & hotel: daftar baris disimpan sebagai JSON.
 * Waktu ditulis "YYYY-MM-DD HH:mm" (jam boleh kosong). */
const ARAH_TERBANG = ['BERANGKAT', 'KEMBALI'];
function bacaWaktu_(v, f, k, label) {
  const t = String(v == null ? '' : v).trim();
  if (!t) return '';
  const m = /^(\d{4}-\d{2}-\d{2})(?:[ T](\d{2}:\d{2}))?$/.exec(t);
  if (!m || !Bersama.parseTanggal(m[1])) { f[k] = label + ' tidak sah.'; return ''; }
  return m[1] + (m[2] ? ' ' + m[2] : '');
}
function bacaJadwal_(v, jenis, f, k) {
  if (v === undefined) return undefined;
  let a = v;
  if (typeof a === 'string') { if (!a.trim()) return ''; try { a = JSON.parse(a); } catch (e) { f[k] = 'Tabel tidak terbaca.'; return ''; } }
  if (!Array.isArray(a)) { f[k] = 'Tabel tidak terbaca.'; return ''; }
  if (a.length > 10) { f[k] = 'Maksimal 10 baris.'; return ''; }
  const teks = function (x, n) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().slice(0, n); };
  const out = [];
  a.forEach(function (x) {
    x = x || {};
    if (jenis === 'terbang') {
      const r = { maskapai: teks(x.maskapai, 40), nomor: teks(x.nomor, 14).toUpperCase(),
        arah: ARAH_TERBANG.indexOf(String(x.arah || '').toUpperCase()) > -1 ? String(x.arah).toUpperCase() : 'BERANGKAT',
        sektor: teks(x.sektor, 24).toUpperCase(), berangkat: bacaWaktu_(x.berangkat, f, k, 'Waktu berangkat'), tiba: bacaWaktu_(x.tiba, f, k, 'Waktu tiba') };
      if (r.maskapai || r.nomor || r.sektor || r.berangkat) out.push(r);
    } else {
      const r = { nama: teks(x.nama, 80), lokasi: teks(x.lokasi, 40), masuk: bacaWaktu_(x.masuk, f, k, 'Waktu check-in'), keluar: bacaWaktu_(x.keluar, f, k, 'Waktu check-out') };
      if (r.masuk && r.keluar && r.keluar.slice(0, 10) < r.masuk.slice(0, 10)) f[k] = 'Check-out tidak boleh sebelum check-in.';
      if (r.nama || r.lokasi || r.masuk) out.push(r);
    }
  });
  return out.length ? JSON.stringify(out) : '';
}
/* kolom lama (maskapai, penerbangan, hotelMakkah, hotelMadinah) tetap diisi dari tabel,
 * supaya manifest dan dokumen lama tidak berubah bentuknya */
function turunkanDariTabel_(g) {
  const tb = jsonAman_(g.penerbanganTabel, []) || [];
  if (tb.length) {
    const brkt = tb.filter(function (r) { return r.arah === 'BERANGKAT'; })[0] || tb[0];
    const mas = tb.map(function (r) { return r.maskapai; }).filter(function (x, i, a) { return x && a.indexOf(x) === i; });
    g.maskapai = mas.join(' / ').slice(0, 80);
    g.penerbangan = tb.map(function (r) { return r.nomor; }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }).join(' / ').slice(0, 80) || String(brkt.nomor || '');
  }
  const ht = jsonAman_(g.hotelTabel, []) || [];
  if (ht.length) {
    const cari = function (re) { const r = ht.filter(function (x) { return re.test(String(x.lokasi || '').toUpperCase()); })[0]; return r ? r.nama : ''; };
    const mk = cari(/MAK|MEK/), md = cari(/MAD/);
    if (mk) g.hotelMakkah = mk;
    if (md) g.hotelMadinah = md;
  }
}
const ISIAN_PESERTA = ['peran', 'paket', 'kamar', 'hubungan', 'visaNo', 'visaTgl', 'siskopatuh', 'polis', 'icv', 'diajakOleh', 'hadir', 'bagasi', 'kabin', 'keterangan'];

function grupSimpan_(p, sesi) {
  const d = p.data || {}, id = String(d.id || '');
  const o = {};
  const f = {};
  const JSONKAN = { tourLeader: 1, muthawwif: 1, penerbanganTabel: 1, hotelTabel: 1 };
  ISIAN_GRUP.forEach(function (k) { if (d[k] !== undefined && !JSONKAN[k]) o[k] = String(d[k] == null ? '' : d[k]).trim(); });
  const tl = bacaPetugas_(d.tourLeader, 'Tour Leader', f, 'tourLeader'), mu = bacaPetugas_(d.muthawwif, 'Muthawwif', f, 'muthawwif');
  if (tl !== undefined) o.tourLeader = tl;
  if (mu !== undefined) o.muthawwif = mu;
  const jt = bacaJadwal_(d.penerbanganTabel, 'terbang', f, 'penerbanganTabel'), jh = bacaJadwal_(d.hotelTabel, 'hotel', f, 'hotelTabel');
  if (jt !== undefined) o.penerbanganTabel = jt;
  if (jh !== undefined) o.hotelTabel = jh;
  if (o.tanggal !== undefined) o.tanggal = Bersama.parseTanggal(o.tanggal);
  if (o.tanggalPulang !== undefined) o.tanggalPulang = Bersama.parseTanggal(o.tanggalPulang, true);
  let lama = null, g;
  if (id) {
    lama = ambil_('Grup', id);
    if (!lama) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
    if (p.versi != null && Number(p.versi) !== Number(lama.versi)) throw galat_('CONFLICT', 'Grup ini baru saja diubah oleh ' + (lama.diubahOleh || 'staf lain') + '. Muat ulang lalu ulangi.');
    g = Object.assign({}, lama, o);
  } else g = o;
  if (!String(g.nama || '').trim()) f.nama = 'Nama grup wajib diisi.';
  if (!g.tanggal) f.tanggal = 'Tanggal berangkat wajib diisi.';
  if (g.tanggalPulang && g.tanggal && g.tanggalPulang < g.tanggal) f.tanggalPulang = 'Tanggal pulang tidak boleh sebelum tanggal berangkat.';
  if (g.linkOneDrive && !/^https?:\/\//i.test(g.linkOneDrive)) f.linkOneDrive = 'Tautan harus diawali https://';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  turunkanDariTabel_(g);
  g.tahun = g.tanggal.slice(0, 4);
  g.diubah = Date.now(); g.diubahOleh = sesi.username; g.versi = Number(lama ? lama.versi : 0) + 1;
  if (!lama) { g.id = seq_('GRP', 'GRP-', 4); g.dibuat = stempel_(); g.arsip = ''; g.berkasAda = ''; g.berkasTanda = ''; tambah_('Grup', [g]); }
  else {
    perbarui_('Grup', g);
    if (g.folderId && (lama.nama !== g.nama || lama.tanggal !== g.tanggal)) {
      try { DriveApp.getFolderById(g.folderId).setName(g.tanggal + ' ' + g.nama.toUpperCase()); } catch (e) { }
    }
  }
  catat_(sesi, lama ? 'GRUP_UBAH' : 'GRUP_BARU', 'Grup', g.id, g.nama, lama ? selisih_(lama, g, ISIAN_GRUP) : null);
  return { grup: bersihkan_(g) };
}

function grupArsip_(p, sesi) {
  const g = ambil_('Grup', wajib_(p.id, 'ID grup kosong.'));
  if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  g.arsip = p.arsip === false ? '' : 'YA'; g.diubah = Date.now(); g.diubahOleh = sesi.username; g.versi = Number(g.versi || 0) + 1;
  perbarui_('Grup', g);
  catat_(sesi, g.arsip ? 'GRUP_ARSIP' : 'GRUP_PULIH', 'Grup', g.id, g.nama);
  return { grup: bersihkan_(g) };
}

/* hapus permanen (Operational): grup, pesertanya, berkas arsipnya, dan temuan Perlu Dicek-nya.
 * Isi data yang dihapus dicatat di Log agar masih bisa ditelusuri. */
function grupHapus_(p, sesi) {
  const g = ambil_('Grup', wajib_(p.id, 'ID grup kosong.'));
  if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  const ps = ambilBanyak_('Peserta', 'grupId', g.id);
  if (ps.length && !p.ikutPeserta) throw galat_('VALIDATION', 'Grup ini masih berisi ' + ps.length + ' peserta. Setujui penghapusan peserta terlebih dahulu.');
  const bk = ambilBanyak_('Berkas', 'pemilikId', g.id).filter(function (b) { return b.pemilik === 'GRUP'; });
  const cek = ambilBanyak_('PerluDicek', 'grupId', g.id);
  bk.forEach(function (b) { try { DriveApp.getFileById(b.fileId).setTrashed(true); } catch (e) { } });
  if (bk.length) hapusBanyak_('Berkas', 'id', bk.map(function (b) { return b.id; }));
  if (ps.length) hapusBanyak_('Peserta', 'id', ps.map(function (s) { return s.id; }));
  if (cek.length) hapusBanyak_('PerluDicek', 'id', cek.map(function (c) { return c.id; }));
  if (g.folderId) { try { DriveApp.getFolderById(g.folderId).setTrashed(true); } catch (e) { } }
  hapusBanyak_('Grup', 'id', [g.id]);
  catat_(sesi, 'GRUP_HAPUS', 'Grup', g.id, 'Grup ' + g.nama + ' dihapus permanen (' + ps.length + ' peserta, ' + bk.length + ' berkas)',
    { lama: { grup: bersihkan_(g), peserta: ps.map(function (s) { return { profilId: s.profilId, peran: s.peran }; }) } });
  return { id: g.id, peserta: ps.length, berkas: bk.length };
}

function pesertaTambah_(p, sesi) {
  const g = ambil_('Grup', wajib_(p.grupId, 'Grup belum dipilih.'));
  if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  const ids = (p.profilIds || []).map(String).filter(Boolean);
  if (!ids.length) throw galat_('VALIDATION', 'Pilih minimal satu jamaah.');
  const peran = Bersama.PERAN.indexOf(p.peran) > -1 ? p.peran : 'JAMAAH';
  const sudah = {}; ambilBanyak_('Peserta', 'grupId', g.id).forEach(function (s) { sudah[s.profilId] = 1; });
  const now = Date.now(), baru = [], lewat = [];
  ids.forEach(function (pid) {
    if (sudah[pid]) { lewat.push(pid); return; }
    if (!ambil_('Profil', pid)) { lewat.push(pid); return; }
    sudah[pid] = 1;
    baru.push({ id: uid_('PST-'), grupId: g.id, profilId: pid, peran: peran, paket: g.jenisPaket || '', dibuat: stempel_(), diubah: now });
  });
  tambah_('Peserta', baru);
  if (baru.length) catat_(sesi, 'PESERTA_TAMBAH', 'Grup', g.id, baru.length + ' peserta ditambahkan ke ' + g.nama);
  return { peserta: baru.map(bersihkan_), dilewati: lewat };
}

function pesertaSimpan_(p, sesi) {
  const d = p.data || {}, s = ambil_('Peserta', wajib_(d.id, 'ID peserta kosong.'));
  if (!s) throw galat_('NOT_FOUND', 'Peserta tidak ditemukan.');
  const lama = Object.assign({}, s);
  ISIAN_PESERTA.forEach(function (k) { if (d[k] !== undefined) s[k] = String(d[k] == null ? '' : d[k]).trim(); });
  if (Bersama.PERAN.indexOf(s.peran) < 0) s.peran = 'JAMAAH';
  if (s.visaTgl) s.visaTgl = Bersama.parseTanggal(s.visaTgl) || s.visaTgl;
  if (s.diajakOleh && !ambil_('Profil', s.diajakOleh)) throw galat_('VALIDATION', 'Profil pengajak tidak ditemukan.', { diajakOleh: 'Tidak ditemukan.' });
  s.diubah = Date.now();
  perbarui_('Peserta', s);
  catat_(sesi, 'PESERTA_UBAH', 'Grup', s.grupId, 'Data peserta ' + s.profilId, selisih_(lama, s, ISIAN_PESERTA));
  return { peserta: bersihkan_(s) };
}

function pesertaHapus_(p, sesi) {
  const s = ambil_('Peserta', wajib_(p.id, 'ID peserta kosong.'));
  if (!s) throw galat_('NOT_FOUND', 'Peserta tidak ditemukan.');
  hapusBanyak_('Peserta', 'id', [s.id]);
  catat_(sesi, 'PESERTA_HAPUS', 'Grup', s.grupId, 'Peserta ' + s.profilId + ' dikeluarkan dari grup');
  return { id: s.id };
}

/* ===== 07_Berkas.gs ===== */
/* =====================================================================
 * 07_Berkas.gs — foto & berkas jamaah, arsip dokumen grup (Google Drive)
 * Berkas TIDAK memakai link publik. Isi berkas hanya keluar lewat API
 * setelah sesi diperiksa. Mengganti berkas tidak menghapus versi lama.
 * ===================================================================== */
function folderProp_(kunci) {
  const id = prop_('FOLDER_' + kunci);
  if (!id) throw galat_('SETUP', 'Folder ' + kunci + ' belum disiapkan. Jalankan setupAppEnvironment().');
  return DriveApp.getFolderById(id);
}
function subfolder_(induk, nama) {
  const it = induk.getFoldersByName(nama);
  return it.hasNext() ? it.next() : induk.createFolder(nama);
}
/* dipanggil DI DALAM kunci: membuat folder pemilik bila belum ada & menyimpan folderId */
function pastikanFolder_(pemilik, row) {
  if (row.folderId) { try { return DriveApp.getFolderById(row.folderId); } catch (e) { } }
  let f;
  if (pemilik === 'PROFIL') f = folderProp_('PROFIL').createFolder(row.id + ' ' + String(row.nama).toUpperCase());
  else f = subfolder_(folderProp_('GRUP'), row.tahun || String(row.tanggal).slice(0, 4)).createFolder(row.tanggal + ' ' + String(row.nama).toUpperCase());
  row.folderId = f.getId();
  const tabel = pemilik === 'PROFIL' ? 'Profil' : 'Grup';
  sh_(tabel).getRange(row._r, hdr_(tabel).idx.folderId + 1).setValue(row.folderId);
  return f;
}

function namaBerkas_(pemilik, jenis, row, namaAsli, ket) {
  const nama = String(row.nama || '').toUpperCase();
  const asli = String(namaAsli || '').replace(/\.[a-z0-9]{2,5}$/i, '').replace(/[\\\/:*?"<>|]+/g, ' ').trim();
  if (pemilik === 'PROFIL') {
    if (jenis === 'LAINNYA') return ('LAINNYA ' + (ket || asli || '') + ' ' + nama).replace(/\s+/g, ' ').trim();
    return jenis + ' ' + nama;
  }
  const label = (Bersama.BERKAS_GRUP[jenis] || jenis).toUpperCase();
  return (label + ' - ' + (asli || nama)).slice(0, 180);
}

function berkasUnggah_(p, sesi) {
  const pemilik = p.pemilik === 'GRUP' ? 'GRUP' : 'PROFIL', jenis = String(p.jenis || '').toUpperCase();
  const daftar = pemilik === 'PROFIL' ? Bersama.BERKAS_PROFIL : Bersama.BERKAS_GRUP;
  if (!daftar[jenis]) throw galat_('VALIDATION', 'Jenis berkas tidak dikenal.');
  const mime = String(p.mime || '');
  if (!MIME_BOLEH[mime]) throw galat_('VALIDATION', 'Format berkas harus JPG, PNG, atau PDF.');
  if (jenis === 'FOTO' && mime === 'application/pdf') throw galat_('VALIDATION', 'Foto harus berupa gambar JPG atau PNG.');
  const bytes = Utilities.base64Decode(String(p.data || ''));
  if (!bytes.length) throw galat_('VALIDATION', 'Berkas kosong.');
  if (bytes.length > BATAS_BERKAS) throw galat_('VALIDATION', 'Ukuran berkas melebihi 10 MB.');
  const tabel = pemilik === 'PROFIL' ? 'Profil' : 'Grup';

  /* 1) folder pemilik (di dalam kunci, agar tidak dobel) */
  let row, folder;
  denganKunci_(function () {
    row = ambil_(tabel, wajib_(p.pemilikId, 'Pemilik berkas kosong.'));
    if (!row) throw galat_('NOT_FOUND', (pemilik === 'PROFIL' ? 'Profil' : 'Grup') + ' tidak ditemukan.');
    folder = pastikanFolder_(pemilik, row);
    if (pemilik === 'GRUP') folder = subfolder_(folder, Bersama.BERKAS_GRUP[jenis]);
  });

  /* 2) tulis berkas ke Drive (di luar kunci: bisa beberapa detik) */
  const nama = namaBerkas_(pemilik, jenis, row, p.namaAsli, p.keterangan) + '.' + MIME_BOLEH[mime];
  const file = folder.createFile(Utilities.newBlob(bytes, mime, nama));
  let kecilId = '';
  if (jenis === 'FOTO' && p.kecil) {
    try {
      const kb = Utilities.base64Decode(String(p.kecil));
      if (kb.length && kb.length < 200 * 1024) kecilId = folderProp_('KECIL').createFile(Utilities.newBlob(kb, 'image/jpeg', row.id + ' ' + Date.now() + '.jpg')).getId();
    } catch (e) { }
  }

  /* 3) catat ke sheet */
  return denganKunci_(function () {
    const now = Date.now(), satuSaja = pemilik === 'PROFIL' && jenis !== 'LAINNYA';
    let versi = 1;
    if (satuSaja) {
      const lama = ambilBanyak_('Berkas', 'pemilikId', row.id).filter(function (b) { return b.pemilik === pemilik && b.jenis === jenis && b.aktif === 'YA'; });
      lama.forEach(function (b) {
        versi = Math.max(versi, Number(b.versi || 1) + 1);
        b.aktif = 'TIDAK'; b.diubah = now;
        try { DriveApp.getFileById(b.fileId).setName(String(b.nama).replace(/(\.[a-z]+)$/i, ' (versi ' + (b.versi || 1) + ')$1')); } catch (e) { }
      });
      if (lama.length) perbaruiBanyak_('Berkas', lama);
    }
    const bk = { id: uid_('BRK-'), pemilik: pemilik, pemilikId: row.id, jenis: jenis, nama: nama, fileId: file.getId(), mime: mime,
      ukuran: bytes.length, versi: versi, aktif: 'YA', keterangan: String(p.keterangan || '').slice(0, 120), dibuat: stempel_(), oleh: sesi.username, diubah: now };
    tambah_('Berkas', [bk]);
    const pemilikRow = ambil_(tabel, row.id), ada = Bersama.berkasAda(pemilikRow);
    if (ada.indexOf(jenis) < 0) ada.push(jenis);
    pemilikRow.berkasAda = ada.join(','); pemilikRow.diubah = now; pemilikRow.diubahOleh = sesi.username;
    if (pemilik === 'PROFIL') {
      if (jenis === 'FOTO') { pemilikRow.fotoId = file.getId(); pemilikRow.fotoKecilId = kecilId; pemilikRow.fotoSumber = 'UNGGAH'; }
      pemilikRow.versi = Number(pemilikRow.versi || 0) + 1;
      hitungStatus_(pemilikRow, jumlahCekTerbuka_(pemilikRow.id));
    }
    perbarui_(tabel, pemilikRow);
    catat_(sesi, 'BERKAS_UNGGAH', pemilik === 'PROFIL' ? 'Profil' : 'Grup', row.id, nama);
    const out = { berkas: bersihkan_(bk) };
    out[pemilik === 'PROFIL' ? 'profil' : 'grup'] = bersihkan_(pemilikRow);
    return out;
  });
}

function cekAksesPemilik_(sesi, pemilik, pemilikId) {
  if (sesi.peran !== 'RM' || pemilik !== 'PROFIL') return;
  const x = ambil_('Profil', pemilikId);
  if (!x || !bolehLihatProfil_(sesi, x, riwayatProfil_(x.id))) throw galat_('FORBIDDEN', 'Berkas ini di luar akses Anda.');
}

function berkasDaftar_(p, sesi) {
  const pemilik = p.pemilik === 'GRUP' ? 'GRUP' : 'PROFIL';
  cekAksesPemilik_(sesi, pemilik, p.pemilikId);
  return ambilBanyak_('Berkas', 'pemilikId', wajib_(p.pemilikId, 'Pemilik kosong.'))
    .filter(function (b) { return b.pemilik === pemilik; })
    .map(bersihkan_)
    .sort(function (a, b) { return Number(b.diubah) - Number(a.diubah); });
}

/* Tandai satu jenis berkas "ada" meski tidak diunggah (catatan opsional), atau batalkan tandanya.
 * Tanda ikut dihitung di kelengkapan (berkasAda) dan tetap terlihat berbeda dari berkas terunggah. */
function berkasTandai_(p, sesi) {
  const pemilik = p.pemilik === 'GRUP' ? 'GRUP' : 'PROFIL', tabel = pemilik === 'GRUP' ? 'Grup' : 'Profil';
  const daftar = pemilik === 'GRUP' ? Bersama.BERKAS_GRUP : Bersama.BERKAS_PROFIL, jenis = String(p.jenis || '').toUpperCase();
  if (!daftar[jenis] || jenis === 'LAINNYA') throw galat_('VALIDATION', 'Jenis berkas tidak dikenal.');
  const row = ambil_(tabel, wajib_(p.pemilikId, 'Pemilik kosong.'));
  if (!row) throw galat_('NOT_FOUND', pemilik === 'GRUP' ? 'Grup tidak ditemukan.' : 'Profil tidak ditemukan.');
  const tanda = Bersama.berkasTanda(row), now = Date.now(), catatan = String(p.catatan || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  let ada = Bersama.berkasAda(row);
  const hapus = p.ada === false;
  if (hapus) {
    if (!tanda[jenis]) return pemilik === 'GRUP' ? { grup: bersihkan_(row) } : { profil: bersihkan_(row) };
    delete tanda[jenis];
    const adaFile = ambilBanyak_('Berkas', 'pemilikId', row.id).some(function (b) { return b.pemilik === pemilik && b.jenis === jenis && b.aktif === 'YA'; }) || (jenis === 'FOTO' && row.fotoId);
    if (!adaFile) ada = ada.filter(function (j) { return j !== jenis; });
  } else {
    tanda[jenis] = { c: catatan, u: sesi.username, w: now };
    if (ada.indexOf(jenis) < 0) ada.push(jenis);
  }
  row.berkasTanda = Object.keys(tanda).length ? JSON.stringify(tanda) : '';
  row.berkasAda = ada.join(',');
  row.diubah = now; row.diubahOleh = sesi.username; row.versi = Number(row.versi || 0) + 1;
  if (pemilik === 'PROFIL') hitungStatus_(row, jumlahCekTerbuka_(row.id));
  perbarui_(tabel, row);
  catat_(sesi, hapus ? 'BERKAS_TANDA_BATAL' : 'BERKAS_TANDA', tabel, row.id, daftar[jenis] + (hapus ? ': tanda "ada tanpa berkas" dibatalkan' : ' ditandai ada tanpa berkas' + (catatan ? ' (' + catatan + ')' : '')));
  return pemilik === 'GRUP' ? { grup: bersihkan_(row) } : { profil: bersihkan_(row) };
}

function berkasTerbaru_() {
  const n = jumlahBaris_('Berkas'); if (!n) return [];
  const h = hdr_('Berkas'), awal = Math.max(2, n + 2 - 40);
  const v = sh_('Berkas').getRange(awal, 1, n + 2 - awal, h.list.length).getValues();
  return v.map(function (r) { return keObj_(h, r); }).filter(function (b) { return b.aktif === 'YA'; })
    .sort(function (a, b) { return Number(b.diubah) - Number(a.diubah); }).slice(0, 12).map(bersihkan_);
}

function berkasAmbil_(p, sesi) {
  const b = ambil_('Berkas', wajib_(p.id, 'ID berkas kosong.'));
  if (!b) throw galat_('NOT_FOUND', 'Berkas tidak ditemukan.');
  cekAksesPemilik_(sesi, b.pemilik, b.pemilikId);
  const blob = DriveApp.getFileById(b.fileId).getBlob();
  if (p.unduh) catat_(sesi, 'BERKAS_UNDUH', b.pemilik === 'PROFIL' ? 'Profil' : 'Grup', b.pemilikId, b.nama);
  return { id: b.id, nama: b.nama, mime: b.mime || blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

function berkasNonaktif_(p, sesi) {
  const b = ambil_('Berkas', wajib_(p.id, 'ID berkas kosong.'));
  if (!b) throw galat_('NOT_FOUND', 'Berkas tidak ditemukan.');
  const now = Date.now();
  b.aktif = 'TIDAK'; b.diubah = now;
  perbarui_('Berkas', b);
  const tabel = b.pemilik === 'PROFIL' ? 'Profil' : 'Grup', row = ambil_(tabel, b.pemilikId);
  if (row) {
    const masih = ambilBanyak_('Berkas', 'pemilikId', row.id).some(function (x) { return x.pemilik === b.pemilik && x.jenis === b.jenis && x.aktif === 'YA'; });
    if (!masih) {
      if (!Bersama.berkasTanda(row)[b.jenis]) row.berkasAda = Bersama.berkasAda(row).filter(function (j) { return j !== b.jenis; }).join(',');
      if (b.jenis === 'FOTO' && row.fotoId === b.fileId) { row.fotoId = ''; row.fotoKecilId = ''; row.fotoSumber = ''; }
    }
    row.diubah = now; row.diubahOleh = sesi.username;
    if (tabel === 'Profil') { row.versi = Number(row.versi || 0) + 1; hitungStatus_(row, jumlahCekTerbuka_(row.id)); }
    perbarui_(tabel, row);
  }
  catat_(sesi, 'BERKAS_ARSIP', tabel, b.pemilikId, b.nama);
  const out = { berkas: bersihkan_(b) };
  if (row) out[tabel === 'Profil' ? 'profil' : 'grup'] = bersihkan_(row);
  return out;
}

/* foto kecil untuk avatar. Hanya ID foto yang tercatat di Profil yang boleh diambil. */
function fotoAmbil_(p) {
  const ids = (p.ids || []).map(String).filter(Boolean).slice(0, 40);
  if (!ids.length) return {};
  const c = CacheService.getScriptCache(), out = {};
  const dariCache = c.getAll(ids.map(function (i) { return 'ft_' + i; }));
  const perlu = ids.filter(function (i) { if (dariCache['ft_' + i]) { out[i] = dariCache['ft_' + i]; return false; } return true; });
  if (!perlu.length) return out;
  const izin = izinFoto_();
  const simpan = {};
  perlu.forEach(function (id) {
    if (!izin[id]) return;
    try {
      const f = DriveApp.getFileById(id);
      let blob = f.getSize() < 250 * 1024 ? f.getBlob() : f.getThumbnail();
      if (!blob) return;
      const url = 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
      if (url.length < 95000) simpan['ft_' + id] = url;
      out[id] = url;
    } catch (e) { }
  });
  if (Object.keys(simpan).length) c.putAll(simpan, 21600);
  return out;
}
function izinFoto_() {
  const k = 'izinfoto_' + prop_('REVT_Profil', 0), c = CacheService.getScriptCache();
  const ada = CacheX.get(k); if (ada) return ada;
  const o = {};
  bacaKolom_('Profil', ['fotoId', 'fotoKecilId']).forEach(function (x) { if (x.fotoId) o[x.fotoId] = 1; if (x.fotoKecilId) o[x.fotoKecilId] = 1; });
  CacheX.put(k, o, 3600);
  return o;
}

/* cache besar dipecah per 50 ribu karakter (batas CacheService 100 KB per nilai) */
const CacheX = {
  SZ: 50000,
  get: function (key) {
    try {
      const c = CacheService.getScriptCache(), head = c.get(key);
      if (head == null) return null;
      if (head.indexOf('__chunks:') !== 0) return JSON.parse(head);
      const n = +head.slice(9), keys = [];
      for (let i = 0; i < n; i++) keys.push(key + '#' + i);
      const parts = c.getAll(keys);
      let s = '';
      for (let i = 0; i < n; i++) { if (parts[keys[i]] == null) return null; s += parts[keys[i]]; }
      return JSON.parse(s);
    } catch (e) { return null; }
  },
  put: function (key, val, ttl) {
    try {
      const s = JSON.stringify(val), c = CacheService.getScriptCache();
      if (s.length <= this.SZ) { c.put(key, s, ttl); return true; }
      const n = Math.ceil(s.length / this.SZ);
      if (n > 40) return false;
      const m = {};
      for (let i = 0; i < n; i++) m[key + '#' + i] = s.substr(i * this.SZ, this.SZ);
      c.putAll(m, ttl);
      c.put(key, '__chunks:' + n, ttl);
      return true;
    } catch (e) { return false; }
  }
};

/* ===== 08_Impor.gs ===== */
/* =====================================================================
 * 08_Impor.gs — impor Excel tanpa template (sisi server)
 * Browser membaca & memilah berkas; server memeriksa ulang (anti-ganda),
 * menulis per 50 baris, dan mencatat jejak agar impor bisa dibatalkan.
 * Kelompok: BARU · ADA (sudah ada) · BEDA (berbeda) · CEK (perlu dicek)
 * ===================================================================== */
function imporMulai_(p, sesi) {
  const id = uid_('IMP-');
  if (p.grupId && !ambil_('Grup', p.grupId)) throw galat_('NOT_FOUND', 'Grup tujuan tidak ditemukan.');
  tambah_('Impor', [{ id: id, berkas: String(p.berkas || '').slice(0, 200), sheet: String(p.sheet || '').slice(0, 100), grupId: p.grupId || '',
    petaKolom: JSON.stringify(p.petaKolom || {}), ringkasan: JSON.stringify({ total: p.total || 0 }), status: 'BERJALAN',
    dibuat: stempel_(), oleh: sesi.username, dibatalkan: '', diubah: Date.now() }]);
  /* judul kolom yang ditanyakan sekali, diingat untuk impor berikutnya */
  if (p.ingat && Object.keys(p.ingat).length) {
    const peta = jsonAman_(pengaturan_('petaKolom'), {});
    Object.keys(p.ingat).forEach(function (k) { if (Bersama.BIDANG[p.ingat[k]]) peta[Bersama.normJudul(k)] = p.ingat[k]; });
    pengaturanSet_('petaKolom', JSON.stringify(peta));
  }
  return { imporId: id };
}

function imporKirim_(p, sesi) {
  const imp = ambil_('Impor', wajib_(p.imporId, 'ID impor kosong.'));
  if (!imp || imp.status !== 'BERJALAN') throw galat_('VALIDATION', 'Sesi impor tidak aktif.');
  const baris = (p.baris || []).slice(0, 60), now = Date.now(), waktu = stempel_();
  const grupId = imp.grupId;

  /* indeks profil (sekali baca) */
  const idx = { nik: {}, paspor: {}, id: {} };
  bacaKolom_('Profil', ['id', 'nik', 'paspor']).forEach(function (x) {
    idx.id[x.id] = x._r;
    if (x.nik) idx.nik[x.nik] = x.id;
    if (x.paspor) idx.paspor[x.paspor] = x.id;
  });
  const diGrup = {};
  if (grupId) ambilBanyak_('Peserta', 'grupId', grupId).forEach(function (s) { diGrup[s.profilId] = 1; });

  const profilBaru = [], profilUbah = {}, pesertaBaru = [], cekBaru = [], jejak = [], hasil = [];
  const baruMap = {};
  function muatProfil(id) {
    if (profilUbah[id]) return profilUbah[id];
    if (baruMap[id]) return baruMap[id];
    const r = idx.id[id]; return r && r > 0 ? bacaBaris_('Profil', r) : null;
  }
  function tambahCek(profilId, t, data) {
    const c = { id: uid_('CEK-'), profilId: profilId || '', grupId: grupId || '', prioritas: t.prioritas || 2, kategori: t.kategori || 'DATA',
      masalah: String(t.masalah || '').slice(0, 300), nilai: String(t.nilai == null ? '' : t.nilai).slice(0, 300), data: data ? JSON.stringify(data) : '',
      status: 'TERBUKA', imporId: imp.id, dibuat: waktu, selesaiOleh: '', selesaiPada: '', diubah: now };
    cekBaru.push(c);
    jejak.push({ imporId: imp.id, aksi: 'CEK_BARU', tabel: 'PerluDicek', refId: c.id, lama: '', waktu: waktu });
    return c;
  }

  baris.forEach(function (b) {
    try {
      const d = rapikanProfil_(b.data || {}), ps = b.peserta || {};
      let aksi = b.aksi, target = null;
      if (aksi === 'CEK') {
        tambahCek('', { kategori: 'IMPOR', prioritas: 1, masalah: b.alasan || 'Identitas meragukan atau tidak lengkap', nilai: d.nama || '(tanpa nama)' },
          { data: b.data || {}, peserta: ps, grupId: grupId, baris: b.no });
        hasil.push({ no: b.no, status: 'CEK' });
        return;
      }
      /* buang isian yang melanggar aturan, simpan sebagai temuan */
      const v0 = Bersama.validasiProfil(Object.assign({ nama: d.nama || 'x' }, d));
      Object.keys(v0.galat).forEach(function (k) {
        if (k === 'nama' || d[k] === undefined) return;
        (b.temuan = b.temuan || []).push({ kategori: k === 'nik' ? 'NIK' : k === 'paspor' || /^paspor/.test(k) ? 'PASPOR' : 'DATA', prioritas: 2, masalah: v0.galat[k], nilai: d[k] });
        delete d[k];
      });
      if (aksi === 'ADA' || aksi === 'BEDA') target = b.targetId ? muatProfil(b.targetId) : null;
      if (!target) {
        /* periksa ulang ganda di server (data bisa berubah sejak dipilah di browser) */
        const gid = (d.nik && idx.nik[d.nik]) || (d.paspor && idx.paspor[d.paspor]);
        if (gid) { target = muatProfil(gid); aksi = 'ADA'; }
      }
      let prof;
      if (!target) {
        if (!d.nama) throw new Error('Nama kosong');
        prof = Object.assign({ kewarganegaraan: 'Indonesia' }, d);
        const w = Bersama.wilayah(prof.alamat, prof.nik);
        if (!prof.kabupaten) prof.kabupaten = w.kabupaten;
        if (!prof.provinsi) prof.provinsi = w.provinsi;
        prof.id = seq_('JMH', 'JMH-', 4); prof.dibuat = waktu; prof.dibuatOleh = sesi.username; prof.diubah = now; prof.diubahOleh = sesi.username;
        prof.versi = 1; prof.arsip = '';
        profilBaru.push(prof); baruMap[prof.id] = prof;
        idx.id[prof.id] = -1; if (prof.nik) idx.nik[prof.nik] = prof.id; if (prof.paspor) idx.paspor[prof.paspor] = prof.id;
        jejak.push({ imporId: imp.id, aksi: 'PROFIL_BARU', tabel: 'Profil', refId: prof.id, lama: '', waktu: waktu });
      } else {
        prof = target;
        const pilih = b.pilih || {}, lama = {}, baru = {};
        Object.keys(d).forEach(function (k) {
          const nilaiLama = String(prof[k] || ''), nilaiBaru = String(d[k] || '');
          if (!nilaiBaru || nilaiLama === nilaiBaru) return;
          if (!nilaiLama || pilih[k] === 'baru') {
            if (k === 'nik' && idx.nik[nilaiBaru] && idx.nik[nilaiBaru] !== prof.id) return;
            if (k === 'paspor' && idx.paspor[nilaiBaru] && idx.paspor[nilaiBaru] !== prof.id) return;
            lama[k] = nilaiLama; baru[k] = nilaiBaru; prof[k] = nilaiBaru;
          }
        });
        if (Object.keys(baru).length) {
          prof.diubah = now; prof.diubahOleh = sesi.username; prof.versi = Number(prof.versi || 0) + 1;
          if (prof._r) profilUbah[prof.id] = prof;
          if (baru.nik) idx.nik[baru.nik] = prof.id;
          if (baru.paspor) idx.paspor[baru.paspor] = prof.id;
          jejak.push({ imporId: imp.id, aksi: 'PROFIL_UBAH', tabel: 'Profil', refId: prof.id, lama: JSON.stringify({ lama: lama, baru: baru }), waktu: waktu });
        }
      }
      /* peserta grup */
      let statusPeserta = '';
      if (grupId) {
        if (diGrup[prof.id]) statusPeserta = 'sudah di grup';
        else {
          const peran = Bersama.PERAN.indexOf(ps.peran) > -1 ? ps.peran : 'JAMAAH';
          const s = { id: uid_('PST-'), grupId: grupId, profilId: prof.id, peran: peran, paket: ps.paket || '', kamar: ps.kamar || '',
            hubungan: ps.hubungan || '', visaNo: ps.visaNo || '', polis: ps.polis || '', icv: ps.icv || '', keterangan: ps.keterangan || '',
            imporId: imp.id, dibuat: waktu, diubah: now };
          pesertaBaru.push(s); diGrup[prof.id] = 1;
          jejak.push({ imporId: imp.id, aksi: 'PESERTA_BARU', tabel: 'Peserta', refId: s.id, lama: '', waktu: waktu });
          statusPeserta = 'masuk grup';
        }
      }
      /* temuan dari browser + pemeriksaan NIK/JK/tanggal */
      const seen = {};
      (b.temuan || []).concat(Bersama.validasiProfil(prof).temuan).forEach(function (t) {
        const k = t.kategori + '|' + t.masalah; if (seen[k]) return; seen[k] = 1;
        tambahCek(prof.id, t);
      });
      hasil.push({ no: b.no, status: aksi === 'BEDA' ? 'BEDA' : target ? 'ADA' : 'BARU', profilId: prof.id, peserta: statusPeserta });
    } catch (e) {
      hasil.push({ no: b.no, status: 'GAGAL', pesan: String(e.message || e).slice(0, 200) });
    }
  });

  /* status data: hitung temuan terbuka (lama + baru) */
  const terbuka = {};
  bacaKolom_('PerluDicek', ['profilId', 'status']).forEach(function (c) { if (c.status === 'TERBUKA' && c.profilId) terbuka[c.profilId] = (terbuka[c.profilId] || 0) + 1; });
  cekBaru.forEach(function (c) { if (c.profilId) terbuka[c.profilId] = (terbuka[c.profilId] || 0) + 1; });
  profilBaru.forEach(function (x) { hitungStatus_(x, terbuka[x.id] || 0, true); });          /* baris impor selalu masuk grup */
  Object.keys(profilUbah).forEach(function (k) { hitungStatus_(profilUbah[k], terbuka[k] || 0, true); });
  /* profil lama yang tidak berubah tetapi mendapat temuan baru → perbarui statusnya juga */
  cekBaru.forEach(function (c) {
    if (!c.profilId || profilUbah[c.profilId] || baruMap[c.profilId]) return;
    const r = idx.id[c.profilId]; if (!r || r < 0) return;
    const x = bacaBaris_('Profil', r);
    if (x.statusData !== 'PERLU_DICEK') { x.statusData = 'PERLU_DICEK'; x.diubah = now; profilUbah[x.id] = x; }
  });

  if (profilBaru.length) tambah_('Profil', profilBaru);
  const ubah = Object.keys(profilUbah).map(function (k) { return profilUbah[k]; });
  if (ubah.length) perbaruiBanyak_('Profil', ubah);
  if (pesertaBaru.length) tambah_('Peserta', pesertaBaru);
  if (cekBaru.length) tambah_('PerluDicek', cekBaru);
  if (jejak.length) tambah_('ImporJejak', jejak);
  return { hasil: hasil };
}

function imporSelesai_(p, sesi) {
  const imp = ambil_('Impor', wajib_(p.imporId, 'ID impor kosong.'));
  if (!imp) throw galat_('NOT_FOUND', 'Impor tidak ditemukan.');
  imp.status = 'SELESAI'; imp.ringkasan = JSON.stringify(p.ringkasan || {}); imp.diubah = Date.now();
  perbarui_('Impor', imp);
  const r = p.ringkasan || {};
  catat_(sesi, 'IMPOR', 'Impor', imp.id, imp.berkas + ': ' + (r.baru || 0) + ' baru, ' + (r.ada || 0) + ' sudah ada, ' + (r.beda || 0) + ' berbeda, ' + (r.cek || 0) + ' perlu dicek');
  return { impor: bersihkan_(imp) };
}

/* Batalkan impor: menarik kembali semua perubahan dari satu impor */
function imporBatal_(p, sesi) {
  const imp = ambil_('Impor', wajib_(p.imporId, 'ID impor kosong.'));
  if (!imp) throw galat_('NOT_FOUND', 'Impor tidak ditemukan.');
  if (imp.status === 'DIBATALKAN') throw galat_('VALIDATION', 'Impor ini sudah dibatalkan.');
  const jejak = ambilBanyak_('ImporJejak', 'imporId', imp.id);
  const per = { PESERTA_BARU: [], CEK_BARU: [], PROFIL_UBAH: [], PROFIL_BARU: [] };
  jejak.forEach(function (j) { if (per[j.aksi]) per[j.aksi].push(j); });
  const now = Date.now(), laporan = { peserta: 0, temuan: 0, dipulihkan: 0, dihapus: 0, diarsipkan: 0, dilewati: 0 };

  laporan.peserta = hapusBanyak_('Peserta', 'id', per.PESERTA_BARU.map(function (j) { return j.refId; }));
  laporan.temuan = hapusBanyak_('PerluDicek', 'id', per.CEK_BARU.map(function (j) { return j.refId; }));

  /* kembalikan nilai lama hanya bila belum diubah orang lain sesudah impor */
  const pulih = {};
  per.PROFIL_UBAH.slice().reverse().forEach(function (j) {
    const x = pulih[j.refId] || ambil_('Profil', j.refId); if (!x) return;
    const ch = jsonAman_(j.lama, {}), lama = ch.lama || {}, baru = ch.baru || {};
    Object.keys(baru).forEach(function (k) {
      if (String(x[k] || '') === String(baru[k])) { x[k] = lama[k] || ''; laporan.dipulihkan++; } else laporan.dilewati++;
    });
    x.diubah = now; x.diubahOleh = sesi.username; x.versi = Number(x.versi || 0) + 1;
    pulih[x.id] = x;
  });

  /* profil baru: dihapus bila belum dipakai di tempat lain, selain itu diarsipkan */
  const idBaru = per.PROFIL_BARU.map(function (j) { return j.refId; }), dipakai = {};
  if (idBaru.length) {
    const set = {}; idBaru.forEach(function (i) { set[i] = 1; });
    bacaKolom_('Peserta', ['profilId']).forEach(function (s) { if (set[s.profilId]) dipakai[s.profilId] = 1; });
    bacaKolom_('Hubungan', ['profilId', 'terkaitId']).forEach(function (h) { if (set[h.profilId]) dipakai[h.profilId] = 1; if (set[h.terkaitId]) dipakai[h.terkaitId] = 1; });
    bacaKolom_('Berkas', ['pemilikId']).forEach(function (b) { if (set[b.pemilikId]) dipakai[b.pemilikId] = 1; });
    bacaKolom_('PerluDicek', ['profilId']).forEach(function (c) { if (set[c.profilId]) dipakai[c.profilId] = 1; });
  }
  const hapus = idBaru.filter(function (i) { return !dipakai[i]; });
  idBaru.filter(function (i) { return dipakai[i]; }).forEach(function (i) {
    const x = pulih[i] || ambil_('Profil', i); if (!x) return;
    x.arsip = 'YA'; x.diubah = now; x.diubahOleh = sesi.username; x.versi = Number(x.versi || 0) + 1; pulih[i] = x; laporan.diarsipkan++;
  });
  const tulis = Object.keys(pulih).map(function (k) { return pulih[k]; }).filter(function (x) { return hapus.indexOf(x.id) < 0; });
  tulis.forEach(function (x) { hitungStatus_(x, jumlahCekTerbuka_(x.id)); });
  if (tulis.length) perbaruiBanyak_('Profil', tulis.map(function (x) { const r = cariBaris_('Profil', 'id', x.id); x._r = r; return x; }).filter(function (x) { return x._r; }));
  laporan.dihapus = hapusBanyak_('Profil', 'id', hapus);

  imp.status = 'DIBATALKAN'; imp.dibatalkan = stempel_() + ' oleh ' + sesi.username; imp.diubah = now;
  perbarui_('Impor', imp);
  catat_(sesi, 'IMPOR_BATAL', 'Impor', imp.id, imp.berkas + ': ' + laporan.dihapus + ' profil dihapus, ' + laporan.diarsipkan + ' diarsipkan, ' + laporan.peserta + ' peserta ditarik');
  return { laporan: laporan };
}

/* ===== 09_Kontak.gs ===== */
/* =====================================================================
 * 09_Kontak.gs — nomor HP & foto dari Google Kontak (People API, BACA SAJA)
 * Hanya kontak berlabel "Alumni Jamaah Umrah" atau label keberangkatan
 * (mis. 2024-SEP) yang diambil. Aplikasi tidak pernah mengubah Google Kontak.
 * ===================================================================== */
function kontakMuat_(p) {
  if (!p.segar) { const ada = CacheX.get('kontak_data'); if (ada) return ada; }
  if (typeof People === 'undefined') throw galat_('SETUP', 'Layanan People API belum diaktifkan di proyek Apps Script (Services → People API).');
  const label = {}; let tok = null;
  do {
    const r = People.ContactGroups.list({ pageSize: 1000, pageToken: tok, groupFields: 'name,groupType' });
    (r.contactGroups || []).forEach(function (g) {
      const n = g.formattedName || g.name || '';
      if (g.groupType === 'USER_CONTACT_GROUP' && (/ALUMNI\s*JAMA'?AH\s*UMRA?H/i.test(n) || Bersama.bacaLabelBerangkat(n))) label[g.resourceName] = n;
    });
    tok = r.nextPageToken;
  } while (tok);
  const kontak = []; tok = null;
  do {
    const r = People.People.Connections.list('people/me', { pageSize: 1000, pageToken: tok, personFields: 'names,phoneNumbers,memberships,photos' });
    (r.connections || []).forEach(function (c) {
      const l = (c.memberships || []).map(function (m) { return m.contactGroupMembership && m.contactGroupMembership.contactGroupResourceName; })
        .filter(function (rn) { return rn && label[rn]; }).map(function (rn) { return label[rn]; });
      if (!l.length) return;
      const hp = (c.phoneNumbers || []).map(function (x) { return Bersama.normHp(x.canonicalForm || x.value); })
        .filter(function (x, i, a) { return x && a.indexOf(x) === i; });
      const foto = (c.photos || []).filter(function (f) { return !f.default && f.url; })[0];
      kontak.push({ r: c.resourceName, n: (c.names && c.names[0] && c.names[0].displayName) || '', hp: hp, l: l, f: foto ? foto.url : '' });
    });
    tok = r.nextPageToken;
  } while (tok);
  const data = { kontak: kontak, label: Object.keys(label).map(function (k) { return label[k]; }).sort(), waktu: Date.now() };
  CacheX.put('kontak_data', data, 1800);
  return data;
}

function urlFotoUkuran_(url, s) {
  url = String(url || '');
  return /=s\d+(-c)?$/.test(url) ? url.replace(/=s\d+(-c)?$/, '=' + s) : url + '=' + s;
}
/* unduh foto kontak (besar & kecil) paralel, simpan ke Drive. Dipanggil DI LUAR kunci. */
function unduhFotoKontak_(items) {
  const req = [];
  items.forEach(function (it) { req.push({ url: urlFotoUkuran_(it.foto, 's1024'), muteHttpExceptions: true }); req.push({ url: urlFotoUkuran_(it.foto, 's256-c'), muteHttpExceptions: true }); });
  if (!req.length) return {};
  kuota_('url', req.length);
  const res = UrlFetchApp.fetchAll(req), out = {};
  items.forEach(function (it, i) {
    const besar = res[i * 2], kecil = res[i * 2 + 1];
    if (!besar || besar.getResponseCode() !== 200) return;
    out[it.profilId] = { besar: besar.getBlob(), kecil: kecil && kecil.getResponseCode() === 200 ? kecil.getBlob() : null, url: it.foto };
  });
  return out;
}
function simpanFotoKontak_(prof, f, sesi, now) {
  /* tidak menimpa foto yang diunggah manual */
  if (prof.fotoId && prof.fotoSumber && prof.fotoSumber !== 'KONTAK') return null;
  const folder = pastikanFolder_('PROFIL', prof);
  const nama = 'FOTO ' + String(prof.nama).toUpperCase() + '.jpg';
  const file = folder.createFile(f.besar.setName(nama));
  const kecilId = f.kecil ? folderProp_('KECIL').createFile(f.kecil.setName(prof.id + ' ' + now + '.jpg')).getId() : '';
  const lama = ambilBanyak_('Berkas', 'pemilikId', prof.id).filter(function (b) { return b.pemilik === 'PROFIL' && b.jenis === 'FOTO' && b.aktif === 'YA'; });
  let versi = 1;
  lama.forEach(function (b) { versi = Math.max(versi, Number(b.versi || 1) + 1); b.aktif = 'TIDAK'; b.diubah = now; });
  if (lama.length) perbaruiBanyak_('Berkas', lama);
  const bk = { id: uid_('BRK-'), pemilik: 'PROFIL', pemilikId: prof.id, jenis: 'FOTO', nama: nama, fileId: file.getId(), mime: 'image/jpeg',
    ukuran: f.besar.getBytes().length, versi: versi, aktif: 'YA', keterangan: 'Dari Google Kontak', dibuat: stempel_(), oleh: sesi.username, diubah: now };
  tambah_('Berkas', [bk]);
  prof.fotoId = file.getId(); prof.fotoKecilId = kecilId; prof.fotoSumber = 'KONTAK'; prof.kontakFoto = f.url;
  const ada = Bersama.berkasAda(prof); if (ada.indexOf('FOTO') < 0) ada.push('FOTO'); prof.berkasAda = ada.join(',');
  return bk;
}

/* setujui hasil pencocokan: isi HP (dan foto bila dipilih) */
function kontakTerapkan_(p, sesi) {
  const items = (p.items || []).slice(0, 25), rm = sesi.peran === 'RM';
  const fotoPerlu = rm ? [] : items.filter(function (it) { return it.ambilFoto && it.foto; });
  const unduhan = unduhFotoKontak_(fotoPerlu);
  return denganKunci_(function () {
    const now = Date.now(), hasil = [], profilOut = [];
    items.forEach(function (it) {
      const prof = ambil_('Profil', it.profilId);
      if (!prof) { hasil.push({ profilId: it.profilId, status: 'tidak ditemukan' }); return; }
      if (rm && !bolehLihatProfil_(sesi, prof, riwayatProfil_(prof.id))) { hasil.push({ profilId: prof.id, status: 'di luar akses' }); return; }
      const hp = Bersama.normHp(it.hp), lama = prof.hp;
      let berubah = false;
      if (hp && (!prof.hp || it.timpaHp)) { prof.hp = hp; berubah = prof.hp !== lama; }
      if (it.kontakId && prof.kontakId !== it.kontakId) { prof.kontakId = it.kontakId; berubah = true; }
      if (unduhan[prof.id] && simpanFotoKontak_(prof, unduhan[prof.id], sesi, now)) berubah = true;
      if (berubah) {
        prof.diubah = now; prof.diubahOleh = sesi.username; prof.versi = Number(prof.versi || 0) + 1;
        hitungStatus_(prof, jumlahCekTerbuka_(prof.id));
        perbarui_('Profil', prof);
        profilOut.push(bersihkan_(prof));
      }
      hasil.push({ profilId: prof.id, status: berubah ? 'diperbarui' : 'tetap' });
    });
    if (profilOut.length) catat_(sesi, 'KONTAK_TERAPKAN', 'Profil', '', profilOut.length + ' profil diperbarui dari Google Kontak');
    return { hasil: hasil, profil: profilOut };
  });
}

/* Sinkron foto: profil yang sudah tertaut ke kontak mengikuti foto terbaru di Google Kontak.
 * Foto yang diunggah manual tidak ditimpa. Diproses 15 profil per panggilan. */
function kontakSinkronFoto_(p, sesi) {
  const data = kontakMuat_({ segar: !p.lanjut });
  const peta = {}; data.kontak.forEach(function (k) { if (k.f) peta[k.r] = k.f; });
  const kandidat = bacaKolom_('Profil', ['id', 'kontakId', 'kontakFoto', 'fotoSumber', 'fotoId', 'arsip']).filter(function (x) {
    return x.kontakId && peta[x.kontakId] && x.arsip !== 'YA' && (!x.fotoId || x.fotoSumber === 'KONTAK') && x.kontakFoto !== peta[x.kontakId];
  });
  const batch = kandidat.slice(0, 15).map(function (x) { return { profilId: x.id, foto: peta[x.kontakId] }; });
  const unduhan = unduhFotoKontak_(batch);
  const diperbarui = denganKunci_(function () {
    const now = Date.now(), out = [];
    batch.forEach(function (it) {
      const prof = ambil_('Profil', it.profilId); if (!prof || !unduhan[prof.id]) return;
      if (simpanFotoKontak_(prof, unduhan[prof.id], sesi, now)) {
        prof.diubah = now; prof.diubahOleh = sesi.username; prof.versi = Number(prof.versi || 0) + 1;
        hitungStatus_(prof, jumlahCekTerbuka_(prof.id));
        perbarui_('Profil', prof); out.push(bersihkan_(prof));
      }
    });
    if (out.length) catat_(sesi, 'KONTAK_FOTO', 'Profil', '', out.length + ' foto disinkronkan dari Google Kontak');
    return out;
  });
  return { profil: diperbarui, sisa: Math.max(0, kandidat.length - batch.length) };
}

/* ===== 10_Cek.gs ===== */
/* =====================================================================
 * 10_Cek.gs — Perlu Dicek: temuan data berprioritas
 * Temuan otomatis (JK/tanggal tidak sesuai NIK, dll.) ditutup sendiri
 * bila datanya sudah diperbaiki.
 * ===================================================================== */
function sinkronTemuanOtomatis_(profilId, temuan, sesi) {
  const now = Date.now(), waktu = stempel_(), berubah = [];
  const ada = ambilBanyak_('PerluDicek', 'profilId', profilId).filter(function (c) { return c.status === 'TERBUKA' && /"auto":1/.test(c.data); });
  const kunci = function (t) { return t.kategori + '|' + t.masalah; };
  const kini = {}; (temuan || []).forEach(function (t) { kini[kunci(t)] = t; });
  ada.forEach(function (c) {
    if (kini[kunci(c)]) { delete kini[kunci(c)]; return; }
    c.status = 'SELESAI'; c.selesaiOleh = 'sistem'; c.selesaiPada = waktu; c.diubah = now; berubah.push(c);
  });
  if (berubah.length) perbaruiBanyak_('PerluDicek', berubah);
  const baru = Object.keys(kini).map(function (k) {
    const t = kini[k];
    return { id: uid_('CEK-'), profilId: profilId, grupId: '', prioritas: t.prioritas || 2, kategori: t.kategori, masalah: t.masalah,
      nilai: String(t.nilai == null ? '' : t.nilai), data: '{"auto":1}', status: 'TERBUKA', imporId: '', dibuat: waktu, selesaiOleh: '', selesaiPada: '', diubah: now };
  });
  if (baru.length) tambah_('PerluDicek', baru);
  return berubah.concat(baru);
}

/* tandai selesai / buka lagi; boleh sekaligus memperbaiki data profil */
function cekSimpan_(p, sesi) {
  const c = ambil_('PerluDicek', wajib_(p.id, 'ID temuan kosong.'));
  if (!c) throw galat_('NOT_FOUND', 'Temuan tidak ditemukan.');
  let profil = null, cekLain = [];
  if (p.perbaikan && c.profilId && Object.keys(p.perbaikan).length) {
    const r = profilSimpan_({ data: Object.assign({ id: c.profilId }, p.perbaikan) }, sesi);
    profil = r.profil; cekLain = r.cek;
  }
  const c2 = ambil_('PerluDicek', c.id);
  if (c2.status === 'TERBUKA' || p.status === 'TERBUKA') {
    c2.status = p.status === 'TERBUKA' ? 'TERBUKA' : 'SELESAI';
    c2.selesaiOleh = c2.status === 'SELESAI' ? sesi.username : ''; c2.selesaiPada = c2.status === 'SELESAI' ? stempel_() : ''; c2.diubah = Date.now();
    if (p.catatan) c2.data = JSON.stringify(Object.assign(jsonAman_(c2.data, {}), { catatan: String(p.catatan).slice(0, 300) }));
    perbarui_('PerluDicek', c2);
  }
  if (c2.profilId) profil = segarkanStatusProfil_(c2.profilId, sesi) || profil;
  catat_(sesi, c2.status === 'SELESAI' ? 'CEK_SELESAI' : 'CEK_BUKA', 'PerluDicek', c2.id, c2.masalah);
  return { cek: [bersihkan_(c2)].concat(cekLain.filter(function (x) { return x.id !== c2.id; })), profil: profil };
}
function segarkanStatusProfil_(profilId) {
  const x = ambil_('Profil', profilId); if (!x) return null;
  const s0 = x.statusData, k0 = x.skor;
  hitungStatus_(x, jumlahCekTerbuka_(profilId));
  if (x.statusData !== s0 || Number(x.skor) !== Number(k0)) { x.diubah = Date.now(); perbarui_('Profil', x); }
  return bersihkan_(x);
}

/* baris impor yang ditahan → diperbaiki lalu dimasukkan */
function cekMasukkan_(p, sesi) {
  const c = ambil_('PerluDicek', wajib_(p.id, 'ID temuan kosong.'));
  if (!c || c.kategori !== 'IMPOR') throw galat_('VALIDATION', 'Temuan ini bukan baris impor yang ditahan.');
  if (c.status !== 'TERBUKA') throw galat_('VALIDATION', 'Temuan ini sudah selesai.');
  const simpan = jsonAman_(c.data, {}), ps = simpan.peserta || {};
  let profil;
  if (p.targetId) {
    const t = ambil_('Profil', p.targetId); if (!t) throw galat_('NOT_FOUND', 'Profil tujuan tidak ditemukan.');
    const isi = { id: t.id }, d = rapikanProfil_(p.data || {});
    Object.keys(d).forEach(function (k) { if (d[k] && !String(t[k] || '').trim()) isi[k] = d[k]; });
    profil = profilSimpan_({ data: isi }, sesi).profil;
  } else {
    profil = profilSimpan_({ data: p.data || {} }, sesi).profil;
  }
  let peserta = [];
  const grupId = c.grupId || simpan.grupId;
  if (grupId && ambil_('Grup', grupId)) {
    peserta = pesertaTambah_({ grupId: grupId, profilIds: [profil.id], peran: ps.peran || 'JAMAAH' }, sesi).peserta;
    if (peserta[0] && (ps.hubungan || ps.paket || ps.keterangan)) {
      peserta[0] = pesertaSimpan_({ data: { id: peserta[0].id, hubungan: ps.hubungan || '', paket: ps.paket || peserta[0].paket, keterangan: ps.keterangan || '' } }, sesi).peserta;
    }
  }
  c.status = 'SELESAI'; c.profilId = profil.id; c.selesaiOleh = sesi.username; c.selesaiPada = stempel_(); c.diubah = Date.now();
  perbarui_('PerluDicek', c);
  catat_(sesi, 'CEK_MASUKKAN', 'Profil', profil.id, 'Baris impor yang ditahan dimasukkan');
  return { profil: segarkanStatusProfil_(profil.id) || profil, peserta: peserta, cek: [bersihkan_(c)] };
}

/* ===== 11_Jadwal.gs ===== */
/* =====================================================================
 * 11_Jadwal.gs — tugas terjadwal (pemicu waktu)
 * - ultahHarian    : ringkasan ulang tahun ke email kantor (bila dinyalakan)
 * - cadanganHarian : salinan spreadsheet ke folder Backup (simpan 14 terakhir)
 * - rawatBulanan   : bersihkan tanda tugas lama, arsipkan Log tahun lalu
 * ===================================================================== */
function daftarUltah_(hari, jumlahHari) {
  const out = [], th = +hari.slice(0, 4);
  bacaKolom_('Profil', ['id', 'nama', 'jk', 'tglLahir', 'hp', 'arsip']).forEach(function (p) {
    if (!p.tglLahir || p.arsip === 'YA') return;
    for (let i = 0; i <= jumlahHari; i++) {
      const t = Bersama.tambahHari(hari, i), u = Bersama.tglUltah(p.tglLahir, +t.slice(0, 4));
      if (u === t) { out.push({ id: p.id, nama: p.nama, hp: p.hp, tanggal: t, usia: Bersama.usia(p.tglLahir, t), jk: p.jk }); break; }
    }
  });
  return out.sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : a.nama < b.nama ? -1 : 1; });
}
function htmlUltah_(list, hari) {
  const baris = function (x) {
    return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee">' + Bersama.fmtTanggal(x.tanggal, 'pendek') + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee"><b>' +
      htmlEsc_(x.nama) + '</b> (' + x.id + ')</td><td style="padding:6px 10px;border-bottom:1px solid #eee">' + x.usia + ' tahun</td><td style="padding:6px 10px;border-bottom:1px solid #eee">' + (x.hp ? Bersama.fmtHp(x.hp) : '-') + '</td></tr>';
  };
  const ini = list.filter(function (x) { return x.tanggal === hari; }), nanti = list.filter(function (x) { return x.tanggal !== hari; });
  return '<div style="font-family:Arial,sans-serif;color:#282828"><p>Assalamu\'alaikum warahmatullahi wabarakatuh,</p>' +
    '<p>Berikut daftar jamaah yang berulang tahun. Ucapan dapat dikirim dari menu <b>Ulang Tahun</b> di aplikasi.</p>' +
    '<h3 style="color:#A98E23">Hari ini, ' + Bersama.fmtTanggal(hari, 'hari') + ' (' + ini.length + ')</h3>' +
    (ini.length ? '<table style="border-collapse:collapse;font-size:13px">' + ini.map(baris).join('') + '</table>' : '<p>Tidak ada.</p>') +
    '<h3 style="color:#A98E23">7 hari ke depan (' + nanti.length + ')</h3>' +
    (nanti.length ? '<table style="border-collapse:collapse;font-size:13px">' + nanti.map(baris).join('') + '</table>' : '<p>Tidak ada.</p>') +
    '<p style="color:#666;font-size:12px;margin-top:24px">' + APP_NAMA + ' · Perjalanan Penuh Cinta</p></div>';
}
function htmlEsc_(s) { return String(s || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

/* pemicu harian 06.00 WIB */
function ultahHarian() { pemicu_('ultahHarian', ultahHarian_); }
function ultahHarian_() {
  if (pengaturan_('emailUltahAktif') !== 'YA') return;
  const ke = pengaturan_('emailKantor'); if (!ke) return;
  const hari = Bersama.hariIni(), list = daftarUltah_(hari, 7);
  if (!list.length) return;
  kuota_('email'); MailApp.sendEmail({ to: ke, subject: 'Ulang tahun jamaah — ' + Bersama.fmtTanggal(hari, 'pendek'), htmlBody: htmlUltah_(list, hari), name: 'Rihlana Ecosystem' });
}
function ultahUji_(p, sesi) {
  const ke = pengaturan_('emailKantor');
  if (!ke) throw galat_('VALIDATION', 'Isi email kantor terlebih dahulu.');
  const hari = Bersama.hariIni(), list = daftarUltah_(hari, 7);
  kuota_('email'); MailApp.sendEmail({ to: ke, subject: '[Uji] Ulang tahun jamaah — ' + Bersama.fmtTanggal(hari, 'pendek'), htmlBody: htmlUltah_(list, hari), name: 'Rihlana Ecosystem' });
  catat_(sesi, 'ULTAH_UJI', 'Pengaturan', 'emailKantor', 'Email uji dikirim ke ' + ke);
  return { terkirim: true, ke: ke, jumlah: list.length, sisaKuota: MailApp.getRemainingDailyQuota() };
}

/* pemicu harian 02.00 WIB */
function cadanganHarian() { pemicu_('cadanganHarian', cadanganHarian_); }
function cadanganHarian_() {
  poinHarian_();                       /* Rilis 5: poin menabung, referal, repeat order dihitung ulang tiap hari */
  const folder = folderProp_('BACKUP'), nama = 'Cadangan Database ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  if (folder.getFilesByName(nama).hasNext()) return;
  DriveApp.getFileById(prop_('SPREADSHEET_ID')).makeCopy(nama, folder);
  const files = []; const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/^Cadangan Database /.test(f.getName())) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); }).slice(14).forEach(function (f) { f.setTrashed(true); });
}

/* pemicu bulanan */
function rawatBulanan() { pemicu_('rawatBulanan', rawatBulanan_); }
function rawatBulanan_() {
  denganKunci_(function () {
    aktivitasArsip_();                 /* catatan aktivitas portal sesuai masa simpan di Pengaturan */
    monArsip_();                       /* kinerja & galat sistem lebih dari 90 hari */
    /* tanda tugas lebih dari 60 hari */
    const batas = Date.now() - 60 * 864e5;
    const lama = bacaKolom_('TugasSelesai', ['kunci', 'diubah']).filter(function (x) { return Number(x.diubah) < batas; }).map(function (x) { return x.kunci; });
    if (lama.length) hapusBanyak_('TugasSelesai', 'kunci', lama);
    /* Log tahun sebelumnya dipindah ke spreadsheet arsip */
    const thIni = Utilities.formatDate(new Date(), TZ, 'yyyy');
    const semua = bacaSemua_('Log'), tua = semua.filter(function (l) { return String(l.waktu).slice(0, 4) < thIni; });
    if (tua.length > 0) {
      const th = String(tua[0].waktu).slice(0, 4), nama = 'Arsip Log ' + th;
      const it = folderProp_('BACKUP').getFilesByName(nama);
      const ss = it.hasNext() ? SpreadsheetApp.open(it.next()) : (function () {
        const s = SpreadsheetApp.create(nama); DriveApp.getFileById(s.getId()).moveTo(folderProp_('BACKUP'));
        s.getSheets()[0].getRange(1, 1, 1, SKEMA.Log.length).setValues([SKEMA.Log]); return s;
      })();
      const shA = ss.getSheets()[0], h = hdr_('Log');
      shA.getRange(shA.getLastRow() + 1, 1, tua.length, h.list.length).setValues(tua.map(function (o) { return keBaris_(h, o); }));
      const sisa = semua.filter(function (l) { return String(l.waktu).slice(0, 4) >= thIni; });
      const sh = sh_('Log'), n = jumlahBaris_('Log');
      if (sisa.length) sh.getRange(2, 1, sisa.length, h.list.length).setValues(sisa.map(function (o) { return keBaris_(h, o); }));
      sh.getRange(2 + sisa.length, 1, n - sisa.length, h.list.length).clearContent();
    }
  });
}

/* ===== 12_Pengaturan.gs ===== */
/* =====================================================================
 * 12_Pengaturan.gs — pengaturan umum, tampilan, aset (logo, font, template)
 * ===================================================================== */
let _PENG = null;
function bacaPengaturan_() {
  if (!_PENG) { _PENG = {}; bacaSemua_('Pengaturan').forEach(function (r) { _PENG[r.kunci] = r; }); }
  return _PENG;
}
function pengaturan_(k) {
  const r = bacaPengaturan_()[k];
  return r ? r.nilai : (PENGATURAN_BAWAAN[k] ? PENGATURAN_BAWAAN[k][0] : '');
}
/* dipanggil di dalam kunci */
function pengaturanSet_(k, v) {
  const p = bacaPengaturan_(), now = Date.now();
  if (p[k]) { p[k].nilai = String(v); p[k].diubah = now; perbarui_('Pengaturan', p[k]); }
  else { const r = { kunci: k, nilai: String(v), keterangan: PENGATURAN_BAWAAN[k] ? PENGATURAN_BAWAAN[k][1] : '', diubah: now }; tambah_('Pengaturan', [r]); p[k] = r; }
}

const WARNA_HEX = /^#[0-9a-fA-F]{6}$/;
function pengaturanSimpan_(p, sesi) {
  const data = p.data || {}, f = {};
  Object.keys(data).forEach(function (k) {
    if (PENGATURAN_BOLEH.indexOf(k) < 0) throw galat_('FORBIDDEN', 'Pengaturan "' + k + '" tidak boleh diubah.');
  });
  if (data.batasPasporBulan !== undefined) {
    const n = Number(data.batasPasporBulan);
    if (!(n >= 1 && n <= 24 && Math.floor(n) === n)) f.batasPasporBulan = 'Isi angka 1 sampai 24.';
  }
  if (data.emailKantor && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(data.emailKantor).trim())) f.emailKantor = 'Alamat email tidak sah.';
  if (data.urlAplikasi && !/^https:\/\//.test(String(data.urlAplikasi).trim())) f.urlAplikasi = 'Alamat harus diawali https://';
  ['emailUltahAktif', 'waAktif'].forEach(function (k) { if (data[k] !== undefined && ['YA', 'TIDAK'].indexOf(data[k]) < 0) f[k] = 'Pilih YA atau TIDAK.'; });
  ['tampilan', 'pilihan', 'petaKolom', 'petaSiskopatuh', 'keanggotaan', 'followup', 'poin', 'majelis', 'berkasGrup', 'dokumen', 'beranda', 'hijriah',
    'kartuAnggota', 'ultahWa', 'portal', 'klaim', 'monitor'].forEach(function (k) {
    if (data[k] === undefined) return;
    const v = typeof data[k] === 'string' ? jsonAman_(data[k], null) : data[k];
    if (!v || typeof v !== 'object') { f[k] = 'Format tidak sah.'; return; }
    if (k === 'tampilan') {
      ['aksen', 'teks', 'latar', 'gradasi'].forEach(function (w) { if (v[w] && !WARNA_HEX.test(v[w])) f[k] = 'Kode warna harus berbentuk #RRGGBB.'; });
    }
    const pesan = validasiAturan_(k, v);
    if (pesan) f[k] = pesan;
    data[k] = JSON.stringify(v);
    if (data[k].length > 40000) f[k] = 'Isian terlalu panjang.';
  });
  if (data.waAktif === 'YA' && !prop_('FONNTE_TOKEN')) f.waAktif = 'Isi token Fonnte terlebih dahulu.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  Object.keys(data).forEach(function (k) { pengaturanSet_(k, typeof data[k] === 'string' ? data[k].trim() : String(data[k])); });
  if (data.waAktif !== undefined) aturPemicuWa_(data.waAktif === 'YA');
  if (data.ultahWa !== undefined) aturPemicuUltah_();
  catat_(sesi, 'PENGATURAN_UBAH', 'Pengaturan', Object.keys(data).join(','), 'Pengaturan diperbarui: ' + Object.keys(data).join(', '));
  return { pengaturan: Object.keys(data).map(function (k) { return bersihkan_(bacaPengaturan_()[k]); }) };
}

/* ---------------- aset: logo, favicon, latar masuk, font, template SISKOPATUH ---------------- */
const ASET = {
  logo: { label: 'Logo aplikasi', mime: ['image/png', 'image/jpeg', 'image/webp'], maks: 1024 * 1024, folder: 'TAMPILAN', publik: true },
  logoDokumen: { label: 'Logo dokumen PDF', mime: ['image/png', 'image/jpeg'], maks: 1024 * 1024, folder: 'TAMPILAN' },
  favicon: { label: 'Favicon', mime: ['image/png'], maks: 200 * 1024, folder: 'TAMPILAN', publik: true },
  latar: { label: 'Latar halaman masuk', mime: ['image/jpeg', 'image/png', 'image/webp'], maks: 1536 * 1024, folder: 'TAMPILAN', publik: true },
  font: { label: 'Berkas font', mime: ['font/woff2', 'font/woff', 'font/ttf', 'font/otf', 'application/octet-stream'], maks: 1024 * 1024, folder: 'TAMPILAN' },
  kartuDepan: { label: 'Template ID Card depan', mime: ['image/png', 'image/jpeg'], maks: 3 * 1024 * 1024, folder: 'TEMPLATE' },
  kartuBelakang: { label: 'Template ID Card belakang', mime: ['image/png', 'image/jpeg'], maks: 3 * 1024 * 1024, folder: 'TEMPLATE' },
  siskopatuh: { label: 'Template SISKOPATUH', mime: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel.sheet.macroEnabled.12', 'application/octet-stream'], maks: 5 * 1024 * 1024, folder: 'TEMPLATE' }
};
function asetPeta_() { return jsonAman_(pengaturan_('aset'), {}); }
function asetUnggah_(p, sesi) {
  const j = String(p.jenis || ''), def = ASET[j];
  if (!def) throw galat_('VALIDATION', 'Jenis aset tidak dikenal.');
  if (p.hapus) {
    return denganKunci_(function () {
      const peta = asetPeta_(); delete peta[j]; pengaturanSet_('aset', JSON.stringify(peta));
      catat_(sesi, 'ASET_HAPUS', 'Pengaturan', j, def.label + ' dikembalikan ke bawaan');
      return { aset: peta };
    });
  }
  const mime = String(p.mime || 'application/octet-stream');
  if (def.mime.indexOf(mime) < 0) throw galat_('VALIDATION', 'Format ' + def.label.toLowerCase() + ' tidak didukung.');
  if (j === 'font' && !/\.(woff2?|ttf|otf)$/i.test(String(p.nama || ''))) throw galat_('VALIDATION', 'Berkas font harus .woff2, .woff, .ttf, atau .otf.');
  if (j === 'siskopatuh' && !/\.(xlsx|xlsm)$/i.test(String(p.nama || ''))) throw galat_('VALIDATION', 'Template SISKOPATUH harus .xlsx atau .xlsm.');
  const bytes = Utilities.base64Decode(String(p.data || ''));
  if (!bytes.length) throw galat_('VALIDATION', 'Berkas kosong.');
  if (bytes.length > def.maks) throw galat_('VALIDATION', 'Ukuran ' + def.label.toLowerCase() + ' maksimal ' + Math.round(def.maks / 1024) + ' KB.');
  const nama = String(p.nama || j).replace(/[\\\/:*?"<>|]+/g, ' ').slice(0, 120);
  const file = folderProp_(def.folder).createFile(Utilities.newBlob(bytes, mime, nama));
  return denganKunci_(function () {
    const peta = asetPeta_(), lama = peta[j];
    peta[j] = { id: file.getId(), nama: nama, mime: mime, ukuran: bytes.length, waktu: stempel_(), namaFont: j === 'font' ? String(p.namaFont || '').slice(0, 60) : undefined };
    pengaturanSet_('aset', JSON.stringify(peta));
    if (lama && lama.id) { try { DriveApp.getFileById(lama.id).setTrashed(true); } catch (e) { } }
    catat_(sesi, 'ASET_UNGGAH', 'Pengaturan', j, def.label + ': ' + nama);
    return { aset: peta };
  });
}
function asetAmbil_(p) {
  const j = String(p.jenis || ''), peta = asetPeta_();
  if (!ASET[j] || !peta[j]) throw galat_('NOT_FOUND', 'Aset belum diunggah.');
  const blob = DriveApp.getFileById(peta[j].id).getBlob();
  return { jenis: j, nama: peta[j].nama, mime: peta[j].mime, data: Utilities.base64Encode(blob.getBytes()) };
}

/* dipakai halaman masuk (tanpa sesi): hanya tampilan & aset publik */
function publikTampilan_() {
  const rev = prop_('REVT_Pengaturan', '0'), k = 'tampilan_' + rev;
  const ada = CacheX.get(k); if (ada) return ada;
  const peta = asetPeta_(), aset = {};
  Object.keys(peta).forEach(function (j) {
    if (!ASET[j] || !ASET[j].publik) return;
    try {
      const b = DriveApp.getFileById(peta[j].id).getBlob();
      aset[j] = { url: 'data:' + peta[j].mime + ';base64,' + Utilities.base64Encode(b.getBytes()), nama: peta[j].nama, namaFont: peta[j].namaFont || '' };
    } catch (e) { }
  });
  if (peta.font) aset.font = { ada: true, nama: peta.font.nama, namaFont: peta.font.namaFont || '', waktu: peta.font.waktu };
  const out = { rev: rev, namaAplikasi: pengaturan_('namaAplikasi'), tampilan: jsonAman_(pengaturan_('tampilan'), {}), aset: aset };
  CacheX.put(k, out, 21600);
  return out;
}

/* berkas font diambil terpisah (sekali, lalu disimpan di perangkat) */
function publikFont_() {
  const peta = asetPeta_(); if (!peta.font) return null;
  const k = 'font_' + peta.font.id, ada = CacheX.get(k); if (ada) return ada;
  const b = DriveApp.getFileById(peta.font.id).getBlob();
  const out = { nama: peta.font.nama, namaFont: peta.font.namaFont || '', mime: peta.font.mime, data: Utilities.base64Encode(b.getBytes()) };
  CacheX.put(k, out, 21600);
  return out;
}

/* validasi aturan Rilis 4–6 (nilai JSON) */
function validasiAturan_(k, v) {
  const angka = function (x, min, maks) { const n = Number(x); return x !== '' && x != null && isFinite(n) && n >= min && n <= maks && Math.floor(n) === n; };
  if (k === 'keanggotaan') {
    if (!angka(v.biayaTravelpreneur || 0, 0, 100000000)) return 'Biaya pendaftaran harus angka rupiah (0–100.000.000).';
    const rt = v.rekeningTujuan || {};
    if (rt.nomor && !/^\d{6,20}$/.test(String(rt.nomor).replace(/[\s.-]/g, ''))) return 'Nomor rekening tujuan hanya angka (6–20 digit).';
    if (Number(v.biayaTravelpreneur) > 0 && !(rt.bank && rt.nomor && rt.atasNama)) return 'Lengkapi bank, nomor rekening, dan atas nama untuk pembayaran.';
    if (v.kartu && ['QR', 'BARCODE'].indexOf(v.kartu.kode) < 0) return 'Pilih QR atau barcode untuk ID Card.';
    if (v.syaratLain && (!Array.isArray(v.syaratLain) || v.syaratLain.length > 10 || v.syaratLain.some(function (x) { return String(x).length > 120; }))) return 'Syarat tambahan maksimal 10 butir, masing-masing 120 huruf.';
  }
  if (k === 'followup') {
    const t = v.target || {};
    if (!angka(t.dihubungi || 0, 0, 10000) || !angka(t.aktif || 0, 0, 10000)) return 'Target harus angka 0–10.000.';
    const ok = Object.keys(v.perUser || {}).every(function (u) { const x = v.perUser[u] || {}; return angka(x.dihubungi || 0, 0, 10000) && angka(x.aktif || 0, 0, 10000); });
    if (!ok) return 'Target per RM harus angka 0–10.000.';
    if (v.template !== undefined) {
      if (!Array.isArray(v.template) || v.template.length > 10) return 'Template pesan WhatsApp maksimal 10.';
      const okT = v.template.every(function (x) { const j = String((x || {}).judul || '').trim(), i = String((x || {}).isi || '').trim(); return j && j.length <= 40 && i && i.length <= 1000; });
      if (!okT) return 'Setiap template wajib berjudul (maks. 40 huruf) dan berisi pesan (maks. 1.000 huruf).';
      v.template = v.template.map(function (x) { return { judul: String(x.judul).trim(), isi: String(x.isi).trim() }; });
    }
  }
  if (k === 'beranda' && !['paspor', 'kurang'].every(function (x) { return angka(v[x], 1, 365); })) return 'Isi angka 1 sampai 365 hari.';
  if (k === 'hijriah') { const h = Bersama.cekHijri(v); if (h) return h.pesan; }
  if (k === 'poin') {
    if (!['hadir', 'menabung', 'referal', 'repeat'].every(function (x) { return angka(v[x] || 0, 0, 100000); })) return 'Nilai poin harus angka 0–100.000.';
    if (v.tabunganKelipatan !== undefined && !angka(v.tabunganKelipatan, 1000, 1000000000)) return 'Kelipatan setoran minimal Rp1.000.';
    if (v.tabunganDasar !== undefined && ['SEMUA', 'ANGGOTA'].indexOf(v.tabunganDasar) < 0) return 'Pilih setoran yang dihitung.';
    if (v.pengali !== undefined && !['MEMBERSHIP', 'TRAVELPRENEUR'].every(function (x) { const n = Number((v.pengali || {})[x]); return isFinite(n) && n >= 0 && n <= 10; })) return 'Pengali kategori harus angka 0 sampai 10.';
    if (v.hangus !== undefined) {
      const h = v.hangus || {}, lama = aturanPoin_().hangus;
      if (h.aktif && !angka(h.bulan, 1, 120)) return 'Masa berlaku poin 1 sampai 120 bulan.';
      /* hitungan dimulai saat aturan dinyalakan, supaya poin lama tidak langsung hangus */
      v.hangus = { aktif: !!h.aktif, bulan: Number(h.bulan) || 12, mulai: h.aktif ? (lama.aktif && lama.mulai ? lama.mulai : hariIniServer_()) : '' };
    }
    if (v.periode !== undefined) {
      if (!Array.isArray(v.periode) || v.periode.length > 40) return 'Periode leaderboard maksimal 40.';
      const ok = v.periode.every(function (x) { return x && /^[a-z0-9]{4,20}$/.test(String(x.id || '')) && String(x.nama || '').trim() && String(x.nama).length <= 60 && Bersama.parseTanggal(x.dari) && Bersama.parseTanggal(x.sampai) && x.dari <= x.sampai; });
      if (!ok) return 'Setiap periode wajib punya nama, tanggal awal, dan tanggal akhir yang benar.';
    }
    if (v.papan !== undefined && ['semua', 'bulan', 'tahun'].indexOf(v.papan) < 0 && !(v.periode || []).some(function (x) { return x.id === v.papan; })) v.papan = 'semua';
  }
  if (k === 'ultahWa') {
    if (!angka(v.jam, 5, 20)) return 'Jam kirim 05.00 sampai 20.00.';
    if (!angka(v.jedaMin, 3, 60) || !angka(v.jedaMaks, 4, 60) || v.jedaMaks <= v.jedaMin) return 'Jeda antarpesan 3–60 detik, dan jeda terlama harus lebih besar dari jeda tersingkat.';
    if (['SEMUA', 'LABEL'].indexOf(v.penerima) < 0) return 'Pilih penerima ucapan.';
    if (v.penerima === 'LABEL' && !(Array.isArray(v.label) && v.label.length)) return 'Pilih minimal satu label penerima.';
    if (!Array.isArray(v.template) || v.template.length > 12 || v.template.some(function (x) { return String(x || '').trim().length < 10 || String(x).length > 2000; })) return 'Template maksimal 12, masing-masing 10 sampai 2.000 huruf.';
    if (v.aktif && !waSiap_()) return 'Isi token Fonnte dan nyalakan pengiriman WhatsApp di tab Notifikasi terlebih dahulu.';
    v.aktif = !!v.aktif;
  }
  if (k === 'kartuAnggota') {
    const o = v.posisi || {}, pct = function (n) { return isFinite(Number(n)) && Number(n) >= 0 && Number(n) <= 100; };
    const sah = ['nomor', 'qr'].every(function (x) { const q = o[x]; return !q || (['depan', 'belakang'].indexOf(q.sisi) > -1 && ['x', 'y', 'w', 'h'].every(function (z) { return pct(q[z]); }) && Number(q.w) > 0 && Number(q.h) > 0); });
    if (!sah) return 'Posisi nomor atau QR berada di luar kartu.';
    const h = v.huruf || {};
    if (h.warna && !WARNA_HEX.test(h.warna)) return 'Kode warna harus berbentuk #RRGGBB.';
    if (h.ukuran !== undefined && !(Number(h.ukuran) >= 20 && Number(h.ukuran) <= 140)) return 'Ukuran nomor 20 sampai 140 persen.';
  }
  if (k === 'portal' && !angka(v.retensiAktivitas, 1, 60)) return 'Catatan aktivitas disimpan 1 sampai 60 bulan.';
  if (k === 'klaim') {
    if (!angka(v.batasBulan || 0, 0, 100)) return 'Batas klaim per bulan 0 sampai 100 (0 = tanpa batas).';
    if (!angka(v.nilaiPoin || 0, 0, 1000000)) return 'Perkiraan nilai satu poin harus angka rupiah.';
    if (!Array.isArray(v.cara) || !v.cara.length || v.cara.some(function (x) { return ['AMBIL', 'KIRIM', 'DIGITAL'].indexOf(x) < 0; })) return 'Pilih minimal satu cara serah.';
  }
  if (k === 'monitor') {
    if (!angka(v.galatPerJam, 1, 10000)) return 'Ambang galat 1 sampai 10.000 per jam.';
    if (!angka(v.persen, 10, 99)) return 'Ambang pemakaian 10 sampai 99 persen.';
    if (v.wa && !Bersama.hpValid(v.nomorWa)) return 'Isi nomor WhatsApp admin yang benar.';
  }
  if (k === 'berkasGrup') {
    const kunci = Object.keys(v);
    if (kunci.length > 20) return 'Maksimal 20 kartu berkas.';
    const sah = kunci.every(function (id) {
      const x = v[id] || {};
      if (!/^[a-z0-9]{2,20}$/.test(id) || typeof x !== 'object') return false;
      if (x.judul !== undefined && String(x.judul).length > 40) return false;
      if (x.ket !== undefined && String(x.ket).length > 160) return false;
      if (x.wajib !== undefined && (!Array.isArray(x.wajib) || x.wajib.length > 24 || x.wajib.some(function (w) { return String(w).length > 24; }))) return false;
      return true;
    });
    if (!sah) return 'Judul kartu maksimal 40 huruf, keterangan 160 huruf, dan isian wajib maksimal 24 butir.';
    kunci.forEach(function (id) {
      const x = v[id];
      x.aktif = x.aktif !== false;
      if (x.judul !== undefined) x.judul = String(x.judul).trim();
      if (x.ket !== undefined) x.ket = String(x.ket).trim();
    });
  }
  if (k === 'dokumen') {
    const ins = v.institusi || {};
    if (['nama', 'alamat', 'kontak'].some(function (x) { return ins[x] !== undefined && String(ins[x]).length > 240; })) return 'Data institusi maksimal 240 huruf.';
    const sah = ['profil', 'grup', 'followup', 'kehadiran'].every(function (d) {
      const x = v[d]; if (x === undefined) return true;
      if (!x || typeof x !== 'object') return false;
      if (x.judul !== undefined && String(x.judul).length > 60) return false;
      if (x.tagline !== undefined && String(x.tagline).length > 60) return false;
      if (x.bagian === undefined) return true;
      if (!Array.isArray(x.bagian) || x.bagian.length > 12) return false;
      return x.bagian.every(function (b) {
        if (!b || typeof b !== 'object' || !/^[a-z]{2,20}$/.test(String(b.id || ''))) return false;
        if (b.judul !== undefined && String(b.judul).length > 60) return false;
        return b.kolom === undefined || (Array.isArray(b.kolom) && b.kolom.length <= 24 && b.kolom.every(function (c) { return /^[A-Z_]{2,30}$/.test(String(c)); }));
      });
    });
    if (!sah) return 'Susunan dokumen tidak sah. Judul maksimal 60 huruf dan setiap bagian wajib punya id.';
  }
  if (k === 'majelis') {
    if (!angka(v.radius, 20, 5000)) return 'Radius 20 sampai 5.000 meter.';
    if (!Array.isArray(v.lokasi || []) || (v.lokasi || []).length > 20) return 'Maksimal 20 titik lokasi.';
    const sah = (v.lokasi || []).every(function (l) { return l && String(l.nama || '').trim() && Math.abs(Number(l.lat)) <= 90 && Math.abs(Number(l.lng)) <= 180 && isFinite(Number(l.lat)) && isFinite(Number(l.lng)); });
    if (!sah) return 'Setiap titik lokasi wajib punya nama, lintang, dan bujur yang sah.';
    if (v.panitia !== undefined) {
      const q = v.panitia || {};
      if (!angka(q.sebelum, 0, 365) || !angka(q.sesudah, 0, 365)) return 'Batas agenda untuk Panitia 0 sampai 365 hari.';
      v.panitia = { sebelum: Math.round(Number(q.sebelum)), sesudah: Math.round(Number(q.sesudah)), samarHp: q.samarHp !== false };
    }
  }
  return '';
}

/* ===== 13_Log.gs ===== */
/* =====================================================================
 * 13_Log.gs — jejak aktivitas: siapa mengubah apa dan kapan
 * ===================================================================== */
function catat_(sesi, aksi, entitas, entitasId, ringkasan, perubahan) {
  try {
    const h = hdr_('Log'), o = {
      waktu: stempel_(), user: sesi ? sesi.username : 'sistem', peran: sesi ? sesi.peran : '', aksi: aksi, entitas: entitas || '',
      entitasId: entitasId || '', ringkasan: String(ringkasan || '').slice(0, 500),
      lama: perubahan && perubahan.lama ? JSON.stringify(redaksi_(perubahan.lama)).slice(0, 3000) : '',
      baru: perubahan && perubahan.baru ? JSON.stringify(redaksi_(perubahan.baru)).slice(0, 3000) : ''
    };
    sh_('Log').appendRow(keBaris_(h, o));
  } catch (e) { console.error('Log gagal: ' + e.message); }
}

/* daftar log terbaru (halaman 50), bisa disaring per profil/grup, pengguna, atau kata */
function logDaftar_(p) {
  const n = jumlahBaris_('Log'), ukuran = Math.min(Number(p.ukuran) || 50, 200), hal = Math.max(0, Number(p.halaman) || 0);
  if (!n) return { baris: [], total: 0 };
  const f = p.filter || {}, h = hdr_('Log'), sh = sh_('Log');
  let rows;
  if (f.entitasId) {
    rows = cariSemuaBaris_('Log', 'entitasId', f.entitasId).map(function (r) { return bacaBaris_('Log', r); });
  } else if (f.user || f.aksi || f.q) {
    const awal = Math.max(2, n + 2 - 4000);
    rows = sh.getRange(awal, 1, n + 2 - awal, h.list.length).getValues().map(function (r) { return keObj_(h, r); });
  } else {
    const akhir = n + 1 - hal * ukuran, awal = Math.max(2, akhir - ukuran + 1);
    if (akhir < 2) return { baris: [], total: n };
    const v = sh.getRange(awal, 1, akhir - awal + 1, h.list.length).getValues().map(function (r) { return keObj_(h, r); }).reverse();
    return { baris: v, total: n, adaLagi: awal > 2 };
  }
  const q = String(f.q || '').toLowerCase();
  rows = rows.filter(function (l) {
    if (f.user && l.user !== f.user) return false;
    if (f.aksi && l.aksi.indexOf(f.aksi) !== 0) return false;
    if (q && (l.ringkasan + ' ' + l.entitasId + ' ' + l.user + ' ' + l.aksi).toLowerCase().indexOf(q) < 0) return false;
    return true;
  }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : a.waktu > b.waktu ? -1 : 0; });
  return { baris: rows.slice(hal * ukuran, (hal + 1) * ukuran), total: rows.length, adaLagi: rows.length > (hal + 1) * ukuran };
}

/* ===== 14_DocEngine.gs ===== */
/* =====================================================================
 * 14_DocEngine.gs — Lembar Profil jamaah dari template Google Docs, ber-QR
 * - Template = skema: placeholder {{KUNCI}} / {{KUNCI|pengubah}}
 *   baris tabel berulang: {{#KELUARGA}} … {{k.nama}} {{k.hubungan}} {{k.id}}
 *                         {{#RIWAYAT}}  … {{r.grup}} {{r.tanggal}} {{r.paket}} {{r.peran}}
 *   gambar: {{LOGO}} {{FOTO}} {{QR}}
 * - Master template tidak pernah diubah: selalu dibuat salinan.
 * - Dokumen terbit dicatat (nomor, kode verifikasi, hash SHA-256 PDF).
 * ===================================================================== */
const DE_KODE_LP = 'LEMBAR_PROFIL', DE_KODE_GRUP = 'LEMBAR_GRUP', DE_KODE_FU = 'LAPORAN_FU', DE_KODE_HD = 'LAPORAN_HADIR';
const DE_KUNCI_UMUM = ['NOMOR', 'TANGGAL', 'TAHUN', 'KODE_VERIFIKASI', 'URL_VERIFIKASI', 'INSTITUSI_NAMA', 'INSTITUSI_ALAMAT', 'INSTITUSI_KONTAK', 'LOGO', 'QR'];
const DE_KUNCI_DIKENAL = ['NAMA', 'ID_PROFIL', 'KODE_ITI', 'LABEL', 'STATUS_DATA', 'SKOR', 'NIK', 'JK', 'TTL', 'TEMPAT_LAHIR', 'TGL_LAHIR', 'USIA',
  'NAMA_AYAH', 'ALAMAT', 'KABUPATEN', 'PROVINSI', 'HP', 'EMAIL', 'STATUS_NIKAH', 'PENDIDIKAN', 'PEKERJAAN', 'KEWARGANEGARAAN', 'PASPOR',
  'PASPOR_KOTA', 'PASPOR_TERBIT', 'PASPOR_HABIS', 'BPJS', 'DIAJAK_OLEH', 'BERKAS', 'POIN', 'FOTO'].concat(DE_KUNCI_UMUM);

/* ---------------- susunan dokumen yang bisa diatur admin (Pengaturan → Dokumen) ----------------
 * Admin memilih bagian mana yang tampil, judulnya, dan isian apa saja di dalamnya.
 * Template Google Docs dibangun ulang otomatis begitu susunannya berubah. */
const DE_BIDANG = {
  profil: { NIK: 'NIK', JK: 'Jenis kelamin', TTL: 'Tempat, tgl lahir', TEMPAT_LAHIR: 'Tempat lahir', TGL_LAHIR: 'Tanggal lahir', USIA: 'Usia',
    NAMA_AYAH: 'Nama ayah', KEWARGANEGARAAN: 'Kewarganegaraan', HP: 'Nomor HP', EMAIL: 'Email', STATUS_NIKAH: 'Status nikah',
    PENDIDIKAN: 'Pendidikan', PEKERJAAN: 'Pekerjaan', ALAMAT: 'Alamat', KABUPATEN: 'Kabupaten/Kota', PROVINSI: 'Provinsi', BPJS: 'BPJS',
    DIAJAK_OLEH: 'Diajak oleh', KODE_ITI: 'Kode SFN', LABEL: 'Label', STATUS_DATA: 'Status data', SKOR: 'Kelengkapan (%)',
    PASPOR: 'Nomor paspor', PASPOR_KOTA: 'Kota terbit paspor', PASPOR_TERBIT: 'Tanggal terbit paspor', PASPOR_HABIS: 'Paspor berlaku hingga' },
  grup: { GRUP_NAMA: 'Nama grup', GRUP_ID: 'Kode grup', PERIODE: 'Periode', BERANGKAT: 'Tanggal berangkat', PULANG: 'Tanggal pulang',
    PAKET: 'Jenis paket', MASKAPAI: 'Maskapai', PENERBANGAN: 'Nomor penerbangan', HOTEL_MAKKAH: 'Hotel Makkah', HOTEL_MADINAH: 'Hotel Madinah',
    TOUR_LEADER: 'Tour Leader', MUTHAWWIF: 'Muthawwif', JUMLAH_JAMAAH: 'Jumlah jamaah', JUMLAH_PESERTA: 'Jumlah peserta', CATATAN: 'Catatan' },
  followup: { PERIODE: 'Periode laporan', PETUGAS: 'Petugas', INTERAKSI: 'Jumlah interaksi', ORANG: 'Orang dihubungi',
    BERSEDIA: 'Bersedia', MENOLAK: 'Menolak / menunda', PROSPEK: 'Dari cold prospek', DIBUAT: 'Dibuat pada' },
  kehadiran: { LINGKUP: 'Laporan untuk', PERIODE: 'Periode', JUMLAH_AGENDA: 'Jumlah agenda', JUMLAH_HADIR: 'Hadir', TIDAK: 'Tidak hadir', ORANG: 'Jumlah orang hadir',
    SM: 'Shahib Membership', ST: 'Shahib Travelpreneur', NON: 'Bukan anggota', TAMU: 'Tamu baru', DIBUAT: 'Dibuat pada' }
};
const DE_BAWAAN = {
  institusi: { nama: 'PT. Rihlana Wisata Indonesia', alamat: 'Panji Laras Indah No.83, Tegalbago, Kec. Arjasa, Kab. Jember, Jawa Timur',
    kontak: 'www.rihlana.com  ·  0811 355 567 (Admin 1)  ·  0811 315 446 (Admin 2)' },
  profil: { judul: 'LEMBAR PROFIL', tagline: 'Perjalanan Penuh Cinta', foto: true, qr: true, bagian: [
    { id: 'identitas', judul: 'IDENTITAS', aktif: true, kolom: ['NIK', 'JK', 'TTL', 'USIA', 'NAMA_AYAH', 'KEWARGANEGARAAN', 'HP', 'EMAIL', 'STATUS_NIKAH', 'PEKERJAAN', 'ALAMAT', 'KABUPATEN'] },
    { id: 'paspor', judul: 'PASPOR', aktif: true, kolom: ['PASPOR', 'PASPOR_KOTA', 'PASPOR_TERBIT', 'PASPOR_HABIS'] },
    { id: 'keluarga', judul: 'KELUARGA', aktif: true }, { id: 'riwayat', judul: 'RIWAYAT UMRAH', aktif: true },
    { id: 'berkas', judul: 'KELENGKAPAN BERKAS', aktif: true }, { id: 'poin', judul: 'POIN LOYALITAS', aktif: true }] },
  grup: { judul: 'LEMBAR GRUP KEBERANGKATAN', tagline: 'Perjalanan Penuh Cinta', qr: true, bagian: [
    { id: 'info', judul: 'INFORMASI KEBERANGKATAN', aktif: true, kolom: ['GRUP_ID', 'PAKET', 'BERANGKAT', 'PULANG', 'JUMLAH_JAMAAH', 'JUMLAH_PESERTA', 'TOUR_LEADER', 'MUTHAWWIF'] },
    { id: 'penerbangan', judul: 'MASKAPAI', aktif: true }, { id: 'hotel', judul: 'HOTEL', aktif: true },
    { id: 'peserta', judul: 'DAFTAR PESERTA', aktif: true }] },
  followup: { judul: 'LAPORAN FOLLOW UP', tagline: 'Relationship Management', qr: true, bagian: [
    { id: 'ringkasan', judul: 'RINGKASAN', aktif: true, kolom: ['PERIODE', 'PETUGAS', 'INTERAKSI', 'ORANG', 'BERSEDIA', 'MENOLAK'] },
    { id: 'petugas', judul: 'KINERJA PER PETUGAS', aktif: true }, { id: 'harian', judul: 'AKTIVITAS HARIAN', aktif: true },
    { id: 'rinci', judul: 'RINCIAN FOLLOW UP', aktif: true }] },
  kehadiran: { judul: 'LAPORAN KEHADIRAN', tagline: 'Majelis Taklim Arrahmah', qr: true, bagian: [
    { id: 'ringkasan', judul: 'RINGKASAN', aktif: true, kolom: ['LINGKUP', 'PERIODE', 'JUMLAH_AGENDA', 'JUMLAH_HADIR', 'TIDAK', 'ORANG', 'SM', 'ST', 'NON', 'TAMU'] },
    { id: 'agenda', judul: 'PER AGENDA', aktif: true }, { id: 'orang', judul: 'HADIR DAN TIDAK HADIR', aktif: true }] }
};
/* susunan tersimpan digabung dengan bawaan, supaya pengaturan lama tetap jalan saat ada bagian baru */
function deKonfig_() {
  const simpan = jsonAman_(pengaturan_('dokumen'), {}) || {}, out = {};
  out.institusi = Object.assign({}, DE_BAWAAN.institusi, simpan.institusi || {});
  ['profil', 'grup', 'followup', 'kehadiran'].forEach(function (k) {
    const b = DE_BAWAAN[k], s = simpan[k] || {};
    const o = Object.assign({}, b, s);
    o.bagian = b.bagian.map(function (def) {
      const ada = (s.bagian || []).filter(function (x) { return x && x.id === def.id; })[0] || {};
      const bag = { id: def.id, judul: String(ada.judul || def.judul).slice(0, 60), aktif: ada.aktif === undefined ? def.aktif !== false : !!ada.aktif };
      if (def.kolom) {
        const sah = Array.isArray(ada.kolom) ? ada.kolom.filter(function (x) { return DE_BIDANG[k][x]; }) : null;
        bag.kolom = sah && sah.length ? sah.slice(0, 24) : def.kolom;
      }
      return bag;
    });
    out[k] = o;
  });
  return out;
}
function deSidik_(obj) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(obj))).slice(0, 16); }

function escRe_(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

/* ---------------- template ---------------- */
function deJenis_(kode) { return kode === DE_KODE_GRUP ? 'grup' : kode === DE_KODE_FU ? 'followup' : kode === DE_KODE_HD ? 'kehadiran' : 'profil'; }
function deNamaDok_(kode) { return kode === DE_KODE_GRUP ? 'Lembar Grup' : kode === DE_KODE_FU ? 'Laporan Follow Up' : kode === DE_KODE_HD ? 'Laporan Kehadiran' : 'Lembar Profil'; }
function deKodeSah_(v) { return [DE_KODE_LP, DE_KODE_GRUP, DE_KODE_FU, DE_KODE_HD].indexOf(String(v || '')) > -1 ? String(v) : DE_KODE_LP; }

/* Template dibangun ulang otomatis bila susunan di Pengaturan berubah (sidik berbeda).
 * Selama susunan tidak berubah, perubahan manual di Google Docs tetap terpakai. */
function deTemplate_(kode) {
  kode = deKodeSah_(kode);
  const cfg = deKonfig_(), sidik = deSidik_({ i: cfg.institusi, d: cfg[deJenis_(kode)] });
  const t = bacaSemua_('DE_Template').filter(function (x) { return x.kode === kode && x.aktif === 'YA'; })[0];
  if (t && (jsonAman_(t.bidang, {}) || {}).sidik === sidik) { try { DriveApp.getFileById(t.fileId); return t; } catch (e) { } }
  return denganKunci_(function () { return deBuatTemplate_(kode, null); });
}
function dokTemplateBaru_(p, sesi) {
  const kode = deKodeSah_(p.kode);
  const t = deBuatTemplate_(kode, sesi);
  catat_(sesi, 'TEMPLATE_BARU', 'Dokumen', t.id, 'Template ' + t.nama + ' dibuat ulang (versi ' + t.versi + ')');
  return dokTemplateInfo_({ kode: kode });
}
/* tanpa p.kode: hanya susunan & daftar template (cepat). Dengan p.kode: isi template itu dipindai. */
function dokTemplateInfo_(p) {
  p = p || {};
  const semua = bacaSemua_('DE_Template');
  const out = { konfig: deKonfig_(), bidang: DE_BIDANG, daftar: [DE_KODE_LP, DE_KODE_GRUP, DE_KODE_FU].map(function (k) {
    const t = semua.filter(function (x) { return x.kode === k && x.aktif === 'YA'; })[0];
    return { kode: k, nama: deNamaDok_(k), versi: t ? Number(t.versi) : 0, diperbarui: t ? t.diperbarui : '',
      url: t ? 'https://docs.google.com/document/d/' + t.fileId + '/edit' : '' };
  }) };
  if (p.kode) {
    const kode = deKodeSah_(p.kode), t = deTemplate_(kode), doc = DocumentApp.openById(t.fileId);
    const teks = [doc.getBody().getText(), doc.getHeader() ? doc.getHeader().getText() : '', doc.getFooter() ? doc.getFooter().getText() : ''].join('\n');
    const ph = dePindaiTeks_(teks), dikenal = DE_KUNCI_DIKENAL.concat(Object.keys(DE_BIDANG[deJenis_(kode)]));
    out.rinci = { kode: kode, id: t.id, nama: t.nama, versi: t.versi, fileId: t.fileId, url: 'https://docs.google.com/document/d/' + t.fileId + '/edit',
      placeholder: ph, tidakDikenal: ph.filter(function (x) { return x.jenis === 'teks' && dikenal.indexOf(x.kunci) < 0; }).map(function (x) { return x.kunci; }) };
  }
  return out;
}
function dePindaiTeks_(teks) {
  const out = [], seen = {}, re = /\{\{\s*([#\/?]?)([A-Za-z0-9_.]+)\s*((?:\|[^}]*)?)\}\}/g;
  let m;
  while ((m = re.exec(teks))) {
    const lit = m[0]; if (seen[lit]) continue; seen[lit] = 1;
    const jenis = m[1] === '#' ? 'blok' : m[1] === '/' ? 'tutup' : /\./.test(m[2]) ? 'kolom' : ['LOGO', 'FOTO', 'QR'].indexOf(m[2].toUpperCase()) > -1 ? 'gambar' : 'teks';
    out.push({ literal: lit, kunci: m[2].toUpperCase(), jenis: jenis, pengubah: m[3] ? m[3].slice(1).split('|').map(function (x) { return x.trim(); }) : [] });
  }
  return out;
}

/* template bawaan bergaya brand (A4, Nunito Sans, aksen emas), disusun dari pengaturan
   Dokumen. Boleh diedit lagi di Google Docs selama susunannya tidak diubah.
   Google Docs menolak teks kosong ("Cannot insert an empty text element"), jadi sel/paragraf kosong diisi spasi. */
function deBuatTemplate_(kode, sesi) {
  kode = deKodeSah_(kode);
  const jenis = deJenis_(kode), cfg = deKonfig_(), dk = cfg[jenis], label = DE_BIDANG[jenis];
  const EMAS = '#A98E23', ABU = '#666666', TINTA = '#282828';
  const doc = DocumentApp.create('Template ' + deNamaDok_(kode) + ' — Rihlana');
  DriveApp.getFileById(doc.getId()).moveTo(folderProp_('TEMPLATE'));
  const body = doc.getBody();
  body.setMarginTop(34).setMarginBottom(34).setMarginLeft(40).setMarginRight(40);
  const gaya = {}; gaya[DocumentApp.Attribute.FONT_FAMILY] = 'Nunito Sans'; gaya[DocumentApp.Attribute.FONT_SIZE] = 10; gaya[DocumentApp.Attribute.FOREGROUND_COLOR] = TINTA;
  body.setAttributes(gaya);
  function tanpaGaris(t) { t.setBorderWidth(0); return t; }
  function sel(c, teks, o) {
    o = o || {}; c.setText(teks || ' ');
    const p = c.getChild(0).asParagraph();
    if (o.ukuran) p.editAsText().setFontSize(o.ukuran);
    if (o.tebal) p.editAsText().setBold(true);
    if (o.warna) p.editAsText().setForegroundColor(o.warna);
    if (o.kanan) p.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
    c.setPaddingTop(o.pt == null ? 2 : o.pt).setPaddingBottom(o.pb == null ? 2 : o.pb).setPaddingLeft(o.pl == null ? 0 : o.pl).setPaddingRight(4);
    if (o.lebar) c.setWidth(o.lebar);
    return p;
  }
  function judulBagian(teks) {
    const p = body.appendParagraph(teks);
    p.editAsText().setBold(true).setFontSize(9).setForegroundColor(EMAS);
    p.setSpacingBefore(14).setSpacingAfter(4);
    return p;
  }
  function paragraf(teks) { const p = body.appendParagraph(teks); p.editAsText().setFontSize(9.5).setBold(false).setForegroundColor(TINTA); return p; }
  /* tabel label-nilai dua pasang per baris, dari daftar kunci yang dipilih admin */
  function tabelIsian(kunci) {
    const pasang = [];
    for (let i = 0; i < kunci.length; i += 2) pasang.push([kunci[i], kunci[i + 1] || null]);
    const t = body.appendTable(pasang.map(function () { return [' ', ' ', ' ', ' ']; }));
    t.setBorderColor('#E5E5E5').setBorderWidth(0.5);
    pasang.forEach(function (b, i) {
      sel(t.getCell(i, 0), label[b[0]] || b[0], { warna: ABU, ukuran: 8.5, pl: 4, lebar: 92 });
      sel(t.getCell(i, 1), '{{' + b[0] + '}}', { ukuran: 9.5, pl: 4, lebar: 170 });
      sel(t.getCell(i, 2), b[1] ? (label[b[1]] || b[1]) : '', { warna: ABU, ukuran: 8.5, pl: 4, lebar: 92 });
      sel(t.getCell(i, 3), b[1] ? '{{' + b[1] + '}}' : '', { ukuran: 9.5, pl: 4 });
    });
    return t;
  }
  function tabelUlang(judul, kolom, ph) {
    judulBagian(judul);
    const t = body.appendTable([kolom, ph]);
    t.setBorderColor('#E5E5E5').setBorderWidth(0.5);
    kolom.forEach(function (k, i) { const c = t.getCell(0, i); c.setBackgroundColor('#F7F3E3'); sel(c, k, { tebal: true, ukuran: 8.5, pl: 4 }); });
    ph.forEach(function (k, i) { sel(t.getCell(1, i), k, { ukuran: 9.5, pl: 4 }); });
  }
  function bagian(id) { return dk.bagian.filter(function (b) { return b.id === id && b.aktif; })[0]; }

  /* ---- kop: logo kiri, judul dokumen kanan ---- */
  const kop = tanpaGaris(body.appendTable([[' ', ' ']]));
  try { body.getChild(0).removeFromParent(); } catch (e) { } /* paragraf kosong bawaan di atas kop */
  sel(kop.getCell(0, 0), '{{LOGO}}', { lebar: 260 });
  sel(kop.getCell(0, 1), String(dk.judul || deNamaDok_(kode)).toUpperCase(), { tebal: true, warna: EMAS, kanan: true, ukuran: 11 });
  if (dk.tagline) {
    const tg = kop.getCell(0, 1).appendParagraph(String(dk.tagline));
    tg.setAlignment(DocumentApp.HorizontalAlignment.RIGHT); tg.editAsText().setItalic(true).setFontSize(9).setForegroundColor(ABU).setBold(false);
  }
  const garis = body.appendTable([[' ']]); garis.setBorderWidth(0);
  const cg = garis.getCell(0, 0); cg.setBackgroundColor('#D9BB45').setPaddingTop(0).setPaddingBottom(0); cg.getChild(0).asParagraph().editAsText().setFontSize(1);

  if (jenis === 'profil') {
    /* identitas utama: foto + nama */
    const idt = tanpaGaris(body.appendTable([[' ', ' ']]));
    if (dk.foto !== false) sel(idt.getCell(0, 0), '{{FOTO}}', { lebar: 110, pt: 8 }); else sel(idt.getCell(0, 0), '', { lebar: 10 });
    sel(idt.getCell(0, 1), '{{NAMA}}', { tebal: true, ukuran: 18, pt: 10, pl: 10 });
    [['ID Profil {{ID_PROFIL}}   ·   Kode SFN {{KODE_ITI}}', ABU], ['{{LABEL}}', EMAS], ['Status data: {{STATUS_DATA}}   ·   Kelengkapan {{SKOR}}%', ABU]].forEach(function (x) {
      const p = idt.getCell(0, 1).appendParagraph(x[0]); p.editAsText().setFontSize(9.5).setBold(false).setForegroundColor(x[1]); p.setIndentStart(10);
    });
    dk.bagian.forEach(function (b) {
      if (!b.aktif) return;
      if (b.kolom) { judulBagian(b.judul); tabelIsian(b.kolom); return; }
      if (b.id === 'keluarga') return tabelUlang(b.judul, ['Nama', 'Hubungan', 'ID Profil'], ['{{#KELUARGA}}{{k.nama}}', '{{k.hubungan}}', '{{k.id}}']);
      if (b.id === 'riwayat') return tabelUlang(b.judul, ['Grup keberangkatan', 'Tanggal', 'Paket', 'Peran'], ['{{#RIWAYAT}}{{r.grup}}', '{{r.tanggal}}', '{{r.paket}}', '{{r.peran}}']);
      if (b.id === 'berkas') { judulBagian(b.judul); paragraf('{{BERKAS}}'); return; }
      if (b.id === 'poin') { judulBagian(b.judul); paragraf('{{POIN}}'); return; }
    });
  } else if (jenis === 'grup') {
    const jd = body.appendParagraph('{{GRUP_NAMA}}'); jd.editAsText().setBold(true).setFontSize(18).setForegroundColor(TINTA); jd.setSpacingBefore(10);
    const pr = body.appendParagraph('{{PERIODE}}'); pr.editAsText().setBold(false).setFontSize(9.5).setForegroundColor(ABU);
    dk.bagian.forEach(function (b) {
      if (!b.aktif) return;
      if (b.kolom) { judulBagian(b.judul); tabelIsian(b.kolom); return; }
      if (b.id === 'penerbangan') return tabelUlang(b.judul, ['No', 'Nama Maskapai', 'Nomor Penerbangan', 'Arah', 'Sektor', 'Berangkat', 'Tiba'],
        ['{{#PENERBANGAN}}{{t.no}}', '{{t.maskapai}}', '{{t.nomor}}', '{{t.arah}}', '{{t.sektor}}', '{{t.berangkat}}', '{{t.tiba}}']);
      if (b.id === 'hotel') return tabelUlang(b.judul, ['No', 'Nama Hotel', 'Lokasi', 'Jumlah Malam', 'Check-In', 'Check-Out'],
        ['{{#HOTEL}}{{h.no}}', '{{h.nama}}', '{{h.lokasi}}', '{{h.malam}}', '{{h.masuk}}', '{{h.keluar}}']);
      if (b.id === 'peserta') return tabelUlang(b.judul, ['No', 'Nama', 'L/P', 'Tanggal Lahir', 'Paspor', 'Peran', 'No HP'],
        ['{{#PESERTA}}{{p.no}}', '{{p.nama}}', '{{p.jk}}', '{{p.lahir}}', '{{p.paspor}}', '{{p.peran}}', '{{p.hp}}']);
    });
  } else if (jenis === 'kehadiran') {
    const jd = body.appendParagraph(String(dk.judul || 'LAPORAN KEHADIRAN')); jd.editAsText().setBold(true).setFontSize(18).setForegroundColor(TINTA); jd.setSpacingBefore(10);
    const pr = body.appendParagraph('{{LINGKUP}}   ·   {{PERIODE}}'); pr.editAsText().setBold(false).setFontSize(9.5).setForegroundColor(ABU);
    dk.bagian.forEach(function (b) {
      if (!b.aktif) return;
      if (b.kolom) { judulBagian(b.judul); tabelIsian(b.kolom); return; }
      if (b.id === 'agenda') return tabelUlang(b.judul, ['Tanggal', 'Agenda', 'Jenis', 'Hadir', 'SM', 'ST', 'Bukan anggota', 'Tamu'],
        ['{{#AGENDA}}{{a.tanggal}}', '{{a.nama}}', '{{a.jenis}}', '{{a.hadir}}', '{{a.sm}}', '{{a.st}}', '{{a.non}}', '{{a.tamu}}']);
      if (b.id === 'orang') return tabelUlang(b.judul, ['No', 'Nama', 'Kode anggota', 'Kategori', 'Kehadiran', 'Keterangan'],
        ['{{#ORANG}}{{o.no}}', '{{o.nama}}', '{{o.kode}}', '{{o.kategori}}', '{{o.hadir}}', '{{o.ket}}']);
    });
  } else {
    const jd = body.appendParagraph(String(dk.judul || 'LAPORAN FOLLOW UP')); jd.editAsText().setBold(true).setFontSize(18).setForegroundColor(TINTA); jd.setSpacingBefore(10);
    const pr = body.appendParagraph('{{PERIODE}}   ·   {{PETUGAS}}'); pr.editAsText().setBold(false).setFontSize(9.5).setForegroundColor(ABU);
    dk.bagian.forEach(function (b) {
      if (!b.aktif) return;
      if (b.kolom) { judulBagian(b.judul); tabelIsian(b.kolom); return; }
      if (b.id === 'petugas') return tabelUlang(b.judul, ['Petugas', 'Orang dihubungi', 'Interaksi', 'Bersedia', 'Menolak / menunda'],
        ['{{#PETUGAS}}{{u.nama}}', '{{u.orang}}', '{{u.interaksi}}', '{{u.bersedia}}', '{{u.menolak}}']);
      if (b.id === 'harian') return tabelUlang(b.judul, ['Tanggal', 'Orang dihubungi', 'Interaksi'],
        ['{{#HARIAN}}{{d.tanggal}}', '{{d.orang}}', '{{d.interaksi}}']);
      if (b.id === 'rinci') return tabelUlang(b.judul, ['Tanggal', 'Nama', 'Sumber', 'Cara', 'Hasil', 'Petugas', 'Catatan'],
        ['{{#RINCI}}{{c.tanggal}}', '{{c.nama}}', '{{c.sumber}}', '{{c.cara}}', '{{c.status}}', '{{c.oleh}}', '{{c.catatan}}']);
    });
  }

  /* ---- verifikasi QR ---- */
  if (dk.qr !== false) {
    body.appendParagraph(' ').setSpacingBefore(10);
    const ver = tanpaGaris(body.appendTable([[' ', ' ']]));
    ver.getCell(0, 0).setBackgroundColor('#FAF7EC'); ver.getCell(0, 1).setBackgroundColor('#FAF7EC');
    sel(ver.getCell(0, 0), '{{QR}}', { lebar: 86, pt: 6, pb: 6, pl: 6 });
    sel(ver.getCell(0, 1), 'Keaslian dokumen dapat diperiksa dengan memindai kode QR atau membuka:', { ukuran: 8.5, warna: ABU, pt: 10, pl: 6 });
    [['{{URL_VERIFIKASI}}', TINTA], ['Kode verifikasi {{KODE_VERIFIKASI}}   ·   Nomor {{NOMOR}}   ·   Dicetak {{TANGGAL}}', ABU]].forEach(function (x) {
      const p = ver.getCell(0, 1).appendParagraph(x[0]); p.editAsText().setFontSize(8.5).setBold(false).setForegroundColor(x[1]); p.setIndentStart(6);
    });
  }
  /* ---- kaki halaman ---- */
  const kaki = doc.addFooter();
  const pk = kaki.getChild(0).asParagraph();
  pk.setText('{{INSTITUSI_NAMA}}  ·  {{INSTITUSI_ALAMAT}}');
  pk.setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setFontSize(7.5).setForegroundColor(ABU).setFontFamily('Nunito Sans');
  const pk2 = kaki.appendParagraph('{{INSTITUSI_KONTAK}}');
  pk2.setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setFontSize(7.5).setForegroundColor(ABU).setFontFamily('Nunito Sans');
  doc.saveAndClose();

  const semua = bacaSemua_('DE_Template').filter(function (x) { return x.kode === kode; });
  const versi = semua.reduce(function (m, x) { return Math.max(m, Number(x.versi) || 0); }, 0) + 1;
  const nonaktif = semua.filter(function (x) { return x.aktif === 'YA'; });
  nonaktif.forEach(function (x) { x.aktif = 'TIDAK'; });
  if (nonaktif.length) perbaruiBanyak_('DE_Template', nonaktif);
  const t = { id: uid_('TPL-'), kode: kode, nama: deNamaDok_(kode), engine: 'docs', fileId: doc.getId(),
    bidang: JSON.stringify({ sidik: deSidik_({ i: cfg.institusi, d: dk }), kunci: Object.keys(label).concat(DE_KUNCI_UMUM) }),
    versi: versi, aktif: 'YA', diperbarui: stempel_() };
  tambah_('DE_Template', [t]);
  return t;
}

/* ---------------- data: isian yang sama di semua dokumen ---------------- */
function deUmum_() {
  const ins = deKonfig_().institusi;
  return { TAHUN: Utilities.formatDate(new Date(), TZ, 'yyyy'), TANGGAL: Bersama.fmtTanggal(Bersama.hariIni()),
    INSTITUSI_NAMA: ins.nama, INSTITUSI_ALAMAT: ins.alamat, INSTITUSI_KONTAK: ins.kontak };
}

/* ---------------- data Lembar Profil ---------------- */
function deDataProfil_(profilId, samarkan) {
  const p = ambil_('Profil', profilId);
  if (!p) throw galat_('NOT_FOUND', 'Profil ' + profilId + ' tidak ditemukan.');
  const peserta = ambilBanyak_('Peserta', 'profilId', p.id), grup = {};
  peserta.forEach(function (s) { if (!grup[s.grupId]) grup[s.grupId] = ambil_('Grup', s.grupId); });
  const riwayat = peserta.map(function (s) { const g = grup[s.grupId] || {}; return { tanggal: g.tanggal || '', peran: s.peran, nama: g.nama || s.grupId, paket: s.paket || g.jenisPaket || '' }; })
    .sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  /* baris (profilId=X, jenis=J, terkaitId=Y): "Y adalah J dari X" */
  const hub = ambilBanyak_('Hubungan', 'profilId', p.id).map(function (h) { return { id: h.terkaitId, jenis: h.jenis, balik: false }; })
    .concat(ambilBanyak_('Hubungan', 'terkaitId', p.id).map(function (h) { return { id: h.profilId, jenis: h.jenis, balik: true }; }));
  const keluarga = hub.map(function (h) {
    const x = ambil_('Profil', h.id) || { nama: h.id, jk: '' };
    return { nama: x.nama, hubungan: h.balik ? Bersama.kebalikan(h.jenis, x.jk) : h.jenis, id: h.id };
  });
  const label = Bersama.labelProfil(p, riwayat);
  hitungStatus_(p, jumlahCekTerbuka_(p.id), peserta.length > 0);
  const ada = Bersama.berkasAda(p);
  const berkas = Bersama.BERKAS_UTAMA.map(function (j) { return Bersama.BERKAS_PROFIL[j] + (ada.indexOf(j) > -1 || (j === 'FOTO' && p.fotoId) ? ' ✓' : ' —'); }).join('     ');
  const pengajak = p.diajakOleh ? (ambil_('Profil', p.diajakOleh) || {}).nama || p.diajakOleh : '—';
  const tgl = function (x) { return x ? Bersama.fmtTanggal(x) : '—'; }, isi = function (x) { return String(x || '').trim() || '—'; };
  const agt = anggotaProfil_(p.id), pn = ringkasPoin_(p.id);
  const kodeIti = agt && agt.status === 'AKTIF' ? Bersama.kodeAnggota(agt) + '  ·  Shahib ' + (agt.jenis === 'TRAVELPRENEUR' ? 'Travelpreneur' : 'Membership') : '—';
  const teksPoin = pn.aktif || pn.tertahan ? (pn.aktif.toLocaleString('id-ID') + ' poin aktif' + (pn.tertahan ? '  ·  ' + pn.tertahan.toLocaleString('id-ID') + ' poin tertahan (aktif saat menjadi anggota)' : '')) : pn.beku ? pn.beku.toLocaleString('id-ID') + ' poin dibekukan (keanggotaan nonaktif)' : 'Belum ada poin tercatat.';
  return {
    profil: p,
    teks: Object.assign(deUmum_(), {
      NAMA: p.nama, ID_PROFIL: p.id, KODE_ITI: kodeIti, LABEL: label.length ? label.join('  ·  ') : 'Jamaah', STATUS_DATA: Bersama.NAMA_STATUS[p.statusData] || 'Kurang',
      SKOR: String(p.skor || 0), NIK: p.nik ? (samarkan ? Bersama.samarkanNik(p.nik) : p.nik) : '—', JK: p.jk === 'L' ? 'Laki-laki' : p.jk === 'P' ? 'Perempuan' : '—',
      TTL: (p.tempatLahir ? Bersama.judul(p.tempatLahir) + ', ' : '') + tgl(p.tglLahir), TEMPAT_LAHIR: isi(p.tempatLahir), TGL_LAHIR: tgl(p.tglLahir),
      USIA: p.tglLahir ? String(Bersama.usia(p.tglLahir)) : '—', NAMA_AYAH: isi(p.namaAyah), ALAMAT: isi(String(p.alamat || '').replace(/\s*\n\s*/g, ', ')),
      KABUPATEN: isi(p.kabupaten), PROVINSI: isi(p.provinsi), HP: p.hp ? Bersama.fmtHp(p.hp) : '—', EMAIL: isi(p.email), STATUS_NIKAH: isi(p.statusNikah),
      PENDIDIKAN: isi(p.pendidikan), PEKERJAAN: isi(p.pekerjaan), KEWARGANEGARAAN: isi(p.kewarganegaraan),
      PASPOR: p.paspor ? (samarkan ? Bersama.samarkanPaspor(p.paspor) : p.paspor) : '—', PASPOR_KOTA: isi(p.pasporKota), PASPOR_TERBIT: tgl(p.pasporTerbit),
      PASPOR_HABIS: tgl(p.pasporHabis), BPJS: p.bpjs ? (samarkan ? Bersama.samarkanPaspor(p.bpjs) : p.bpjs) : '—', DIAJAK_OLEH: pengajak, BERKAS: berkas,
      POIN: teksPoin
    }),
    ulang: {
      KELUARGA: keluarga,
      RIWAYAT: riwayat.map(function (r) { return { grup: r.nama, tanggal: r.tanggal ? Bersama.fmtTanggal(r.tanggal, 'pendek') : '—', paket: r.paket || '—', peran: Bersama.judul(r.peran) }; })
    }
  };
}

/* ---------------- render ---------------- */
function nilaiPengubah_(v, pengubah) {
  let x = v == null ? '' : String(v);
  (pengubah || []).forEach(function (m) {
    const a = m.split(':'), n = a[0].toLowerCase(), arg = a.slice(1).join(':');
    if (n === 'kapital') x = x.toUpperCase();
    else if (n === 'kecil') x = x.toLowerCase();
    else if (n === 'judul') x = Bersama.judul(x);
    else if (n === 'bawaan' && (!x || x === '—')) x = arg;
    else if (n === 'tanggal' && /^\d{4}-\d{2}-\d{2}$/.test(x)) x = Utilities.formatDate(Bersama.keDate(x), 'UTC', arg || 'dd/MM/yyyy');
  });
  return x;
}
function deGanti_(el, literal, nilai) {
  const pola = escRe_(literal), bersih = String(nilai == null ? '' : nilai).replace(/\{\{|\}\}/g, '').replace(/\r?\n/g, ', ');
  let r = el.findText(pola), aman = 0;
  while (r && aman++ < 200) {
    const t = r.getElement().asText(), a = r.getStartOffset(), b = r.getEndOffsetInclusive();
    const attrs = t.getAttributes(a), gaya = {};
    Object.keys(attrs).forEach(function (k) { if (attrs[k] !== null && attrs[k] !== undefined) gaya[k] = attrs[k]; });
    t.deleteText(a, b);
    if (bersih) { t.insertText(a, bersih); t.setAttributes(a, a + bersih.length - 1, gaya); }
    r = el.findText(pola);
  }
}
function deGambar_(el, literal, blob, lebar) {
  const pola = escRe_(literal);
  let r = el.findText(pola), aman = 0;
  while (r && aman++ < 20) {
    const t = r.getElement().asText(), a = r.getStartOffset(), b = r.getEndOffsetInclusive();
    t.deleteText(a, b);
    if (blob) {
      const par = t.getParent();
      if (par && typeof par.insertInlineImage === 'function') {
        const img = par.insertInlineImage(a > 0 ? par.getChildIndex(t) + 1 : par.getChildIndex(t), blob);
        const w = img.getWidth(), h = img.getHeight();
        if (w && h && lebar) { img.setWidth(lebar); img.setHeight(Math.round(h * lebar / w)); }
      }
    }
    r = el.findText(pola);
  }
}
function deUlangBaris_(el, kunci, items) {
  const pola = escRe_('{{#' + kunci + '}}');
  let r = el.findText(pola), aman = 0;
  while (r && aman++ < 10) {
    let row = r.getElement();
    while (row && row.getType() !== DocumentApp.ElementType.TABLE_ROW) row = row.getParent();
    if (!row) { const t = r.getElement().asText(); t.deleteText(r.getStartOffset(), r.getEndOffsetInclusive()); r = el.findText(pola); continue; }
    const tabel = row.getParent().asTable(), idx = tabel.getChildIndex(row), daftar = items.length ? items : [null];
    daftar.forEach(function (it, i) {
      const baru = tabel.insertTableRow(idx + 1 + i, row.copy());
      deGanti_(baru, '{{#' + kunci + '}}', '');
      const ph = (baru.getText().match(/\{\{\s*[a-z]\.[A-Za-z0-9_]+\s*\}\}/g) || []).filter(function (x, j, a) { return a.indexOf(x) === j; });
      ph.forEach(function (lit, j) {
        const f = lit.replace(/[{}\s]/g, '').split('.')[1];
        deGanti_(baru, lit, it ? (it[f] == null || it[f] === '' ? '—' : it[f]) : (j === 0 ? 'Belum ada data' : ''));
      });
    });
    tabel.removeRow(idx);
    r = el.findText(pola);
  }
}
/* isi satu wadah (body/header/footer) */
function deIsi_(el, data, gambar) {
  if (!el) return;
  Object.keys(data.ulang || {}).forEach(function (k) { deUlangBaris_(el, k, data.ulang[k]); });
  dePindaiTeks_(el.getText()).forEach(function (ph) {
    if (ph.jenis === 'gambar') deGambar_(el, ph.literal, gambar[ph.kunci] || null, ph.kunci === 'LOGO' ? 190 : ph.kunci === 'FOTO' ? 96 : 74);
    else if (ph.jenis === 'teks') deGanti_(el, ph.literal, nilaiPengubah_(data.teks[ph.kunci] != null ? data.teks[ph.kunci] : '', ph.pengubah));
    else deGanti_(el, ph.literal, '');
  });
}
function deBlobLogo_() {
  const peta = asetPeta_(), a = peta.logoDokumen || peta.logo;
  if (!a) return null;
  try { return DriveApp.getFileById(a.id).getBlob(); } catch (e) { return null; }
}
function deBlobFoto_(p) {
  if (!p.fotoId) return null;
  try { return DriveApp.getFileById(p.fotoId).getBlob(); } catch (e) { return null; }
}
function deBlobQr_(url) {
  const q = qrcode(0, 'M'); q.addData(url); q.make();
  const b64 = q.createDataURL(4, 8).split(',')[1];
  return Utilities.newBlob(Utilities.base64Decode(b64), 'image/gif', 'qr.gif');
}
function deUrlVerifikasi_(basis) {
  let u = pengaturan_('urlAplikasi');
  if (!u && basis && /^https:\/\//.test(basis)) { u = String(basis).replace(/[^\/]*$/, ''); denganKunci_(function () { pengaturanSet_('urlAplikasi', u); }); }
  if (!u) u = 'https://rihlana.github.io/ecosystem/';
  if (!/\/$/.test(u)) u += '/';
  return u + 'verifikasi.html?k=';
}
function deNomor_(kode) {
  const th = Utilities.formatDate(new Date(), TZ, 'yyyy');
  const rows = bacaSemua_('DE_Nomor'), r = rows.filter(function (x) { return x.kode === kode && String(x.tahun) === th; })[0];
  let n;
  if (r) { n = Number(r.urut) + 1; r.urut = n; perbarui_('DE_Nomor', r); } else { n = 1; tambah_('DE_Nomor', [{ kode: kode, tahun: th, urut: 1 }]); }
  return kode + '/' + th + '/' + ('0000' + n).slice(-5);
}
function deKunciData_(p, samarkan, t) {
  return [p.versi, prop_('REVT_Hubungan', 0), prop_('REVT_Peserta', 0), prop_('REVT_Grup', 0), prop_('REVT_Pengaturan', 0), prop_('REVT_Anggota', 0), prop_('REVT_Poin', 0), t.versi, samarkan ? 1 : 0, Bersama.hariIni()].join('|');
}

/* ---------------- Lembar Profil satu jamaah ---------------- */
function dokLembarProfil_(p, sesi) {
  const samarkan = !!p.samarkan, t = deTemplate_(), data = deDataProfil_(wajib_(p.profilId, 'Profil belum dipilih.'), samarkan);
  const kunci = deKunciData_(data.profil, samarkan, t);
  /* data belum berubah → kirim PDF yang sama (hemat waktu & ruang Drive) */
  const lama = ambilBanyak_('DE_Dokumen', 'profilId', data.profil.id).filter(function (d) { return d.kunciData === kunci && d.status === 'TERBIT' && !d.grupId; })[0];
  if (lama) {
    try {
      const b = DriveApp.getFileById(lama.fileId).getBlob();
      catat_(sesi, 'PDF_PRATINJAU', 'Profil', data.profil.id, 'Lembar Profil ' + lama.nomor + (samarkan ? ' (disamarkan)' : ''));
      return { nama: b.getName(), data: Utilities.base64Encode(b.getBytes()), nomor: lama.nomor, kode: lama.kodeVerifikasi, url: deUrlVerifikasi_(p.basisUrl) + lama.kodeVerifikasi };
    } catch (e) { }
  }
  const kodeV = acak_(20), url = deUrlVerifikasi_(p.basisUrl) + kodeV;
  const nomor = denganKunci_(function () { return deNomor_('LP'); });
  data.teks.KODE_VERIFIKASI = kodeV; data.teks.URL_VERIFIKASI = url; data.teks.NOMOR = nomor;
  const salinan = DriveApp.getFileById(t.fileId).makeCopy('Lembar Profil ' + data.profil.id, folderProp_('DOKUMEN'));
  const doc = DocumentApp.openById(salinan.getId());
  const gambar = { LOGO: deBlobLogo_(), FOTO: deBlobFoto_(data.profil), QR: deBlobQr_(url) };
  deIsi_(doc.getBody(), data, gambar); deIsi_(doc.getHeader(), data, gambar); deIsi_(doc.getFooter(), data, gambar);
  doc.saveAndClose();
  const nama = 'LEMBAR PROFIL ' + data.profil.id + ' ' + String(data.profil.nama).toUpperCase() + (samarkan ? ' (DISAMARKAN)' : '') + '.pdf';
  const pdf = salinan.getAs(MimeType.PDF).setName(nama), bytes = pdf.getBytes();
  const file = folderProp_('DOKUMEN').createFile(pdf);
  salinan.setTrashed(true);
  denganKunci_(function () {
    tambah_('DE_Dokumen', [{ id: uid_('DOK-'), templateId: t.id, versi: t.versi, nomor: nomor, status: 'TERBIT', profilId: data.profil.id, grupId: '',
      samarkan: samarkan ? 'YA' : '', kunciData: kunci, kodeVerifikasi: kodeV, hashPdf: sha256Hex_(bytes), fileId: file.getId(),
      dibuat: stempel_(), oleh: sesi.username, diubah: Date.now() }]);
  });
  catat_(sesi, 'PDF_TERBIT', 'Profil', data.profil.id, 'Lembar Profil ' + nomor + (samarkan ? ' (disamarkan)' : ''));
  return { nama: nama, data: Utilities.base64Encode(bytes), nomor: nomor, kode: kodeV, url: url };
}

/* ---------------- Lembar Profil satu grup (maks. 50), diproses bertahap ---------------- */
function dokGrupMulai_(p, sesi) {
  const g = ambil_('Grup', wajib_(p.grupId, 'Grup belum dipilih.'));
  if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  const ids = (p.profilIds || []).map(String).filter(Boolean);
  if (!ids.length) throw galat_('VALIDATION', 'Pilih minimal satu jamaah.');
  if (ids.length > 50) throw galat_('VALIDATION', 'Maksimal 50 jamaah sekali buat.');
  const t = deTemplate_();
  const salinan = DriveApp.getFileById(t.fileId).makeCopy('Lembar Profil Grup ' + g.id, folderProp_('DOKUMEN'));
  const doc = DocumentApp.openById(salinan.getId());
  doc.getBody().clear();
  doc.saveAndClose();
  const job = { id: uid_('JOB-'), docId: salinan.getId(), grupId: g.id, grupNama: g.nama, ids: ids, i: 0, samarkan: !!p.samarkan, dok: [], t: t, basis: p.basisUrl || '', user: sesi.username };
  CacheX.put('dokjob_' + job.id, job, 3600);
  return { jobId: job.id, total: ids.length };
}
function dokGrupLanjut_(p, sesi) {
  const job = CacheX.get('dokjob_' + p.jobId);
  if (!job || job.user !== sesi.username) throw galat_('NOT_FOUND', 'Proses pembuatan PDF tidak ditemukan atau sudah kedaluwarsa. Ulangi dari awal.');
  const t0 = Date.now(), tpl = DocumentApp.openById(job.t.fileId), tb = tpl.getBody(), doc = DocumentApp.openById(job.docId), body = doc.getBody();
  const logo = deBlobLogo_(), T = DocumentApp.ElementType;
  while (job.i < job.ids.length && Date.now() - t0 < 22000) {
    const data = deDataProfil_(job.ids[job.i], job.samarkan), kodeV = acak_(20), url = deUrlVerifikasi_(job.basis) + kodeV;
    const nomor = denganKunci_(function () { return deNomor_('LP'); });
    data.teks.KODE_VERIFIKASI = kodeV; data.teks.URL_VERIFIKASI = url; data.teks.NOMOR = nomor;
    if (job.i > 0) body.appendPageBreak();
    for (let c = 0; c < tb.getNumChildren(); c++) {
      const el = tb.getChild(c).copy(), ty = el.getType();
      if (ty === T.PARAGRAPH) body.appendParagraph(el); else if (ty === T.TABLE) body.appendTable(el); else if (ty === T.LIST_ITEM) body.appendListItem(el);
    }
    deIsi_(body, data, { LOGO: logo, FOTO: deBlobFoto_(data.profil), QR: deBlobQr_(url) });
    if (job.i === 0) deIsi_(doc.getFooter(), data, {});
    job.dok.push({ profilId: data.profil.id, nomor: nomor, kode: kodeV });
    job.i++;
  }
  doc.saveAndClose();
  if (job.i < job.ids.length) { CacheX.put('dokjob_' + job.id, job, 3600); return { selesai: false, proses: job.i, total: job.ids.length }; }
  const f = DriveApp.getFileById(job.docId);
  const nama = 'LEMBAR PROFIL GRUP ' + job.grupId + ' ' + String(job.grupNama).toUpperCase() + (job.samarkan ? ' (DISAMARKAN)' : '') + '.pdf';
  const pdf = f.getAs(MimeType.PDF).setName(nama), bytes = pdf.getBytes(), file = folderProp_('DOKUMEN').createFile(pdf), hash = sha256Hex_(bytes);
  f.setTrashed(true);
  denganKunci_(function () {
    const now = Date.now();
    tambah_('DE_Dokumen', job.dok.map(function (d) {
      return { id: uid_('DOK-'), templateId: job.t.id, versi: job.t.versi, nomor: d.nomor, status: 'TERBIT', profilId: d.profilId, grupId: job.grupId,
        samarkan: job.samarkan ? 'YA' : '', kunciData: '', kodeVerifikasi: d.kode, hashPdf: hash, fileId: file.getId(), dibuat: stempel_(), oleh: sesi.username, diubah: now };
    }));
  });
  CacheService.getScriptCache().remove('dokjob_' + job.id);
  catat_(sesi, 'PDF_TERBIT', 'Grup', job.grupId, 'Lembar Profil grup ' + job.grupNama + ' (' + job.dok.length + ' jamaah)' + (job.samarkan ? ', disamarkan' : ''));
  return { selesai: true, proses: job.i, total: job.ids.length, nama: nama, data: Utilities.base64Encode(bytes) };
}

/* ---------------- verifikasi publik (QR) ---------------- */
function verifikasiCek_(p) {
  const k = String(p.k || p.kode || '').trim();
  if (!/^[A-Za-z0-9]{20}$/.test(k)) return { valid: false, pesan: 'Kode verifikasi tidak sah.' };
  const d = ambil_('DE_Dokumen', k, 'kodeVerifikasi');
  if (!d) return { valid: false, pesan: 'Dokumen tidak terdaftar.' };
  const tpl = ambil_('DE_Template', d.templateId) || {};
  const jenis = tpl.kode === DE_KODE_GRUP ? 'Lembar Grup Keberangkatan' : tpl.kode === DE_KODE_FU ? 'Laporan Follow Up' : 'Lembar Profil Jamaah';
  const prof = d.profilId ? ambil_('Profil', d.profilId) || {} : {};
  const grup = !d.profilId && d.grupId ? ambil_('Grup', d.grupId) || {} : {};
  return { valid: d.status === 'TERBIT', status: d.status, jenis: jenis, nomor: d.nomor, terbit: d.dibuat,
    nama: prof.nama || grup.nama || '', profilId: d.profilId, penerbit: deKonfig_().institusi.nama + ' (Rihlana)', sidik: String(d.hashPdf || '').slice(0, 16) };
}

/* =====================================================================
 * Lembar Grup Keberangkatan & Laporan Follow Up (Rilis 7)
 * Susunannya diatur admin di Pengaturan → Dokumen & template.
 * ===================================================================== */
function deJam_(v) {
  const t = String(v || '').trim(); if (!t) return '—';
  const tgl = Bersama.fmtTanggal(t.slice(0, 10), 'pendek');
  return t.length > 10 ? tgl + ', ' + t.slice(11, 16) : tgl;
}
function deMalam_(a, b) {
  const n = a && b ? Bersama.selisihHari(String(a).slice(0, 10), String(b).slice(0, 10)) : 0;
  return n > 0 ? n + ' Malam' : '—';
}
function deDataGrup_(grupId) {
  const g = ambil_('Grup', grupId);
  if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  const ps = ambilBanyak_('Peserta', 'grupId', g.id);
  const urut = { 'TOUR LEADER': 0, MUTHAWWIF: 1, PEMBIMBING: 2, PETUGAS: 3, JAMAAH: 4 };
  ps.sort(function (a, b) { return (urut[a.peran] == null ? 4 : urut[a.peran]) - (urut[b.peran] == null ? 4 : urut[b.peran]); });
  const isi = function (x) { return String(x == null ? '' : x).trim() || '—'; };
  const nama = function (k) { return Bersama.petugasGrup(g, k).map(function (x) { return x.nama; }).join(', '); };
  const terbang = (jsonAman_(g.penerbanganTabel, []) || []).map(function (r, i) {
    return { no: i + 1, maskapai: isi(r.maskapai), nomor: isi(r.nomor), arah: r.arah === 'KEMBALI' ? 'Kembali' : 'Berangkat',
      sektor: isi(r.sektor), berangkat: deJam_(r.berangkat), tiba: deJam_(r.tiba) };
  });
  const hotel = (jsonAman_(g.hotelTabel, []) || []).map(function (r, i) {
    return { no: i + 1, nama: isi(r.nama), lokasi: isi(r.lokasi), malam: deMalam_(r.masuk, r.keluar), masuk: deJam_(r.masuk), keluar: deJam_(r.keluar) };
  });
  const peserta = ps.map(function (s, i) {
    const p = ambil_('Profil', s.profilId) || { nama: s.profilId };
    return { no: i + 1, nama: String(p.nama || '').toUpperCase(), jk: p.jk || '—', lahir: p.tglLahir ? Bersama.fmtTanggal(p.tglLahir, 'pendek') : '—',
      paspor: isi(p.paspor), peran: Bersama.judul(s.peran || 'Jamaah'), hp: p.hp ? Bersama.fmtHp(p.hp) : '—' };
  });
  return {
    grup: g,
    teks: Object.assign(deUmum_(), {
      GRUP_NAMA: String(g.nama || '').toUpperCase(), GRUP_ID: g.id,
      PERIODE: (Bersama.fmtTanggal(g.tanggal) || '—') + (g.tanggalPulang ? '  —  ' + Bersama.fmtTanggal(g.tanggalPulang) : ''),
      BERANGKAT: g.tanggal ? Bersama.fmtTanggal(g.tanggal) : '—', PULANG: g.tanggalPulang ? Bersama.fmtTanggal(g.tanggalPulang) : '—',
      PAKET: isi(g.jenisPaket), MASKAPAI: isi(g.maskapai), PENERBANGAN: isi(g.penerbangan),
      HOTEL_MAKKAH: isi(g.hotelMakkah || g.hotel), HOTEL_MADINAH: isi(g.hotelMadinah),
      TOUR_LEADER: nama('tourLeader') || '—', MUTHAWWIF: nama('muthawwif') || '—',
      JUMLAH_JAMAAH: String(ps.filter(function (s) { return s.peran === 'JAMAAH'; }).length), JUMLAH_PESERTA: String(ps.length),
      CATATAN: isi(g.catatan)
    }),
    ulang: { PENERBANGAN: terbang, HOTEL: hotel, PESERTA: peserta }
  };
}
function deDataFu_(dari, sampai, oleh) {
  const fu = bacaSemua_('FollowUp').filter(function (f) {
    const t = String(f.tanggal).slice(0, 10);
    return t >= dari && t <= sampai && (!oleh || f.oleh === oleh);
  }).sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : 0; });
  const r = Bersama.ringkasFollowUp(fu, dari, sampai);
  const pengguna = {}; bacaSemua_('Pengguna').forEach(function (u) { pengguna[u.username] = u.nama || u.username; });
  const namaOrang = {};
  const rinci = fu.map(function (f) {
    const k = f.prospekId ? 'P' + f.prospekId : f.profilId;
    if (namaOrang[k] === undefined) {
      const o = f.prospekId ? ambil_('Prospek', f.prospekId) : ambil_('Profil', f.profilId);
      namaOrang[k] = o ? o.nama : (f.profilId || f.prospekId || '—');
    }
    return { tanggal: Bersama.fmtTanggal(f.tanggal, 'pendek'), nama: namaOrang[k], sumber: f.prospekId ? 'Cold prospek' : 'Jamaah',
      cara: f.cara || '—', status: STATUS_FU[f.status] || f.status, oleh: pengguna[f.oleh] || f.oleh,
      catatan: String(f.catatan || f.alasan || '').slice(0, 160) || '—' };
  });
  return {
    teks: Object.assign(deUmum_(), {
      PERIODE: Bersama.fmtTanggal(dari, 'pendek') + '  —  ' + Bersama.fmtTanggal(sampai, 'pendek'),
      PETUGAS: oleh ? (pengguna[oleh] || oleh) : 'Semua petugas',
      INTERAKSI: String(r.interaksi), ORANG: String(r.orang), BERSEDIA: String(r.bersedia), MENOLAK: String(r.menolak),
      PROSPEK: String(r.prospek), DIBUAT: stempel_()
    }),
    ulang: {
      PETUGAS: r.perUser.map(function (u) { return { nama: pengguna[u.oleh] || u.oleh, orang: String(u.orang), interaksi: String(u.interaksi), bersedia: String(u.bersedia), menolak: String(u.menolak) }; }),
      HARIAN: r.perHari.map(function (d) { return { tanggal: Bersama.fmtTanggal(d.tanggal, 'pendek'), orang: String(d.orang), interaksi: String(d.interaksi) }; }),
      RINCI: rinci
    }
  };
}
/* satu alur terbit: salin template → isi → PDF → catat DE_Dokumen */
function deTerbitkan_(kode, data, opsi, sesi) {
  const t = deTemplate_(kode), kodeV = acak_(20), url = deUrlVerifikasi_(opsi.basisUrl) + kodeV;
  const nomor = denganKunci_(function () { return deNomor_(opsi.awalan); });
  data.teks.KODE_VERIFIKASI = kodeV; data.teks.URL_VERIFIKASI = url; data.teks.NOMOR = nomor;
  const salinan = DriveApp.getFileById(t.fileId).makeCopy(opsi.namaKerja, folderProp_('DOKUMEN'));
  const doc = DocumentApp.openById(salinan.getId());
  const gambar = { LOGO: deBlobLogo_(), QR: deBlobQr_(url) };
  deIsi_(doc.getBody(), data, gambar); deIsi_(doc.getHeader(), data, gambar); deIsi_(doc.getFooter(), data, gambar);
  doc.saveAndClose();
  const pdf = salinan.getAs(MimeType.PDF).setName(opsi.nama), bytes = pdf.getBytes();
  const file = folderProp_('DOKUMEN').createFile(pdf);
  salinan.setTrashed(true);
  denganKunci_(function () {
    tambah_('DE_Dokumen', [{ id: uid_('DOK-'), templateId: t.id, versi: t.versi, nomor: nomor, status: 'TERBIT',
      profilId: '', grupId: opsi.grupId || '', samarkan: '', kunciData: '', kodeVerifikasi: kodeV, hashPdf: sha256Hex_(bytes),
      fileId: file.getId(), dibuat: stempel_(), oleh: sesi.username, diubah: Date.now() }]);
  });
  return { nama: opsi.nama, data: Utilities.base64Encode(bytes), nomor: nomor, kode: kodeV, url: url };
}
function dokLembarGrup_(p, sesi) {
  const data = deDataGrup_(wajib_(p.grupId, 'Grup belum dipilih.'));
  const nama = 'LEMBAR GRUP ' + data.grup.id + ' ' + String(data.grup.nama).toUpperCase() + '.pdf';
  const hasil = deTerbitkan_(DE_KODE_GRUP, data, { awalan: 'LG', nama: nama, namaKerja: 'Lembar Grup ' + data.grup.id, grupId: data.grup.id, basisUrl: p.basisUrl }, sesi);
  catat_(sesi, 'PDF_TERBIT', 'Grup', data.grup.id, 'Lembar Grup ' + hasil.nomor + ' · ' + data.grup.nama);
  return hasil;
}
function dokLaporanFu_(p, sesi) {
  const pola = /^\d{4}-\d{2}-\d{2}$/, dari = String(p.dari || ''), sampai = String(p.sampai || '');
  if (!pola.test(dari) || !pola.test(sampai)) throw galat_('VALIDATION', 'Pilih tanggal awal dan akhir periode.');
  if (dari > sampai) throw galat_('VALIDATION', 'Tanggal awal harus sebelum tanggal akhir.');
  if (Bersama.selisihHari(dari, sampai) > 366) throw galat_('VALIDATION', 'Periode maksimal satu tahun.');
  const oleh = String(p.oleh || '');
  const data = deDataFu_(dari, sampai, oleh);
  const nama = 'LAPORAN FOLLOW UP ' + dari + ' sd ' + sampai + (oleh ? ' ' + oleh.toUpperCase() : '') + '.pdf';
  const hasil = deTerbitkan_(DE_KODE_FU, data, { awalan: 'LF', nama: nama, namaKerja: 'Laporan Follow Up ' + dari, basisUrl: p.basisUrl }, sesi);
  catat_(sesi, 'PDF_TERBIT', 'Dokumen', hasil.nomor, 'Laporan Follow Up ' + dari + ' s.d. ' + sampai + (oleh ? ' · ' + oleh : ''));
  return hasil;
}

/* Laporan Kehadiran: satu agenda, satu orang, atau satu periode (paling banyak 300 baris orang; lengkapnya di Excel) */
const DE_BATAS_ORANG = 300;
function deDataHadir_(p) {
  const hari = hariIniServer_(), jam = stempel_().slice(11, 16), pola = /^\d{4}-\d{2}-\d{2}$/, semua = bacaSemua_('Agenda').filter(function (a) { return a.status !== 'BATAL'; });
  let agenda, lingkup, dari = String(p.dari || ''), sampai = String(p.sampai || '');
  const orang = p.profilId ? ambil_('Profil', p.profilId) : null;
  if (p.profilId && !orang) throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (p.agendaId) {
    agenda = semua.filter(function (a) { return a.id === p.agendaId; });
    if (!agenda.length) throw galat_('NOT_FOUND', 'Agenda tidak ditemukan.');
    lingkup = agenda[0].nama; dari = sampai = agenda[0].tanggal;
  } else {
    if (!pola.test(dari) || !pola.test(sampai) || dari > sampai) throw galat_('VALIDATION', 'Pilih tanggal awal dan akhir periode.');
    if (Bersama.selisihHari(dari, sampai) > 366) throw galat_('VALIDATION', 'Periode maksimal satu tahun.');
    agenda = semua.filter(function (a) { return a.tanggal >= dari && a.tanggal <= sampai && a.tanggal <= hari && (!p.jenis || a.jenis === p.jenis); });
    lingkup = orang ? orang.nama : p.jenis ? 'Agenda ' + JENIS_AGENDA[p.jenis] : 'Semua agenda';
  }
  agenda.sort(function (a, b) { return a.waktu < b.waktu ? -1 : 1; });
  const peta = {}; agenda.forEach(function (a) { peta[a.id] = { a: a, sm: 0, st: 0, non: 0, tamu: 0, hadir: 0, saya: null }; });
  const anggota = bacaSemua_('Anggota'), agt = {}; anggota.forEach(function (a) { if (a.status === 'AKTIF') agt[a.profilId] = a; });
  const profil = bacaKolom_('Profil', ['id', 'nama', 'arsip', 'anggotaMajelis', 'dibuat']), nama = {}; profil.forEach(function (x) { nama[x.id] = x.nama; });
  const semuaHadir = bacaSemua_('Kehadiran'), tgl = {}; semua.forEach(function (a) { tgl[a.id] = a.tanggal; });
  const mulai = Bersama.pesertaMajelis(profil, anggota, semuaHadir, tgl);
  const jenisOrang = function (pid) { return !pid ? 'tamu' : !agt[pid] ? 'non' : agt[pid].jenis === 'TRAVELPRENEUR' ? 'st' : 'sm'; };
  const per = {}; let hadir = 0, tidak = 0;
  semuaHadir.forEach(function (k) {
    const o = peta[k.agendaId]; if (!o || k.status === 'BATAL') return;
    if (orang) { if (k.profilId === orang.id) { o.saya = k; o.hadir++; hadir++; } return; }
    const j = jenisOrang(k.profilId), kunci = k.profilId || k.id;
    o[j]++; o.hadir++; hadir++; (o.siapa = o.siapa || {})[kunci] = 1;
    const x = per[kunci] || (per[kunci] = { nama: k.profilId ? nama[k.profilId] || k.profilId : (jsonAman_(k.dataTamu, {}).nama || 'Tamu'), kode: Bersama.kodeAnggota(agt[k.profilId]), j: j, n: 0, tidak: 0, jam: String(k.waktu).slice(11, 16), cara: k.cara });
    x.n++;
  });
  /* peserta majelis yang tidak absen ditulis "Tidak hadir" (hanya agenda yang sudah selesai dan sesudah ia terdaftar) */
  agenda.forEach(function (a) {
    const o = peta[a.id]; o.tidak = 0; o.selesai = Bersama.agendaSelesai(a, hari, jam);
    if (orang) { o.belum = !o.saya && mulai[orang.id] > a.tanggal; if (!o.saya && o.selesai && !o.belum) tidak++; return; }
    if (!o.selesai) return;
    Object.keys(mulai).forEach(function (pid) {
      if (mulai[pid] > a.tanggal || (o.siapa && o.siapa[pid])) return;
      o.tidak++; tidak++;
      const x = per[pid] || (per[pid] = { nama: nama[pid] || pid, kode: Bersama.kodeAnggota(agt[pid]), j: jenisOrang(pid), n: 0, tidak: 0, jam: '', cara: '' }); x.tidak++;
    });
  });
  const KAT = { sm: 'Shahib Membership', st: 'Shahib Travelpreneur', non: 'Bukan anggota', tamu: 'Tamu baru' }, CARA = { MANDIRI: 'Mandiri', MANUAL: 'Manual', KARTU: 'Kartu', NFC: 'Kartu NFC', TAMU: 'Tamu baru' };
  const persen = function (n, m) { return n + m ? Math.round(n / (n + m) * 100) + '%' : '—'; };
  const list = Object.keys(per).map(function (k) { return per[k]; }).sort(function (a, b) { return b.n - a.n || (p.agendaId && a.jam !== b.jam ? (a.jam < b.jam ? -1 : 1) : a.nama < b.nama ? -1 : 1); });
  const jml = { sm: 0, st: 0, non: 0, tamu: 0 }; let nOrang = 0; list.forEach(function (x) { if (x.n) { jml[x.j]++; nOrang++; } });
  const tg = function (x) { return Bersama.fmtTanggal(x, 'pendek'); };
  return {
    lingkup: lingkup, dari: dari, sampai: sampai,
    teks: Object.assign(deUmum_(), { LINGKUP: lingkup, PERIODE: dari === sampai ? tg(dari) : tg(dari) + '  —  ' + tg(sampai), JUMLAH_AGENDA: String(agenda.length), JUMLAH_HADIR: String(hadir), TIDAK: String(tidak),
      ORANG: orang ? '1' : String(nOrang), SM: String(jml.sm), ST: String(jml.st), NON: String(jml.non), TAMU: String(jml.tamu), DIBUAT: stempel_() }),
    ulang: {
      AGENDA: agenda.map(function (a) { const o = peta[a.id]; return { tanggal: tg(a.tanggal), nama: a.nama, jenis: JENIS_AGENDA[a.jenis] || '', hadir: orang ? (o.saya ? 'Hadir ' + String(o.saya.waktu).slice(11, 16) : o.belum ? 'Belum terdaftar' : o.selesai ? 'Tidak hadir' : 'Belum absen') : String(o.hadir), sm: orang ? '—' : String(o.sm), st: orang ? '—' : String(o.st), non: orang ? '—' : String(o.non), tamu: orang ? '—' : String(o.tamu) }; }),
      ORANG: orang ? [{ no: '1', nama: orang.nama, kode: Bersama.kodeAnggota(agt[orang.id]) || '—', kategori: agt[orang.id] ? JENIS_ANGGOTA[agt[orang.id].jenis] : 'Bukan anggota', hadir: 'Hadir ' + hadir + ', tidak hadir ' + tidak, ket: persen(hadir, tidak) }] :
        list.slice(0, DE_BATAS_ORANG).map(function (x, i) { return { no: String(i + 1), nama: x.nama, kode: x.kode || '—', kategori: KAT[x.j], hadir: p.agendaId ? (x.n ? 'Hadir ' + x.jam : 'Tidak hadir') : 'Hadir ' + x.n + ', tidak hadir ' + x.tidak, ket: p.agendaId ? (x.n ? CARA[x.cara] || x.cara : '—') : persen(x.n, x.tidak) }; })
          .concat(list.length > DE_BATAS_ORANG ? [{ no: '', nama: '… dan ' + (list.length - DE_BATAS_ORANG) + ' orang lainnya', kode: '', kategori: '', hadir: '', ket: 'Lengkapnya di Excel' }] : [])
    }
  };
}
function dokLaporanHadir_(p, sesi) {
  const data = deDataHadir_(p), nama = 'LAPORAN KEHADIRAN ' + String(data.lingkup).toUpperCase() + ' ' + data.dari + (data.sampai !== data.dari ? ' sd ' + data.sampai : '') + '.pdf';
  const hasil = deTerbitkan_(DE_KODE_HD, data, { awalan: 'LH', nama: nama, namaKerja: 'Laporan Kehadiran ' + data.dari, basisUrl: p.basisUrl }, sesi);
  catat_(sesi, 'PDF_TERBIT', 'Dokumen', hasil.nomor, 'Laporan Kehadiran ' + data.lingkup + ' ' + data.dari);
  return hasil;
}

/* ===== 15_QrLib.gs ===== */
/* 15_QrLib.gs — QR Code Generator for JavaScript (Kazuhiko Arase, MIT) v1.4.4, disalin apa adanya dari npm qrcode-generator. */
//---------------------------------------------------------------------
//
// QR Code Generator for JavaScript
//
// Copyright (c) 2009 Kazuhiko Arase
//
// URL: http://www.d-project.com/
//
// Licensed under the MIT license:
//  http://www.opensource.org/licenses/mit-license.php
//
// The word 'QR Code' is registered trademark of
// DENSO WAVE INCORPORATED
//  http://www.denso-wave.com/qrcode/faqpatent-e.html
//
//---------------------------------------------------------------------

var qrcode = function() {

  //---------------------------------------------------------------------
  // qrcode
  //---------------------------------------------------------------------

  /**
   * qrcode
   * @param typeNumber 1 to 40
   * @param errorCorrectionLevel 'L','M','Q','H'
   */
  var qrcode = function(typeNumber, errorCorrectionLevel) {

    var PAD0 = 0xEC;
    var PAD1 = 0x11;

    var _typeNumber = typeNumber;
    var _errorCorrectionLevel = QRErrorCorrectionLevel[errorCorrectionLevel];
    var _modules = null;
    var _moduleCount = 0;
    var _dataCache = null;
    var _dataList = [];

    var _this = {};

    var makeImpl = function(test, maskPattern) {

      _moduleCount = _typeNumber * 4 + 17;
      _modules = function(moduleCount) {
        var modules = new Array(moduleCount);
        for (var row = 0; row < moduleCount; row += 1) {
          modules[row] = new Array(moduleCount);
          for (var col = 0; col < moduleCount; col += 1) {
            modules[row][col] = null;
          }
        }
        return modules;
      }(_moduleCount);

      setupPositionProbePattern(0, 0);
      setupPositionProbePattern(_moduleCount - 7, 0);
      setupPositionProbePattern(0, _moduleCount - 7);
      setupPositionAdjustPattern();
      setupTimingPattern();
      setupTypeInfo(test, maskPattern);

      if (_typeNumber >= 7) {
        setupTypeNumber(test);
      }

      if (_dataCache == null) {
        _dataCache = createData(_typeNumber, _errorCorrectionLevel, _dataList);
      }

      mapData(_dataCache, maskPattern);
    };

    var setupPositionProbePattern = function(row, col) {

      for (var r = -1; r <= 7; r += 1) {

        if (row + r <= -1 || _moduleCount <= row + r) continue;

        for (var c = -1; c <= 7; c += 1) {

          if (col + c <= -1 || _moduleCount <= col + c) continue;

          if ( (0 <= r && r <= 6 && (c == 0 || c == 6) )
              || (0 <= c && c <= 6 && (r == 0 || r == 6) )
              || (2 <= r && r <= 4 && 2 <= c && c <= 4) ) {
            _modules[row + r][col + c] = true;
          } else {
            _modules[row + r][col + c] = false;
          }
        }
      }
    };

    var getBestMaskPattern = function() {

      var minLostPoint = 0;
      var pattern = 0;

      for (var i = 0; i < 8; i += 1) {

        makeImpl(true, i);

        var lostPoint = QRUtil.getLostPoint(_this);

        if (i == 0 || minLostPoint > lostPoint) {
          minLostPoint = lostPoint;
          pattern = i;
        }
      }

      return pattern;
    };

    var setupTimingPattern = function() {

      for (var r = 8; r < _moduleCount - 8; r += 1) {
        if (_modules[r][6] != null) {
          continue;
        }
        _modules[r][6] = (r % 2 == 0);
      }

      for (var c = 8; c < _moduleCount - 8; c += 1) {
        if (_modules[6][c] != null) {
          continue;
        }
        _modules[6][c] = (c % 2 == 0);
      }
    };

    var setupPositionAdjustPattern = function() {

      var pos = QRUtil.getPatternPosition(_typeNumber);

      for (var i = 0; i < pos.length; i += 1) {

        for (var j = 0; j < pos.length; j += 1) {

          var row = pos[i];
          var col = pos[j];

          if (_modules[row][col] != null) {
            continue;
          }

          for (var r = -2; r <= 2; r += 1) {

            for (var c = -2; c <= 2; c += 1) {

              if (r == -2 || r == 2 || c == -2 || c == 2
                  || (r == 0 && c == 0) ) {
                _modules[row + r][col + c] = true;
              } else {
                _modules[row + r][col + c] = false;
              }
            }
          }
        }
      }
    };

    var setupTypeNumber = function(test) {

      var bits = QRUtil.getBCHTypeNumber(_typeNumber);

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[Math.floor(i / 3)][i % 3 + _moduleCount - 8 - 3] = mod;
      }

      for (var i = 0; i < 18; i += 1) {
        var mod = (!test && ( (bits >> i) & 1) == 1);
        _modules[i % 3 + _moduleCount - 8 - 3][Math.floor(i / 3)] = mod;
      }
    };

    var setupTypeInfo = function(test, maskPattern) {

      var data = (_errorCorrectionLevel << 3) | maskPattern;
      var bits = QRUtil.getBCHTypeInfo(data);

      // vertical
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 6) {
          _modules[i][8] = mod;
        } else if (i < 8) {
          _modules[i + 1][8] = mod;
        } else {
          _modules[_moduleCount - 15 + i][8] = mod;
        }
      }

      // horizontal
      for (var i = 0; i < 15; i += 1) {

        var mod = (!test && ( (bits >> i) & 1) == 1);

        if (i < 8) {
          _modules[8][_moduleCount - i - 1] = mod;
        } else if (i < 9) {
          _modules[8][15 - i - 1 + 1] = mod;
        } else {
          _modules[8][15 - i - 1] = mod;
        }
      }

      // fixed module
      _modules[_moduleCount - 8][8] = (!test);
    };

    var mapData = function(data, maskPattern) {

      var inc = -1;
      var row = _moduleCount - 1;
      var bitIndex = 7;
      var byteIndex = 0;
      var maskFunc = QRUtil.getMaskFunction(maskPattern);

      for (var col = _moduleCount - 1; col > 0; col -= 2) {

        if (col == 6) col -= 1;

        while (true) {

          for (var c = 0; c < 2; c += 1) {

            if (_modules[row][col - c] == null) {

              var dark = false;

              if (byteIndex < data.length) {
                dark = ( ( (data[byteIndex] >>> bitIndex) & 1) == 1);
              }

              var mask = maskFunc(row, col - c);

              if (mask) {
                dark = !dark;
              }

              _modules[row][col - c] = dark;
              bitIndex -= 1;

              if (bitIndex == -1) {
                byteIndex += 1;
                bitIndex = 7;
              }
            }
          }

          row += inc;

          if (row < 0 || _moduleCount <= row) {
            row -= inc;
            inc = -inc;
            break;
          }
        }
      }
    };

    var createBytes = function(buffer, rsBlocks) {

      var offset = 0;

      var maxDcCount = 0;
      var maxEcCount = 0;

      var dcdata = new Array(rsBlocks.length);
      var ecdata = new Array(rsBlocks.length);

      for (var r = 0; r < rsBlocks.length; r += 1) {

        var dcCount = rsBlocks[r].dataCount;
        var ecCount = rsBlocks[r].totalCount - dcCount;

        maxDcCount = Math.max(maxDcCount, dcCount);
        maxEcCount = Math.max(maxEcCount, ecCount);

        dcdata[r] = new Array(dcCount);

        for (var i = 0; i < dcdata[r].length; i += 1) {
          dcdata[r][i] = 0xff & buffer.getBuffer()[i + offset];
        }
        offset += dcCount;

        var rsPoly = QRUtil.getErrorCorrectPolynomial(ecCount);
        var rawPoly = qrPolynomial(dcdata[r], rsPoly.getLength() - 1);

        var modPoly = rawPoly.mod(rsPoly);
        ecdata[r] = new Array(rsPoly.getLength() - 1);
        for (var i = 0; i < ecdata[r].length; i += 1) {
          var modIndex = i + modPoly.getLength() - ecdata[r].length;
          ecdata[r][i] = (modIndex >= 0)? modPoly.getAt(modIndex) : 0;
        }
      }

      var totalCodeCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalCodeCount += rsBlocks[i].totalCount;
      }

      var data = new Array(totalCodeCount);
      var index = 0;

      for (var i = 0; i < maxDcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < dcdata[r].length) {
            data[index] = dcdata[r][i];
            index += 1;
          }
        }
      }

      for (var i = 0; i < maxEcCount; i += 1) {
        for (var r = 0; r < rsBlocks.length; r += 1) {
          if (i < ecdata[r].length) {
            data[index] = ecdata[r][i];
            index += 1;
          }
        }
      }

      return data;
    };

    var createData = function(typeNumber, errorCorrectionLevel, dataList) {

      var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, errorCorrectionLevel);

      var buffer = qrBitBuffer();

      for (var i = 0; i < dataList.length; i += 1) {
        var data = dataList[i];
        buffer.put(data.getMode(), 4);
        buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
        data.write(buffer);
      }

      // calc num max data.
      var totalDataCount = 0;
      for (var i = 0; i < rsBlocks.length; i += 1) {
        totalDataCount += rsBlocks[i].dataCount;
      }

      if (buffer.getLengthInBits() > totalDataCount * 8) {
        throw 'code length overflow. ('
          + buffer.getLengthInBits()
          + '>'
          + totalDataCount * 8
          + ')';
      }

      // end code
      if (buffer.getLengthInBits() + 4 <= totalDataCount * 8) {
        buffer.put(0, 4);
      }

      // padding
      while (buffer.getLengthInBits() % 8 != 0) {
        buffer.putBit(false);
      }

      // padding
      while (true) {

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD0, 8);

        if (buffer.getLengthInBits() >= totalDataCount * 8) {
          break;
        }
        buffer.put(PAD1, 8);
      }

      return createBytes(buffer, rsBlocks);
    };

    _this.addData = function(data, mode) {

      mode = mode || 'Byte';

      var newData = null;

      switch(mode) {
      case 'Numeric' :
        newData = qrNumber(data);
        break;
      case 'Alphanumeric' :
        newData = qrAlphaNum(data);
        break;
      case 'Byte' :
        newData = qr8BitByte(data);
        break;
      case 'Kanji' :
        newData = qrKanji(data);
        break;
      default :
        throw 'mode:' + mode;
      }

      _dataList.push(newData);
      _dataCache = null;
    };

    _this.isDark = function(row, col) {
      if (row < 0 || _moduleCount <= row || col < 0 || _moduleCount <= col) {
        throw row + ',' + col;
      }
      return _modules[row][col];
    };

    _this.getModuleCount = function() {
      return _moduleCount;
    };

    _this.make = function() {
      if (_typeNumber < 1) {
        var typeNumber = 1;

        for (; typeNumber < 40; typeNumber++) {
          var rsBlocks = QRRSBlock.getRSBlocks(typeNumber, _errorCorrectionLevel);
          var buffer = qrBitBuffer();

          for (var i = 0; i < _dataList.length; i++) {
            var data = _dataList[i];
            buffer.put(data.getMode(), 4);
            buffer.put(data.getLength(), QRUtil.getLengthInBits(data.getMode(), typeNumber) );
            data.write(buffer);
          }

          var totalDataCount = 0;
          for (var i = 0; i < rsBlocks.length; i++) {
            totalDataCount += rsBlocks[i].dataCount;
          }

          if (buffer.getLengthInBits() <= totalDataCount * 8) {
            break;
          }
        }

        _typeNumber = typeNumber;
      }

      makeImpl(false, getBestMaskPattern() );
    };

    _this.createTableTag = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var qrHtml = '';

      qrHtml += '<table style="';
      qrHtml += ' border-width: 0px; border-style: none;';
      qrHtml += ' border-collapse: collapse;';
      qrHtml += ' padding: 0px; margin: ' + margin + 'px;';
      qrHtml += '">';
      qrHtml += '<tbody>';

      for (var r = 0; r < _this.getModuleCount(); r += 1) {

        qrHtml += '<tr>';

        for (var c = 0; c < _this.getModuleCount(); c += 1) {
          qrHtml += '<td style="';
          qrHtml += ' border-width: 0px; border-style: none;';
          qrHtml += ' border-collapse: collapse;';
          qrHtml += ' padding: 0px; margin: 0px;';
          qrHtml += ' width: ' + cellSize + 'px;';
          qrHtml += ' height: ' + cellSize + 'px;';
          qrHtml += ' background-color: ';
          qrHtml += _this.isDark(r, c)? '#000000' : '#ffffff';
          qrHtml += ';';
          qrHtml += '"/>';
        }

        qrHtml += '</tr>';
      }

      qrHtml += '</tbody>';
      qrHtml += '</table>';

      return qrHtml;
    };

    _this.createSvgTag = function(cellSize, margin, alt, title) {

      var opts = {};
      if (typeof arguments[0] == 'object') {
        // Called by options.
        opts = arguments[0];
        // overwrite cellSize and margin.
        cellSize = opts.cellSize;
        margin = opts.margin;
        alt = opts.alt;
        title = opts.title;
      }

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      // Compose alt property surrogate
      alt = (typeof alt === 'string') ? {text: alt} : alt || {};
      alt.text = alt.text || null;
      alt.id = (alt.text) ? alt.id || 'qrcode-description' : null;

      // Compose title property surrogate
      title = (typeof title === 'string') ? {text: title} : title || {};
      title.text = title.text || null;
      title.id = (title.text) ? title.id || 'qrcode-title' : null;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var c, mc, r, mr, qrSvg='', rect;

      rect = 'l' + cellSize + ',0 0,' + cellSize +
        ' -' + cellSize + ',0 0,-' + cellSize + 'z ';

      qrSvg += '<svg version="1.1" xmlns="http://www.w3.org/2000/svg"';
      qrSvg += !opts.scalable ? ' width="' + size + 'px" height="' + size + 'px"' : '';
      qrSvg += ' viewBox="0 0 ' + size + ' ' + size + '" ';
      qrSvg += ' preserveAspectRatio="xMinYMin meet"';
      qrSvg += (title.text || alt.text) ? ' role="img" aria-labelledby="' +
          escapeXml([title.id, alt.id].join(' ').trim() ) + '"' : '';
      qrSvg += '>';
      qrSvg += (title.text) ? '<title id="' + escapeXml(title.id) + '">' +
          escapeXml(title.text) + '</title>' : '';
      qrSvg += (alt.text) ? '<description id="' + escapeXml(alt.id) + '">' +
          escapeXml(alt.text) + '</description>' : '';
      qrSvg += '<rect width="100%" height="100%" fill="white" cx="0" cy="0"/>';
      qrSvg += '<path d="';

      for (r = 0; r < _this.getModuleCount(); r += 1) {
        mr = r * cellSize + margin;
        for (c = 0; c < _this.getModuleCount(); c += 1) {
          if (_this.isDark(r, c) ) {
            mc = c*cellSize+margin;
            qrSvg += 'M' + mc + ',' + mr + rect;
          }
        }
      }

      qrSvg += '" stroke="transparent" fill="black"/>';
      qrSvg += '</svg>';

      return qrSvg;
    };

    _this.createDataURL = function(cellSize, margin) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      return createDataURL(size, size, function(x, y) {
        if (min <= x && x < max && min <= y && y < max) {
          var c = Math.floor( (x - min) / cellSize);
          var r = Math.floor( (y - min) / cellSize);
          return _this.isDark(r, c)? 0 : 1;
        } else {
          return 1;
        }
      } );
    };

    _this.createImgTag = function(cellSize, margin, alt) {

      cellSize = cellSize || 2;
      margin = (typeof margin == 'undefined')? cellSize * 4 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;

      var img = '';
      img += '<img';
      img += '\u0020src="';
      img += _this.createDataURL(cellSize, margin);
      img += '"';
      img += '\u0020width="';
      img += size;
      img += '"';
      img += '\u0020height="';
      img += size;
      img += '"';
      if (alt) {
        img += '\u0020alt="';
        img += escapeXml(alt);
        img += '"';
      }
      img += '/>';

      return img;
    };

    var escapeXml = function(s) {
      var escaped = '';
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charAt(i);
        switch(c) {
        case '<': escaped += '&lt;'; break;
        case '>': escaped += '&gt;'; break;
        case '&': escaped += '&amp;'; break;
        case '"': escaped += '&quot;'; break;
        default : escaped += c; break;
        }
      }
      return escaped;
    };

    var _createHalfASCII = function(margin) {
      var cellSize = 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r1, r2, p;

      var blocks = {
        '██': '█',
        '█ ': '▀',
        ' █': '▄',
        '  ': ' '
      };

      var blocksLastLineNoMargin = {
        '██': '▀',
        '█ ': '▀',
        ' █': ' ',
        '  ': ' '
      };

      var ascii = '';
      for (y = 0; y < size; y += 2) {
        r1 = Math.floor((y - min) / cellSize);
        r2 = Math.floor((y + 1 - min) / cellSize);
        for (x = 0; x < size; x += 1) {
          p = '█';

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r1, Math.floor((x - min) / cellSize))) {
            p = ' ';
          }

          if (min <= x && x < max && min <= y+1 && y+1 < max && _this.isDark(r2, Math.floor((x - min) / cellSize))) {
            p += ' ';
          }
          else {
            p += '█';
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          ascii += (margin < 1 && y+1 >= max) ? blocksLastLineNoMargin[p] : blocks[p];
        }

        ascii += '\n';
      }

      if (size % 2 && margin > 0) {
        return ascii.substring(0, ascii.length - size - 1) + Array(size+1).join('▀');
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.createASCII = function(cellSize, margin) {
      cellSize = cellSize || 1;

      if (cellSize < 2) {
        return _createHalfASCII(margin);
      }

      cellSize -= 1;
      margin = (typeof margin == 'undefined')? cellSize * 2 : margin;

      var size = _this.getModuleCount() * cellSize + margin * 2;
      var min = margin;
      var max = size - margin;

      var y, x, r, p;

      var white = Array(cellSize+1).join('██');
      var black = Array(cellSize+1).join('  ');

      var ascii = '';
      var line = '';
      for (y = 0; y < size; y += 1) {
        r = Math.floor( (y - min) / cellSize);
        line = '';
        for (x = 0; x < size; x += 1) {
          p = 1;

          if (min <= x && x < max && min <= y && y < max && _this.isDark(r, Math.floor((x - min) / cellSize))) {
            p = 0;
          }

          // Output 2 characters per pixel, to create full square. 1 character per pixels gives only half width of square.
          line += p ? white : black;
        }

        for (r = 0; r < cellSize; r += 1) {
          ascii += line + '\n';
        }
      }

      return ascii.substring(0, ascii.length-1);
    };

    _this.renderTo2dContext = function(context, cellSize) {
      cellSize = cellSize || 2;
      var length = _this.getModuleCount();
      for (var row = 0; row < length; row++) {
        for (var col = 0; col < length; col++) {
          context.fillStyle = _this.isDark(row, col) ? 'black' : 'white';
          context.fillRect(row * cellSize, col * cellSize, cellSize, cellSize);
        }
      }
    }

    return _this;
  };

  //---------------------------------------------------------------------
  // qrcode.stringToBytes
  //---------------------------------------------------------------------

  qrcode.stringToBytesFuncs = {
    'default' : function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        bytes.push(c & 0xff);
      }
      return bytes;
    }
  };

  qrcode.stringToBytes = qrcode.stringToBytesFuncs['default'];

  //---------------------------------------------------------------------
  // qrcode.createStringToBytes
  //---------------------------------------------------------------------

  /**
   * @param unicodeData base64 string of byte array.
   * [16bit Unicode],[16bit Bytes], ...
   * @param numChars
   */
  qrcode.createStringToBytes = function(unicodeData, numChars) {

    // create conversion map.

    var unicodeMap = function() {

      var bin = base64DecodeInputStream(unicodeData);
      var read = function() {
        var b = bin.read();
        if (b == -1) throw 'eof';
        return b;
      };

      var count = 0;
      var unicodeMap = {};
      while (true) {
        var b0 = bin.read();
        if (b0 == -1) break;
        var b1 = read();
        var b2 = read();
        var b3 = read();
        var k = String.fromCharCode( (b0 << 8) | b1);
        var v = (b2 << 8) | b3;
        unicodeMap[k] = v;
        count += 1;
      }
      if (count != numChars) {
        throw count + ' != ' + numChars;
      }

      return unicodeMap;
    }();

    var unknownChar = '?'.charCodeAt(0);

    return function(s) {
      var bytes = [];
      for (var i = 0; i < s.length; i += 1) {
        var c = s.charCodeAt(i);
        if (c < 128) {
          bytes.push(c);
        } else {
          var b = unicodeMap[s.charAt(i)];
          if (typeof b == 'number') {
            if ( (b & 0xff) == b) {
              // 1byte
              bytes.push(b);
            } else {
              // 2bytes
              bytes.push(b >>> 8);
              bytes.push(b & 0xff);
            }
          } else {
            bytes.push(unknownChar);
          }
        }
      }
      return bytes;
    };
  };

  //---------------------------------------------------------------------
  // QRMode
  //---------------------------------------------------------------------

  var QRMode = {
    MODE_NUMBER :    1 << 0,
    MODE_ALPHA_NUM : 1 << 1,
    MODE_8BIT_BYTE : 1 << 2,
    MODE_KANJI :     1 << 3
  };

  //---------------------------------------------------------------------
  // QRErrorCorrectionLevel
  //---------------------------------------------------------------------

  var QRErrorCorrectionLevel = {
    L : 1,
    M : 0,
    Q : 3,
    H : 2
  };

  //---------------------------------------------------------------------
  // QRMaskPattern
  //---------------------------------------------------------------------

  var QRMaskPattern = {
    PATTERN000 : 0,
    PATTERN001 : 1,
    PATTERN010 : 2,
    PATTERN011 : 3,
    PATTERN100 : 4,
    PATTERN101 : 5,
    PATTERN110 : 6,
    PATTERN111 : 7
  };

  //---------------------------------------------------------------------
  // QRUtil
  //---------------------------------------------------------------------

  var QRUtil = function() {

    var PATTERN_POSITION_TABLE = [
      [],
      [6, 18],
      [6, 22],
      [6, 26],
      [6, 30],
      [6, 34],
      [6, 22, 38],
      [6, 24, 42],
      [6, 26, 46],
      [6, 28, 50],
      [6, 30, 54],
      [6, 32, 58],
      [6, 34, 62],
      [6, 26, 46, 66],
      [6, 26, 48, 70],
      [6, 26, 50, 74],
      [6, 30, 54, 78],
      [6, 30, 56, 82],
      [6, 30, 58, 86],
      [6, 34, 62, 90],
      [6, 28, 50, 72, 94],
      [6, 26, 50, 74, 98],
      [6, 30, 54, 78, 102],
      [6, 28, 54, 80, 106],
      [6, 32, 58, 84, 110],
      [6, 30, 58, 86, 114],
      [6, 34, 62, 90, 118],
      [6, 26, 50, 74, 98, 122],
      [6, 30, 54, 78, 102, 126],
      [6, 26, 52, 78, 104, 130],
      [6, 30, 56, 82, 108, 134],
      [6, 34, 60, 86, 112, 138],
      [6, 30, 58, 86, 114, 142],
      [6, 34, 62, 90, 118, 146],
      [6, 30, 54, 78, 102, 126, 150],
      [6, 24, 50, 76, 102, 128, 154],
      [6, 28, 54, 80, 106, 132, 158],
      [6, 32, 58, 84, 110, 136, 162],
      [6, 26, 54, 82, 110, 138, 166],
      [6, 30, 58, 86, 114, 142, 170]
    ];
    var G15 = (1 << 10) | (1 << 8) | (1 << 5) | (1 << 4) | (1 << 2) | (1 << 1) | (1 << 0);
    var G18 = (1 << 12) | (1 << 11) | (1 << 10) | (1 << 9) | (1 << 8) | (1 << 5) | (1 << 2) | (1 << 0);
    var G15_MASK = (1 << 14) | (1 << 12) | (1 << 10) | (1 << 4) | (1 << 1);

    var _this = {};

    var getBCHDigit = function(data) {
      var digit = 0;
      while (data != 0) {
        digit += 1;
        data >>>= 1;
      }
      return digit;
    };

    _this.getBCHTypeInfo = function(data) {
      var d = data << 10;
      while (getBCHDigit(d) - getBCHDigit(G15) >= 0) {
        d ^= (G15 << (getBCHDigit(d) - getBCHDigit(G15) ) );
      }
      return ( (data << 10) | d) ^ G15_MASK;
    };

    _this.getBCHTypeNumber = function(data) {
      var d = data << 12;
      while (getBCHDigit(d) - getBCHDigit(G18) >= 0) {
        d ^= (G18 << (getBCHDigit(d) - getBCHDigit(G18) ) );
      }
      return (data << 12) | d;
    };

    _this.getPatternPosition = function(typeNumber) {
      return PATTERN_POSITION_TABLE[typeNumber - 1];
    };

    _this.getMaskFunction = function(maskPattern) {

      switch (maskPattern) {

      case QRMaskPattern.PATTERN000 :
        return function(i, j) { return (i + j) % 2 == 0; };
      case QRMaskPattern.PATTERN001 :
        return function(i, j) { return i % 2 == 0; };
      case QRMaskPattern.PATTERN010 :
        return function(i, j) { return j % 3 == 0; };
      case QRMaskPattern.PATTERN011 :
        return function(i, j) { return (i + j) % 3 == 0; };
      case QRMaskPattern.PATTERN100 :
        return function(i, j) { return (Math.floor(i / 2) + Math.floor(j / 3) ) % 2 == 0; };
      case QRMaskPattern.PATTERN101 :
        return function(i, j) { return (i * j) % 2 + (i * j) % 3 == 0; };
      case QRMaskPattern.PATTERN110 :
        return function(i, j) { return ( (i * j) % 2 + (i * j) % 3) % 2 == 0; };
      case QRMaskPattern.PATTERN111 :
        return function(i, j) { return ( (i * j) % 3 + (i + j) % 2) % 2 == 0; };

      default :
        throw 'bad maskPattern:' + maskPattern;
      }
    };

    _this.getErrorCorrectPolynomial = function(errorCorrectLength) {
      var a = qrPolynomial([1], 0);
      for (var i = 0; i < errorCorrectLength; i += 1) {
        a = a.multiply(qrPolynomial([1, QRMath.gexp(i)], 0) );
      }
      return a;
    };

    _this.getLengthInBits = function(mode, type) {

      if (1 <= type && type < 10) {

        // 1 - 9

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 10;
        case QRMode.MODE_ALPHA_NUM : return 9;
        case QRMode.MODE_8BIT_BYTE : return 8;
        case QRMode.MODE_KANJI     : return 8;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 27) {

        // 10 - 26

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 12;
        case QRMode.MODE_ALPHA_NUM : return 11;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 10;
        default :
          throw 'mode:' + mode;
        }

      } else if (type < 41) {

        // 27 - 40

        switch(mode) {
        case QRMode.MODE_NUMBER    : return 14;
        case QRMode.MODE_ALPHA_NUM : return 13;
        case QRMode.MODE_8BIT_BYTE : return 16;
        case QRMode.MODE_KANJI     : return 12;
        default :
          throw 'mode:' + mode;
        }

      } else {
        throw 'type:' + type;
      }
    };

    _this.getLostPoint = function(qrcode) {

      var moduleCount = qrcode.getModuleCount();

      var lostPoint = 0;

      // LEVEL1

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount; col += 1) {

          var sameCount = 0;
          var dark = qrcode.isDark(row, col);

          for (var r = -1; r <= 1; r += 1) {

            if (row + r < 0 || moduleCount <= row + r) {
              continue;
            }

            for (var c = -1; c <= 1; c += 1) {

              if (col + c < 0 || moduleCount <= col + c) {
                continue;
              }

              if (r == 0 && c == 0) {
                continue;
              }

              if (dark == qrcode.isDark(row + r, col + c) ) {
                sameCount += 1;
              }
            }
          }

          if (sameCount > 5) {
            lostPoint += (3 + sameCount - 5);
          }
        }
      };

      // LEVEL2

      for (var row = 0; row < moduleCount - 1; row += 1) {
        for (var col = 0; col < moduleCount - 1; col += 1) {
          var count = 0;
          if (qrcode.isDark(row, col) ) count += 1;
          if (qrcode.isDark(row + 1, col) ) count += 1;
          if (qrcode.isDark(row, col + 1) ) count += 1;
          if (qrcode.isDark(row + 1, col + 1) ) count += 1;
          if (count == 0 || count == 4) {
            lostPoint += 3;
          }
        }
      }

      // LEVEL3

      for (var row = 0; row < moduleCount; row += 1) {
        for (var col = 0; col < moduleCount - 6; col += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row, col + 1)
              &&  qrcode.isDark(row, col + 2)
              &&  qrcode.isDark(row, col + 3)
              &&  qrcode.isDark(row, col + 4)
              && !qrcode.isDark(row, col + 5)
              &&  qrcode.isDark(row, col + 6) ) {
            lostPoint += 40;
          }
        }
      }

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount - 6; row += 1) {
          if (qrcode.isDark(row, col)
              && !qrcode.isDark(row + 1, col)
              &&  qrcode.isDark(row + 2, col)
              &&  qrcode.isDark(row + 3, col)
              &&  qrcode.isDark(row + 4, col)
              && !qrcode.isDark(row + 5, col)
              &&  qrcode.isDark(row + 6, col) ) {
            lostPoint += 40;
          }
        }
      }

      // LEVEL4

      var darkCount = 0;

      for (var col = 0; col < moduleCount; col += 1) {
        for (var row = 0; row < moduleCount; row += 1) {
          if (qrcode.isDark(row, col) ) {
            darkCount += 1;
          }
        }
      }

      var ratio = Math.abs(100 * darkCount / moduleCount / moduleCount - 50) / 5;
      lostPoint += ratio * 10;

      return lostPoint;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // QRMath
  //---------------------------------------------------------------------

  var QRMath = function() {

    var EXP_TABLE = new Array(256);
    var LOG_TABLE = new Array(256);

    // initialize tables
    for (var i = 0; i < 8; i += 1) {
      EXP_TABLE[i] = 1 << i;
    }
    for (var i = 8; i < 256; i += 1) {
      EXP_TABLE[i] = EXP_TABLE[i - 4]
        ^ EXP_TABLE[i - 5]
        ^ EXP_TABLE[i - 6]
        ^ EXP_TABLE[i - 8];
    }
    for (var i = 0; i < 255; i += 1) {
      LOG_TABLE[EXP_TABLE[i] ] = i;
    }

    var _this = {};

    _this.glog = function(n) {

      if (n < 1) {
        throw 'glog(' + n + ')';
      }

      return LOG_TABLE[n];
    };

    _this.gexp = function(n) {

      while (n < 0) {
        n += 255;
      }

      while (n >= 256) {
        n -= 255;
      }

      return EXP_TABLE[n];
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrPolynomial
  //---------------------------------------------------------------------

  function qrPolynomial(num, shift) {

    if (typeof num.length == 'undefined') {
      throw num.length + '/' + shift;
    }

    var _num = function() {
      var offset = 0;
      while (offset < num.length && num[offset] == 0) {
        offset += 1;
      }
      var _num = new Array(num.length - offset + shift);
      for (var i = 0; i < num.length - offset; i += 1) {
        _num[i] = num[i + offset];
      }
      return _num;
    }();

    var _this = {};

    _this.getAt = function(index) {
      return _num[index];
    };

    _this.getLength = function() {
      return _num.length;
    };

    _this.multiply = function(e) {

      var num = new Array(_this.getLength() + e.getLength() - 1);

      for (var i = 0; i < _this.getLength(); i += 1) {
        for (var j = 0; j < e.getLength(); j += 1) {
          num[i + j] ^= QRMath.gexp(QRMath.glog(_this.getAt(i) ) + QRMath.glog(e.getAt(j) ) );
        }
      }

      return qrPolynomial(num, 0);
    };

    _this.mod = function(e) {

      if (_this.getLength() - e.getLength() < 0) {
        return _this;
      }

      var ratio = QRMath.glog(_this.getAt(0) ) - QRMath.glog(e.getAt(0) );

      var num = new Array(_this.getLength() );
      for (var i = 0; i < _this.getLength(); i += 1) {
        num[i] = _this.getAt(i);
      }

      for (var i = 0; i < e.getLength(); i += 1) {
        num[i] ^= QRMath.gexp(QRMath.glog(e.getAt(i) ) + ratio);
      }

      // recursive call
      return qrPolynomial(num, 0).mod(e);
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // QRRSBlock
  //---------------------------------------------------------------------

  var QRRSBlock = function() {

    var RS_BLOCK_TABLE = [

      // L
      // M
      // Q
      // H

      // 1
      [1, 26, 19],
      [1, 26, 16],
      [1, 26, 13],
      [1, 26, 9],

      // 2
      [1, 44, 34],
      [1, 44, 28],
      [1, 44, 22],
      [1, 44, 16],

      // 3
      [1, 70, 55],
      [1, 70, 44],
      [2, 35, 17],
      [2, 35, 13],

      // 4
      [1, 100, 80],
      [2, 50, 32],
      [2, 50, 24],
      [4, 25, 9],

      // 5
      [1, 134, 108],
      [2, 67, 43],
      [2, 33, 15, 2, 34, 16],
      [2, 33, 11, 2, 34, 12],

      // 6
      [2, 86, 68],
      [4, 43, 27],
      [4, 43, 19],
      [4, 43, 15],

      // 7
      [2, 98, 78],
      [4, 49, 31],
      [2, 32, 14, 4, 33, 15],
      [4, 39, 13, 1, 40, 14],

      // 8
      [2, 121, 97],
      [2, 60, 38, 2, 61, 39],
      [4, 40, 18, 2, 41, 19],
      [4, 40, 14, 2, 41, 15],

      // 9
      [2, 146, 116],
      [3, 58, 36, 2, 59, 37],
      [4, 36, 16, 4, 37, 17],
      [4, 36, 12, 4, 37, 13],

      // 10
      [2, 86, 68, 2, 87, 69],
      [4, 69, 43, 1, 70, 44],
      [6, 43, 19, 2, 44, 20],
      [6, 43, 15, 2, 44, 16],

      // 11
      [4, 101, 81],
      [1, 80, 50, 4, 81, 51],
      [4, 50, 22, 4, 51, 23],
      [3, 36, 12, 8, 37, 13],

      // 12
      [2, 116, 92, 2, 117, 93],
      [6, 58, 36, 2, 59, 37],
      [4, 46, 20, 6, 47, 21],
      [7, 42, 14, 4, 43, 15],

      // 13
      [4, 133, 107],
      [8, 59, 37, 1, 60, 38],
      [8, 44, 20, 4, 45, 21],
      [12, 33, 11, 4, 34, 12],

      // 14
      [3, 145, 115, 1, 146, 116],
      [4, 64, 40, 5, 65, 41],
      [11, 36, 16, 5, 37, 17],
      [11, 36, 12, 5, 37, 13],

      // 15
      [5, 109, 87, 1, 110, 88],
      [5, 65, 41, 5, 66, 42],
      [5, 54, 24, 7, 55, 25],
      [11, 36, 12, 7, 37, 13],

      // 16
      [5, 122, 98, 1, 123, 99],
      [7, 73, 45, 3, 74, 46],
      [15, 43, 19, 2, 44, 20],
      [3, 45, 15, 13, 46, 16],

      // 17
      [1, 135, 107, 5, 136, 108],
      [10, 74, 46, 1, 75, 47],
      [1, 50, 22, 15, 51, 23],
      [2, 42, 14, 17, 43, 15],

      // 18
      [5, 150, 120, 1, 151, 121],
      [9, 69, 43, 4, 70, 44],
      [17, 50, 22, 1, 51, 23],
      [2, 42, 14, 19, 43, 15],

      // 19
      [3, 141, 113, 4, 142, 114],
      [3, 70, 44, 11, 71, 45],
      [17, 47, 21, 4, 48, 22],
      [9, 39, 13, 16, 40, 14],

      // 20
      [3, 135, 107, 5, 136, 108],
      [3, 67, 41, 13, 68, 42],
      [15, 54, 24, 5, 55, 25],
      [15, 43, 15, 10, 44, 16],

      // 21
      [4, 144, 116, 4, 145, 117],
      [17, 68, 42],
      [17, 50, 22, 6, 51, 23],
      [19, 46, 16, 6, 47, 17],

      // 22
      [2, 139, 111, 7, 140, 112],
      [17, 74, 46],
      [7, 54, 24, 16, 55, 25],
      [34, 37, 13],

      // 23
      [4, 151, 121, 5, 152, 122],
      [4, 75, 47, 14, 76, 48],
      [11, 54, 24, 14, 55, 25],
      [16, 45, 15, 14, 46, 16],

      // 24
      [6, 147, 117, 4, 148, 118],
      [6, 73, 45, 14, 74, 46],
      [11, 54, 24, 16, 55, 25],
      [30, 46, 16, 2, 47, 17],

      // 25
      [8, 132, 106, 4, 133, 107],
      [8, 75, 47, 13, 76, 48],
      [7, 54, 24, 22, 55, 25],
      [22, 45, 15, 13, 46, 16],

      // 26
      [10, 142, 114, 2, 143, 115],
      [19, 74, 46, 4, 75, 47],
      [28, 50, 22, 6, 51, 23],
      [33, 46, 16, 4, 47, 17],

      // 27
      [8, 152, 122, 4, 153, 123],
      [22, 73, 45, 3, 74, 46],
      [8, 53, 23, 26, 54, 24],
      [12, 45, 15, 28, 46, 16],

      // 28
      [3, 147, 117, 10, 148, 118],
      [3, 73, 45, 23, 74, 46],
      [4, 54, 24, 31, 55, 25],
      [11, 45, 15, 31, 46, 16],

      // 29
      [7, 146, 116, 7, 147, 117],
      [21, 73, 45, 7, 74, 46],
      [1, 53, 23, 37, 54, 24],
      [19, 45, 15, 26, 46, 16],

      // 30
      [5, 145, 115, 10, 146, 116],
      [19, 75, 47, 10, 76, 48],
      [15, 54, 24, 25, 55, 25],
      [23, 45, 15, 25, 46, 16],

      // 31
      [13, 145, 115, 3, 146, 116],
      [2, 74, 46, 29, 75, 47],
      [42, 54, 24, 1, 55, 25],
      [23, 45, 15, 28, 46, 16],

      // 32
      [17, 145, 115],
      [10, 74, 46, 23, 75, 47],
      [10, 54, 24, 35, 55, 25],
      [19, 45, 15, 35, 46, 16],

      // 33
      [17, 145, 115, 1, 146, 116],
      [14, 74, 46, 21, 75, 47],
      [29, 54, 24, 19, 55, 25],
      [11, 45, 15, 46, 46, 16],

      // 34
      [13, 145, 115, 6, 146, 116],
      [14, 74, 46, 23, 75, 47],
      [44, 54, 24, 7, 55, 25],
      [59, 46, 16, 1, 47, 17],

      // 35
      [12, 151, 121, 7, 152, 122],
      [12, 75, 47, 26, 76, 48],
      [39, 54, 24, 14, 55, 25],
      [22, 45, 15, 41, 46, 16],

      // 36
      [6, 151, 121, 14, 152, 122],
      [6, 75, 47, 34, 76, 48],
      [46, 54, 24, 10, 55, 25],
      [2, 45, 15, 64, 46, 16],

      // 37
      [17, 152, 122, 4, 153, 123],
      [29, 74, 46, 14, 75, 47],
      [49, 54, 24, 10, 55, 25],
      [24, 45, 15, 46, 46, 16],

      // 38
      [4, 152, 122, 18, 153, 123],
      [13, 74, 46, 32, 75, 47],
      [48, 54, 24, 14, 55, 25],
      [42, 45, 15, 32, 46, 16],

      // 39
      [20, 147, 117, 4, 148, 118],
      [40, 75, 47, 7, 76, 48],
      [43, 54, 24, 22, 55, 25],
      [10, 45, 15, 67, 46, 16],

      // 40
      [19, 148, 118, 6, 149, 119],
      [18, 75, 47, 31, 76, 48],
      [34, 54, 24, 34, 55, 25],
      [20, 45, 15, 61, 46, 16]
    ];

    var qrRSBlock = function(totalCount, dataCount) {
      var _this = {};
      _this.totalCount = totalCount;
      _this.dataCount = dataCount;
      return _this;
    };

    var _this = {};

    var getRsBlockTable = function(typeNumber, errorCorrectionLevel) {

      switch(errorCorrectionLevel) {
      case QRErrorCorrectionLevel.L :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 0];
      case QRErrorCorrectionLevel.M :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 1];
      case QRErrorCorrectionLevel.Q :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 2];
      case QRErrorCorrectionLevel.H :
        return RS_BLOCK_TABLE[(typeNumber - 1) * 4 + 3];
      default :
        return undefined;
      }
    };

    _this.getRSBlocks = function(typeNumber, errorCorrectionLevel) {

      var rsBlock = getRsBlockTable(typeNumber, errorCorrectionLevel);

      if (typeof rsBlock == 'undefined') {
        throw 'bad rs block @ typeNumber:' + typeNumber +
            '/errorCorrectionLevel:' + errorCorrectionLevel;
      }

      var length = rsBlock.length / 3;

      var list = [];

      for (var i = 0; i < length; i += 1) {

        var count = rsBlock[i * 3 + 0];
        var totalCount = rsBlock[i * 3 + 1];
        var dataCount = rsBlock[i * 3 + 2];

        for (var j = 0; j < count; j += 1) {
          list.push(qrRSBlock(totalCount, dataCount) );
        }
      }

      return list;
    };

    return _this;
  }();

  //---------------------------------------------------------------------
  // qrBitBuffer
  //---------------------------------------------------------------------

  var qrBitBuffer = function() {

    var _buffer = [];
    var _length = 0;

    var _this = {};

    _this.getBuffer = function() {
      return _buffer;
    };

    _this.getAt = function(index) {
      var bufIndex = Math.floor(index / 8);
      return ( (_buffer[bufIndex] >>> (7 - index % 8) ) & 1) == 1;
    };

    _this.put = function(num, length) {
      for (var i = 0; i < length; i += 1) {
        _this.putBit( ( (num >>> (length - i - 1) ) & 1) == 1);
      }
    };

    _this.getLengthInBits = function() {
      return _length;
    };

    _this.putBit = function(bit) {

      var bufIndex = Math.floor(_length / 8);
      if (_buffer.length <= bufIndex) {
        _buffer.push(0);
      }

      if (bit) {
        _buffer[bufIndex] |= (0x80 >>> (_length % 8) );
      }

      _length += 1;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrNumber
  //---------------------------------------------------------------------

  var qrNumber = function(data) {

    var _mode = QRMode.MODE_NUMBER;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var data = _data;

      var i = 0;

      while (i + 2 < data.length) {
        buffer.put(strToNum(data.substring(i, i + 3) ), 10);
        i += 3;
      }

      if (i < data.length) {
        if (data.length - i == 1) {
          buffer.put(strToNum(data.substring(i, i + 1) ), 4);
        } else if (data.length - i == 2) {
          buffer.put(strToNum(data.substring(i, i + 2) ), 7);
        }
      }
    };

    var strToNum = function(s) {
      var num = 0;
      for (var i = 0; i < s.length; i += 1) {
        num = num * 10 + chatToNum(s.charAt(i) );
      }
      return num;
    };

    var chatToNum = function(c) {
      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      }
      throw 'illegal char :' + c;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrAlphaNum
  //---------------------------------------------------------------------

  var qrAlphaNum = function(data) {

    var _mode = QRMode.MODE_ALPHA_NUM;
    var _data = data;

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _data.length;
    };

    _this.write = function(buffer) {

      var s = _data;

      var i = 0;

      while (i + 1 < s.length) {
        buffer.put(
          getCode(s.charAt(i) ) * 45 +
          getCode(s.charAt(i + 1) ), 11);
        i += 2;
      }

      if (i < s.length) {
        buffer.put(getCode(s.charAt(i) ), 6);
      }
    };

    var getCode = function(c) {

      if ('0' <= c && c <= '9') {
        return c.charCodeAt(0) - '0'.charCodeAt(0);
      } else if ('A' <= c && c <= 'Z') {
        return c.charCodeAt(0) - 'A'.charCodeAt(0) + 10;
      } else {
        switch (c) {
        case ' ' : return 36;
        case '$' : return 37;
        case '%' : return 38;
        case '*' : return 39;
        case '+' : return 40;
        case '-' : return 41;
        case '.' : return 42;
        case '/' : return 43;
        case ':' : return 44;
        default :
          throw 'illegal char :' + c;
        }
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qr8BitByte
  //---------------------------------------------------------------------

  var qr8BitByte = function(data) {

    var _mode = QRMode.MODE_8BIT_BYTE;
    var _data = data;
    var _bytes = qrcode.stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return _bytes.length;
    };

    _this.write = function(buffer) {
      for (var i = 0; i < _bytes.length; i += 1) {
        buffer.put(_bytes[i], 8);
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // qrKanji
  //---------------------------------------------------------------------

  var qrKanji = function(data) {

    var _mode = QRMode.MODE_KANJI;
    var _data = data;

    var stringToBytes = qrcode.stringToBytesFuncs['SJIS'];
    if (!stringToBytes) {
      throw 'sjis not supported.';
    }
    !function(c, code) {
      // self test for sjis support.
      var test = stringToBytes(c);
      if (test.length != 2 || ( (test[0] << 8) | test[1]) != code) {
        throw 'sjis not supported.';
      }
    }('\u53cb', 0x9746);

    var _bytes = stringToBytes(data);

    var _this = {};

    _this.getMode = function() {
      return _mode;
    };

    _this.getLength = function(buffer) {
      return ~~(_bytes.length / 2);
    };

    _this.write = function(buffer) {

      var data = _bytes;

      var i = 0;

      while (i + 1 < data.length) {

        var c = ( (0xff & data[i]) << 8) | (0xff & data[i + 1]);

        if (0x8140 <= c && c <= 0x9FFC) {
          c -= 0x8140;
        } else if (0xE040 <= c && c <= 0xEBBF) {
          c -= 0xC140;
        } else {
          throw 'illegal char at ' + (i + 1) + '/' + c;
        }

        c = ( (c >>> 8) & 0xff) * 0xC0 + (c & 0xff);

        buffer.put(c, 13);

        i += 2;
      }

      if (i < data.length) {
        throw 'illegal char at ' + (i + 1);
      }
    };

    return _this;
  };

  //=====================================================================
  // GIF Support etc.
  //

  //---------------------------------------------------------------------
  // byteArrayOutputStream
  //---------------------------------------------------------------------

  var byteArrayOutputStream = function() {

    var _bytes = [];

    var _this = {};

    _this.writeByte = function(b) {
      _bytes.push(b & 0xff);
    };

    _this.writeShort = function(i) {
      _this.writeByte(i);
      _this.writeByte(i >>> 8);
    };

    _this.writeBytes = function(b, off, len) {
      off = off || 0;
      len = len || b.length;
      for (var i = 0; i < len; i += 1) {
        _this.writeByte(b[i + off]);
      }
    };

    _this.writeString = function(s) {
      for (var i = 0; i < s.length; i += 1) {
        _this.writeByte(s.charCodeAt(i) );
      }
    };

    _this.toByteArray = function() {
      return _bytes;
    };

    _this.toString = function() {
      var s = '';
      s += '[';
      for (var i = 0; i < _bytes.length; i += 1) {
        if (i > 0) {
          s += ',';
        }
        s += _bytes[i];
      }
      s += ']';
      return s;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64EncodeOutputStream
  //---------------------------------------------------------------------

  var base64EncodeOutputStream = function() {

    var _buffer = 0;
    var _buflen = 0;
    var _length = 0;
    var _base64 = '';

    var _this = {};

    var writeEncoded = function(b) {
      _base64 += String.fromCharCode(encode(b & 0x3f) );
    };

    var encode = function(n) {
      if (n < 0) {
        // error.
      } else if (n < 26) {
        return 0x41 + n;
      } else if (n < 52) {
        return 0x61 + (n - 26);
      } else if (n < 62) {
        return 0x30 + (n - 52);
      } else if (n == 62) {
        return 0x2b;
      } else if (n == 63) {
        return 0x2f;
      }
      throw 'n:' + n;
    };

    _this.writeByte = function(n) {

      _buffer = (_buffer << 8) | (n & 0xff);
      _buflen += 8;
      _length += 1;

      while (_buflen >= 6) {
        writeEncoded(_buffer >>> (_buflen - 6) );
        _buflen -= 6;
      }
    };

    _this.flush = function() {

      if (_buflen > 0) {
        writeEncoded(_buffer << (6 - _buflen) );
        _buffer = 0;
        _buflen = 0;
      }

      if (_length % 3 != 0) {
        // padding
        var padlen = 3 - _length % 3;
        for (var i = 0; i < padlen; i += 1) {
          _base64 += '=';
        }
      }
    };

    _this.toString = function() {
      return _base64;
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // base64DecodeInputStream
  //---------------------------------------------------------------------

  var base64DecodeInputStream = function(str) {

    var _str = str;
    var _pos = 0;
    var _buffer = 0;
    var _buflen = 0;

    var _this = {};

    _this.read = function() {

      while (_buflen < 8) {

        if (_pos >= _str.length) {
          if (_buflen == 0) {
            return -1;
          }
          throw 'unexpected end of file./' + _buflen;
        }

        var c = _str.charAt(_pos);
        _pos += 1;

        if (c == '=') {
          _buflen = 0;
          return -1;
        } else if (c.match(/^\s$/) ) {
          // ignore if whitespace.
          continue;
        }

        _buffer = (_buffer << 6) | decode(c.charCodeAt(0) );
        _buflen += 6;
      }

      var n = (_buffer >>> (_buflen - 8) ) & 0xff;
      _buflen -= 8;
      return n;
    };

    var decode = function(c) {
      if (0x41 <= c && c <= 0x5a) {
        return c - 0x41;
      } else if (0x61 <= c && c <= 0x7a) {
        return c - 0x61 + 26;
      } else if (0x30 <= c && c <= 0x39) {
        return c - 0x30 + 52;
      } else if (c == 0x2b) {
        return 62;
      } else if (c == 0x2f) {
        return 63;
      } else {
        throw 'c:' + c;
      }
    };

    return _this;
  };

  //---------------------------------------------------------------------
  // gifImage (B/W)
  //---------------------------------------------------------------------

  var gifImage = function(width, height) {

    var _width = width;
    var _height = height;
    var _data = new Array(width * height);

    var _this = {};

    _this.setPixel = function(x, y, pixel) {
      _data[y * _width + x] = pixel;
    };

    _this.write = function(out) {

      //---------------------------------
      // GIF Signature

      out.writeString('GIF87a');

      //---------------------------------
      // Screen Descriptor

      out.writeShort(_width);
      out.writeShort(_height);

      out.writeByte(0x80); // 2bit
      out.writeByte(0);
      out.writeByte(0);

      //---------------------------------
      // Global Color Map

      // black
      out.writeByte(0x00);
      out.writeByte(0x00);
      out.writeByte(0x00);

      // white
      out.writeByte(0xff);
      out.writeByte(0xff);
      out.writeByte(0xff);

      //---------------------------------
      // Image Descriptor

      out.writeString(',');
      out.writeShort(0);
      out.writeShort(0);
      out.writeShort(_width);
      out.writeShort(_height);
      out.writeByte(0);

      //---------------------------------
      // Local Color Map

      //---------------------------------
      // Raster Data

      var lzwMinCodeSize = 2;
      var raster = getLZWRaster(lzwMinCodeSize);

      out.writeByte(lzwMinCodeSize);

      var offset = 0;

      while (raster.length - offset > 255) {
        out.writeByte(255);
        out.writeBytes(raster, offset, 255);
        offset += 255;
      }

      out.writeByte(raster.length - offset);
      out.writeBytes(raster, offset, raster.length - offset);
      out.writeByte(0x00);

      //---------------------------------
      // GIF Terminator
      out.writeString(';');
    };

    var bitOutputStream = function(out) {

      var _out = out;
      var _bitLength = 0;
      var _bitBuffer = 0;

      var _this = {};

      _this.write = function(data, length) {

        if ( (data >>> length) != 0) {
          throw 'length over';
        }

        while (_bitLength + length >= 8) {
          _out.writeByte(0xff & ( (data << _bitLength) | _bitBuffer) );
          length -= (8 - _bitLength);
          data >>>= (8 - _bitLength);
          _bitBuffer = 0;
          _bitLength = 0;
        }

        _bitBuffer = (data << _bitLength) | _bitBuffer;
        _bitLength = _bitLength + length;
      };

      _this.flush = function() {
        if (_bitLength > 0) {
          _out.writeByte(_bitBuffer);
        }
      };

      return _this;
    };

    var getLZWRaster = function(lzwMinCodeSize) {

      var clearCode = 1 << lzwMinCodeSize;
      var endCode = (1 << lzwMinCodeSize) + 1;
      var bitLength = lzwMinCodeSize + 1;

      // Setup LZWTable
      var table = lzwTable();

      for (var i = 0; i < clearCode; i += 1) {
        table.add(String.fromCharCode(i) );
      }
      table.add(String.fromCharCode(clearCode) );
      table.add(String.fromCharCode(endCode) );

      var byteOut = byteArrayOutputStream();
      var bitOut = bitOutputStream(byteOut);

      // clear code
      bitOut.write(clearCode, bitLength);

      var dataIndex = 0;

      var s = String.fromCharCode(_data[dataIndex]);
      dataIndex += 1;

      while (dataIndex < _data.length) {

        var c = String.fromCharCode(_data[dataIndex]);
        dataIndex += 1;

        if (table.contains(s + c) ) {

          s = s + c;

        } else {

          bitOut.write(table.indexOf(s), bitLength);

          if (table.size() < 0xfff) {

            if (table.size() == (1 << bitLength) ) {
              bitLength += 1;
            }

            table.add(s + c);
          }

          s = c;
        }
      }

      bitOut.write(table.indexOf(s), bitLength);

      // end code
      bitOut.write(endCode, bitLength);

      bitOut.flush();

      return byteOut.toByteArray();
    };

    var lzwTable = function() {

      var _map = {};
      var _size = 0;

      var _this = {};

      _this.add = function(key) {
        if (_this.contains(key) ) {
          throw 'dup key:' + key;
        }
        _map[key] = _size;
        _size += 1;
      };

      _this.size = function() {
        return _size;
      };

      _this.indexOf = function(key) {
        return _map[key];
      };

      _this.contains = function(key) {
        return typeof _map[key] != 'undefined';
      };

      return _this;
    };

    return _this;
  };

  var createDataURL = function(width, height, getPixel) {
    var gif = gifImage(width, height);
    for (var y = 0; y < height; y += 1) {
      for (var x = 0; x < width; x += 1) {
        gif.setPixel(x, y, getPixel(x, y) );
      }
    }

    var b = byteArrayOutputStream();
    gif.write(b);

    var base64 = base64EncodeOutputStream();
    var bytes = b.toByteArray();
    for (var i = 0; i < bytes.length; i += 1) {
      base64.writeByte(bytes[i]);
    }
    base64.flush();

    return 'data:image/gif;base64,' + base64;
  };

  //---------------------------------------------------------------------
  // returns qrcode function.

  return qrcode;
}();

// multibyte support
!function() {

  qrcode.stringToBytesFuncs['UTF-8'] = function(s) {
    // http://stackoverflow.com/questions/18729405/how-to-convert-utf8-string-to-byte-array
    function toUTF8Array(str) {
      var utf8 = [];
      for (var i=0; i < str.length; i++) {
        var charcode = str.charCodeAt(i);
        if (charcode < 0x80) utf8.push(charcode);
        else if (charcode < 0x800) {
          utf8.push(0xc0 | (charcode >> 6),
              0x80 | (charcode & 0x3f));
        }
        else if (charcode < 0xd800 || charcode >= 0xe000) {
          utf8.push(0xe0 | (charcode >> 12),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
        // surrogate pair
        else {
          i++;
          // UTF-16 encodes 0x10000-0x10FFFF by
          // subtracting 0x10000 and splitting the
          // 20 bits of 0x0-0xFFFFF into two halves
          charcode = 0x10000 + (((charcode & 0x3ff)<<10)
            | (str.charCodeAt(i) & 0x3ff));
          utf8.push(0xf0 | (charcode >>18),
              0x80 | ((charcode>>12) & 0x3f),
              0x80 | ((charcode>>6) & 0x3f),
              0x80 | (charcode & 0x3f));
        }
      }
      return utf8;
    }
    return toUTF8Array(s);
  };

}();

(function (factory) {
  if (typeof define === 'function' && define.amd) {
      define([], factory);
  } else if (typeof exports === 'object') {
      module.exports = factory();
  }
}(function () {
    return qrcode;
}));

/* ===== 16_Wa.gs ===== */
/* =====================================================================
 * 16_Wa.gs — WhatsApp otomatis lewat Fonnte (OPSIONAL)
 * Bawaan: tombol WhatsApp membuka pesan siap kirim (wa.me), dikirim manual.
 * Bila token Fonnte diisi & "waAktif" = YA, pesan bisa diantrekan dan
 * dikirim pemicu tiap menit (tidak memperlambat aplikasi).
 * Token HANYA di Script Properties (FONNTE_TOKEN).
 * ===================================================================== */
function waSiap_() { return pengaturan_('waAktif') === 'YA' && !!prop_('FONNTE_TOKEN'); }

function waKirim_(p, sesi) {
  if (!waSiap_()) throw galat_('WA_MATI', 'Pengiriman otomatis belum aktif. Gunakan tombol WhatsApp biasa.');
  const hp = Bersama.normHp(p.hp), pesan = String(p.pesan || '').trim();
  if (!hp) throw galat_('VALIDATION', 'Nomor HP tidak sah.');
  if (!pesan) throw galat_('VALIDATION', 'Pesan kosong.');
  const nama = p.profilId ? (ambil_('Profil', p.profilId) || {}).nama || '' : '';
  const row = { id: uid_('ANT-'), kanal: 'WA', tujuan: Bersama.hp62(hp), nama: nama, pesan: pesan.slice(0, 4000), refId: p.refId || p.profilId || '',
    status: 'ANTRI', percobaan: 0, respon: '', dibuat: stempel_(), dikirim: '', oleh: sesi.username };
  tambah_('AntrianNotif', [row]);
  setProp_('ANTRIAN_ADA', '1');
  catat_(sesi, 'WA_ANTRI', 'Profil', p.profilId || '', 'Pesan WhatsApp diantrekan ke ' + Bersama.fmtHp(hp));
  return { antri: true, id: row.id };
}

function fonnteKirim_(tujuan62, pesan) {
  kuota_('url');
  const res = UrlFetchApp.fetch('https://api.fonnte.com/send', {
    method: 'post', muteHttpExceptions: true, headers: { Authorization: prop_('FONNTE_TOKEN') },
    payload: { target: tujuan62, message: pesan, countryCode: '62' }
  });
  const teks = res.getContentText(), j = jsonAman_(teks, {});
  return { ok: res.getResponseCode() === 200 && j.status === true, respon: String(j.reason || j.detail || teks).slice(0, 300) };
}

function waUji_(p, sesi) {
  if (!prop_('FONNTE_TOKEN')) throw galat_('VALIDATION', 'Isi token Fonnte terlebih dahulu.');
  const hp = Bersama.normHp(p.hp); if (!hp) throw galat_('VALIDATION', 'Nomor HP uji tidak sah.');
  const r = fonnteKirim_(Bersama.hp62(hp), "Assalamu'alaikum warahmatullahi wabarakatuh. Ini pesan uji dari Rihlana Ecosystem.");
  catat_(sesi, 'WA_UJI', 'Pengaturan', 'FONNTE_TOKEN', (r.ok ? 'Berhasil' : 'Gagal') + ' kirim uji ke ' + Bersama.fmtHp(hp));
  if (!r.ok) throw galat_('VALIDATION', 'Fonnte menolak: ' + r.respon);
  return { terkirim: true };
}

/* pemicu tiap menit (dipasang saat waAktif = YA) */
function prosesAntrianWa() { pemicu_('prosesAntrianWa', prosesAntrianWa_); }
function prosesAntrianWa_() {
  if (prop_('ANTRIAN_ADA') !== '1' || !waSiap_()) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  let antre;
  try { antre = bacaSemua_('AntrianNotif').filter(function (r) { return r.status === 'ANTRI'; }).slice(0, 15); }
  finally { lock.releaseLock(); }
  if (!antre.length) { setProp_('ANTRIAN_ADA', '0'); return; }
  const t0 = Date.now(), hasil = [], at = aturanUltahWa_(), jeda = [Math.max(3, Number(at.jedaMin) || 5), Math.min(60, Math.max(4, Number(at.jedaMaks) || 20))];
  antre.forEach(function (r, i) {
    if (Date.now() - t0 > 200000) return;
    if (i) Utilities.sleep((jeda[0] + Math.random() * (jeda[1] - jeda[0])) * 1000);      /* jeda acak, melindungi nomor dari blokir */
    const k = fonnteKirim_(r.tujuan, r.pesan);
    r.percobaan = Number(r.percobaan || 0) + 1; r.respon = k.respon;
    r.status = k.ok ? 'TERKIRIM' : r.percobaan >= 3 ? 'GAGAL' : 'ANTRI';
    if (k.ok) r.dikirim = stempel_();
    hasil.push(r);
  });
  denganKunci_(function () { if (hasil.length) perbaruiBanyak_('AntrianNotif', hasil); });
}

function aturPemicuWa_(aktif) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'prosesAntrianWa') ScriptApp.deleteTrigger(t); });
  if (aktif) ScriptApp.newTrigger('prosesAntrianWa').timeBased().everyMinutes(1).create();
}

/* ===== 17_Setup.gs ===== */
/* =====================================================================
 * 17_Setup.gs — persiapan awal (idempoten: aman dijalankan berulang)
 * Jalankan setupAppEnvironment() SEKALI dari editor, lalu Deploy → Web app.
 * Tidak pernah menghapus data, kolom, atau rahasia yang sudah ada.
 * ===================================================================== */
function setupAppEnvironment() {
  Logger.log('🚀 Menyiapkan ' + APP_NAMA + ' v' + APP_VERSI + ' …');
  segarkanProp_();
  /* 1. folder Drive */
  let root = null;
  if (prop_('FOLDER_ROOT')) { try { root = DriveApp.getFolderById(prop_('FOLDER_ROOT')); } catch (e) { root = null; } }
  if (!root) { const it = DriveApp.getFoldersByName(FOLDER.ROOT); root = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER.ROOT); }
  const fp = { FOLDER_ROOT: root.getId() };
  Object.keys(FOLDER).forEach(function (k) { if (k !== 'ROOT') fp['FOLDER_' + k] = subfolder_(root, FOLDER[k]).getId(); });
  setProps_(fp);
  /* 2. spreadsheet database */
  let ss = null;
  if (prop_('SPREADSHEET_ID')) { try { ss = SpreadsheetApp.openById(prop_('SPREADSHEET_ID')); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Database — Rihlana Ecosystem');
    DriveApp.getFileById(ss.getId()).moveTo(root);
    setProp_('SPREADSHEET_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(TZ);
  _DB.ss = ss; _DB.sh = {}; _DB.hdr = {};
  /* 3. sheet & kolom */
  const laporan = migrasiSkema_(ss);
  setProp_('SKEMA_VERSI', APP_VERSI);
  /* 4. pengaturan bawaan */
  _PENG = null;
  const ada = bacaPengaturan_(), baru = [];
  Object.keys(PENGATURAN_BAWAAN).forEach(function (k) {
    if (ada[k]) return;
    let v = PENGATURAN_BAWAAN[k][0];
    if (k === 'emailKantor') { try { v = Session.getEffectiveUser().getEmail() || ''; } catch (e) { } }
    baru.push({ kunci: k, nilai: v, keterangan: PENGATURAN_BAWAAN[k][1], diubah: Date.now() });
  });
  if (baru.length) tambah_('Pengaturan', baru);
  /* 5. nomor urut mengikuti data yang sudah ada */
  [['JMH', 'Profil', /^JMH-(\d+)$/, 'id'], ['GRP', 'Grup', /^GRP-(\d+)$/, 'id'], ['SFN', 'Anggota', /^SFN(\d+)$/, 'kodeIti'], ['AGD', 'Agenda', /^AGD-(\d+)$/, 'id'], ['PJN', 'Pengajuan', /^PJN-(\d+)$/, 'id']].forEach(function (x) {
    let maks = Number(prop_('SEQ_' + x[0], 0));
    bacaKolom_(x[1], [x[3]]).forEach(function (r) { const m = String(r[x[3]]).match(x[2]); if (m) maks = Math.max(maks, Number(m[1])); });
    setProp_('SEQ_' + x[0], maks);
  });
  kodeSiapkan_();
  /* 6. rahasia sesi & akses darurat */
  setupRahasia_();
  /* 7. akun Operational awal */
  const op = bacaSemua_('Pengguna').filter(function (u) { return u.peran === 'OPERATIONAL' && u.aktif === 'YA'; });
  if (!op.length) {
    const sandi = sandiAcak_(10), salt = Utilities.getUuid();
    tambah_('Pengguna', [{ username: 'admin', nama: 'Admin Operational', peran: 'OPERATIONAL', profilId: '', hash: hashPass_(sandi, salt), salt: salt,
      aktif: 'YA', wajibGanti: 'YA', terakhirMasuk: '', dibuat: stempel_(), diubah: Date.now() }]);
    Logger.log('👤 Akun awal: username "admin", password sementara "' + sandi + '" (wajib diganti saat pertama masuk)');
  }
  /* 8. pemicu terjadwal */
  pasangPemicu_();
  /* 9. People API (Google Kontak, baca saja) */
  try { People.ContactGroups.list({ pageSize: 1 }); Logger.log('✅ People API siap (Google Kontak, baca saja).'); }
  catch (e) { Logger.log('⚠️ People API belum aktif: Editor → Services (+) → People API → Add. Pesan: ' + e.message); }
  Logger.log('📋 Sheet: ' + laporan.join(' · '));
  Logger.log('✅ Selesai. Spreadsheet: ' + ss.getUrl());
  Logger.log('➡️  Lanjut: Deploy → New deployment → Web app · Execute as: Me · Who has access: Anyone. Salin URL /exec ke js/config.js.');
}

/* buat sheet yang belum ada & tambahkan kolom yang kurang (di ujung kanan). Tidak menghapus apa pun. */
/* Pembaruan versi: kolom baru ditambahkan otomatis sekali (hanya menambah, tidak pernah menghapus/menggeser data).
 * Dipanggil di awal setiap permintaan bersesi; murah karena dicek lewat Script Properties. */
function pastikanSkema_() {
  if (prop_('SKEMA_VERSI') === APP_VERSI || !prop_('SPREADSHEET_ID')) return;
  denganKunci_(function () {
    if (PropertiesService.getScriptProperties().getProperty('SKEMA_VERSI') === APP_VERSI) { setProp_('SKEMA_VERSI', APP_VERSI); return; }
    const ss = ss_(), laporan = [];
    Object.keys(SKEMA).forEach(function (nama) {
      const kolom = SKEMA[nama];
      let sh = ss.getSheetByName(nama);
      if (!sh) {
        sh = ss.insertSheet(nama);
        if (sh.getMaxColumns() < kolom.length) sh.insertColumnsAfter(sh.getMaxColumns(), kolom.length - sh.getMaxColumns());
        sh.getRange(1, 1, sh.getMaxRows(), kolom.length).setNumberFormat('@');
        sh.getRange(1, 1, 1, kolom.length).setValues([kolom]).setFontWeight('bold').setBackground('#F7F3E3');
        sh.setFrozenRows(1); laporan.push(nama + ' (baru)'); return;
      }
      const lc = Math.max(1, sh.getLastColumn()), h = sh.getRange(1, 1, 1, lc).getValues()[0].map(String);
      const kurang = kolom.filter(function (k) { return h.indexOf(k) < 0; });
      if (!kurang.length) return;
      if (sh.getMaxColumns() < lc + kurang.length) sh.insertColumnsAfter(sh.getMaxColumns(), lc + kurang.length - sh.getMaxColumns());
      sh.getRange(1, lc + 1, sh.getMaxRows(), kurang.length).setNumberFormat('@');
      sh.getRange(1, lc + 1, 1, kurang.length).setValues([kurang]).setFontWeight('bold').setBackground('#F7F3E3');
      laporan.push(nama + ' (+' + kurang.join(',') + ')');
    });
    _DB.sh = {}; _DB.hdr = {};
    setProp_('SKEMA_VERSI', APP_VERSI);
    try { poinPindahKelipatan_(); } catch (e) { console.error('poinPindahKelipatan_: ' + e.message); }   /* gagal = dicoba lagi oleh pemicu malam */
    try { kodeSiapkan_(); } catch (e) { console.error('kodeSiapkan_: ' + e.message); }
    try { poinPapanSelama_(); } catch (e) { console.error('poinPapanSelama_: ' + e.message); }
    try { aturPemicuMonitor_(); } catch (e) { console.error('aturPemicuMonitor_: ' + e.message); }
    if (laporan.length) console.log('Skema diperbarui ke v' + APP_VERSI + ': ' + laporan.join('; '));
  });
}

function migrasiSkema_(ss) {
  const laporan = [];
  Object.keys(SKEMA).forEach(function (nama) {
    let sh = ss.getSheetByName(nama);
    const kolom = SKEMA[nama];
    if (!sh) {
      sh = ss.insertSheet(nama);
      sh.getRange(1, 1, 1, kolom.length).setValues([kolom]);
      laporan.push(nama + ' (baru)');
    } else {
      const lc = Math.max(1, sh.getLastColumn()), h = sh.getRange(1, 1, 1, lc).getValues()[0].map(String);
      const kurang = kolom.filter(function (k) { return h.indexOf(k) < 0; });
      if (kurang.length) { sh.getRange(1, lc + 1, 1, kurang.length).setValues([kurang]); laporan.push(nama + ' (+' + kurang.join(',') + ')'); }
    }
    const lebar = Math.max(sh.getLastColumn(), kolom.length);
    if (sh.getMaxColumns() < lebar) sh.insertColumnsAfter(sh.getMaxColumns(), lebar - sh.getMaxColumns());
    sh.getRange(1, 1, sh.getMaxRows(), lebar).setNumberFormat('@');
    sh.getRange(1, 1, 1, lebar).setFontWeight('bold').setBackground('#F7F3E3');
    sh.setFrozenRows(1);
  });
  ['Sheet1', 'Lembar1', 'Sheet 1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  _DB.sh = {}; _DB.hdr = {};
  return laporan.length ? laporan : ['skema sudah lengkap'];
}

function pasangPemicu_() {
  const nama = { ultahHarian: 1, cadanganHarian: 1, rawatBulanan: 1 };
  ScriptApp.getProjectTriggers().forEach(function (t) { if (nama[t.getHandlerFunction()]) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('ultahHarian').timeBased().everyDays(1).atHour(6).inTimezone(TZ).create();
  ScriptApp.newTrigger('cadanganHarian').timeBased().everyDays(1).atHour(2).inTimezone(TZ).create();
  ScriptApp.newTrigger('rawatBulanan').timeBased().onMonthDay(1).atHour(3).inTimezone(TZ).create();
  if (pengaturan_('waAktif') === 'YA') aturPemicuWa_(true);
  aturPemicuUltah_(); aturPemicuMonitor_(); poinPapanSelama_();
}

/* Cek cepat dari editor: menampilkan status kesiapan tanpa mengubah apa pun */
function cekKesiapan() {
  segarkanProp_();
  const ok = function (b) { return b ? '✅' : '❌'; };
  Logger.log(ok(prop_('SPREADSHEET_ID')) + ' Spreadsheet');
  Logger.log(ok(prop_('FOLDER_ROOT')) + ' Folder Drive');
  Logger.log(ok(prop_('SESSION_SECRET')) + ' Rahasia sesi');
  Logger.log(ok(prop_('EMERGENCY_PASS_HASH')) + ' Akses darurat');
  Logger.log(ok(prop_('FONNTE_TOKEN')) + ' Token Fonnte (opsional)');
  Logger.log('Pemicu: ' + ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); }).join(', '));
}

/* ===== 18_Bersama.gs ===== */
/* 18_Bersama.gs — SALINAN dari frontend/js/bersama.js (jangan diedit terpisah) */
/* =====================================================================
 * bersama.js — Logika bersama Rihlana Ecosystem
 * Dipakai DUA tempat dengan isi yang sama persis:
 *   - frontend : js/bersama.js
 *   - backend  : 18_Bersama.gs (salinan berkas ini)
 * Isinya fungsi murni: normalisasi, validasi NIK/paspor, tanggal,
 * kelengkapan data, label turunan, hubungan keluarga, pengenalan kolom Excel.
 * Jangan memakai window/document/SpreadsheetApp di berkas ini.
 * ===================================================================== */
var Bersama = (function () {
  'use strict';

  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var BULAN_P = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  /* nama bulan Indonesia & Inggris (untuk membaca teks tanggal dan label Google Kontak) */
  var PETA_BULAN = {
    JAN: 1, JANUARI: 1, JANUARY: 1, FEB: 2, FEBRUARI: 2, FEBRUARY: 2, PEB: 2, MAR: 3, MARET: 3, MARCH: 3,
    APR: 4, APRIL: 4, MEI: 5, MAY: 5, JUN: 6, JUNI: 6, JUNE: 6, JUL: 7, JULI: 7, JULY: 7,
    AGU: 8, AGS: 8, AGT: 8, AGUSTUS: 8, AUG: 8, AUGUST: 8, SEP: 9, SEPT: 9, SEPTEMBER: 9,
    OKT: 10, OKTOBER: 10, OCT: 10, OCTOBER: 10, NOV: 11, NOPEMBER: 11, NOVEMBER: 11,
    DES: 12, DESEMBER: 12, DEC: 12, DECEMBER: 12
  };

  /* ---------------- Teks & nama ---------------- */
  function s(v) { return v == null ? '' : String(v).trim(); }
  function normTeks(v) {
    return s(v).toUpperCase().replace(/[‘’`´]/g, "'").replace(/[^A-Z0-9' ]+/g, ' ').replace(/\s+/g, ' ').trim();
  }
  /* gelar & sapaan dibuang hanya untuk pencocokan, bukan untuk disimpan */
  var GELAR = /^(H|HJ|HAJI|HAJJAH|HJH|IR|DR|DRS|DRA|PROF|USTADZ|UST|USTADZAH|KH|NY|NYONYA|TN|TUAN|BPK|BAPAK|BP|PAK|IBU|IB|BU|SDR|SDRI|MR|MRS|MS|MISS|ALM|ALMH|AN)$/;
  var GELAR_BLKG = /^(S|SE|SH|SPD|SPDI|SAG|SKOM|SKM|SKED|SPSI|SSOS|SST|ST|STP|SP|SPT|SS|SIP|SIKOM|SFARM|SGZ|AMD|AMK|AMKEB|MM|MPD|MSI|MKES|MH|MT|MA|MAG|MKOM|MBA|DR|SPOG|SPA|SPB|SPPD|SPKK|SPM|APT|NS|BSC|LC)$/;
  function normNama(v) {
    var t = s(v).toUpperCase().replace(/\(.*?\)/g, ' ');
    /* "SITI AMINAH, S.PD" → buang bagian setelah koma (gelar belakang) */
    var koma = t.split(','); t = koma[0];
    var kata = t.replace(/[^A-Z' ]+/g, ' ').replace(/'/g, '').split(/\s+/).filter(Boolean);
    var hasil = kata.filter(function (k, i) {
      if (GELAR.test(k) && kata.length > 1) return false;
      if (i > 0 && GELAR_BLKG.test(k) && i === kata.length - 1 && kata.length > 2) return false;
      return true;
    });
    return hasil.join(' ');
  }
  function levenshtein(a, b) {
    if (a === b) return 0; if (!a.length) return b.length; if (!b.length) return a.length;
    var v0 = [], v1 = [], i, j;
    for (i = 0; i <= b.length; i++) v0[i] = i;
    for (i = 0; i < a.length; i++) {
      v1[0] = i + 1;
      for (j = 0; j < b.length; j++) v1[j + 1] = Math.min(v1[j] + 1, v0[j + 1] + 1, v0[j] + (a[i] === b[j] ? 0 : 1));
      for (j = 0; j <= b.length; j++) v0[j] = v1[j];
    }
    return v1[b.length];
  }
  /* kemiripan nama 0..1 — gabungan kata yang sama dan jarak huruf */
  function kemiripan(a, b) {
    a = normNama(a); b = normNama(b);
    if (!a || !b) return 0; if (a === b) return 1;
    var ka = a.split(' '), kb = b.split(' '), sama = 0;
    ka.forEach(function (k) { if (kb.indexOf(k) > -1) sama++; });
    var jaccard = sama / (ka.length + kb.length - sama);
    var lev = 1 - levenshtein(a, b) / Math.max(a.length, b.length);
    /* nama panggilan: "SITI" cocok sebagian dengan "SITI AMINAH" */
    var awal = (a.indexOf(b) === 0 || b.indexOf(a) === 0) ? 0.82 : 0;
    return Math.max(jaccard * 0.55 + lev * 0.45, awal);
  }
  /* Nama dengan tambahan: "SUPARTO" (KTP, di Google Kontak) vs "MUHAMAD SUPARTO SUDIMAN" (hasil impor).
   * Mengembalikan kata yang sama, dan apakah SEMUA kata nama terpendek termuat di nama terpanjang. */
  function kataSama(a, b) {
    var ka = normNama(a).split(' ').filter(Boolean), kb = normNama(b).split(' ').filter(Boolean);
    if (!ka.length || !kb.length) return { kata: [], semua: false, pendek: 0 };
    var pendek = ka.length <= kb.length ? ka : kb, sisa = (pendek === ka ? kb : ka).slice(), sama = [];
    pendek.forEach(function (k) { var i = sisa.indexOf(k); if (i > -1) { sisa.splice(i, 1); sama.push(k); } });
    return { kata: sama, semua: sama.length === pendek.length, pendek: pendek.length };
  }
  /* Ringkasan laporan follow up dari baris FollowUp, dipakai halaman Laporan dan dokumen PDF
   * supaya angkanya selalu sama. Satu orang dihitung sekali per periode. */
  function ringkasFollowUp(rows, dari, sampai) {
    var o = { interaksi: 0, orang: {}, bersedia: {}, menolak: {}, prospek: {}, perUser: {}, perHari: {} };
    (rows || []).forEach(function (f) {
      var t = s(f.tanggal).slice(0, 10);
      if ((dari && t < dari) || (sampai && t > sampai)) return;
      var kunci = f.prospekId ? 'P' + f.prospekId : f.profilId;
      if (!kunci) return;
      o.interaksi++; o.orang[kunci] = 1;
      if (f.prospekId) o.prospek[kunci] = 1;
      if (f.status === 'BERSEDIA') o.bersedia[kunci] = 1;
      if (f.status === 'MENOLAK') o.menolak[kunci] = 1;
      var u = o.perUser[f.oleh] || (o.perUser[f.oleh] = { interaksi: 0, orang: {}, bersedia: {}, menolak: {} });
      u.interaksi++; u.orang[kunci] = 1;
      if (f.status === 'BERSEDIA') u.bersedia[kunci] = 1;
      if (f.status === 'MENOLAK') u.menolak[kunci] = 1;
      var h = o.perHari[t] || (o.perHari[t] = { interaksi: 0, orang: {} });
      h.interaksi++; h.orang[kunci] = 1;
    });
    var n = function (x) { return Object.keys(x).length; };
    var out = { interaksi: o.interaksi, orang: n(o.orang), bersedia: n(o.bersedia), menolak: n(o.menolak), prospek: n(o.prospek), perUser: [], perHari: [] };
    Object.keys(o.perUser).forEach(function (u) {
      var x = o.perUser[u];
      out.perUser.push({ oleh: u, interaksi: x.interaksi, orang: n(x.orang), bersedia: n(x.bersedia), menolak: n(x.menolak) });
    });
    out.perUser.sort(function (a, b) { return b.orang - a.orang || (a.oleh < b.oleh ? -1 : 1); });
    Object.keys(o.perHari).sort().forEach(function (t) { out.perHari.push({ tanggal: t, interaksi: o.perHari[t].interaksi, orang: n(o.perHari[t].orang) }); });
    return out;
  }
  /* Poin menabung (v2.2.1): total setoran tabungan dibagi kelipatan, sisa digabung ke setoran berikutnya.
   * Dipakai backend (perhitungan poin) dan layar Setoran (pratinjau) supaya angkanya selalu sama.
   * rows = setoran SATU orang; sejak = tanggal mulai dihitung ('' = semua). daftar[].kali = kelipatan baru yang tercapai di setoran itu. */
  function hitungKelipatan(rows, kelipatan, sejak) {
    var kel = Math.round(+kelipatan) || 0, total = 0, sudah = 0, daftar = [];
    (rows || []).filter(function (r) { return r.status === 'SAH' && r.jenis === 'TABUNGAN' && (!sejak || s(r.tanggal) >= sejak); })
      .sort(function (a, b) { var x = s(a.tanggal) + '|' + s(a.dibuat) + '|' + s(a.id), y = s(b.tanggal) + '|' + s(b.dibuat) + '|' + s(b.id); return x < y ? -1 : x > y ? 1 : 0; })
      .forEach(function (r) {
        total += +r.nominal || 0;
        var n = kel > 0 ? Math.floor(total / kel) : 0;
        daftar.push({ id: r.id, tanggal: s(r.tanggal), total: total, kali: n - sudah }); sudah = n;
      });
    return { total: total, kelipatan: sudah, sisa: kel > 0 ? total - sudah * kel : 0, daftar: daftar };
  }
  function inisial(nama) {
    var k = normNama(nama).split(' ').filter(Boolean);
    if (!k.length) return '?';
    return (k[0][0] + (k.length > 1 ? k[k.length - 1][0] : (k[0][1] || ''))).toUpperCase();
  }
  function judul(v) { return s(v).toLowerCase().replace(/(^|[\s\-'.(\/])([a-z])/g, function (m, p, c) { return p + c.toUpperCase(); }); }

  /* ---------------- Identitas ---------------- */
  function normNik(v) {
    if (typeof v === 'number') v = v.toFixed(0);
    return s(v).replace(/[^0-9]/g, '');
  }
  function nikValid(v) { return /^\d{16}$/.test(s(v)); }
  /* digit 7-12 NIK = tgl lahir (DD+40 utk perempuan), bulan, 2 digit tahun */
  function nikInfo(nik) {
    nik = normNik(nik); if (!nikValid(nik)) return null;
    var dd = +nik.substr(6, 2), mm = +nik.substr(8, 2), yy = nik.substr(10, 2), jk = 'L';
    if (dd > 40) { dd -= 40; jk = 'P'; }
    if (dd < 1 || dd > 31 || mm < 1 || mm > 12) return { jk: jk, sah: false, prov: nik.substr(0, 2), kab: nik.substr(0, 4) };
    return { jk: jk, dd: dd, mm: mm, yy: yy, sah: true, prov: nik.substr(0, 2), kab: nik.substr(0, 4) };
  }
  function normPaspor(v) { return s(v).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
  function pasporValid(v) { return /^[A-Z0-9]{6,9}$/.test(normPaspor(v)) && /\d{5,}/.test(normPaspor(v)); }
  function pasporIndonesia(v) { return /^[A-Z]{1,2}\d{6,7}$/.test(normPaspor(v)); }
  function normJk(v) {
    var t = normTeks(v).replace(/\s/g, '');
    if (!t) return '';
    if (/^(L|LK|LAKI|LAKILAKI|PRIA|M|MALE|MR|LELAKI|COWOK)$/.test(t)) return 'L';
    if (/^(P|PR|PEREMPUAN|WANITA|F|FEMALE|MRS|MS|MISS|CEWEK)$/.test(t)) return 'P';
    return '';
  }
  /* HP disimpan "08…" ; "62…"/"+62…" dinormalisasi; angka hilang 0 di depan diperbaiki */
  function normHp(v) {
    if (typeof v === 'number') v = v.toFixed(0);
    var t = s(v).replace(/[^0-9+]/g, '');
    if (!t) return '';
    t = t.replace(/^\+/, '');
    if (t.indexOf('62') === 0) t = '0' + t.slice(2);
    else if (t.indexOf('8') === 0) t = '0' + t;
    return /^0\d{8,13}$/.test(t) ? t : '';
  }
  function hpValid(v) { return /^08\d{7,12}$/.test(normHp(v)); }
  function hp62(v) { var h = normHp(v); return h ? '62' + h.slice(1) : ''; }
  function fmtHp(v) {
    var h = normHp(v); if (!h) return s(v);
    return h.replace(/^(\d{4})(\d{4})(\d{0,5})$/, function (m, a, b, c) { return a + '-' + b + (c ? '-' + c : ''); });
  }
  function samarkanNik(v) { v = s(v); return v.length >= 8 ? v.slice(0, 4) + '••••••' + v.slice(-4) : v; }
  function samarkanPaspor(v) { v = s(v); return v.length >= 5 ? v.slice(0, 1) + '•••••' + v.slice(-2) : v; }

  /* ---------------- Tanggal (disimpan "YYYY-MM-DD") ---------------- */
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function iso(y, m, d) {
    y = +y; m = +m; d = +d;
    if (!y || !m || !d || m < 1 || m > 12 || d < 1 || d > 31) return '';
    var t = new Date(Date.UTC(y, m - 1, d));
    if (t.getUTCFullYear() !== y || t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) return '';
    return y + '-' + pad(m) + '-' + pad(d);
  }
  function tahun2(yy, masaDepan) {
    yy = +yy; var kini = new Date().getFullYear() % 100;
    if (masaDepan) return 2000 + yy;            /* tanggal habis paspor selalu 20xx */
    return yy > kini ? 1900 + yy : 2000 + yy;
  }
  /* v: Date | nomor seri Excel | teks. masaDepan=true untuk tanggal habis paspor */
  function parseTanggal(v, masaDepan) {
    if (v == null || v === '') return '';
    if (Object.prototype.toString.call(v) === '[object Date]') {
      if (isNaN(v.getTime())) return '';
      /* Date dari Sheets/SheetJS: ambil komponen lokal (tanggal kalender) */
      return iso(v.getFullYear(), v.getMonth() + 1, v.getDate());
    }
    if (typeof v === 'number') {
      if (v > 59 && v < 80000) { var t = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5); return iso(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()); }
      return '';
    }
    var x = s(v).toUpperCase().replace(/\s+/g, ' ');
    var m;
    if ((m = x.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) return iso(m[1], m[2], m[3]);
    if ((m = x.match(/^(\d{1,2})[-\/. ](\d{1,2})[-\/. ](\d{2,4})$/))) return iso(m[3].length === 2 ? tahun2(m[3], masaDepan) : m[3], m[2], m[1]);
    if ((m = x.match(/^(\d{1,2})[-\/. ]?([A-Z]{3,9})[-\/., ]*(\d{2,4})$/))) {
      var b = PETA_BULAN[m[2]]; if (!b) return '';
      return iso(m[3].length === 2 ? tahun2(m[3], masaDepan) : m[3], b, m[1]);
    }
    if ((m = x.match(/^([A-Z]{3,9}) (\d{1,2}),? (\d{4})$/))) { var b2 = PETA_BULAN[m[1]]; return b2 ? iso(m[3], b2, m[2]) : ''; }
    if (/^\d{5}$/.test(x)) return parseTanggal(+x, masaDepan);
    return '';
  }
  function hariIni(zonaOffsetMenit) {
    /* tanggal kalender WIB (UTC+7) tanpa bergantung zona perangkat/server */
    var off = zonaOffsetMenit == null ? 420 : zonaOffsetMenit;
    var t = new Date(Date.now() + off * 6e4);
    return iso(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate());
  }
  function keDate(isoStr) { var p = s(isoStr).split('-'); return p.length === 3 ? new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])) : null; }
  function tambahBulan(isoStr, n) {
    var d = keDate(isoStr); if (!d) return '';
    var y = d.getUTCFullYear(), m = d.getUTCMonth() + n, hari = d.getUTCDate();
    var akhir = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    var t = new Date(Date.UTC(y, m, Math.min(hari, akhir)));
    return iso(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate());
  }
  function tambahHari(isoStr, n) { var d = keDate(isoStr); if (!d) return ''; d = new Date(d.getTime() + n * 864e5); return iso(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()); }
  function selisihHari(a, b) { var x = keDate(a), y = keDate(b); return x && y ? Math.round((y - x) / 864e5) : null; }
  function fmtTanggal(isoStr, gaya) {
    var d = keDate(isoStr); if (!d) return s(isoStr);
    var tg = d.getUTCDate(), bl = d.getUTCMonth(), th = d.getUTCFullYear();
    if (gaya === 'pendek') return tg + ' ' + BULAN_P[bl] + ' ' + th;
    if (gaya === 'angka') return pad(tg) + '/' + pad(bl + 1) + '/' + th;
    if (gaya === 'manifest') return pad(tg) + '-' + pad(bl + 1) + '-' + th;
    if (gaya === 'hari') return HARI[d.getUTCDay()] + ', ' + tg + ' ' + BULAN[bl] + ' ' + th;
    return tg + ' ' + BULAN[bl] + ' ' + th;
  }
  function usia(tglLahir, ref) {
    var a = keDate(tglLahir), b = keDate(ref || hariIni()); if (!a || !b) return null;
    var u = b.getUTCFullYear() - a.getUTCFullYear();
    if (b.getUTCMonth() < a.getUTCMonth() || (b.getUTCMonth() === a.getUTCMonth() && b.getUTCDate() < a.getUTCDate())) u--;
    return u;
  }
  function kabisat(y) { return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0; }
  /* tanggal ulang tahun pada tahun y. Lahir 29 Feb → 28 Feb di tahun biasa */
  function tglUltah(tglLahir, y) {
    var p = s(tglLahir).split('-'); if (p.length !== 3) return '';
    var m = +p[1], d = +p[2];
    if (m === 2 && d === 29 && !kabisat(y)) d = 28;
    return iso(y, m, d);
  }

  /* ---------------- Kalender Hijriah Indonesia (Kemenag) ----------------
   * Tanggal 1 tiap bulan menurut Kalender Hijriah Indonesia 2026 & 2027 terbitan Ditjen Bimas Islam Kemenag.
   * Ramadan, Syawal, dan Zulhijah menunggu sidang isbat: admin menggantinya di Pengaturan → Beranda & kalender.
   * Bulan sesudah tabel ini diisi admin dari kalender Kemenag tahun berikutnya; tidak pernah ditebak. */
  var BULAN_HIJRI = ['Muharram', 'Safar', 'Rabiulawal', 'Rabiulakhir', 'Jumadilawal', 'Jumadilakhir', 'Rajab', 'Syakban', 'Ramadan', 'Syawal', 'Zulkaidah', 'Zulhijah'];
  var AWAL_HIJRI = {
    '1447-08': '2026-01-20', '1447-09': '2026-02-19', '1447-10': '2026-03-21', '1447-11': '2026-04-19', '1447-12': '2026-05-18',
    '1448-01': '2026-06-16', '1448-02': '2026-07-16', '1448-03': '2026-08-14', '1448-04': '2026-09-13', '1448-05': '2026-10-12', '1448-06': '2026-11-11',
    '1448-07': '2026-12-10', '1448-08': '2027-01-09', '1448-09': '2027-02-08', '1448-10': '2027-03-10', '1448-11': '2027-04-08', '1448-12': '2027-05-08',
    '1449-01': '2027-06-06', '1449-02': '2027-07-06', '1449-03': '2027-08-04', '1449-04': '2027-09-02', '1449-05': '2027-10-02', '1449-06': '2027-10-31',
    '1449-07': '2027-11-30', '1449-08': '2027-12-29'
  };
  function namaBulanHijri(kunci) { return BULAN_HIJRI[+kunci.slice(5) - 1] + ' ' + (+kunci.slice(0, 4)) + ' H'; }
  function bulanHijriSesudah(kunci) { var t = +kunci.slice(0, 4), b = +kunci.slice(5) + 1; if (b > 12) { b = 1; t++; } return t + '-' + pad(b); }
  /* tabel Kemenag + ubahan admin, urut. ubahan: { '1448-09': '2027-02-08' } */
  function daftarHijri(ubahan) {
    var u = ubahan || {}, t = Object.assign({}, AWAL_HIJRI);
    Object.keys(u).forEach(function (k) { if (/^\d{4}-(0[1-9]|1[0-2])$/.test(k) && parseTanggal(u[k])) t[k] = u[k]; });
    return Object.keys(t).sort().map(function (k) { return { kunci: k, mulai: t[k], bawaan: AWAL_HIJRI[k] || '' }; });
  }
  /* null bila benar; selain itu { kunci, pesan } untuk bulan pertama yang keliru */
  function cekHijri(ubahan) {
    var k = Object.keys(ubahan || {}), i, n;
    if (k.length > 120) return { kunci: '', pesan: 'Kalender Hijriah terlalu panjang.' };
    for (i = 0; i < k.length; i++) if (!/^1[4-5]\d\d-(0[1-9]|1[0-2])$/.test(k[i]) || !/^\d{4}-\d\d-\d\d$/.test(s(ubahan[k[i]])) || !parseTanggal(ubahan[k[i]], true)) return { kunci: k[i], pesan: 'Tanggal awal bulan belum benar.' };
    var a = daftarHijri(ubahan);
    for (i = 1; i < a.length; i++) {
      if (a[i].kunci !== bulanHijriSesudah(a[i - 1].kunci)) return { kunci: a[i].kunci, pesan: namaBulanHijri(bulanHijriSesudah(a[i - 1].kunci)) + ' belum diisi.' };
      n = selisihHari(a[i - 1].mulai, a[i].mulai);
      if (n !== 29 && n !== 30) return { kunci: a[i].kunci, pesan: namaBulanHijri(a[i - 1].kunci) + ' menjadi ' + n + ' hari. Satu bulan Hijriah hanya 29 atau 30 hari.' };
    }
    return null;
  }
  /* '' bila tanggal di luar tabel (tidak ditebak) */
  function hijriah(isoStr, ubahan) {
    var a = daftarHijri(ubahan), i = a.length - 1;
    while (i >= 0 && a[i].mulai > isoStr) i--;
    if (i < 0) return '';
    var h = selisihHari(a[i].mulai, isoStr) + 1;
    return h > (a[i + 1] ? 30 : 29) ? '' : h + ' ' + namaBulanHijri(a[i].kunci);
  }

  /* ---------------- Wilayah dari NIK (Jawa Timur, kode BPS) ---------------- */
  var KAB_JATIM = { '3501': 'Kab. Pacitan', '3502': 'Kab. Ponorogo', '3503': 'Kab. Trenggalek', '3504': 'Kab. Tulungagung', '3505': 'Kab. Blitar', '3506': 'Kab. Kediri', '3507': 'Kab. Malang', '3508': 'Kab. Lumajang', '3509': 'Kab. Jember', '3510': 'Kab. Banyuwangi', '3511': 'Kab. Bondowoso', '3512': 'Kab. Situbondo', '3513': 'Kab. Probolinggo', '3514': 'Kab. Pasuruan', '3515': 'Kab. Sidoarjo', '3516': 'Kab. Mojokerto', '3517': 'Kab. Jombang', '3518': 'Kab. Nganjuk', '3519': 'Kab. Madiun', '3520': 'Kab. Magetan', '3521': 'Kab. Ngawi', '3522': 'Kab. Bojonegoro', '3523': 'Kab. Tuban', '3524': 'Kab. Lamongan', '3525': 'Kab. Gresik', '3526': 'Kab. Bangkalan', '3527': 'Kab. Sampang', '3528': 'Kab. Pamekasan', '3529': 'Kab. Sumenep', '3571': 'Kota Kediri', '3572': 'Kota Blitar', '3573': 'Kota Malang', '3574': 'Kota Probolinggo', '3575': 'Kota Pasuruan', '3576': 'Kota Mojokerto', '3577': 'Kota Madiun', '3578': 'Kota Surabaya', '3579': 'Kota Batu' };
  var PROVINSI = { '11': 'Aceh', '12': 'Sumatera Utara', '13': 'Sumatera Barat', '14': 'Riau', '15': 'Jambi', '16': 'Sumatera Selatan', '17': 'Bengkulu', '18': 'Lampung', '19': 'Kepulauan Bangka Belitung', '21': 'Kepulauan Riau', '31': 'DKI Jakarta', '32': 'Jawa Barat', '33': 'Jawa Tengah', '34': 'DI Yogyakarta', '35': 'Jawa Timur', '36': 'Banten', '51': 'Bali', '52': 'Nusa Tenggara Barat', '53': 'Nusa Tenggara Timur', '61': 'Kalimantan Barat', '62': 'Kalimantan Tengah', '63': 'Kalimantan Selatan', '64': 'Kalimantan Timur', '65': 'Kalimantan Utara', '71': 'Sulawesi Utara', '72': 'Sulawesi Tengah', '73': 'Sulawesi Selatan', '74': 'Sulawesi Tenggara', '75': 'Gorontalo', '76': 'Sulawesi Barat', '81': 'Maluku', '82': 'Maluku Utara' };
  /* Kabupaten dari teks alamat ("KAB. JEMBER", "KOTA SURABAYA"), cadangan dari kode NIK */
  function wilayah(alamat, nik) {
    var a = normTeks(alamat), m = a.match(/\b(KAB(?:UPATEN)?|KOTA)\s+([A-Z]+(?: [A-Z]+)?)\s*$/) || a.match(/\b(KAB(?:UPATEN)?)\s+([A-Z]+)/);
    var kab = '', prov = '', jkt = a.match(/\bJAKARTA (PUSAT|UTARA|BARAT|SELATAN|TIMUR)\b/);
    if (m) kab = (m[1].indexOf('KAB') === 0 ? 'Kab. ' : 'Kota ') + judul(m[2]);
    else if (jkt) { kab = 'Kota Jakarta ' + judul(jkt[1]); prov = 'DKI Jakarta'; }
    else {
      /* nama kabupaten/kota Jawa Timur yang tertulis di alamat */
      Object.keys(KAB_JATIM).some(function (k) {
        var nm = KAB_JATIM[k].replace(/^(Kab\.|Kota) /, '').toUpperCase();
        if ((' ' + a + ' ').indexOf(' ' + nm + ' ') > -1 && a.lastIndexOf(nm) > a.length / 2) { kab = KAB_JATIM[k].indexOf('Kota') === 0 ? KAB_JATIM[k] : 'Kab. ' + judul(nm); return true; }
        return false;
      });
    }
    if (kab && prov) return { kabupaten: kab, provinsi: prov };
    var info = nikValid(normNik(nik)) ? normNik(nik) : '';
    if (!kab && info && KAB_JATIM[info.substr(0, 4)]) kab = KAB_JATIM[info.substr(0, 4)];
    if (info && PROVINSI[info.substr(0, 2)]) prov = PROVINSI[info.substr(0, 2)];
    return { kabupaten: kab, provinsi: prov };
  }

  /* ---------------- Kelengkapan ---------------- */
  var BERKAS_UTAMA = ['KTP', 'KK', 'PASPOR', 'FOTO', 'VAKSIN'];
  var BERKAS_PROFIL = {
    KTP: 'KTP', KK: 'KK', PASPOR: 'Paspor', FOTO: 'Foto', VAKSIN: 'Kartu vaksin',
    PERJANJIAN: 'Surat perjanjian', TABUNGAN: 'Buku tabungan', LAINNYA: 'Lainnya'
  };
  var BERKAS_GRUP = {
    TIKET: 'Tiket pesawat', VISA: 'Visa', HOTEL: 'Confirmation letter hotel', SISKOPATUH: 'SISKOPATUH',
    ASURANSI: 'Polis asuransi', VAKSIN: 'Vaksin', ALBUM: 'Album Umrah', ITINERARY: 'Itinerary',
    ROOMLIST: 'Room list & denah bus', LAINNYA: 'Lainnya'
  };
  var ISIAN_LENGKAP = [
    ['nama', 'Nama lengkap'], ['jk', 'Jenis kelamin'], ['nik', 'NIK'], ['tempatLahir', 'Tempat lahir'], ['tglLahir', 'Tanggal lahir'],
    ['alamat', 'Alamat'], ['paspor', 'Nomor paspor'], ['pasporTerbit', 'Tanggal terbit paspor'], ['pasporHabis', 'Tanggal habis paspor']
  ];
  function adaIsian(p, k) { return k === 'nik' ? nikValid(p.nik) : !!s(p[k]); }
  function berkasAda(p) { return s(p.berkasAda).split(',').filter(Boolean); }
  /* berkas yang ditandai "ada" tanpa unggahan: { JENIS: { c: catatan, u: user, w: waktu } } */
  function berkasTanda(p) { var t = s(p && p.berkasTanda); if (!t) return {}; try { var o = JSON.parse(t); return o && typeof o === 'object' && !Array.isArray(o) ? o : {}; } catch (e) { return {}; } }
  /* Tour Leader / Muthawwif grup: [{ id?, nama, hp? }] */
  function petugasGrup(g, k) { var t = s(g && g[k]); if (!t) return []; try { var a = JSON.parse(t); return Array.isArray(a) ? a.filter(function (x) { return x && x.nama; }) : []; } catch (e) { return []; } }
  /* yang diminta mengikuti keperluan orangnya (beberapa label → dipakai yang paling lengkap):
   * PENUH  = pernah/sudah masuk grup keberangkatan · DAFTAR = Taburah, DP, Agen (tanpa paspor) · TAKLIM = peserta taklim saja */
  var KEBUTUHAN = {
    PENUH: { isian: ISIAN_LENGKAP.map(function (x) { return x[0]; }), berkas: BERKAS_UTAMA },
    DAFTAR: { isian: ['nama', 'jk', 'nik', 'tempatLahir', 'tglLahir', 'alamat'], berkas: ['KTP', 'KK'] },
    TAKLIM: { isian: ['nama', 'jk', 'tglLahir'], berkas: [] }
  };
  function kebutuhan(p, adaGrup) {
    if (adaGrup) return 'PENUH';
    if (s(p.label).split(',').some(function (x) { return LABEL_MANUAL.indexOf(x.trim()) > -1; })) return 'DAFTAR';
    return s(p.anggotaMajelis) === 'YA' ? 'TAKLIM' : 'DAFTAR';
  }
  function berkasTerisi(p, j) { return berkasAda(p).indexOf(j) > -1 || (j === 'FOTO' && !!s(p.fotoId)); }
  /* skor 0-100: 60% isian wajib + HP, 40% berkas (100% isian bila tidak ada berkas yang diminta) */
  function hitungSkor(p, perlu) {
    var k = KEBUTUHAN[perlu] || KEBUTUHAN.PENUH;
    var isian = (k.isian.filter(function (x) { return adaIsian(p, x); }).length + (hpValid(p.hp) ? 1 : 0)) / (k.isian.length + 1);
    if (!k.berkas.length) return Math.round(isian * 100);
    return Math.round(isian * 60 + (k.berkas.filter(function (j) { return berkasTerisi(p, j); }).length / k.berkas.length) * 40);
  }
  function daftarKurang(p, perlu) {
    var k = KEBUTUHAN[perlu] || KEBUTUHAN.PENUH, out = [];
    ISIAN_LENGKAP.forEach(function (x) { if (k.isian.indexOf(x[0]) > -1 && !adaIsian(p, x[0])) out.push(x[1]); });
    if (!hpValid(p.hp)) out.push('Nomor HP');
    k.berkas.forEach(function (j) { if (!berkasTerisi(p, j)) out.push('Berkas ' + BERKAS_PROFIL[j]); });
    return out;
  }
  /* LENGKAP bila isian yang diminta lengkap; PERLU_DICEK bila ada temuan terbuka */
  function statusData(p, jumlahCekTerbuka, perlu) {
    if (jumlahCekTerbuka > 0) return 'PERLU_DICEK';
    var k = KEBUTUHAN[perlu] || KEBUTUHAN.PENUH;
    for (var i = 0; i < k.isian.length; i++) if (!adaIsian(p, k.isian[i])) return 'KURANG';
    return k !== KEBUTUHAN.PENUH && !hpValid(p.hp) ? 'KURANG' : 'LENGKAP';
  }
  var NAMA_STATUS = { LENGKAP: 'Lengkap', KURANG: 'Kurang', PERLU_DICEK: 'Perlu dicek' };

  /* ---------------- Validasi profil ----------------
   * galat  → menahan simpan (aturan PRD)
   * temuan → peringatan, masuk Perlu Dicek */
  function validasiProfil(p) {
    var galat = {}, temuan = [];
    if (!s(p.nama)) galat.nama = 'Nama wajib diisi.';
    if (s(p.nik) && !nikValid(p.nik)) galat.nik = 'NIK harus 16 angka.';
    if (s(p.paspor) && !pasporValid(p.paspor)) galat.paspor = 'Nomor paspor tidak sah.';
    if (s(p.pasporTerbit) && s(p.pasporHabis) && p.pasporHabis <= p.pasporTerbit) galat.pasporHabis = 'Tanggal habis paspor harus sesudah tanggal terbit.';
    if (s(p.hp) && !hpValid(p.hp)) galat.hp = 'Nomor HP tidak sah. Contoh: 0812 3456 7890.';
    if (s(p.email) && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s(p.email))) galat.email = 'Alamat email tidak sah.';
    if (s(p.tglLahir) && s(p.tglLahir) > hariIni()) galat.tglLahir = 'Tanggal lahir tidak boleh di masa depan.';
    var info = nikInfo(p.nik);
    if (info) {
      if (!info.sah) temuan.push({ kategori: 'NIK', prioritas: 2, masalah: 'Tanggal di dalam NIK tidak sah', nilai: p.nik });
      else {
        if (p.jk && info.jk !== p.jk) temuan.push({ kategori: 'NIK', prioritas: 2, masalah: 'Jenis kelamin tidak sesuai NIK (NIK menunjukkan ' + (info.jk === 'L' ? 'laki-laki' : 'perempuan') + ')', nilai: p.jk });
        if (p.tglLahir) {
          var t = p.tglLahir.split('-');
          if (+t[2] !== info.dd || +t[1] !== info.mm || t[0].slice(2) !== info.yy) temuan.push({ kategori: 'NIK', prioritas: 2, masalah: 'Tanggal lahir tidak sesuai NIK', nilai: fmtTanggal(p.tglLahir) });
        }
      }
    }
    if (s(p.paspor) && pasporValid(p.paspor) && !pasporIndonesia(p.paspor) && normTeks(p.kewarganegaraan || 'INDONESIA') === 'INDONESIA') temuan.push({ kategori: 'PASPOR', prioritas: 3, masalah: 'Format nomor paspor tidak lazim untuk paspor Indonesia', nilai: p.paspor });
    return { galat: galat, temuan: temuan, sah: Object.keys(galat).length === 0 };
  }

  /* ---------------- Label & tahapan ----------------
   * riwayat: [{tanggal, peran}] dari Peserta+Grup */
  var LABEL_MANUAL = ['TABURAH', 'DP', 'AGEN'];
  function adalahAlumni(riwayat, hari) {
    hari = hari || hariIni();
    return (riwayat || []).some(function (r) { return r.peran === 'JAMAAH' && r.tanggal && r.tanggal < hari; });
  }
  function labelProfil(p, riwayat, hari) {
    var manual = s(p.label).split(',').map(function (x) { return x.trim(); }).filter(function (x) { return LABEL_MANUAL.indexOf(x) > -1; });
    var alumni = adalahAlumni(riwayat, hari), out = manual.slice();
    if (alumni) out.unshift('ALUMNI');
    if (s(p.anggotaMajelis) === 'YA') out.push('TAKLIM');
    return out;
  }
  /* label ditambah keanggotaan yang aktif; AGEN tidak tampil lagi setelah aktif sebagai Travelpreneur */
  function labelAnggota(label, anggota) {
    if (!anggota || anggota.status !== 'AKTIF') return label.slice();
    if (anggota.jenis !== 'TRAVELPRENEUR') return label.concat('MEMBERSHIP');
    return label.filter(function (x) { return x !== 'AGEN'; }).concat('TRAVELPRENEUR');
  }
  /* selesai[i] = langkah itu benar-benar terjadi (langkah yang dilewati tidak dicentang) */
  function tahapan(p, riwayat, hari) {
    var label = labelProfil(p, riwayat, hari);
    if (label.indexOf('AGEN') > -1 && label.indexOf('ALUMNI') < 0 && !(riwayat || []).length) {
      return { jenis: 'agen', langkah: ['Terdaftar', 'Diajukan', 'Diverifikasi', 'Travelpreneur'], selesai: [true, false, false, false] };
    }
    var berangkat = (riwayat || []).some(function (r) { return r.peran === 'JAMAAH'; });
    return { jenis: 'jamaah', langkah: ['Terdaftar', 'Tabungan/DP', 'Berangkat', 'Alumni'],
      selesai: [true, label.indexOf('TABURAH') > -1 || label.indexOf('DP') > -1, berangkat, label.indexOf('ALUMNI') > -1] };
  }

  /* ---------------- Kode anggota ----------------
   * kodeIti = kunci tetap di database; kode = kode yang berlaku sekarang (SFN-SM-00001 / SFN-ST-00001);
   * kodeLama = kode yang sudah dipensiunkan; QR kartu = kode + akhiran acak (kodeQr) */
  var AWALAN_KODE = { MEMBERSHIP: 'SFN-SM-', TRAVELPRENEUR: 'SFN-ST-' };
  function kodeAnggota(a) { return a ? s(a.kode) || s(a.kodeIti) : ''; }
  function isiQr(a) { return kodeAnggota(a) + (s(a && a.kodeQr) ? '-' + s(a.kodeQr) : ''); }
  /* teks dari pemindai → { kode, akhiran } (kode baru, kode lama ITI00001, atau ID profil) */
  function bacaKode(teks) {
    var t = s(teks).toUpperCase().replace(/\s+/g, ''), m = t.match(/SFN-S[MT]-\d{5}/);
    if (m) { var x = t.slice(t.indexOf(m[0]) + m[0].length).match(/^-([A-Z0-9]{4})$/); return { kode: m[0], akhiran: x ? x[1] : '', sisa: t.slice(t.indexOf(m[0]) + m[0].length) }; }
    m = t.match(/SFN\d{5}/) || t.match(/JMH-\d{4,}/);
    return m ? { kode: m[0], akhiran: '', sisa: '' } : null;
  }
  /* "SITI RAHMAWATI" → "Siti R." (leaderboard portal) */
  function namaSingkat(nama) {
    var k = judul(nama).split(' ').filter(Boolean);
    return k.length < 2 ? (k[0] || '') : k[0] + ' ' + k[k.length - 1].charAt(0).toUpperCase() + '.';
  }

  /* ---------------- Poin ----------------
   * Baris positif = perolehan, negatif = klaim/hangus/penyesuaian. Saldo = jumlah baris AKTIF.
   * Anggota nonaktif: saldo dibekukan (tidak dihapus). Bukan anggota: semua TERTAHAN. */
  var SUMBER_POIN = { HADIR: 'Hadir majelis', MENABUNG: 'Menabung', REFERAL: 'Referal', REPEAT: 'Repeat order', TUGAS: 'Tugas poin', AJAK: 'Ajak taklim', SESUAI: 'Penyesuaian', KLAIM: 'Klaim poin', HANGUS: 'Poin hangus' };
  function mulaiHangus(x, hangus) { var t = s(x.aktifPada) > s(x.tanggal) ? s(x.aktifPada) : s(x.tanggal); t = t.slice(0, 10); return s(hangus.mulai) > t ? s(hangus.mulai) : t; }
  /* sisa tiap perolehan setelah dipotong pemakaian (yang terlama terpakai dulu) → [{ x, sisa, hangus }] */
  function sisaPoin(rows, hangus) {
    var h = hangus || {}, pakai = 0, lot = [];
    rows.forEach(function (x) { if (x.status !== 'AKTIF') return; var n = +x.jumlah || 0; if (n < 0) pakai -= n; else if (n > 0) lot.push(x); });
    lot.sort(function (a, b) { var p = mulaiHangus(a, h), q = mulaiHangus(b, h); return p < q ? -1 : p > q ? 1 : a.id < b.id ? -1 : 1; });
    return lot.map(function (x) { var n = +x.jumlah, k = Math.min(n, pakai); pakai -= k; return { x: x, sisa: n - k, hangus: tambahBulan(mulaiHangus(x, h), +h.bulan || 12) }; }).filter(function (l) { return l.sisa > 0; });
  }
  /* statusAnggota: 'AKTIF' | 'NONAKTIF' | '' (bukan anggota) */
  function ringkasPoin(rows, statusAnggota, hari, hangus) {
    var o = { saldo: 0, aktif: 0, tertahan: 0, beku: 0, tersedia: 0, akanHangus: 0, tglHangus: '' };
    rows.forEach(function (x) { var n = +x.jumlah || 0; if (x.status === 'AKTIF') o.saldo += n; else if (x.status === 'TERTAHAN') o.tertahan += n; });
    if (statusAnggota === 'NONAKTIF') o.beku = Math.max(0, o.saldo);
    else { o.aktif = Math.max(0, o.saldo); if (statusAnggota === 'AKTIF') o.tersedia = o.aktif; }
    if (hangus && hangus.aktif && o.tersedia) {
      var batas = tambahHari(hari || hariIni(), 30);
      sisaPoin(rows, hangus).forEach(function (l) { if (l.hangus > batas) return; o.akanHangus += l.sisa; if (!o.tglHangus || l.hangus < o.tglHangus) o.tglHangus = l.hangus; });
    }
    return o;
  }
  /* peringkat perolehan poin dalam satu periode; hanya anggota aktif; penyesuaian kantor tidak ikut dihitung */
  function leaderboard(rows, aktif, dari, sampai) {
    var per = {};
    rows.forEach(function (x) {
      var n = +x.jumlah || 0, t = s(x.tanggal).slice(0, 10);
      /* yang dihitung: semua poin yang diperoleh, termasuk penyesuaian kantor. Klaim dan poin hangus = pemakaian, tidak menurunkan peringkat */
      if (x.status !== 'AKTIF' || (n <= 0 && x.sumber !== 'SESUAI') || !aktif[x.profilId] || t < dari || t > sampai) return;
      per[x.profilId] = (per[x.profilId] || 0) + n;
    });
    var out = Object.keys(per).filter(function (k) { return per[k] > 0; }).map(function (k) { return { profilId: k, poin: per[k] }; }).sort(function (a, b) { return b.poin - a.poin || (a.profilId < b.profilId ? -1 : 1); });
    out.forEach(function (x, i) { x.peringkat = i && out[i - 1].poin === x.poin ? out[i - 1].peringkat : i + 1; });
    return out;
  }
  /* 'semua' | 'bulan' | 'tahun' | id periode buatan admin → { nama, dari, sampai } */
  function periodePoin(pilih, daftar, hari) {
    hari = hari || hariIni();
    var p = (daftar || []).filter(function (x) { return x.id === pilih; })[0], th = hari.slice(0, 4), bl = hari.slice(0, 7);
    if (p) return { id: p.id, nama: p.nama, dari: p.dari, sampai: p.sampai };
    if (pilih === 'semua') return { id: 'semua', nama: 'Selama ini', dari: '', sampai: hari };
    if (pilih === 'tahun') return { id: 'tahun', nama: 'Tahun ' + th, dari: th + '-01-01', sampai: th + '-12-31' };
    return { id: 'bulan', nama: BULAN[+hari.slice(5, 7) - 1] + ' ' + th, dari: bl + '-01', sampai: tambahHari(tambahBulan(bl + '-01', 1), -1) };
  }

  /* ---------------- Agenda berulang ----------------
   * pola: PEKAN | DUA_PEKAN | BULAN (hari & pekan yang sama tiap bulan, mis. Ahad ke-2) */
  function tanggalBerulang(mulai, pola, sampai, maks) {
    var out = [], t = mulai, d = keDate(mulai), ke = Math.ceil(d.getUTCDate() / 7), hr = d.getUTCDay(), bl = mulai.slice(0, 7);
    maks = maks || 60;
    while (t && t <= sampai && out.length < maks) {
      out.push(t);
      if (pola === 'BULAN') {
        bl = tambahBulan(bl + '-01', 1).slice(0, 7);
        var tgl = 1 + (hr - keDate(bl + '-01').getUTCDay() + 7) % 7 + (ke - 1) * 7, akhir = +tambahHari(tambahBulan(bl + '-01', 1), -1).slice(8);
        if (tgl > akhir) tgl -= 7;                       /* pekan ke-5 tidak ada → pekan terakhir */
        t = bl + '-' + ('0' + tgl).slice(-2);
      } else t = tambahHari(t, pola === 'DUA_PEKAN' ? 14 : 7);
    }
    return out;
  }
  /* ---------------- Hadir / Tidak hadir ----------------
   * Peserta majelis = anggota Shahib aktif, berlabel Taklim, atau pernah hadir. Dihitung sejak ia bergabung,
   * terdaftar, atau pertama hadir (mana yang paling awal), supaya agenda sebelum itu tidak ditulis "Tidak hadir".
   * → { profilId: tanggal mulai } */
  function pesertaMajelis(profil, anggota, hadir, tglAgenda) {
    var mulai = {}, arsip = {};
    function catat(id, t) { t = s(t).slice(0, 10); if (!id || !t || arsip[id]) return; if (!mulai[id] || t < mulai[id]) mulai[id] = t; }
    profil.forEach(function (p) { if (p.arsip === 'YA') arsip[p.id] = 1; else if (p.anggotaMajelis === 'YA') catat(p.id, p.dibuat); });
    anggota.forEach(function (a) { if (a.status === 'AKTIF') catat(a.profilId, a.tanggalAktif || a.dibuat); });
    hadir.forEach(function (k) { if (k.status === 'SAH') catat(k.profilId, tglAgenda[k.agendaId]); });
    return mulai;
  }
  /* sebelum acaranya selesai, orang yang belum absen belum boleh ditulis "Tidak hadir" */
  function agendaSelesai(a, hari, jam) { return s(a.tanggal) < hari || (s(a.tanggal) === hari && !!s(a.jamTutup) && s(jam) > s(a.jamTutup)); }
  /* biasa hadir, lalu tertulis "Tidak hadir" di 3 kajian Rutin terakhir (yang sudah > 6 bulan tidak datang tidak dimunculkan) → [{ profilId, terakhir, kali, lewat, sejak }] */
  function tidakHadirBeruntun(agenda, hadir, hari, jumlah) {
    jumlah = jumlah || 3;
    var rutin = agenda.filter(function (a) { return a.jenis === 'RUTIN' && a.status !== 'BATAL' && s(a.tanggal) < hari; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
    if (rutin.length < jumlah) return [];
    var batas = rutin[jumlah - 1].tanggal, sejak = tambahBulan(batas, -6), tgl = {}, per = {};
    agenda.forEach(function (a) { tgl[a.id] = a.tanggal; });
    hadir.forEach(function (k) {
      var t = tgl[k.agendaId]; if (k.status !== 'SAH' || !k.profilId || !t || t < sejak) return;
      var o = per[k.profilId] || (per[k.profilId] = { profilId: k.profilId, terakhir: '', kali: 0 });
      o.kali++; if (t > o.terakhir) o.terakhir = t;
    });
    return Object.keys(per).map(function (k) { return per[k]; }).filter(function (o) { return o.terakhir < batas; })
      .map(function (o) { o.lewat = rutin.filter(function (a) { return a.tanggal > o.terakhir; }).length; o.sejak = batas; return o; })
      .sort(function (a, b) { return a.lewat - b.lewat || b.kali - a.kali; });
  }

  /* ---------------- Paspor ---------------- */
  function cekPaspor(p, tglBerangkat, batasBulan) {
    if (!s(p.pasporHabis)) return null;
    var batas = tambahBulan(tglBerangkat || hariIni(), batasBulan == null ? 6 : +batasBulan);
    if (p.pasporHabis <= (tglBerangkat || hariIni())) return { tingkat: 'habis', pesan: 'Paspor sudah habis' + (tglBerangkat ? ' sebelum berangkat' : '') };
    if (p.pasporHabis < batas) return { tingkat: 'hampir', pesan: 'Masa paspor kurang dari ' + (batasBulan == null ? 6 : batasBulan) + ' bulan' + (tglBerangkat ? ' dari tanggal berangkat' : '') };
    return null;
  }

  /* ---------------- Hubungan keluarga ----------------
   * baris (profilId=A, jenis=J, terkaitId=B) artinya: "B adalah J dari A" */
  var HUBUNGAN = ['Suami', 'Istri', 'Ayah', 'Ibu', 'Anak', 'Saudara', 'Kakek', 'Nenek', 'Cucu', 'Mertua', 'Menantu', 'Lainnya'];
  function kebalikan(jenis, jkA) {
    switch (jenis) {
      case 'Suami': return 'Istri';
      case 'Istri': return 'Suami';
      case 'Ayah': case 'Ibu': return 'Anak';
      case 'Anak': return jkA === 'P' ? 'Ibu' : jkA === 'L' ? 'Ayah' : 'Orang tua';
      case 'Kakek': case 'Nenek': return 'Cucu';
      case 'Cucu': return jkA === 'P' ? 'Nenek' : jkA === 'L' ? 'Kakek' : 'Kakek/Nenek';
      case 'Mertua': return 'Menantu';
      case 'Menantu': return 'Mertua';
      case 'Saudara': return 'Saudara';
      default: return 'Lainnya';
    }
  }

  /* ---------------- Pengenalan kolom Excel ---------------- */
  var BIDANG = {
    nama: 'Nama lengkap', nik: 'NIK', jk: 'Jenis kelamin', tempatLahir: 'Tempat lahir', tglLahir: 'Tanggal lahir', ttl: 'Tempat & tanggal lahir',
    alamat: 'Alamat', kabupaten: 'Kabupaten/Kota', provinsi: 'Provinsi', hp: 'Nomor HP', email: 'Email', namaAyah: 'Nama ayah',
    kewarganegaraan: 'Kewarganegaraan', statusNikah: 'Status nikah', pendidikan: 'Pendidikan', pekerjaan: 'Pekerjaan',
    paspor: 'Nomor paspor', pasporKota: 'Kota terbit paspor', pasporTerbit: 'Tanggal terbit paspor', pasporHabis: 'Tanggal habis paspor',
    bpjs: 'BPJS', relasi: 'Relasi (peran atau hubungan)', paket: 'Paket', kamar: 'Kamar', visaNo: 'Nomor visa', polis: 'Nomor polis',
    icv: 'Nomor ICV', keterangan: 'Keterangan', abaikan: '— Abaikan kolom ini —'
  };
  var SINONIM = {
    nama: ['FULL NAME', 'NAMA', 'NAMA LENGKAP', 'NAMA JAMAAH', 'NAMA JAMA AH', "NAMA JAMA'AH", 'NAME', 'NAMA SESUAI PASPOR', 'PASSENGER NAME', 'NAMA PESERTA', 'GIVEN NAME'],
    nik: ['NIK', 'NO KTP', 'NOMOR KTP', 'NIK KTP', 'NO NIK', 'NOMOR NIK', 'ID NUMBER', 'NOMOR INDUK KEPENDUDUKAN', 'KTP'],
    jk: ['GEN', 'GENDER', 'JK', 'JENIS KELAMIN', 'L P', 'SEX', 'KELAMIN'],
    tempatLahir: ['PLACE OF BIRTH', 'TEMPAT LAHIR', 'POB', 'BIRTH PLACE', 'TMP LAHIR', 'TEMPAT'],
    tglLahir: ['DATE OF BIRTH', 'TANGGAL LAHIR', 'TGL LAHIR', 'DOB', 'BIRTH DATE', 'BIRTHDATE', 'TGL LHR'],
    ttl: ['TTL', 'TEMPAT TANGGAL LAHIR', 'TEMPAT TGL LAHIR', 'TEMPAT DAN TANGGAL LAHIR'],
    alamat: ['ALAMAT', 'ADDRESS', 'ALAMAT LENGKAP', 'DOMISILI', 'ALAMAT RUMAH'],
    kabupaten: ['KABUPATEN', 'KAB KOTA', 'KOTA KABUPATEN', 'KOTA', 'CITY'],
    provinsi: ['PROVINSI', 'PROPINSI', 'PROVINCE'],
    hp: ['HP', 'NO HP', 'NOMOR HP', 'TELEPON', 'NO TELP', 'NO TELEPON', 'TELP', 'WA', 'NO WA', 'NOMOR WA', 'WHATSAPP', 'PHONE', 'MOBILE', 'PHONE NUMBER', 'HANDPHONE', 'KONTAK'],
    email: ['EMAIL', 'E MAIL', 'SUREL'],
    namaAyah: ['NAMA AYAH', 'FATHER NAME', 'FATHER S NAME', "FATHER'S NAME", 'AYAH', 'NAMA AYAH KANDUNG'],
    kewarganegaraan: ['NATIONALITY', 'KEWARGANEGARAAN', 'WARGA NEGARA', 'WN'],
    statusNikah: ['STATUS NIKAH', 'STATUS PERKAWINAN', 'MARITAL STATUS', 'STATUS KAWIN'],
    pendidikan: ['PENDIDIKAN', 'EDUCATION', 'PENDIDIKAN TERAKHIR'],
    pekerjaan: ['PEKERJAAN', 'OCCUPATION', 'PROFESSION', 'PROFESI'],
    paspor: ['PASPOR OF NUMBER', 'PASSPORT OF NUMBER', 'PASSPORT NO', 'PASSPORT NUMBER', 'NO PASPOR', 'NOMOR PASPOR', 'PASPOR', 'PASSPORT', 'NO PASSPORT', 'PASPOR NO'],
    pasporKota: ['PLACE OF ISSUED', 'PLACE OF ISSUE', 'KOTA TERBIT', 'TEMPAT TERBIT', 'KANTOR IMIGRASI', 'ISSUING OFFICE', 'ISSUED AT', 'TEMPAT DIKELUARKAN'],
    pasporTerbit: ['DATE OF ISSUED', 'DATE OF ISSUE', 'TGL TERBIT', 'TANGGAL TERBIT', 'ISSUED DATE', 'ISSUE DATE', 'TGL DIKELUARKAN', 'TANGGAL DIKELUARKAN'],
    pasporHabis: ['DATE OF EXPIRED', 'DATE OF EXPIRY', 'EXPIRED', 'EXPIRY DATE', 'EXPIRED DATE', 'TGL HABIS', 'TANGGAL HABIS', 'MASA BERLAKU', 'BERLAKU SAMPAI', 'BERLAKU HINGGA', 'EXP', 'EXP DATE', 'EXPIRY'],
    bpjs: ['BPJS', 'NO BPJS', 'NOMOR BPJS'],
    relasi: ['RELATION', 'RELASI', 'HUBUNGAN', 'KETERANGAN HUBUNGAN', 'HUB', 'MAHRAM', 'STATUS KELUARGA'],
    paket: ['PAKET', 'PACKAGE', 'JENIS PAKET'],
    kamar: ['KAMAR', 'ROOM', 'TIPE KAMAR', 'ROOM TYPE'],
    visaNo: ['NO VISA', 'NOMOR VISA', 'VISA NUMBER', 'VISA NO', 'VISA'],
    polis: ['NO POLIS', 'NOMOR POLIS', 'POLICY', 'POLICY NUMBER', 'POLIS'],
    icv: ['ICV', 'NO ICV', 'NOMOR ICV', 'SERTIFIKAT VAKSIN', 'NO SERTIFIKAT VAKSIN'],
    keterangan: ['KETERANGAN', 'CATATAN', 'REMARK', 'REMARKS', 'NOTE', 'NOTES', 'KET'],
    abaikan: ['NO', 'NO URUT', 'NOMOR URUT', 'NOMOR', 'TITLE', 'MR MRS', 'USIA', 'AGE', 'UMUR', 'TTD', 'TANDA TANGAN', 'PARAF']
  };
  var _indeksSinonim = null;
  function indeksSinonim() {
    if (_indeksSinonim) return _indeksSinonim;
    _indeksSinonim = {};
    Object.keys(SINONIM).forEach(function (f) { SINONIM[f].forEach(function (x) { _indeksSinonim[normTeks(x).replace(/'/g, '')] = f; }); });
    return _indeksSinonim;
  }
  function normJudul(h) { return normTeks(h).replace(/'/g, ''); }
  /* peta: kolom yang pernah ditanyakan dan diingat { "JUDUL": "bidang" } */
  function tebakKolom(judulKolom, peta) {
    var k = normJudul(judulKolom); if (!k) return '';
    if (peta && peta[k]) return peta[k];
    var idx = indeksSinonim();
    if (idx[k]) return idx[k];
    /* judul panjang yang mengandung sinonim, mis. "NOMOR PASPOR JAMAAH" */
    var terbaik = '', panjang = 0;
    Object.keys(idx).forEach(function (x) {
      if (x.length >= 4 && x.length > panjang && (' ' + k + ' ').indexOf(' ' + x + ' ') > -1) { terbaik = idx[x]; panjang = x.length; }
    });
    return terbaik;
  }
  /* tebak dari isi kolom bila judul tidak dikenali */
  function tebakIsi(nilai) {
    var v = nilai.map(s).filter(Boolean).slice(0, 25); if (!v.length) return '';
    function porsi(fn) { return v.filter(fn).length / v.length; }
    if (porsi(function (x) { return nikValid(normNik(x)); }) > 0.7) return 'nik';
    if (porsi(function (x) { return pasporIndonesia(x); }) > 0.7) return 'paspor';
    if (porsi(function (x) { return !!normJk(x); }) > 0.8) return 'jk';
    if (porsi(function (x) { return !!normHp(x) && /^(\+?62|0)8/.test(x.replace(/[^0-9+]/g, '')); }) > 0.7) return 'hp';
    return '';
  }
  /* cari baris judul: baris (dari 25 baris pertama) dengan kecocokan judul terbanyak */
  function cariBarisJudul(baris, peta) {
    var terbaik = -1, skor = 0;
    for (var i = 0; i < Math.min(25, baris.length); i++) {
      var r = baris[i] || [], n = 0, terisi = 0;
      for (var j = 0; j < r.length; j++) { if (s(r[j])) { terisi++; if (tebakKolom(r[j], peta)) n++; } }
      if (n >= 2 && n > skor && n / Math.max(terisi, 1) >= 0.4) { skor = n; terbaik = i; }
    }
    return terbaik;
  }
  /* "PERIODE 31 AGUSTUS - 11 SEPTEMBER 2025" → {mulai:'2025-08-31', selesai:'2025-09-11'} */
  function tebakPeriode(teks) {
    var t = normTeks(teks);
    var m = t.match(/(\d{1,2})\s*([A-Z]+)?\s*(\d{4})?\s+(?:S D|SD|SAMPAI|HINGGA|-)?\s*(\d{1,2})\s+([A-Z]+)\s+(\d{4})/);
    if (!m) { m = t.match(/(\d{1,2}) ([A-Z]+) (\d{4})/); if (!m) return null; var b = PETA_BULAN[m[2]]; return b ? { mulai: iso(m[3], b, m[1]), selesai: '' } : null; }
    var b2 = PETA_BULAN[m[5]]; if (!b2) return null;
    var y2 = +m[6], b1 = m[2] ? PETA_BULAN[m[2]] : b2, y1 = m[3] ? +m[3] : (b1 > b2 ? y2 - 1 : y2);
    if (!b1) return null;
    return { mulai: iso(y1, b1, m[1]), selesai: iso(y2, b2, m[4]) };
  }
  var PERAN = ['JAMAAH', 'TOUR LEADER', 'MUTHAWWIF', 'PEMBIMBING', 'PETUGAS'];
  /* nilai kolom RELATION: peran petugas atau hubungan keluarga */
  function bacaRelasi(v) {
    var t = normTeks(v);
    if (!t) return { peran: 'JAMAAH', hubungan: '' };
    if (/TOUR ?LEADER|^TL$/.test(t)) return { peran: 'TOUR LEADER', hubungan: '' };
    if (/MUTHAW+IF|MUTOWIF|MUTAWIF/.test(t)) return { peran: 'MUTHAWWIF', hubungan: '' };
    if (/PEMBIMBING|USTADZ|USTAD/.test(t)) return { peran: 'PEMBIMBING', hubungan: '' };
    if (/PETUGAS|CREW|STAFF|STAF/.test(t)) return { peran: 'PETUGAS', hubungan: '' };
    if (/^(JAMAAH|JAMA AH|PESERTA|SELF|DIRI SENDIRI|KEPALA KELUARGA|KK)$/.test(t)) return { peran: 'JAMAAH', hubungan: '' };
    return { peran: 'JAMAAH', hubungan: judul(v) };
  }
  /* label Google Kontak per keberangkatan: "2024-SEP", "2025-AGU (2)" → {th, bl} */
  function bacaLabelBerangkat(nama) {
    var t = normTeks(nama), m = t.match(/(20\d\d)\s*([A-Z]{3,9})/) || t.match(/([A-Z]{3,9})\s*(20\d\d)/);
    if (!m) return null;
    var th = /^\d/.test(m[1]) ? +m[1] : +m[2], bl = PETA_BULAN[/^\d/.test(m[1]) ? m[2] : m[1]];
    return bl ? { th: th, bl: bl } : null;
  }

  /* ---------------- Pesan ---------------- */
  function sapaan(p) { return p && p.jk === 'P' ? 'Ibu' : p && p.jk === 'L' ? 'Bapak' : 'Bapak/Ibu'; }
  function isiTemplate(t, v) { return s(t).replace(/\{(\w+)\}/g, function (m, k) { return v[k] != null ? String(v[k]) : m; }); }

  return {
    BULAN: BULAN, BULAN_P: BULAN_P, HARI: HARI, BERKAS_UTAMA: BERKAS_UTAMA, BERKAS_PROFIL: BERKAS_PROFIL, BERKAS_GRUP: BERKAS_GRUP,
    ISIAN_LENGKAP: ISIAN_LENGKAP, NAMA_STATUS: NAMA_STATUS, HUBUNGAN: HUBUNGAN, BIDANG: BIDANG, PERAN: PERAN, LABEL_MANUAL: LABEL_MANUAL,
    s: s, normTeks: normTeks, normNama: normNama, kemiripan: kemiripan, kataSama: kataSama, levenshtein: levenshtein, inisial: inisial, judul: judul,
    normNik: normNik, nikValid: nikValid, nikInfo: nikInfo, normPaspor: normPaspor, pasporValid: pasporValid, pasporIndonesia: pasporIndonesia,
    normJk: normJk, normHp: normHp, hpValid: hpValid, hp62: hp62, fmtHp: fmtHp, samarkanNik: samarkanNik, samarkanPaspor: samarkanPaspor,
    iso: iso, parseTanggal: parseTanggal, hariIni: hariIni, keDate: keDate, tambahBulan: tambahBulan, tambahHari: tambahHari, selisihHari: selisihHari,
    fmtTanggal: fmtTanggal, usia: usia, kabisat: kabisat, tglUltah: tglUltah, hijriah: hijriah, daftarHijri: daftarHijri, cekHijri: cekHijri, namaBulanHijri: namaBulanHijri, bulanHijriSesudah: bulanHijriSesudah, wilayah: wilayah,
    hitungSkor: hitungSkor, daftarKurang: daftarKurang, statusData: statusData, berkasAda: berkasAda, berkasTanda: berkasTanda, petugasGrup: petugasGrup, validasiProfil: validasiProfil,
    adalahAlumni: adalahAlumni, labelProfil: labelProfil, labelAnggota: labelAnggota, kebutuhan: kebutuhan, KEBUTUHAN: KEBUTUHAN, AWALAN_KODE: AWALAN_KODE, kodeAnggota: kodeAnggota, isiQr: isiQr, bacaKode: bacaKode,
    namaSingkat: namaSingkat, SUMBER_POIN: SUMBER_POIN, sisaPoin: sisaPoin, ringkasPoin: ringkasPoin, leaderboard: leaderboard, periodePoin: periodePoin, tanggalBerulang: tanggalBerulang, tidakHadirBeruntun: tidakHadirBeruntun, pesertaMajelis: pesertaMajelis, agendaSelesai: agendaSelesai, tahapan: tahapan, cekPaspor: cekPaspor, kebalikan: kebalikan, ringkasFollowUp: ringkasFollowUp, hitungKelipatan: hitungKelipatan,
    normJudul: normJudul, tebakKolom: tebakKolom, tebakIsi: tebakIsi, cariBarisJudul: cariBarisJudul, tebakPeriode: tebakPeriode,
    bacaRelasi: bacaRelasi, bacaLabelBerangkat: bacaLabelBerangkat, sapaan: sapaan, isiTemplate: isiTemplate
  };
})();
if (typeof window !== 'undefined') window.Bersama = Bersama;

/* ===== 19_Anggota.gs ===== */
/* =====================================================================
 * 19_Anggota.gs — Rilis 4: keanggotaan Shahib (Membership & Travelpreneur),
 * kode SFN, pengajuan & verifikasi, akun Portal Anggota, bukti berkas.
 * Semua pemeriksaan hak dilakukan di server (lihat daftarAksi_).
 * ===================================================================== */

/* ---------------- pembantu umum ---------------- */
const JENIS_ANGGOTA = { MEMBERSHIP: 'Shahib Membership', TRAVELPRENEUR: 'Shahib Travelpreneur' };

function aturanAnggota_() {
  const d = jsonAman_(PENGATURAN_BAWAAN.keanggotaan[0], {}), v = jsonAman_(pengaturan_('keanggotaan'), {}) || {};
  const o = Object.assign({}, d, v);
  o.syarat = Object.assign({}, d.syarat, v.syarat || {});
  o.rekeningTujuan = Object.assign({}, d.rekeningTujuan, v.rekeningTujuan || {});
  o.kartu = Object.assign({}, d.kartu, v.kartu || {});
  o.syaratLain = Array.isArray(o.syaratLain) ? o.syaratLain : [];
  o.biayaTravelpreneur = Math.max(0, Number(o.biayaTravelpreneur) || 0);
  return o;
}
/* folder Drive: dibuat bila belum ada (untuk pemasangan lama yang belum punya folder baru) */
function folderPastikan_(kunci) {
  const id = prop_('FOLDER_' + kunci);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const root = DriveApp.getFolderById(wajib_(prop_('FOLDER_ROOT'), 'Folder utama belum disiapkan. Jalankan setupAppEnvironment().'));
  const f = subfolder_(root, FOLDER[kunci] || kunci);
  setProp_('FOLDER_' + kunci, f.getId());
  return f;
}
/* simpan bukti (gambar/PDF) ke Drive; dipanggil DI LUAR kunci karena bisa beberapa detik */
function simpanBukti_(kunciFolder, data, mime, nama, batas) {
  mime = String(mime || '');
  if (!MIME_BOLEH[mime]) throw galat_('VALIDATION', 'Bukti harus berupa JPG, PNG, atau PDF.', { bukti: 'Format harus JPG, PNG, atau PDF.' });
  const bytes = Utilities.base64Decode(String(data || ''));
  if (!bytes.length) throw galat_('VALIDATION', 'Berkas bukti kosong.', { bukti: 'Berkas kosong.' });
  if (bytes.length > (batas || BATAS_BERKAS)) throw galat_('VALIDATION', 'Ukuran bukti melebihi ' + Math.round((batas || BATAS_BERKAS) / 1048576) + ' MB.', { bukti: 'Berkas terlalu besar.' });
  const nm = String(nama || 'bukti').replace(/[\\\/:*?"<>|]+/g, ' ').slice(0, 90) + '.' + MIME_BOLEH[mime];
  return folderPastikan_(kunciFolder).createFile(Utilities.newBlob(bytes, mime, nm)).getId();
}
function hariIniServer_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function anggotaProfil_(profilId) {
  if (!profilId) return null;
  const list = ambilBanyak_('Anggota', 'profilId', profilId);
  return list.filter(function (a) { return a.status === 'AKTIF'; })[0] || list[0] || null;
}
function anggotaAktif_(profilId) { const a = anggotaProfil_(profilId); return a && a.status === 'AKTIF' ? a : null; }
function labelServer_(p) { return Bersama.labelProfil(p, riwayatProfil_(p.id), hariIniServer_()); }
function catatRiwayatAnggota_(a, aksi, sesi, ket) {
  const r = jsonAman_(a.riwayat, []);
  r.push({ w: stempel_(), aksi: aksi, jenis: a.jenis, oleh: sesi ? sesi.username : 'sistem', ket: ket || '' });
  a.riwayat = JSON.stringify(r.slice(-30));
}
function syaratKurang_(p, rekening, aturan) {
  const kurang = [];
  if (aturan.syarat.nik && !Bersama.nikValid(p.nik)) kurang.push('NIK 16 angka');
  if (aturan.syarat.hp && !Bersama.hpValid(p.hp)) kurang.push('nomor HP');
  if (aturan.syarat.bsi && !String(rekening || '').trim()) kurang.push('rekening tabungan BSI');
  return kurang;
}
function normRekening_(v) {
  const t = String(v || '').replace(/[\s.-]/g, '');
  if (t && !/^\d{6,20}$/.test(t)) throw galat_('VALIDATION', 'Nomor rekening hanya berisi angka (6–20 digit).', { rekeningBsi: 'Hanya angka, 6–20 digit.' });
  return t;
}

/* ---------------- inti aktivasi (dipakai langsung oleh admin & saat pengajuan disetujui) ---------------- */
function aktivasiInti_(profilId, jenis, o, sesi) {
  if (!JENIS_ANGGOTA[jenis]) throw galat_('VALIDATION', 'Jenis keanggotaan tidak dikenal.');
  const p = ambil_('Profil', profilId);
  if (!p || p.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan atau sudah diarsipkan.');
  const aturan = aturanAnggota_(), lama = anggotaProfil_(profilId), now = Date.now();
  const rekening = o.rekeningBsi !== undefined && o.rekeningBsi !== '' ? normRekening_(o.rekeningBsi) : (lama ? lama.rekeningBsi : '');
  const kurang = syaratKurang_(p, rekening, aturan);
  if (kurang.length) throw galat_('VALIDATION', 'Syarat aktivasi belum lengkap: ' + kurang.join(', ') + '. Lengkapi dulu atau ubah aturan di Pengaturan → Keanggotaan.');
  const gabung = tanggalGabung_(o.tanggalGabung);
  let a;
  if (lama) {
    if (lama.status === 'AKTIF' && lama.jenis === jenis) throw galat_('VALIDATION', p.nama + ' sudah aktif sebagai ' + JENIS_ANGGOTA[jenis] + ' (' + Bersama.kodeAnggota(lama) + ').');
    const gantiJenis = lama.jenis !== jenis;
    const aksi = lama.status !== 'AKTIF' ? 'AKTIF_KEMBALI' : 'UBAH_JENIS';
    lama.jenis = jenis; lama.status = 'AKTIF'; lama.rekeningBsi = rekening; lama.diubah = now;
    if (o.pengajuanId) lama.pengajuanId = o.pengajuanId;
    if (gabung) lama.tanggalAktif = gabung; else if (!lama.tanggalAktif) lama.tanggalAktif = hariIniServer_();
    if (o.nomorLama) lama.nomorLama = String(o.nomorLama).trim().slice(0, 40);
    if (gantiJenis && kodeBaruAktif_()) terbitkanKode_(lama);
    catatRiwayatAnggota_(lama, aksi, sesi, o.catatan);
    if (aksi === 'AKTIF_KEMBALI') poinCair_(p.id);
    perbarui_('Anggota', lama); a = lama;
    catat_(sesi, aksi === 'UBAH_JENIS' ? 'ANGGOTA_UBAH_JENIS' : 'ANGGOTA_AKTIF_KEMBALI', 'Profil', p.id, p.nama + ' → ' + JENIS_ANGGOTA[jenis] + ' (' + Bersama.kodeAnggota(a) + ')');
  } else {
    a = { kodeIti: '', profilId: p.id, jenis: jenis, status: 'AKTIF', rekeningBsi: rekening, tanggalAktif: gabung || hariIniServer_(),
      dibuat: stempel_(), diubah: now, pengajuanId: o.pengajuanId || '', oleh: sesi.username, catatan: String(o.catatan || '').slice(0, 300), riwayat: '',
      kode: '', kodeLama: '', kodeQr: '', nomorLama: String(o.nomorLama || '').trim().slice(0, 40) };
    /* kodeIti = kunci tetap di database. Sebelum kode SM/ST disusun admin, anggota baru tetap memakai pola lama dan ikut disusun nanti. */
    if (kodeBaruAktif_()) { terbitkanKode_(a); a.kodeIti = a.kode; } else a.kodeIti = seq_('SFN', 'SFN', 5);
    catatRiwayatAnggota_(a, 'AKTIF', sesi, o.catatan);
    tambah_('Anggota', [a]);
    catat_(sesi, 'ANGGOTA_AKTIF', 'Profil', p.id, p.nama + ' diaktifkan sebagai ' + JENIS_ANGGOTA[jenis] + ' (' + Bersama.kodeAnggota(a) + ')');
  }
  const poin = o.tanpaPoin ? [] : poinAktifkan_(p.id);          /* aktivasi massal menghitung poin sekali di akhir */
  return { anggota: bersihkan_(a), poin: poin };
}

/* ---------------- aksi admin: aktivasi langsung, ubah jenis, rekening, status ---------------- */
function anggotaAktifkan_(p, sesi) {
  return aktivasiInti_(wajib_(p.profilId, 'Profil belum dipilih.'), String(p.jenis || 'MEMBERSHIP'), { rekeningBsi: p.rekeningBsi, catatan: p.catatan, tanggalGabung: p.tanggalGabung, nomorLama: p.nomorLama }, sesi);
}
/* tanggal bergabung untuk anggota yang sudah terdaftar sebelum aplikasi ini (kosong = hari ini) */
function tanggalGabung_(v) {
  if (!String(v || '').trim()) return '';
  const t = Bersama.parseTanggal(v);
  if (!t || t < '2000-01-01') throw galat_('VALIDATION', 'Tanggal bergabung tidak sah.', { tanggalGabung: 'Tanggal tidak sah.' });
  if (t > hariIniServer_()) throw galat_('VALIDATION', 'Tanggal bergabung tidak boleh di masa depan.', { tanggalGabung: 'Tidak boleh di masa depan.' });
  return t;
}
function anggotaSimpan_(p, sesi) {
  const a = ambil_('Anggota', wajib_(p.kodeIti, 'Kode SFN kosong.'));
  if (!a) throw galat_('NOT_FOUND', 'Data anggota tidak ditemukan.');
  const lama = { rekeningBsi: a.rekeningBsi, catatan: a.catatan, status: a.status, jenis: a.jenis, tanggalAktif: a.tanggalAktif, nomorLama: a.nomorLama, kode: a.kode };
  let hitung = false;
  if (p.rekeningBsi !== undefined) a.rekeningBsi = normRekening_(p.rekeningBsi);
  if (p.catatan !== undefined) a.catatan = String(p.catatan || '').slice(0, 300);
  if (p.nomorLama !== undefined) a.nomorLama = String(p.nomorLama || '').trim().slice(0, 40);
  if (p.tanggalGabung !== undefined) { const t = tanggalGabung_(p.tanggalGabung); if (t && t !== a.tanggalAktif) { a.tanggalAktif = t; hitung = true; } }
  if (p.jenis !== undefined && p.jenis !== a.jenis) {
    if (!JENIS_ANGGOTA[p.jenis]) throw galat_('VALIDATION', 'Jenis keanggotaan tidak dikenal.');
    a.jenis = p.jenis; hitung = true; if (kodeBaruAktif_()) terbitkanKode_(a);
    catatRiwayatAnggota_(a, 'UBAH_JENIS', sesi, p.alasan);
  }
  if (p.status !== undefined && p.status !== a.status) {
    if (['AKTIF', 'NONAKTIF'].indexOf(p.status) < 0) throw galat_('VALIDATION', 'Status tidak dikenal.');
    if (p.status === 'NONAKTIF' && !String(p.alasan || '').trim()) throw galat_('VALIDATION', 'Tuliskan alasan menonaktifkan.', { alasan: 'Alasan wajib diisi.' });
    a.status = p.status; catatRiwayatAnggota_(a, p.status === 'AKTIF' ? 'AKTIF_KEMBALI' : 'NONAKTIF', sesi, p.alasan);
    hitung = true;
    if (p.status === 'NONAKTIF') revokeAll_('agt:' + a.profilId); else poinCair_(a.profilId);
  }
  a.diubah = Date.now();
  perbarui_('Anggota', a);
  const poin = hitung ? (a.status === 'AKTIF' ? poinAktifkan_(a.profilId) : poinTurunan_([a.profilId])) : [];
  const prof = ambil_('Profil', a.profilId) || {};
  catat_(sesi, 'ANGGOTA_UBAH', 'Profil', a.profilId, (prof.nama || a.profilId) + ' (' + Bersama.kodeAnggota(a) + ')', { lama: lama, baru: { rekeningBsi: a.rekeningBsi, catatan: a.catatan, status: a.status, jenis: a.jenis, tanggalAktif: a.tanggalAktif, nomorLama: a.nomorLama, kode: a.kode } });
  return { anggota: bersihkan_(a), poin: poin };
}

/* ---------------- pengajuan ---------------- */
function pengajuanMenunggu_(profilId, jenis) {
  return ambilBanyak_('Pengajuan', 'profilId', profilId).filter(function (x) { return x.status === 'MENUNGGU' && (!jenis || x.jenis === jenis); })[0] || null;
}
/* RM / Operational mengajukan aktivasi dari Follow Up atau profil */
function pengajuanBuat_(p, sesi) {
  const prof = ambil_('Profil', wajib_(p.profilId, 'Profil belum dipilih.'));
  if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  const jenis = String(p.jenis || 'MEMBERSHIP');
  if (!JENIS_ANGGOTA[jenis]) throw galat_('VALIDATION', 'Jenis keanggotaan tidak dikenal.');
  if (sesi.peran === 'RM') {
    if (!bolehLihatProfil_(sesi, prof, riwayatProfil_(prof.id))) throw galat_('FORBIDDEN', 'Relationship Manager hanya dapat mengajukan Alumni dan Taklim.');
    if (jenis !== 'MEMBERSHIP') throw galat_('FORBIDDEN', 'Relationship Manager hanya dapat mengajukan Shahib Membership.');
  }
  const a = anggotaAktif_(prof.id);
  if (a && a.jenis === jenis) throw galat_('VALIDATION', prof.nama + ' sudah aktif sebagai ' + JENIS_ANGGOTA[jenis] + '.');
  if (pengajuanMenunggu_(prof.id, jenis)) throw galat_('VALIDATION', 'Pengajuan untuk ' + prof.nama + ' sedang menunggu verifikasi.');
  const row = { id: seq_('PJN', 'PJN-', 5), profilId: prof.id, jenis: jenis, dataPemohon: '', buktiBayarId: '', status: 'MENUNGGU', verifikator: '',
    catatan: String(p.catatan || '').slice(0, 500), dibuat: stempel_(), diubah: Date.now(), sumber: sesi.peran === 'RM' ? 'RM' : 'KANTOR', oleh: sesi.username,
    nominal: 0, diverifikasiPada: '', kodeIti: '' };
  tambah_('Pengajuan', [row]);
  catat_(sesi, 'PENGAJUAN_BUAT', 'Profil', prof.id, prof.nama + ' diajukan sebagai ' + JENIS_ANGGOTA[jenis] + ' (' + row.id + ')');
  return { pengajuan: bersihkan_(row) };
}
/* calon profil yang sama dengan pemohon luar (NIK / HP) */
function calonGandaPemohon_(d) {
  const out = {}, nik = Bersama.normNik(d.nik), hp = Bersama.normHp(d.hp);
  if (nik) cariSemuaBaris_('Profil', 'nik', nik).forEach(function (r) { const x = bacaBaris_('Profil', r); if (x.arsip !== 'YA') out[x.id] = { id: x.id, nama: x.nama, alasan: 'NIK sama' }; });
  if (hp) cariSemuaBaris_('Profil', 'hp', hp).forEach(function (r) { const x = bacaBaris_('Profil', r); if (x.arsip !== 'YA') out[x.id] = out[x.id] ? Object.assign(out[x.id], { alasan: 'NIK & HP sama' }) : { id: x.id, nama: x.nama, alasan: 'HP sama' }; });
  return Object.keys(out).map(function (k) { return out[k]; });
}
function pengajuanCalon_(p) {
  const pj = ambil_('Pengajuan', wajib_(p.id, 'Pengajuan belum dipilih.'));
  if (!pj) throw galat_('NOT_FOUND', 'Pengajuan tidak ditemukan.');
  return { calon: pj.sumber === 'LUAR' && !pj.profilId ? calonGandaPemohon_(jsonAman_(pj.dataPemohon, {})) : [] };
}
function pengajuanSetujui_(p, sesi) {
  const pj = ambil_('Pengajuan', wajib_(p.id, 'Pengajuan belum dipilih.'));
  if (!pj) throw galat_('NOT_FOUND', 'Pengajuan tidak ditemukan.');
  if (pj.status !== 'MENUNGGU') throw galat_('VALIDATION', 'Pengajuan ini sudah ' + (pj.status === 'DISETUJUI' ? 'disetujui' : 'ditolak') + '.');
  const out = {};
  let profilId = pj.profilId;
  if (!profilId) {
    /* pendaftar luar: tautkan ke profil yang sudah ada atau buat profil baru */
    const d = jsonAman_(pj.dataPemohon, {});
    if (p.profilId) {
      const ada = ambil_('Profil', p.profilId);
      if (!ada || ada.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil yang dipilih tidak ditemukan.');
      profilId = ada.id;
      let ubah = false;
      if (!Bersama.hpValid(ada.hp) && Bersama.hpValid(d.hp)) { ada.hp = Bersama.normHp(d.hp); ubah = true; }
      if (!ada.email && d.email) { ada.email = String(d.email).trim().toLowerCase(); ubah = true; }
      const lab = String(ada.label || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
      if (lab.indexOf('AGEN') < 0) { lab.push('AGEN'); ada.label = lab.join(','); ubah = true; }
      if (ubah) { ada.diubah = Date.now(); ada.diubahOleh = sesi.username; ada.versi = Number(ada.versi || 0) + 1; hitungStatus_(ada, jumlahCekTerbuka_(ada.id)); perbarui_('Profil', ada); out.profil = bersihkan_(ada); }
    } else {
      if (!p.buatBaru) {
        const calon = calonGandaPemohon_(d);
        if (calon.length) throw galat_('GANDA', 'Ditemukan profil dengan NIK atau HP yang sama. Pilih profil tersebut atau buat profil baru.', { calon: JSON.stringify(calon) });
      }
      const baru = profilDariPemohon_(d, sesi);
      profilId = baru.id; out.profil = bersihkan_(baru);
    }
    pj.profilId = profilId;
  }
  const hasil = aktivasiInti_(profilId, pj.jenis, { rekeningBsi: p.rekeningBsi, catatan: 'Pengajuan ' + pj.id, pengajuanId: pj.id }, sesi);
  pj.status = 'DISETUJUI'; pj.verifikator = sesi.username; pj.diverifikasiPada = stempel_(); pj.kodeIti = Bersama.kodeAnggota(hasil.anggota); pj.diubah = Date.now();
  if (p.catatan) pj.catatan = String(p.catatan).slice(0, 500);
  perbarui_('Pengajuan', pj);
  catat_(sesi, 'PENGAJUAN_SETUJUI', 'Profil', profilId, pj.id + ' disetujui (' + pj.kodeIti + ')');
  out.pengajuan = bersihkan_(pj); out.anggota = hasil.anggota; out.poin = hasil.poin;
  return out;
}
function pengajuanTolak_(p, sesi) {
  const pj = ambil_('Pengajuan', wajib_(p.id, 'Pengajuan belum dipilih.'));
  if (!pj) throw galat_('NOT_FOUND', 'Pengajuan tidak ditemukan.');
  if (pj.status !== 'MENUNGGU') throw galat_('VALIDATION', 'Pengajuan ini sudah diproses.');
  const alasan = String(p.catatan || '').trim();
  if (alasan.length < 5) throw galat_('VALIDATION', 'Tuliskan alasan penolakan (minimal 5 huruf).', { catatan: 'Alasan wajib diisi.' });
  pj.status = 'DITOLAK'; pj.verifikator = sesi.username; pj.diverifikasiPada = stempel_(); pj.catatan = alasan.slice(0, 500); pj.diubah = Date.now();
  perbarui_('Pengajuan', pj);
  catat_(sesi, 'PENGAJUAN_TOLAK', 'Pengajuan', pj.id, pj.id + ' ditolak: ' + alasan.slice(0, 120));
  return { pengajuan: bersihkan_(pj) };
}
/* profil baru dari formulir pendaftar luar (dipanggil di dalam kunci) */
function profilDariPemohon_(d, sesi, o) {
  o = o || { label: 'AGEN', catatan: 'Dari formulir Travelpreneur' };
  const now = Date.now();
  const baru = { id: seq_('JMH', 'JMH-', 4), nama: String(d.nama || '').trim().toUpperCase(), jk: Bersama.normJk(d.jk), nik: Bersama.normNik(d.nik),
    tempatLahir: String(d.tempatLahir || '').trim().toUpperCase(), tglLahir: Bersama.parseTanggal(d.tglLahir) || '', alamat: String(d.alamat || '').trim(),
    kabupaten: String(d.kabupaten || '').trim().toUpperCase(), hp: Bersama.normHp(d.hp), email: String(d.email || '').trim().toLowerCase(),
    kewarganegaraan: 'Indonesia', label: o.label, catatan: o.catatan, arsip: '', dibuat: stempel_(), dibuatOleh: sesi.username,
    diubah: now, diubahOleh: sesi.username, versi: 1, berkasAda: '', berkasTanda: '' };
  cekGanda_(baru, '');
  hitungStatus_(baru, 0);
  tambah_('Profil', [baru]);
  catat_(sesi, 'PROFIL_BARU', 'Profil', baru.id, baru.nama + ' (' + o.catatan.charAt(0).toLowerCase() + o.catatan.slice(1) + ')');
  return baru;
}

/* ---------------- akun Portal Anggota (dikelola Operational) ---------------- */
function bolehPortal_(p) {
  if (anggotaAktif_(p.id)) return true;
  return String(p.label || '').split(',').map(function (x) { return x.trim(); }).indexOf('AGEN') > -1;
}
function portalAkunBuat_(p, sesi) {
  const prof = ambil_('Profil', wajib_(p.profilId, 'Profil belum dipilih.'));
  if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (!bolehPortal_(prof)) throw galat_('VALIDATION', 'Akun portal hanya untuk Shahib Membership, Travelpreneur, atau agen yang belum aktivasi.');
  const hp = Bersama.normHp(prof.hp);
  if (!Bersama.hpValid(hp)) throw galat_('VALIDATION', 'Lengkapi nomor HP ' + prof.nama + ' terlebih dahulu. Nomor HP dipakai untuk masuk portal.');
  const lain = cariSemuaBaris_('AkunPortal', 'hp', hp).map(function (r) { return bacaBaris_('AkunPortal', r); }).filter(function (x) { return x.profilId !== prof.id; });
  if (lain.length) throw galat_('VALIDATION', 'Nomor HP ini sudah dipakai akun portal ' + ((ambil_('Profil', lain[0].profilId) || {}).nama || lain[0].profilId) + '.');
  const sandi = sandiAcak_(8), salt = Utilities.getUuid(), now = Date.now();
  let akun = ambil_('AkunPortal', prof.id);
  if (akun) {
    if (!p.reset) throw galat_('VALIDATION', 'Akun portal sudah ada. Gunakan Reset password.');
    akun.hp = hp; akun.salt = salt; akun.hash = hashPass_(sandi, salt); akun.wajibGanti = 'YA'; akun.aktif = 'YA'; akun.diubah = now;
    perbarui_('AkunPortal', akun);
    revokeAll_('agt:' + prof.id);
    catat_(sesi, 'PORTAL_RESET', 'Profil', prof.id, 'Password portal ' + prof.nama + ' direset');
  } else {
    akun = { profilId: prof.id, hp: hp, hash: hashPass_(sandi, salt), salt: salt, aktif: 'YA', wajibGanti: 'YA', terakhirMasuk: '', dibuat: stempel_(), oleh: sesi.username, diubah: now };
    tambah_('AkunPortal', [akun]);
    catat_(sesi, 'PORTAL_BUAT', 'Profil', prof.id, 'Akun portal dibuat untuk ' + prof.nama);
  }
  const x = bersihkan_(akun); delete x.hash; delete x.salt;
  return { akunPortal: x, sandiSementara: sandi, hp: hp };
}
function portalAkunStatus_(p, sesi) {
  const akun = ambil_('AkunPortal', wajib_(p.profilId, 'Profil belum dipilih.'));
  if (!akun) throw galat_('NOT_FOUND', 'Akun portal belum dibuat.');
  akun.aktif = p.aktif ? 'YA' : 'TIDAK'; akun.diubah = Date.now();
  perbarui_('AkunPortal', akun);
  if (!p.aktif) revokeAll_('agt:' + akun.profilId);
  catat_(sesi, p.aktif ? 'PORTAL_AKTIF' : 'PORTAL_NONAKTIF', 'Profil', akun.profilId, 'Akun portal ' + (p.aktif ? 'diaktifkan' : 'dinonaktifkan'));
  const x = bersihkan_(akun); delete x.hash; delete x.salt;
  return { akunPortal: x };
}

/* ---------------- lihat bukti (bayar, setoran, foto absen) ---------------- */
function buktiAmbil_(p, sesi) {
  const peta = { PENGAJUAN: ['Pengajuan', 'buktiBayarId'], SETORAN: ['Setoran', 'buktiId'], KEHADIRAN: ['Kehadiran', 'fotoId'], TUGAS: ['TugasKirim', 'fotoId'], KLAIM: ['Klaim', 'buktiId'] };
  const x = peta[p.sumber]; if (!x) throw galat_('VALIDATION', 'Sumber bukti tidak dikenal.');
  if (sesi.peran === 'RM') throw galat_('FORBIDDEN', 'Peran Anda tidak memiliki akses untuk melihat bukti ini.');
  const row = ambil_(x[0], wajib_(p.id, 'ID kosong.'));
  if (!row || !row[x[1]]) throw galat_('NOT_FOUND', 'Bukti tidak ditemukan.');
  const f = DriveApp.getFileById(row[x[1]]);
  let blob = f.getBlob(), mime = blob.getContentType() || 'application/octet-stream';
  return { id: row.id, nama: f.getName(), mime: mime, data: Utilities.base64Encode(blob.getBytes()) };
}

/* ===== 20_Layanan.gs ===== */
/* =====================================================================
 * 20_Layanan.gs — Rilis 4: setoran tabungan & DP (bukan akuntansi),
 * follow up Relationship Manager.
 * ===================================================================== */
const JENIS_SETORAN = { TABUNGAN: 'Tabungan umrah', DP: 'DP' };
const STATUS_FU = { DIHUBUNGI: 'Sudah dihubungi', BERSEDIA: 'Bersedia', MENOLAK: 'Menolak / menunda' };
const CARA_FU = ['WhatsApp', 'Telepon', 'Kunjungan', 'Majelis', 'Lainnya'];

/* label TABURAH / DP otomatis saat setoran pertama tercatat (tidak pernah dihapus otomatis) */
function tambahLabel_(prof, label, sesi) {
  const lab = String(prof.label || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
  if (lab.indexOf(label) > -1) return false;
  lab.push(label); prof.label = lab.join(','); prof.diubah = Date.now(); prof.diubahOleh = sesi ? sesi.username : 'sistem';
  prof.versi = Number(prof.versi || 0) + 1;
  perbarui_('Profil', prof);
  return true;
}
function validasiSetoran_(d) {
  const f = {};
  if (!JENIS_SETORAN[d.jenis]) f.jenis = 'Pilih jenis setoran.';
  const tgl = Bersama.parseTanggal(d.tanggal);
  if (!tgl) f.tanggal = 'Tanggal tidak sah.';
  else if (tgl > Utilities.formatDate(new Date(Date.now() + 86400000), TZ, 'yyyy-MM-dd')) f.tanggal = 'Tanggal tidak boleh di masa depan.';
  const n = Math.round(Number(String(d.nominal).replace(/[^\d]/g, '')));
  if (!(n >= 1000 && n <= 2000000000)) f.nominal = 'Nominal minimal Rp1.000.';
  return { f: f, tanggal: tgl, nominal: n };
}

/* simpan setoran baru / ubah; bukti opsional (diunggah di luar kunci) */
function setoranSimpan_(p, sesi) {
  const d = p.data || {};
  const v = validasiSetoran_(d);
  if (Object.keys(v.f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', v.f);
  let buktiId = '';
  const prof0 = ambil_('Profil', wajib_(d.profilId, 'Jamaah belum dipilih.'));
  if (!prof0 || prof0.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  if (p.bukti && p.bukti.data) buktiId = simpanBukti_('SETORAN', p.bukti.data, p.bukti.mime, prof0.id + ' ' + prof0.nama + ' ' + v.tanggal + ' ' + d.jenis);
  return denganKunci_(function () {
    const prof = ambil_('Profil', prof0.id), now = Date.now(), out = {};
    let row;
    if (d.id) {
      row = ambil_('Setoran', d.id);
      if (!row) throw galat_('NOT_FOUND', 'Setoran tidak ditemukan.');
      if (row.status === 'BATAL') throw galat_('VALIDATION', 'Setoran yang dibatalkan tidak bisa diubah.');
      const lama = { jenis: row.jenis, tanggal: row.tanggal, nominal: row.nominal, keterangan: row.keterangan };
      row.jenis = d.jenis; row.tanggal = v.tanggal; row.nominal = v.nominal; row.keterangan = String(d.keterangan || '').slice(0, 200);
      if (buktiId) row.buktiId = buktiId;
      row.diubah = now;
      perbarui_('Setoran', row);
      catat_(sesi, 'SETORAN_UBAH', 'Profil', prof.id, prof.nama + ' · ' + JENIS_SETORAN[row.jenis] + ' Rp' + row.nominal.toLocaleString('id-ID'), { lama: lama, baru: { jenis: row.jenis, tanggal: row.tanggal, nominal: row.nominal, keterangan: row.keterangan } });
    } else {
      row = { id: uid_('STR-'), profilId: prof.id, jenis: d.jenis, tanggal: v.tanggal, nominal: v.nominal, buktiId: buktiId, status: 'SAH', dibuat: stempel_(),
        oleh: sesi.username, diubah: now, keterangan: String(d.keterangan || '').slice(0, 200), imporId: '', alasanBatal: '' };
      tambah_('Setoran', [row]);
      catat_(sesi, 'SETORAN_CATAT', 'Profil', prof.id, prof.nama + ' · ' + JENIS_SETORAN[row.jenis] + ' Rp' + row.nominal.toLocaleString('id-ID') + ' (' + row.tanggal + ')');
    }
    if (tambahLabel_(prof, row.jenis === 'TABUNGAN' ? 'TABURAH' : 'DP', sesi)) out.profil = bersihkan_(prof);
    out.setoran = bersihkan_(row);
    out.poin = poinTurunan_([prof.id]);
    return out;
  });
}
function setoranBatal_(p, sesi) {
  const row = ambil_('Setoran', wajib_(p.id, 'Setoran belum dipilih.'));
  if (!row) throw galat_('NOT_FOUND', 'Setoran tidak ditemukan.');
  if (row.status === 'BATAL') throw galat_('VALIDATION', 'Setoran ini sudah dibatalkan.');
  const alasan = String(p.alasan || '').trim();
  if (alasan.length < 3) throw galat_('VALIDATION', 'Tuliskan alasan pembatalan.', { alasan: 'Alasan wajib diisi.' });
  row.status = 'BATAL'; row.alasanBatal = alasan.slice(0, 200); row.diubah = Date.now();
  perbarui_('Setoran', row);
  const prof = ambil_('Profil', row.profilId) || {};
  catat_(sesi, 'SETORAN_BATAL', 'Profil', row.profilId, (prof.nama || row.profilId) + ' · Rp' + Number(row.nominal).toLocaleString('id-ID') + ' dibatalkan: ' + alasan.slice(0, 80));
  return { setoran: bersihkan_(row), poin: poinTurunan_([row.profilId]) };
}
/* impor setoran: baris sudah dicocokkan ke profil di perangkat (maks. 400 baris per kiriman) */
function setoranImpor_(p, sesi) {
  const baris = (p.baris || []).slice(0, 400), imporId = String(p.imporId || uid_('IMS-')).slice(0, 20), now = Date.now();
  if (!baris.length) throw galat_('VALIDATION', 'Tidak ada baris untuk diimpor.');
  const adaKunci = {};
  bacaKolom_('Setoran', ['profilId', 'jenis', 'tanggal', 'nominal', 'status']).forEach(function (s) { if (s.status === 'SAH') adaKunci[[s.profilId, s.jenis, s.tanggal, Number(s.nominal)].join('|')] = 1; });
  const baru = [], galat = [], profilBaru = {}, labelPerlu = {};
  baris.forEach(function (d, i) {
    const v = validasiSetoran_(d);
    if (Object.keys(v.f).length) { galat.push({ i: d.i != null ? d.i : i, pesan: Object.keys(v.f).map(function (k) { return v.f[k]; }).join(' ') }); return; }
    if (!d.profilId || !cariBaris_('Profil', 'id', d.profilId)) { galat.push({ i: d.i != null ? d.i : i, pesan: 'Profil tidak ditemukan.' }); return; }
    const k = [d.profilId, d.jenis, v.tanggal, v.nominal].join('|');
    if (adaKunci[k]) { galat.push({ i: d.i != null ? d.i : i, pesan: 'Sudah tercatat (tanggal & nominal sama).', lewati: true }); return; }
    adaKunci[k] = 1;
    baru.push({ id: uid_('STR-'), profilId: d.profilId, jenis: d.jenis, tanggal: v.tanggal, nominal: v.nominal, buktiId: '', status: 'SAH', dibuat: stempel_(),
      oleh: sesi.username, diubah: now, keterangan: String(d.keterangan || '').slice(0, 200), imporId: imporId, alasanBatal: '' });
    profilBaru[d.profilId] = 1; labelPerlu[d.profilId + '|' + (d.jenis === 'TABUNGAN' ? 'TABURAH' : 'DP')] = 1;
  });
  if (baru.length) tambah_('Setoran', baru);
  const profilUbah = [];
  Object.keys(labelPerlu).forEach(function (k) {
    const x = k.split('|'), prof = ambil_('Profil', x[0]);
    if (prof && tambahLabel_(prof, x[1], sesi)) profilUbah.push(bersihkan_(prof));
  });
  if (baru.length) catat_(sesi, 'SETORAN_IMPOR', 'Setoran', imporId, baru.length + ' setoran diimpor');
  return { setoran: baru.map(bersihkan_), profil: profilUbah, galat: galat, poin: poinTurunan_(Object.keys(profilBaru)) };
}

/* ---------------- Follow up Relationship Manager ---------------- */
function followupCatat_(p, sesi) {
  const prospekId = String(p.prospekId || '');
  let prof = null, prospek = null;
  if (prospekId) {
    prospek = ambil_('Prospek', prospekId);
    if (!prospek || prospek.arsip === 'YA') throw galat_('NOT_FOUND', 'Prospek tidak ditemukan.');
  } else {
    prof = ambil_('Profil', wajib_(p.profilId, 'Jamaah belum dipilih.'));
    if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
    if (sesi.peran === 'RM' && !bolehLihatProfil_(sesi, prof, riwayatProfil_(prof.id))) throw galat_('FORBIDDEN', 'Relationship Manager hanya dapat mem-follow up Alumni dan Taklim.');
  }
  const f = {}, tgl = Bersama.parseTanggal(p.tanggal) || hariIniServer_();
  if (!STATUS_FU[p.status]) f.status = 'Pilih hasil follow up.';
  if (CARA_FU.indexOf(p.cara) < 0) f.cara = 'Pilih cara menghubungi.';
  if (p.status === 'MENOLAK' && String(p.alasan || '').trim().length < 3) f.alasan = 'Tuliskan alasan menolak atau menunda.';
  const jadwal = p.jadwalBerikutnya ? Bersama.parseTanggal(p.jadwalBerikutnya) : '';
  if (p.jadwalBerikutnya && !jadwal) f.jadwalBerikutnya = 'Tanggal tidak sah.';
  else if (jadwal && jadwal < tgl) f.jadwalBerikutnya = 'Jadwal berikutnya harus sesudah tanggal follow up.';
  if (tgl > hariIniServer_()) f.tanggal = 'Tanggal follow up tidak boleh di masa depan.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  const row = { id: uid_('FU-'), profilId: prof ? prof.id : '', tanggal: tgl, cara: p.cara, status: p.status, alasan: String(p.alasan || '').slice(0, 200),
    catatan: String(p.catatan || '').slice(0, 500), jadwalBerikutnya: jadwal, oleh: sesi.username, diubah: Date.now(), dibuat: stempel_(), prospekId: prospekId };
  tambah_('FollowUp', [row]);
  const out = { followup: bersihkan_(row) };
  if (prospek) {
    prospek.status = row.status; prospek.oleh = sesi.username; prospek.diubah = Date.now();
    perbarui_('Prospek', prospek);
    out.prospek = bersihkan_(prospek);
  }
  catat_(sesi, 'FOLLOWUP', prospek ? 'Prospek' : 'Profil', prospek ? prospek.id : prof.id,
    (prospek ? prospek.nama : prof.nama) + ' · ' + STATUS_FU[row.status] + ' (' + row.cara + ')');
  return out;
}

/* hapus satu catatan follow up (Operational, untuk membetulkan salah input) */
function followupHapus_(p, sesi) {
  const row = ambil_('FollowUp', wajib_(p.id, 'Catatan follow up belum dipilih.'));
  if (!row) throw galat_('NOT_FOUND', 'Catatan follow up tidak ditemukan.');
  hapusBanyak_('FollowUp', 'id', [row.id]);
  const nama = row.profilId ? (ambil_('Profil', row.profilId) || {}).nama || row.profilId : (ambil_('Prospek', row.prospekId) || {}).nama || row.prospekId;
  catat_(sesi, 'FOLLOWUP_HAPUS', 'Profil', row.profilId || row.prospekId, (nama || '') + ' · catatan ' + row.tanggal + ' dihapus', { lama: bersihkan_(row) });
  return { id: row.id };
}

/* ---------------- Kinerja Tim (Direktur & Operational): RM dan Operational per periode ---------------- */
const AKSI_KINERJA_OP = {
  dataDiubah: ['PROFIL_UBAH', 'PROFIL_HP', 'PROFIL_GABUNG', 'KELUARGA_TAUT', 'KELUARGA_LEPAS', 'PESERTA_TAMBAH', 'PESERTA_UBAH', 'PESERTA_HAPUS', 'GRUP_BARU', 'GRUP_UBAH', 'KONTAK_TERAPKAN'],
  berkas: ['BERKAS_UNGGAH', 'BERKAS_TANDA'],
  verifikasi: ['PENGAJUAN_SETUJUI', 'PENGAJUAN_TOLAK'],
  aktivasi: ['ANGGOTA_AKTIF', 'ANGGOTA_AKTIF_KEMBALI'],
  cekSelesai: ['CEK_SELESAI']
};
function kinerjaTim_(p) {
  const dari = String(p.dari || ''), sampai = String(p.sampai || ''), polaTgl = /^\d{4}-\d{2}-\d{2}$/;
  if (!polaTgl.test(dari) || !polaTgl.test(sampai)) throw galat_('VALIDATION', 'Pilih tanggal awal dan akhir periode.');
  if (dari > sampai) throw galat_('VALIDATION', 'Tanggal awal harus sebelum tanggal akhir.');
  if (Bersama.selisihHari(dari, sampai) > 366) throw galat_('VALIDATION', 'Periode maksimal satu tahun.');
  const rev = ['FollowUp', 'Anggota', 'Pengajuan', 'Setoran', 'Pengguna', 'Pengaturan'].map(function (t) { return prop_('REVT_' + t, 0); }).join('|') + '|' + jumlahBaris_('Log');
  const kc = 'kinerja_' + dari + '_' + sampai + '_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, rev)).slice(0, 12);
  const tersimpan = CacheX.get(kc); if (tersimpan) return tersimpan;

  const dalam = function (t) { const d = String(t || '').slice(0, 10); return d >= dari && d <= sampai; };
  const pengguna = bacaSemua_('Pengguna'), fu = bacaSemua_('FollowUp'), agt = bacaSemua_('Anggota'), pj = bacaSemua_('Pengajuan'), str = bacaSemua_('Setoran');
  const aturan = jsonAman_(pengaturan_('followup'), {}) || {}, tBawaan = aturan.target || {}, tPer = aturan.perUser || {};
  /* target hanya bila periode tepat satu bulan penuh atau beberapa bulan penuh */
  const akhirBulan = function (ym) { const d = new Date(Number(ym.slice(0, 4)), Number(ym.slice(5, 7)), 0); return ym + '-' + ('0' + d.getDate()).slice(-2); };
  let nBulan = 0;
  if (dari.slice(8) === '01' && sampai === akhirBulan(sampai.slice(0, 7))) nBulan = (Number(sampai.slice(0, 4)) - Number(dari.slice(0, 4))) * 12 + Number(sampai.slice(5, 7)) - Number(dari.slice(5, 7)) + 1;

  /* ---- Relationship Manager ---- */
  /* satu orang dihitung sekali; prospek belum punya profilId sehingga dibedakan dengan awalan P */
  const kunciFu = function (f) { return f.prospekId ? 'P' + f.prospekId : f.profilId; };
  const pernah = {}; /* username → {profilId: tanggal follow up pertama} */
  fu.forEach(function (f) { if (!f.profilId || String(f.tanggal) > sampai) return; const m = pernah[f.oleh] || (pernah[f.oleh] = {}); if (!m[f.profilId] || f.tanggal < m[f.profilId]) m[f.profilId] = f.tanggal; });
  const rm = pengguna.filter(function (u) { return u.peran === 'RM'; }).map(function (u) {
    const o = { username: u.username, nama: u.nama, aktifAkun: u.aktif === 'YA', terakhirMasuk: u.terakhirMasuk || '', interaksi: 0, dihubungi: 0, bersedia: 0, menolak: 0, diajukan: 0, aktif: 0, target: null };
    const dh = {}, bs = {}, mn = {};
    fu.forEach(function (f) { const kk = kunciFu(f); if (!kk || f.oleh !== u.username || !dalam(f.tanggal)) return; o.interaksi++; dh[kk] = 1; if (f.status === 'BERSEDIA') bs[kk] = 1; if (f.status === 'MENOLAK') mn[kk] = 1; });
    o.dihubungi = Object.keys(dh).length; o.bersedia = Object.keys(bs).length; o.menolak = Object.keys(mn).length;
    o.diajukan = pj.filter(function (x) { return x.oleh === u.username && dalam(x.dibuat); }).length;
    const m = pernah[u.username] || {};
    o.aktif = agt.filter(function (a) { return a.status === 'AKTIF' && dalam(a.tanggalAktif) && m[a.profilId] && m[a.profilId] <= a.tanggalAktif; }).length;
    if (nBulan) { const x = tPer[u.username] || {}; o.target = { dihubungi: (Number(x.dihubungi || tBawaan.dihubungi) || 0) * nBulan, aktif: (Number(x.aktif || tBawaan.aktif) || 0) * nBulan }; }
    o.konversi = o.dihubungi ? Math.round(o.aktif / o.dihubungi * 100) : 0;
    return o;
  }).sort(function (a, b) { return b.aktif - a.aktif || b.dihubungi - a.dihubungi || (a.nama < b.nama ? -1 : 1); });

  /* tren 6 bulan sampai bulan akhir periode */
  const bulan = []; let th = Number(sampai.slice(0, 4)), bl = Number(sampai.slice(5, 7));
  for (let i = 0; i < 6; i++) { bulan.unshift(th + '-' + ('0' + bl).slice(-2)); bl--; if (!bl) { bl = 12; th--; } }
  rm.forEach(function (o) {
    const m = pernah[o.username] || {};
    o.tren = bulan.map(function (ym) {
      const dh = {}; fu.forEach(function (f) { const kk = kunciFu(f); if (kk && f.oleh === o.username && String(f.tanggal).slice(0, 7) === ym) dh[kk] = 1; });
      return { dihubungi: Object.keys(dh).length, aktif: agt.filter(function (a) { return a.status === 'AKTIF' && String(a.tanggalAktif).slice(0, 7) === ym && m[a.profilId] && m[a.profilId] <= a.tanggalAktif; }).length };
    });
  });
  /* tren gabungan hanya dari follow up para RM, agar sama dengan tabel & ringkasan di atasnya */
  const namaRm = rm.map(function (o) { return o.username; });
  const tren = bulan.map(function (ym) {
    const dh = {}; fu.forEach(function (f) { const kk = kunciFu(f); if (kk && String(f.tanggal).slice(0, 7) === ym && namaRm.indexOf(f.oleh) > -1) dh[f.oleh + '|' + kk] = 1; });
    const ak = agt.filter(function (a) { return a.status === 'AKTIF' && String(a.tanggalAktif).slice(0, 7) === ym && namaRm.some(function (u) { const t = (pernah[u] || {})[a.profilId]; return t && t <= a.tanggalAktif; }); }).length;
    return { bulan: ym, dihubungi: Object.keys(dh).length, aktif: ak };
  });

  /* ---- Operational: dari Log Aktivitas (dibaca dari bawah sampai sebelum periode) ---- */
  const op = {}; pengguna.filter(function (u) { return u.peran === 'OPERATIONAL'; }).forEach(function (u) {
    op[u.username] = { username: u.username, nama: u.nama, aktifAkun: u.aktif === 'YA', terakhirMasuk: u.terakhirMasuk || '', jamaahBaru: 0, dataDiubah: 0, berkas: 0, verifikasi: 0, rataVerifikasiJam: null, setoran: 0, setoranNominal: 0, cekSelesai: 0, aktivasi: 0, absensi: 0, aktivitas: 0, followup: 0, followupInteraksi: 0 };
  });
  /* follow up oleh Operational: tugas tambahan, dihitung tanpa target */
  const fuOp = {};
  fu.forEach(function (f) { const kk = kunciFu(f), o = op[f.oleh]; if (!kk || !o || !dalam(f.tanggal)) return; o.followupInteraksi++; (fuOp[f.oleh] = fuOp[f.oleh] || {})[kk] = 1; });
  Object.keys(fuOp).forEach(function (u) { op[u].followup = Object.keys(fuOp[u]).length; });
  const peta = {}; Object.keys(AKSI_KINERJA_OP).forEach(function (k) { AKSI_KINERJA_OP[k].forEach(function (a) { peta[a] = k; }); });
  const n = jumlahBaris_('Log');
  if (n) {
    const h = hdr_('Log'), sh = sh_('Log'), iW = h.idx.waktu, iU = h.idx.user, iA = h.idx.aksi, iR = h.idx.ringkasan;
    let akhir = n + 1, selesai = false;
    while (akhir >= 2 && !selesai) {
      const awal = Math.max(2, akhir - 1999), v = sh.getRange(awal, 1, akhir - awal + 1, h.list.length).getValues();
      for (let i = v.length - 1; i >= 0; i--) {
        const w = nilaiSel_(v[i][iW]).slice(0, 10);
        if (w && w < dari) { selesai = true; break; }
        if (w > sampai) continue;
        const o = op[String(v[i][iU])]; if (!o) continue;
        const a = String(v[i][iA]);
        if (a === 'MASUK' || a === 'KELUAR' || a === 'MASUK_DARURAT') continue;
        o.aktivitas++;
        if (a === 'PROFIL_BARU') o.jamaahBaru++;
        else if (a === 'IMPOR') { const m = /(\d+) baru/.exec(String(v[i][iR])); if (m) o.jamaahBaru += Number(m[1]); }
        else if (a.indexOf('HADIR_') === 0) o.absensi++;
        else if (peta[a]) o[peta[a]]++;
      }
      akhir = awal - 1;
    }
  }
  pj.forEach(function (x) {
    const o = op[x.verifikator]; if (!o || !x.diverifikasiPada || !dalam(x.diverifikasiPada) || !x.dibuat) return;
    const jam = (new Date(String(x.diverifikasiPada).replace(' ', 'T')) - new Date(String(x.dibuat).replace(' ', 'T'))) / 3600000;
    if (!isFinite(jam) || jam < 0) return;
    o._jam = (o._jam || 0) + jam; o._nj = (o._nj || 0) + 1;
  });
  str.forEach(function (s) { const o = op[s.oleh]; if (!o || s.status !== 'SAH' || !dalam(s.dibuat)) return; o.setoran++; o.setoranNominal += Number(s.nominal) || 0; });
  const daftarOp = Object.keys(op).map(function (k) {
    const o = op[k]; if (o._nj) o.rataVerifikasiJam = Math.round(o._jam / o._nj * 10) / 10; delete o._jam; delete o._nj; return o;
  }).sort(function (a, b) { return b.aktivitas - a.aktivitas || (a.nama < b.nama ? -1 : 1); });

  const hasil = { dari: dari, sampai: sampai, nBulan: nBulan, rm: rm, op: daftarOp, tren: tren, dibuat: stempel_() };
  CacheX.put(kc, hasil, 600);
  return hasil;
}

/* ===== 21_Majelis.gs ===== */
/* =====================================================================
 * 21_Majelis.gs — Rilis 5: agenda Majelis Taklim Arrahmah & kehadiran.
 * Cara absen: MANDIRI (halaman absensi: HP + lokasi + foto), MANUAL (cari nama),
 * KARTU / NFC (petugas memindai QR atau menempelkan ID Card), TAMU (tamu baru).
 * Asal catatan (kolom sumber): MANDIRI, KANTOR (App Kantor), RESEPSIONIS (26_Resepsi.gs).
 * ===================================================================== */
const JENIS_AGENDA = { RUTIN: 'Rutin', INSIDENTAL: 'Insidental', EVENT: 'Event' };
const POLA_ULANG = { PEKAN: 'Setiap pekan', DUA_PEKAN: 'Setiap dua pekan', BULAN: 'Setiap bulan' };

function aturanMajelis_() { const o = jsonAman_(pengaturan_('majelis'), {}) || {}; o.radius = Number(o.radius) || 100; o.lokasi = Array.isArray(o.lokasi) ? o.lokasi : []; return o; }
function jamSah_(v) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(v || '')); }
function koordinat_(v, min, maks) { if (v === '' || v === null || v === undefined) return ''; const n = Number(v); return isFinite(n) && n >= min && n <= maks ? String(Math.round(n * 1e6) / 1e6) : null; }
/* jarak dua titik (meter, rumus haversine) */
function jarakMeter_(a1, o1, a2, o2) {
  const R = 6371000, r = Math.PI / 180, da = (a2 - a1) * r, dob = (o2 - o1) * r;
  const h = Math.sin(da / 2) * Math.sin(da / 2) + Math.cos(a1 * r) * Math.cos(a2 * r) * Math.sin(dob / 2) * Math.sin(dob / 2);
  return Math.round(2 * R * Math.asin(Math.min(1, Math.sqrt(h))));
}
function waktuServer_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
/* status jam absen agenda: BELUM / BUKA / TUTUP */
function jendelaAbsen_(ag) {
  const now = waktuServer_(), buka = ag.tanggal + ' ' + (ag.jamBuka || '00:00'), tutup = ag.tanggal + ' ' + (ag.jamTutup || '23:59');
  return now < buka ? 'BELUM' : now > tutup ? 'TUTUP' : 'BUKA';
}

/* ---------------- agenda (Operational) ---------------- */
function agendaSimpan_(p, sesi) {
  const d = p.data || {}, f = {}, aturan = aturanMajelis_();
  if (!JENIS_AGENDA[d.jenis]) f.jenis = 'Pilih jenis agenda.';
  if (String(d.nama || '').trim().length < 3) f.nama = 'Nama agenda minimal 3 huruf.';
  const tgl = Bersama.parseTanggal(d.tanggal); if (!tgl) f.tanggal = 'Tanggal tidak sah.';
  if (!jamSah_(d.jamMulai)) f.jamMulai = 'Format jam HH:MM.';
  if (!jamSah_(d.jamBuka)) f.jamBuka = 'Format jam HH:MM.';
  if (!jamSah_(d.jamTutup)) f.jamTutup = 'Format jam HH:MM.';
  else if (jamSah_(d.jamBuka) && d.jamTutup <= d.jamBuka) f.jamTutup = 'Jam tutup absen harus sesudah jam buka.';
  const lat = koordinat_(d.lat, -90, 90), lng = koordinat_(d.lng, -180, 180);
  if (lat === null || lng === null || (lat === '') !== (lng === '')) f.lat = 'Isi titik lokasi yang sah (lintang & bujur) atau kosongkan keduanya.';
  const radius = d.radius === '' || d.radius == null ? aturan.radius : Math.round(Number(d.radius));
  if (!(radius >= 20 && radius <= 5000)) f.radius = 'Radius 20 sampai 5.000 meter.';
  /* berulang: satu baris per tanggal, dihubungkan kolom seri */
  let tanggal = [tgl];
  if (!d.id && d.ulang) {
    const sampai = Bersama.parseTanggal(d.ulangSampai);
    if (!POLA_ULANG[d.ulang]) f.ulang = 'Pilih pola pengulangan.';
    else if (!sampai || (tgl && sampai <= tgl)) f.ulangSampai = 'Isi tanggal akhir sesudah tanggal agenda.';
    else if (tgl && Bersama.selisihHari(tgl, sampai) > 366) f.ulangSampai = 'Maksimal satu tahun.';
    else if (tgl) tanggal = Bersama.tanggalBerulang(tgl, d.ulang, sampai, 60);
  }
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  const now = Date.now();
  const isi = { jenis: d.jenis, nama: String(d.nama).trim().slice(0, 120), lokasi: String(d.lokasi || '').trim().slice(0, 120),
    lat: lat, lng: lng, radius: radius, jamBuka: d.jamBuka, jamTutup: d.jamTutup, catatan: String(d.catatan || '').slice(0, 300), diubah: now };
  if (d.id) {
    const row = ambil_('Agenda', d.id);
    if (!row) throw galat_('NOT_FOUND', 'Agenda tidak ditemukan.');
    const awal = row.tanggal, lain = p.berikutnya && row.seri ? ambilBanyak_('Agenda', 'seri', row.seri).filter(function (x) { return x.id !== row.id && x.tanggal > awal && x.status !== 'BATAL'; }) : [];
    Object.assign(row, isi, { tanggal: tgl, waktu: tgl + ' ' + d.jamMulai });
    lain.forEach(function (x) { Object.assign(x, isi, { waktu: x.tanggal + ' ' + d.jamMulai }); });          /* tanggal tiap agenda tetap */
    perbaruiBanyak_('Agenda', [row].concat(lain));
    catat_(sesi, 'AGENDA_UBAH', 'Agenda', row.id, row.nama + ' · ' + row.tanggal + (lain.length ? ' dan ' + lain.length + ' agenda berikutnya' : ''));
    return { agenda: bersihkan_(row), lain: lain.map(bersihkan_) };
  }
  const seri = tanggal.length > 1 ? uid_('SR-') : '';
  const rows = tanggal.map(function (x) { return Object.assign({ id: seq_('AGD', 'AGD-', 4), kunci: acak_(10, 'abcdefghjkmnpqrstuvwxyz23456789'), status: 'AKTIF', dibuat: stempel_(), oleh: sesi.username,
    tanggal: x, waktu: x + ' ' + d.jamMulai, seri: seri }, isi); });
  tambah_('Agenda', rows);
  catat_(sesi, 'AGENDA_BARU', 'Agenda', rows[0].id, rows[0].nama + ' · ' + rows[0].tanggal + (seri ? ' (' + rows.length + ' tanggal, ' + POLA_ULANG[d.ulang].toLowerCase() + ')' : ''));
  return { agenda: bersihkan_(rows[0]), lain: rows.slice(1).map(bersihkan_) };
}
function agendaStatus_(p, sesi) {
  const row = ambil_('Agenda', wajib_(p.id, 'Agenda belum dipilih.'));
  if (!row) throw galat_('NOT_FOUND', 'Agenda tidak ditemukan.');
  row.status = p.batal ? 'BATAL' : 'AKTIF'; row.diubah = Date.now();
  if (p.berikutnya && row.seri && !p.kunciBaru) {
    const lain = ambilBanyak_('Agenda', 'seri', row.seri).filter(function (x) { return x.tanggal >= row.tanggal; });
    lain.forEach(function (x) { x.status = row.status; x.diubah = row.diubah; });
    perbaruiBanyak_('Agenda', lain);
    catat_(sesi, p.batal ? 'AGENDA_BATAL' : 'AGENDA_AKTIF', 'Agenda', row.id, row.nama + ' · ' + lain.length + ' agenda');
    return { agenda: bersihkan_(row), lain: lain.map(bersihkan_) };
  }
  if (p.kunciBaru) row.kunci = acak_(10, 'abcdefghjkmnpqrstuvwxyz23456789');
  perbarui_('Agenda', row);
  catat_(sesi, p.kunciBaru ? 'AGENDA_QR_BARU' : p.batal ? 'AGENDA_BATAL' : 'AGENDA_AKTIF', 'Agenda', row.id, row.nama);
  return { agenda: bersihkan_(row) };
}

/* ---------------- kehadiran oleh petugas (manual / pindai kartu) ---------------- */
function kehadiranAda_(agendaId, profilId) {
  return ambilBanyak_('Kehadiran', 'agendaId', agendaId).filter(function (k) { return k.profilId === profilId && k.status !== 'BATAL'; })[0] || null;
}
/* kode dari kartu/ketikan → { profilId, catatan } (kode baru + akhiran QR, kode lama, atau ID profil) */
function profilDariKode_(teks) {
  const tk = pecahTautan_(teks);
  if (tk) return { profilId: tautanDariToken_(tk).t.profilId, catatan: '' };       /* kartu NFC / magic link */
  const k = Bersama.bacaKode(teks);
  if (!k) throw galat_('VALIDATION', 'Kode tidak dikenali. Pindai QR pada ID Card anggota.');
  if (k.kode.indexOf('JMH-') === 0) return { profilId: k.kode, catatan: '' };
  const x = anggotaDariKode_(k.kode);
  if (!x) throw galat_('NOT_FOUND', 'Kode ' + k.kode + ' tidak terdaftar.');
  if (k.sisa && !x.lama && !samaAman_(k.akhiran, String(x.a.kodeQr || ''))) throw galat_('VALIDATION', 'Kartu tidak sah: akhiran QR tidak cocok dengan ' + k.kode + '.');
  if (x.a.status !== 'AKTIF') throw galat_('VALIDATION', 'Keanggotaan ' + k.kode + ' sedang nonaktif.');
  return { profilId: x.a.profilId, catatan: x.lama ? 'Kartu lama (' + k.kode + '), kode sekarang ' + Bersama.kodeAnggota(x.a) : '' };
}
function hadirCatat_(p, sesi) {
  const ag = ambil_('Agenda', wajib_(p.agendaId, 'Agenda belum dipilih.'));
  if (!ag || ag.status === 'BATAL') throw galat_('NOT_FOUND', 'Agenda tidak ditemukan atau dibatalkan.');
  const cara = p.kode ? 'KARTU' : 'MANUAL';
  const profilId = p.kode ? profilDariKode_(p.kode).profilId : wajib_(p.profilId, 'Jamaah belum dipilih.');
  const prof = ambil_('Profil', profilId);
  if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
  const ada = kehadiranAda_(ag.id, prof.id);
  if (ada) return { sudah: true, nama: prof.nama, kehadiran: bersihkan_(ada) };
  const row = { id: uid_('KHD-'), agendaId: ag.id, profilId: prof.id, waktu: stempel_(), cara: cara, jarak: 0, fotoId: '', status: 'SAH', diubah: Date.now(),
    hp: '', dataTamu: '', akurasi: 0, oleh: sesi.username, catatan: '', sumber: 'KANTOR', pengajak: '' };
  tambah_('Kehadiran', [row]);
  const pn = poinHadir_(row, prof);
  catat_(sesi, 'HADIR_' + cara, 'Agenda', ag.id, prof.nama + ' hadir di ' + ag.nama);
  return { nama: prof.nama, kodeIti: Bersama.kodeAnggota(anggotaAktif_(prof.id)), kehadiran: bersihkan_(row), poin: pn ? [pn] : [] };
}
function hadirBatal_(p, sesi) {
  const row = ambil_('Kehadiran', wajib_(p.id, 'Kehadiran belum dipilih.'));
  if (!row) throw galat_('NOT_FOUND', 'Kehadiran tidak ditemukan.');
  if (row.status === 'BATAL') throw galat_('VALIDATION', 'Kehadiran ini sudah dibatalkan.');
  const alasan = String(p.alasan || '').trim();
  if (alasan.length < 3) throw galat_('VALIDATION', 'Tuliskan alasan pembatalan.', { alasan: 'Alasan wajib diisi.' });
  row.status = 'BATAL'; row.catatan = alasan.slice(0, 200); row.diubah = Date.now();
  perbarui_('Kehadiran', row);
  const pn = poinBatalRef_('HADIR|' + row.id), aj = ajakBatal_(row);
  catat_(sesi, 'HADIR_BATAL', 'Agenda', row.agendaId, (row.profilId || row.hp) + ' dibatalkan: ' + alasan.slice(0, 80));
  return { kehadiran: bersihkan_(row), poin: [pn, aj].filter(Boolean) };
}
/* nomor HP yang belum dikenal: Operational mencocokkan ke profil atau membuat profil Taklim baru */
function hadirCocokkan_(p, sesi) {
  const row = ambil_('Kehadiran', wajib_(p.id, 'Kehadiran belum dipilih.'));
  if (!row) throw galat_('NOT_FOUND', 'Kehadiran tidak ditemukan.');
  if (row.status !== 'MENUNGGU') throw galat_('VALIDATION', 'Kehadiran ini sudah dicocokkan.');
  const out = {}, tamu = jsonAman_(row.dataTamu, {});
  let prof;
  if (p.profilId) {
    prof = ambil_('Profil', p.profilId);
    if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Profil tidak ditemukan.');
    if (!Bersama.hpValid(prof.hp) && Bersama.hpValid(row.hp)) { prof.hp = Bersama.normHp(row.hp); prof.diubah = Date.now(); prof.diubahOleh = sesi.username; prof.versi = Number(prof.versi || 0) + 1; hitungStatus_(prof, jumlahCekTerbuka_(prof.id)); perbarui_('Profil', prof); out.profil = bersihkan_(prof); }
  } else {
    const nama = String(p.nama || tamu.nama || '').trim();
    if (nama.length < 3) throw galat_('VALIDATION', 'Nama minimal 3 huruf.', { nama: 'Nama wajib diisi.' });
    const now = Date.now();
    prof = { id: seq_('JMH', 'JMH-', 4), nama: nama.toUpperCase(), jk: Bersama.normJk(p.jk), tglLahir: Bersama.parseTanggal(p.tglLahir || tamu.tglLahir) || '',
      hp: Bersama.normHp(row.hp), kewarganegaraan: 'Indonesia', anggotaMajelis: 'YA', label: '', catatan: 'Dari absensi majelis', arsip: '', dibuat: stempel_(),
      dibuatOleh: sesi.username, diubah: now, diubahOleh: sesi.username, versi: 1, berkasAda: '', berkasTanda: '' };
    hitungStatus_(prof, 0);
    tambah_('Profil', [prof]);
    out.profil = bersihkan_(prof);
    catat_(sesi, 'PROFIL_BARU', 'Profil', prof.id, prof.nama + ' (dari absensi majelis)');
  }
  const ganda = kehadiranAda_(row.agendaId, prof.id);
  row.profilId = prof.id; row.diubah = Date.now(); row.oleh = sesi.username;
  if (ganda && ganda.id !== row.id) { row.status = 'BATAL'; row.catatan = 'Ganda dengan kehadiran ' + ganda.id; }
  else row.status = 'SAH';
  perbarui_('Kehadiran', row);
  const pn = row.status === 'SAH' ? poinHadir_(row, prof) : null;
  catat_(sesi, 'HADIR_COCOK', 'Agenda', row.agendaId, row.hp + ' → ' + prof.nama);
  out.kehadiran = bersihkan_(row); out.poin = pn ? [pn] : [];
  return out;
}

/* kode pengajak = kode anggota (tanpa akhiran QR) → ID profil pengajak yang aktif */
function pengajakDariKode_(kode, diri) {
  const k = Bersama.bacaKode(kode), x = k && k.kode.indexOf('JMH-') < 0 ? anggotaDariKode_(k.kode) : null;
  if (!x || x.a.status !== 'AKTIF') throw galat_('VALIDATION', 'Kode pengajak tidak ditemukan. Kosongkan bila tidak diajak siapa pun.', { pengajak: 'Kode tidak ditemukan.' });
  if (x.a.profilId === diri) throw galat_('VALIDATION', 'Kode pengajak tidak boleh kode sendiri.', { pengajak: 'Isi kode orang yang mengajak.' });
  return x.a.profilId;
}

/* ---------------- tidak hadir 3 agenda Rutin berturut-turut → daftar Follow Up RM ----------------
 * Hilang dari daftar bila orangnya hadir lagi atau sudah di-follow up sesudah agenda pertama yang dilewatkan. */
function majelisMangkir_(p, sesi) {
  const hari = hariIniServer_(), kc = 'mangkir_' + hari + '_' + ['Agenda', 'Kehadiran', 'FollowUp', 'Profil'].map(function (t) { return prop_('REVT_' + t, 0); }).join('_');
  let list = CacheX.get(kc);
  /* tanggal 3 kajian Rutin terakhir yang sudah selesai: ditulis di layar sebagai "Tidak hadir ..." */
  const kajian = bacaKolom_('Agenda', ['jenis', 'tanggal', 'status']).filter(function (a) { return a.jenis === 'RUTIN' && a.status !== 'BATAL' && a.tanggal < hari; }).map(function (a) { return a.tanggal; }).sort().slice(-3);
  if (!list) {
    const pj = {}, fu = {};
    bacaKolom_('Profil', ['id', 'pj', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA') pj[x.id] = x.pj || ''; });
    bacaKolom_('FollowUp', ['profilId', 'tanggal']).forEach(function (x) { if (x.profilId && x.tanggal > (fu[x.profilId] || '')) fu[x.profilId] = x.tanggal; });
    list = Bersama.tidakHadirBeruntun(bacaKolom_('Agenda', ['id', 'jenis', 'tanggal', 'status']), bacaKolom_('Kehadiran', ['agendaId', 'profilId', 'status']), hari)
      .filter(function (x) { return pj[x.profilId] !== undefined && (fu[x.profilId] || '') < x.sejak; }).map(function (x) { x.pj = pj[x.profilId]; return x; });
    CacheX.put(kc, list, 21600);
  }
  if (sesi.peran === 'RM') {
    const rm = {}, boleh = bolehRm_(); bacaKolom_('Pengguna', ['username', 'peran', 'aktif']).forEach(function (u) { if (u.peran === 'RM' && u.aktif === 'YA') rm[u.username] = 1; });
    list = list.filter(function (x) { return boleh[x.profilId] && (!rm[x.pj] || x.pj === sesi.username); });
  }
  return { daftar: list.slice(0, 200), jumlah: list.length, kajian: kajian };
}

/* ---------------- Halaman Absensi publik (tanpa login) ---------------- */
function agendaPublik_(p) {
  const ag = ambil_('Agenda', String(p.a || '').trim());
  if (!ag || !p.k || !samaAman_(String(p.k), String(ag.kunci || ''))) throw galat_('NOT_FOUND', 'Kode QR absensi tidak sah. Pindai ulang QR di lokasi acara.');
  if (ag.status === 'BATAL') throw galat_('VALIDATION', 'Agenda ini dibatalkan.');
  return ag;
}
function absenInfo_(p) {
  const ag = agendaPublik_(p), j = jendelaAbsen_(ag);
  return { nama: ag.nama, jenis: JENIS_AGENDA[ag.jenis] || '', tanggal: ag.tanggal, jamMulai: String(ag.waktu || '').slice(11, 16), lokasi: ag.lokasi,
    jamBuka: ag.jamBuka, jamTutup: ag.jamTutup, status: j, pakaiLokasi: !!(ag.lat && ag.lng), radius: Number(ag.radius) || 100 };
}
function absenKirim_(p) {
  batasPublik_('absen', 300);
  const ag = agendaPublik_(p), j = jendelaAbsen_(ag);
  if (j === 'BELUM') throw galat_('VALIDATION', 'Absen dibuka pukul ' + ag.jamBuka + '. Silakan coba lagi nanti.');
  if (j === 'TUTUP') throw galat_('VALIDATION', 'Absen sudah ditutup pukul ' + ag.jamTutup + '. Hubungi petugas untuk absen manual.');
  if (!p.setuju) throw galat_('VALIDATION', 'Setujui penyimpanan foto dan lokasi terlebih dahulu.', { setuju: 'Wajib disetujui.' });
  const hp = Bersama.normHp(p.hp);
  if (!Bersama.hpValid(hp)) throw galat_('VALIDATION', 'Nomor HP tidak sah. Contoh: 0812 3456 7890.', { hp: 'Nomor HP tidak sah.' });
  /* lokasi */
  let jarak = 0, akurasi = Math.max(0, Math.round(Number(p.akurasi) || 0));
  if (ag.lat && ag.lng) {
    const lat = Number(p.lat), lng = Number(p.lng);
    if (!isFinite(lat) || !isFinite(lng) || (lat === 0 && lng === 0)) throw galat_('VALIDATION', 'Lokasi belum terbaca. Izinkan akses lokasi lalu coba lagi.', { lokasi: 'Lokasi wajib diizinkan.' });
    jarak = jarakMeter_(Number(ag.lat), Number(ag.lng), lat, lng);
    const toleransi = Math.min(akurasi, 100);
    if (jarak - toleransi > Number(ag.radius || 100)) throw galat_('VALIDATION', 'Anda berada sekitar ' + jarak.toLocaleString('id-ID') + ' m dari lokasi acara (batas ' + ag.radius + ' m). Absen hanya bisa dilakukan di lokasi.', { lokasi: 'Di luar radius.' });
  }
  if (!p.foto || !p.foto.data) throw galat_('VALIDATION', 'Ambil foto terlebih dahulu.', { foto: 'Foto wajib.' });
  const c = CacheService.getScriptCache(), kc = 'abs_' + ag.id + '_' + hp;
  if (c.get(kc)) return { sudah: true, pesan: 'Kehadiran dengan nomor ini sudah tercatat.' };
  /* cari profil lewat nomor HP; bila satu nomor dipakai beberapa orang, tanggal lahir menentukan */
  const calon = cariSemuaBaris_('Profil', 'hp', hp).map(function (r) { return bacaBaris_('Profil', r); }).filter(function (x) { return x.arsip !== 'YA'; });
  const tglLahir = Bersama.parseTanggal(p.tglLahir);
  let prof = null;
  if (calon.length === 1) prof = calon[0];
  else if (calon.length > 1) {
    if (!tglLahir) return { perluTanggal: true, pesan: 'Nomor ini dipakai lebih dari satu orang. Isi tanggal lahir Anda.' };
    prof = calon.filter(function (x) { return x.tglLahir === tglLahir; })[0] || null;
  }
  const nama = String(p.nama || '').trim();
  if (!prof && (nama.length < 3 || !tglLahir)) return { perluData: true, pesan: 'Nomor ini belum terdaftar. Isi nama lengkap dan tanggal lahir Anda.' };
  if (prof && kehadiranAda_(ag.id, prof.id)) { c.put(kc, '1', 21600); return { sudah: true, pesan: 'Kehadiran Anda sudah tercatat.' }; }
  const pengajak = p.pengajak ? pengajakDariKode_(p.pengajak, prof ? prof.id : '') : '';
  /* foto ke Drive (di luar kunci) */
  const fotoId = simpanFotoAbsen_(ag, p.foto, hp);
  return denganKunci_(function () {
    if (prof && kehadiranAda_(ag.id, prof.id)) return { sudah: true, pesan: 'Kehadiran Anda sudah tercatat.' };
    if (!prof && ambilBanyak_('Kehadiran', 'agendaId', ag.id).some(function (k) { return k.hp === hp && k.status === 'MENUNGGU'; })) return { sudah: true, pesan: 'Kehadiran dengan nomor ini sudah dikirim dan menunggu dicocokkan petugas.' };
    const row = { id: uid_('KHD-'), agendaId: ag.id, profilId: prof ? prof.id : '', waktu: stempel_(), cara: 'MANDIRI', jarak: jarak, fotoId: fotoId,
      status: prof ? 'SAH' : 'MENUNGGU', diubah: Date.now(), hp: hp, dataTamu: prof ? '' : JSON.stringify({ nama: nama.slice(0, 80).toUpperCase(), tglLahir: tglLahir }),
      akurasi: akurasi, oleh: 'mandiri', catatan: '', sumber: 'MANDIRI', pengajak: pengajak };
    tambah_('Kehadiran', [row]);
    if (prof) poinHadir_(row, prof);
    c.put(kc, '1', 21600);
    return { ok: true, status: row.status, waktu: row.waktu.slice(11, 16),
      pesan: prof ? 'Kehadiran Anda tercatat pukul ' + row.waktu.slice(11, 16) + '.' : 'Terima kasih. Kehadiran Anda tercatat dan akan dicocokkan petugas.' };
  });
}
function simpanFotoAbsen_(ag, foto, hp) {
  if (foto.mime !== 'image/jpeg' && foto.mime !== 'image/png') throw galat_('VALIDATION', 'Foto harus berupa gambar.', { foto: 'Foto harus gambar.' });
  const bytes = Utilities.base64Decode(String(foto.data));
  if (!bytes.length || bytes.length > 3 * 1024 * 1024) throw galat_('VALIDATION', 'Ukuran foto terlalu besar. Coba ambil ulang.', { foto: 'Foto terlalu besar.' });
  const folder = subfolder_(folderPastikan_('ABSENSI'), ag.id + ' ' + ag.tanggal);
  return folder.createFile(Utilities.newBlob(bytes, foto.mime, hp + ' ' + Utilities.formatDate(new Date(), TZ, 'HHmmss') + '.jpg')).getId();
}

/* ===== 22_Poin.gs ===== */
/* =====================================================================
 * 22_Poin.gs — poin loyalitas (PRD 5.13; diperluas di v2.3.0)
 *  HADIR    : saat kehadiran majelis sah (refId HADIR|<kehadiranId>)
 *  MENABUNG : tiap kelipatan (mis. Rp100.000) dari total setoran tabungan, sisa digabung ke setoran
 *             berikutnya (TAB|<setoranId>). Selalu mengikuti aturan yang berlaku sekarang.
 *  REFERAL  : jamaah yang diajak sudah berangkat (REF|<profil yang diajak>)
 *  REPEAT   : anggota berangkat umrah lagi setelah aktif (RO|<pesertaId>)
 *  TUGAS, AJAK : 29_Tugas.gs · KLAIM : 30_Klaim.gs · SESUAI : penyesuaian kantor · HANGUS : masa berlaku habis
 * Status baris: AKTIF (anggota aktif) · TERTAHAN (belum anggota: kehadiran & setoran, cair saat aktivasi) · BATAL.
 * Anggota nonaktif: barisnya tidak diubah, saldonya dibekukan oleh Bersama.ringkasPoin.
 * Saldo = jumlah baris AKTIF; klaim, hangus, dan pengurangan berupa baris negatif.
 * ===================================================================== */
function aturanPoin_() {
  const d = jsonAman_(PENGATURAN_BAWAAN.poin[0], {}), v = jsonAman_(pengaturan_('poin'), {}) || {};
  const o = Object.assign({}, d, v);
  ['hadir', 'menabung', 'referal', 'repeat', 'tabunganKelipatan'].forEach(function (k) { o[k] = Math.max(0, Math.round(Number(o[k]) || 0)); });
  if (o.tabunganDasar !== 'ANGGOTA') o.tabunganDasar = 'SEMUA';   /* SEMUA = semua setoran tercatat · ANGGOTA = sejak tanggal menjadi anggota */
  o.pengali = Object.assign({}, d.pengali, v.pengali || {});
  o.hangus = Object.assign({}, d.hangus, v.hangus || {});
  o.periode = Array.isArray(o.periode) ? o.periode : [];
  return o;
}
/* nilai poin dikali pengali kategori keanggotaan saat poin dicatat */
function kaliPoin_(aturan, jumlah, anggota) { const k = anggota ? Number(aturan.pengali[anggota.jenis]) : 1; return Math.round(jumlah * (k >= 0 ? k : 1)); }
function bolehCatatanHadir_(p, riwayat) {
  const lab = Bersama.labelProfil(p, riwayat, hariIniServer_());
  if (['TABURAH', 'DP', 'ALUMNI', 'TAKLIM'].some(function (x) { return lab.indexOf(x) > -1; })) return true;
  return lab.indexOf('AGEN') > -1 && riwayat.some(function (r) { return r.peran === 'JAMAAH'; });
}
/* poin hadir untuk satu kehadiran sah (dipanggil di dalam kunci) */
function poinHadir_(k, prof) {
  if (!k.profilId || k.status !== 'SAH') return null;
  if (k.pengajak) ajakTaklim_(k, prof || ambil_('Profil', k.profilId) || {});       /* 29_Tugas.gs */
  const ref = 'HADIR|' + k.id;
  if (cariBaris_('Poin', 'refId', ref)) return null;
  const aturan = aturanPoin_(); if (!aturan.hadir) return null;
  const p = prof || ambil_('Profil', k.profilId); if (!p) return null;
  const agt = anggotaProfil_(p.id), aktif = agt && agt.status === 'AKTIF';
  if (!agt && !bolehCatatanHadir_(p, riwayatProfil_(p.id))) return null;
  const row = { id: uid_('PON-'), profilId: p.id, sumber: 'HADIR', jumlah: kaliPoin_(aturan, aturan.hadir, agt), status: aktif ? 'AKTIF' : 'TERTAHAN', tanggal: String(k.waktu).slice(0, 10),
    refId: ref, diubah: Date.now(), keterangan: '', aktifPada: aktif ? hariIniServer_() : '', oleh: 'sistem' };
  const ag = ambil_('Agenda', k.agendaId); if (ag) { row.keterangan = String(ag.nama).slice(0, 80); if (ag.tanggal) row.tanggal = String(ag.tanggal).slice(0, 10); }   /* absen susulan masuk ke periode agendanya */
  tambah_('Poin', [row]);
  return bersihkan_(row);
}
function poinBatalRef_(ref) {
  const r = cariBaris_('Poin', 'refId', ref); if (!r) return null;
  const row = bacaBaris_('Poin', r); if (row.status === 'BATAL') return null;
  row.status = 'BATAL'; row.diubah = Date.now(); perbarui_('Poin', row);
  return bersihkan_(row);
}
/* saat menjadi anggota: semua poin tertahan menjadi aktif (satu profil atau daftar profil) */
function poinAktifkan_(ids) {
  ids = [].concat(ids);
  const now = Date.now(), hari = hariIniServer_(), pilih = {}; ids.forEach(function (i) { pilih[i] = 1; });
  const ubah = (ids.length > 3 ? bacaSemua_('Poin') : ids.reduce(function (o, i) { return o.concat(ambilBanyak_('Poin', 'profilId', i)); }, []))
    .filter(function (x) { return pilih[x.profilId] && x.status === 'TERTAHAN'; });
  ubah.forEach(function (x) { x.status = 'AKTIF'; x.aktifPada = hari; x.diubah = now; });
  if (ubah.length) perbaruiBanyak_('Poin', ubah);
  return ubah.map(bersihkan_).concat(poinTurunan_(ids));
}
/* anggota aktif kembali: masa berlaku poin yang tadinya dibekukan dihitung ulang dari hari ini */
function poinCair_(profilId) {
  if (!aturanPoin_().hangus.aktif) return;
  const hari = hariIniServer_(), now = Date.now(), ubah = ambilBanyak_('Poin', 'profilId', profilId).filter(function (x) { return x.status === 'AKTIF' && Number(x.jumlah) > 0; });
  ubah.forEach(function (x) { x.aktifPada = hari; x.diubah = now; });
  if (ubah.length) perbaruiBanyak_('Poin', ubah);
}
function ringkasPoin_(profilId) {
  const a = anggotaProfil_(profilId);
  return Bersama.ringkasPoin(ambilBanyak_('Poin', 'profilId', profilId), a ? a.status : '', hariIniServer_(), aturanPoin_().hangus);
}

/* Hitung ulang poin MENABUNG, REFERAL, REPEAT (idempoten). ids = daftar profil (null = semua).
 * Mengembalikan baris Poin yang berubah. Dipanggil di dalam kunci. */
function poinTurunan_(ids) {
  const aturan = aturanPoin_(), hari = hariIniServer_(), now = Date.now();
  const pilih = ids ? {} : null; (ids || []).forEach(function (i) { pilih[i] = 1; });
  const agt = {}, beku = {};       /* anggota aktif · anggota nonaktif (poinnya tidak disentuh) */
  bacaKolom_('Anggota', ['kodeIti', 'profilId', 'status', 'tanggalAktif', 'jenis']).forEach(function (a) { if (a.status === 'AKTIF') agt[a.profilId] = a; else beku[a.profilId] = a; });
  Object.keys(agt).forEach(function (k) { delete beku[k]; });
  const ingin = {};   /* refId → baris yang seharusnya ada */
  /* MENABUNG */
  if (aturan.menabung && aturan.tabunganKelipatan) {
    const per = {}, rp = function (n) { return 'Rp' + Number(n).toLocaleString('id-ID'); };
    bacaKolom_('Setoran', ['id', 'profilId', 'jenis', 'tanggal', 'nominal', 'status', 'dibuat']).forEach(function (s) {
      if (beku[s.profilId] || (pilih && !pilih[s.profilId])) return;
      if (!agt[s.profilId] && aturan.tabunganDasar === 'ANGGOTA') return;          /* aturan admin: setoran sebelum menjadi anggota tidak dihitung */
      (per[s.profilId] = per[s.profilId] || []).push(s);
    });
    Object.keys(per).forEach(function (pid) {
      Bersama.hitungKelipatan(per[pid], aturan.tabunganKelipatan, aturan.tabunganDasar === 'ANGGOTA' ? agt[pid].tanggalAktif : '').daftar.forEach(function (x) {
        if (!x.kali) return;
        ingin['TAB|' + x.id] = { profilId: pid, sumber: 'MENABUNG', jumlah: kaliPoin_(aturan, aturan.menabung * x.kali, agt[pid]), tanggal: x.tanggal, status: agt[pid] ? 'AKTIF' : 'TERTAHAN',
          keterangan: x.kali + ' × ' + rp(aturan.tabunganKelipatan) + ' · total tabungan ' + rp(x.total) };
      });
    });
  }
  /* REFERAL & REPEAT butuh keberangkatan */
  if (aturan.referal || aturan.repeat) {
    const grup = {};
    bacaKolom_('Grup', ['id', 'tanggal', 'arsip', 'nama']).forEach(function (g) { if (g.arsip !== 'YA') grup[g.id] = g; });
    const berangkat = {};   /* profilId → [{tanggal, pesertaId, nama, diajakOleh}] sudah berangkat sebagai jamaah */
    bacaKolom_('Peserta', ['id', 'grupId', 'profilId', 'peran', 'diajakOleh']).forEach(function (s) {
      const g = grup[s.grupId]; if (!g || !g.tanggal || g.tanggal >= hari || s.peran !== 'JAMAAH') return;
      (berangkat[s.profilId] = berangkat[s.profilId] || []).push({ tanggal: g.tanggal, pesertaId: s.id, nama: g.nama, diajakOleh: s.diajakOleh });
    });
    if (aturan.repeat) Object.keys(agt).forEach(function (pid) {
      if (pilih && !pilih[pid]) return;
      (berangkat[pid] || []).forEach(function (b) {
        if (b.tanggal <= agt[pid].tanggalAktif) return;
        ingin['RO|' + b.pesertaId] = { profilId: pid, sumber: 'REPEAT', jumlah: kaliPoin_(aturan, aturan.repeat, agt[pid]), tanggal: b.tanggal, keterangan: 'Berangkat lagi: ' + String(b.nama || '').slice(0, 60) };
      });
    });
    if (aturan.referal) {
      const prof = {};
      bacaKolom_('Profil', ['id', 'nama', 'diajakOleh', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA') prof[x.id] = x; });
      Object.keys(berangkat).forEach(function (pid) {
        const list = berangkat[pid].slice().sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : 1; });
        const pengajak = (prof[pid] && prof[pid].diajakOleh) || (list.filter(function (b) { return b.diajakOleh; })[0] || {}).diajakOleh;
        if (!pengajak || pengajak === pid || !agt[pengajak]) return;
        if (pilih && !pilih[pengajak] && !pilih[pid]) return;
        /* referal dihitung bila jamaah yang diajak berangkat sesudah pengajak menjadi anggota */
        const b = list.filter(function (x) { return x.tanggal >= agt[pengajak].tanggalAktif; })[0];
        if (!b) return;
        ingin['REF|' + pid] = { profilId: pengajak, sumber: 'REFERAL', jumlah: kaliPoin_(aturan, aturan.referal, agt[pengajak]), tanggal: b.tanggal, keterangan: 'Mengajak ' + String((prof[pid] || {}).nama || pid).slice(0, 60) };
      });
    }
  }
  /* bandingkan dengan yang sudah tercatat */
  const ada = {}, ubah = [], baru = [];
  bacaSemua_('Poin').forEach(function (x) { if (/^(TAB|RO|REF)\|/.test(x.refId)) ada[x.refId] = x; });
  Object.keys(ingin).forEach(function (ref) {
    const w = ingin[ref], x = ada[ref];
    if (!x) baru.push({ id: uid_('PON-'), profilId: w.profilId, sumber: w.sumber, jumlah: w.jumlah, status: w.status || 'AKTIF', tanggal: w.tanggal, refId: ref, diubah: now, keterangan: w.keterangan,
      aktifPada: w.status === 'TERTAHAN' ? '' : hari, oleh: 'sistem' });
    else if (w.sumber === 'MENABUNG' && (x.status !== w.status || Number(x.jumlah) !== w.jumlah || x.tanggal !== w.tanggal || x.keterangan !== w.keterangan)) {
      if (x.status !== w.status) x.aktifPada = w.status === 'AKTIF' ? hari : '';
      x.status = w.status; x.jumlah = w.jumlah; x.tanggal = w.tanggal; x.keterangan = w.keterangan; x.diubah = now; ubah.push(x);
    }
    else if (w.sumber !== 'MENABUNG' && (x.status !== 'AKTIF' || x.profilId !== w.profilId)) { x.status = 'AKTIF'; x.profilId = w.profilId; x.diubah = now; ubah.push(x); }
  });
  Object.keys(ada).forEach(function (ref) {
    const x = ada[ref]; if (ingin[ref] || x.status === 'BATAL' || beku[x.profilId]) return;
    /* hanya batalkan poin milik profil yang sedang dihitung */
    if (pilih && !pilih[x.profilId] && !(x.sumber === 'REFERAL' && pilih[ref.slice(4)])) return;
    x.status = 'BATAL'; x.diubah = now; ubah.push(x);
  });
  if (baru.length) tambah_('Poin', baru);
  if (ubah.length) perbaruiBanyak_('Poin', ubah);
  return baru.concat(ubah).map(bersihkan_);
}
/* sinkron poin hadir yang terlewat (mis. aturan berubah) */
function poinHadirSusul_() {
  const sudah = {};
  bacaKolom_('Poin', ['refId']).forEach(function (x) { if (/^HADIR\|/.test(x.refId)) sudah[x.refId] = 1; });
  const out = [];
  bacaSemua_('Kehadiran').forEach(function (k) {
    if (k.status !== 'SAH' || !k.profilId || sudah['HADIR|' + k.id]) return;
    const r = poinHadir_(k); if (r) out.push(r);
  });
  return out;
}
/* tombol "Hitung ulang poin" (Operational) */
function poinHitung_(p, sesi) {
  const a = poinHadirSusul_(), b = poinTurunan_(null);
  catat_(sesi, 'POIN_HITUNG', 'Poin', '', 'Hitung ulang poin: ' + (a.length + b.length) + ' perubahan');
  return { poin: a.concat(b), jumlah: a.length + b.length };
}
/* sekali saja setelah pembaruan v2.2.1: poin menabung lama (per periode) diganti aturan kelipatan. Dipanggil di dalam kunci. */
function poinPindahKelipatan_() {
  if (prop_('POIN_MENABUNG') === 'KELIPATAN') return;
  const n = poinTurunan_(null).length;
  setProp_('POIN_MENABUNG', 'KELIPATAN');
  if (n) catat_({ username: 'sistem', nama: 'Sistem', peran: '' }, 'POIN_HITUNG', 'Poin', '', 'Poin menabung dihitung ulang memakai aturan kelipatan: ' + n + ' perubahan');
}
/* v2.3.1, sekali jalan: leaderboard mengikuti poin yang diperoleh selama ini (keputusan pemilik). Sesudahnya bebas diubah admin. */
function poinPapanSelama_() {
  if (prop_('POIN_PAPAN') === 'SELAMA') return;
  const r = bacaPengaturan_().poin, v = r ? jsonAman_(r.nilai, null) : null;
  if (v && v.papan === 'bulan') { v.papan = 'semua'; pengaturanSet_('poin', JSON.stringify(v)); }
  setProp_('POIN_PAPAN', 'SELAMA');
}
/* dijalankan harian dari pemicu cadangan */
function poinHarian_() {
  try { denganKunci_(function () { poinTurunan_(null); poinHangus_(); }); } catch (e) { console.error('poinHarian_: ' + e.message); }
}
/* poin yang masa berlakunya habis dicatat sebagai baris negatif (yang terlama terpakai dulu). Aman diulang. */
function poinHangus_() {
  const h = aturanPoin_().hangus; if (!h.aktif) return [];
  const hari = hariIniServer_(), now = Date.now(), per = {}, baru = [];
  const aktif = {}; bacaKolom_('Anggota', ['profilId', 'status']).forEach(function (a) { if (a.status === 'AKTIF') aktif[a.profilId] = 1; });
  bacaSemua_('Poin').forEach(function (x) { if (aktif[x.profilId]) (per[x.profilId] = per[x.profilId] || []).push(x); });
  Object.keys(per).forEach(function (pid) {
    const n = Bersama.sisaPoin(per[pid], h).filter(function (l) { return l.hangus <= hari; }).reduce(function (a, l) { return a + l.sisa; }, 0);
    if (n) baru.push({ id: uid_('PON-'), profilId: pid, sumber: 'HANGUS', jumlah: -n, status: 'AKTIF', tanggal: hari, refId: 'HANGUS|' + pid + '|' + hari, diubah: now,
      keterangan: 'Masa berlaku ' + h.bulan + ' bulan habis', aktifPada: hari, oleh: 'sistem' });
  });
  if (baru.length) { tambah_('Poin', baru); catat_(null, 'POIN_HANGUS', 'Poin', '', 'Poin hangus: ' + baru.length + ' anggota'); }
  return baru;
}

/* ---------------- penyesuaian kantor (Operational): satu orang atau banyak sekaligus, alasan wajib ---------------- */
function poinSesuaikan_(p, sesi) {
  const ids = (p.profilIds || []).filter(function (x, i, a) { return x && a.indexOf(x) === i; }), n = Math.round(Number(p.jumlah)), alasan = String(p.alasan || '').trim();
  if (!ids.length || ids.length > 500) throw galat_('VALIDATION', 'Pilih 1 sampai 500 orang.');
  const f = {};
  if (!n || !isFinite(n) || Math.abs(n) > 1000000) f.jumlah = 'Isi angka poin, tidak boleh 0.';
  if (alasan.length < 5) f.alasan = 'Tuliskan alasan (minimal 5 huruf).';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  const agt = {}, nama = {}, per = {}, pilih = {}; ids.forEach(function (i) { pilih[i] = 1; });
  bacaKolom_('Anggota', ['profilId', 'status']).forEach(function (a) { if (agt[a.profilId] !== 'AKTIF') agt[a.profilId] = a.status; });
  bacaKolom_('Profil', ['id', 'nama', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA') nama[x.id] = x.nama; });
  if (n < 0) bacaSemua_('Poin').forEach(function (x) { if (pilih[x.profilId]) (per[x.profilId] = per[x.profilId] || []).push(x); });
  const hari = hariIniServer_(), now = Date.now(), uid = uid_(''), baru = [], lewat = [];
  ids.forEach(function (pid) {
    let sebab = '';
    if (!nama[pid]) sebab = 'profil tidak ditemukan';
    else if (agt[pid] === 'NONAKTIF') sebab = 'keanggotaan nonaktif, poinnya dibekukan';
    else if (n < 0 && !agt[pid]) sebab = 'belum menjadi anggota';
    else if (n < 0 && Bersama.ringkasPoin(per[pid] || [], 'AKTIF').tersedia + n < 0) sebab = 'saldo tidak cukup';
    if (sebab) { lewat.push({ profilId: pid, nama: nama[pid] || pid, sebab: sebab }); return; }
    baru.push({ id: uid_('PON-'), profilId: pid, sumber: 'SESUAI', jumlah: n, status: agt[pid] === 'AKTIF' ? 'AKTIF' : 'TERTAHAN', tanggal: hari, refId: 'SESUAI|' + uid + '|' + pid, diubah: now,
      keterangan: alasan.slice(0, 200), aktifPada: agt[pid] === 'AKTIF' ? hari : '', oleh: sesi.username });
  });
  if (!baru.length) throw galat_('VALIDATION', 'Tidak ada yang bisa disesuaikan: ' + lewat.slice(0, 3).map(function (x) { return x.nama + ' (' + x.sebab + ')'; }).join(', ') + '.');
  tambah_('Poin', baru);
  catat_(sesi, 'POIN_SESUAI', baru.length === 1 ? 'Profil' : 'Poin', baru.length === 1 ? baru[0].profilId : '', (n > 0 ? '+' : '') + n + ' poin untuk ' + (baru.length === 1 ? nama[baru[0].profilId] : baru.length + ' orang') + ': ' + alasan.slice(0, 120));
  return { poin: baru.map(bersihkan_), lewat: lewat };
}

/* ---------------- leaderboard (kantor & portal) ---------------- */
function poinPapan_(p) {
  const aturan = aturanPoin_(), pr = Bersama.periodePoin(String(p.periode || aturan.papan || 'semua'), aturan.periode, hariIniServer_());
  const kc = 'papan_' + pr.id + '_' + pr.dari + '_' + ['Poin', 'Anggota', 'Profil', 'Pengaturan'].map(function (t) { return prop_('REVT_' + t, 0); }).join('_');
  const ada = CacheX.get(kc); if (ada) return ada;
  const agt = {}, aktif = {}, prof = {};
  bacaSemua_('Anggota').forEach(function (a) { if (a.status === 'AKTIF') { agt[a.profilId] = a; aktif[a.profilId] = 1; } });
  bacaKolom_('Profil', ['id', 'nama', 'arsip']).forEach(function (x) { if (x.arsip === 'YA') delete aktif[x.id]; else prof[x.id] = x.nama; });
  const out = { periode: pr, daftar: Bersama.leaderboard(bacaKolom_('Poin', ['profilId', 'sumber', 'jumlah', 'status', 'tanggal']), aktif, pr.dari, pr.sampai).map(function (x) {
    x.nama = prof[x.profilId] || x.profilId; x.kode = Bersama.kodeAnggota(agt[x.profilId]); x.jenis = agt[x.profilId].jenis; return x;
  }) };
  CacheX.put(kc, out, 3600);
  return out;
}

/* ===== 23_Portal.gs ===== */
/* =====================================================================
 * 23_Portal.gs — Rilis 6: Portal Anggota (masuk dengan nomor HP),
 * pengajuan aktivasi agen, dan Formulir Shahib Travelpreneur untuk pendaftar luar.
 * Portal hanya membaca data milik sendiri (ditambah nama & hubungan keluarga).
 * Data utama tetap diubah lewat App Kantor.
 * ===================================================================== */

/* pembatas sederhana untuk aksi publik: maks. N panggilan per menit untuk satu kunci */
function batasPublik_(kunci, maks) {
  const c = CacheService.getScriptCache(), k = 'lim_' + kunci + '_' + Math.floor(Date.now() / 60000), n = Number(c.get(k) || 0);
  if (n >= maks) throw galat_('SIBUK', 'Terlalu banyak permintaan. Silakan coba lagi sebentar lagi.');
  c.put(k, String(n + 1), 120);
}
/* penuh = aksi yang menyangkut data pribadi: sesi dari magic link/kartu harus memasukkan password dulu */
function sesiAnggota_(sesi, penuh) {
  const pid = sesi.profilId, akun = ambil_('AkunPortal', pid);
  if (sesi.tautan) {
    const t = ambil_('TautanPortal', pid);
    if (!t || t.status !== 'AKTIF' || Number(t.versi) !== Number(sesi.tautan) || aturanPortal_().tautanAktif === false || !anggotaAktif_(pid)) throw galat_('AUTH', 'Tautan ini sudah tidak berlaku. Hubungi admin Rihlana.');
    if (penuh) throw galat_('PERLU_SANDI', 'Masukkan password untuk membuka bagian ini.');
  } else if (!akun || akun.aktif !== 'YA') throw galat_('AUTH', 'Akun portal tidak aktif. Hubungi admin Rihlana.');
  const p = ambil_('Profil', pid);
  if (!p || p.arsip === 'YA') throw galat_('AUTH', 'Data Anda tidak ditemukan. Hubungi admin Rihlana.');
  return { akun: akun, profil: p };
}

/* ---------------- masuk portal ---------------- */
function portalMasuk_(p) {
  const hp = Bersama.normHp(p.hp), pw = String(p.password || '');
  if (!Bersama.hpValid(hp) || !pw) throw galat_('VALIDATION', 'Nomor HP dan password wajib diisi.');
  batasPublik_('pmasuk', 120);
  const c = CacheService.getScriptCache(), kGagal = 'pgagal_' + hp, gagal = Number(c.get(kGagal) || 0);
  if (gagal >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.');
  const r = cariBaris_('AkunPortal', 'hp', hp), akun = r ? bacaBaris_('AkunPortal', r) : null;
  const cocok = akun && akun.aktif === 'YA' && akun.hash && samaAman_(hashPass_(pw, akun.salt), akun.hash);
  if (!akun) hashPass_(pw, 'samaran');
  if (!cocok) {
    c.put(kGagal, String(gagal + 1), 900);
    if (akun) aktivitas_(akun.profilId, 'GAGAL_MASUK', akun.aktif === 'YA' ? 'Password salah' : 'Akun nonaktif', p.perangkat);
    throw galat_('AUTH_GAGAL', 'Nomor HP atau password salah.' + (gagal + 1 >= 3 && gagal + 1 < 5 ? ' Sisa percobaan: ' + (4 - gagal) + '.' : gagal + 1 >= 5 ? ' Akun dikunci 15 menit.' : ''));
  }
  const prof = ambil_('Profil', akun.profilId);
  if (!prof || prof.arsip === 'YA' || !bolehPortal_(prof)) throw galat_('AUTH_GAGAL', 'Akun Anda belum dapat dipakai. Hubungi admin Rihlana.');
  c.remove(kGagal);
  denganKunci_(function () {
    const x = ambil_('AkunPortal', akun.profilId);
    if (x) sh_('AkunPortal').getRange(x._r, hdr_('AkunPortal').idx.terakhirMasuk + 1).setValue(stempel_());
  });
  aktivitas_(prof.id, 'MASUK_SANDI', '', p.perangkat);
  const u = { username: 'agt:' + prof.id, peran: 'ANGGOTA', nama: prof.nama, profilId: prof.id, wajibGanti: akun.wajibGanti === 'YA', jam: SESI_ANGGOTA_JAM };
  return { token: buatSesi_(u), pengguna: { nama: prof.nama, profilId: prof.id, wajibGanti: u.wajibGanti } };
}
function portalGantiSandi_(p, sesi) {
  const s = sesiAnggota_(sesi), akun = s.akun; if (!akun || akun.aktif !== 'YA') throw galat_('VALIDATION', 'Password portal Anda belum dibuat. Mintalah ke admin Rihlana.');
  const lama = String(p.lama || ''), baru = String(p.baru || '');
  if (!samaAman_(hashPass_(lama, akun.salt), akun.hash)) throw galat_('VALIDATION', 'Password lama tidak sesuai.', { lama: 'Password lama tidak sesuai.' });
  cekSandiBaru_(baru, lama);
  akun.salt = Utilities.getUuid(); akun.hash = hashPass_(baru, akun.salt); akun.wajibGanti = ''; akun.diubah = Date.now();
  perbarui_('AkunPortal', akun);
  revokeAll_('agt:' + akun.profilId);
  Utilities.sleep(5);
  catat_(sesi, 'PORTAL_GANTI_SANDI', 'Profil', akun.profilId, 'Password portal diganti'); aktivitas_(akun.profilId, 'GANTI_SANDI', '', p.perangkat);
  const u = { username: 'agt:' + akun.profilId, peran: 'ANGGOTA', nama: s.profil.nama, profilId: akun.profilId, wajibGanti: false, jam: SESI_ANGGOTA_JAM };
  return { token: buatSesi_(u), pengguna: { nama: s.profil.nama, profilId: akun.profilId, wajibGanti: false } };
}

/* ---------------- data portal milik sendiri ---------------- */
function portalSaya_(p, sesi) {
  const s = sesiAnggota_(sesi), prof = s.profil, terbatas = !!sesi.tautan;
  const rev = ['Profil', 'Anggota', 'AkunPortal', 'Poin', 'Peserta', 'Grup', 'Hubungan', 'Agenda', 'Kehadiran', 'Pengajuan', 'Pengaturan'].map(function (t) { return prop_('REVT_' + t, 0); }).join('.');
  const kc = 'ps_' + prof.id + '_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, rev + '|' + (terbatas ? 'L' : 'P') + '|' + prof.versi + '|' + hariIniServer_())).slice(0, 16);
  const ada = CacheX.get(kc); if (ada) return ada;
  const hari = hariIniServer_(), riw = riwayatProfil_(prof.id);
  const grup = {}; riw.forEach(function (r) { grup[r.grupId] = ambil_('Grup', r.grupId) || {}; });
  const peserta = {}; ambilBanyak_('Peserta', 'profilId', prof.id).forEach(function (x) { peserta[x.id] = x; });
  const agt = anggotaProfil_(prof.id), aturan = aturanAnggota_();
  const poin = ambilBanyak_('Poin', 'profilId', prof.id).filter(function (x) { return x.status !== 'BATAL'; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  const rp = Bersama.ringkasPoin(poin, agt ? agt.status : '', hari, aturanPoin_().hangus);
  const keluarga = terbatas ? [] : ambilBanyak_('Hubungan', 'profilId', prof.id).map(function (h) { return { id: h.terkaitId, jenis: h.jenis, balik: false }; })
    .concat(ambilBanyak_('Hubungan', 'terkaitId', prof.id).map(function (h) { return { id: h.profilId, jenis: h.jenis, balik: true }; }))
    .map(function (h) { const x = ambil_('Profil', h.id); return x && x.arsip !== 'YA' ? { nama: x.nama, hubungan: h.balik ? Bersama.kebalikan(h.jenis, x.jk) : h.jenis } : null; }).filter(Boolean);
  const agenda = bacaSemua_('Agenda').filter(function (a) { return a.status !== 'BATAL'; });
  const peta = {}; agenda.forEach(function (a) { peta[a.id] = a; });
  const hadir = ambilBanyak_('Kehadiran', 'profilId', prof.id).filter(function (k) { return k.status === 'SAH'; })
    .map(function (k) { const a = peta[k.agendaId] || {}; return { tanggal: a.tanggal || String(k.waktu).slice(0, 10), nama: a.nama || 'Majelis', cara: k.cara }; })
    .sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  const pj = ambilBanyak_('Pengajuan', 'profilId', prof.id).sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; })[0];
  const label = Bersama.labelProfil(prof, riw, hari);
  const out = {
    terbatas: terbatas, punyaSandi: !!(s.akun && s.akun.aktif === 'YA'),
    profil: terbatas ? { id: prof.id, nama: prof.nama, jk: prof.jk, label: label } : { id: prof.id, nama: prof.nama, jk: prof.jk, tempatLahir: prof.tempatLahir, tglLahir: prof.tglLahir, hp: prof.hp, email: prof.email,
      alamat: prof.alamat, kabupaten: prof.kabupaten, nik: prof.nik ? Bersama.samarkanNik(prof.nik) : '', paspor: prof.paspor ? Bersama.samarkanPaspor(prof.paspor) : '',
      pasporHabis: prof.pasporHabis, label: label },
    anggota: agt ? { kodeIti: Bersama.kodeAnggota(agt), isiQr: Bersama.isiQr(agt), jenis: agt.jenis, status: agt.status, tanggalAktif: agt.tanggalAktif, adaRekening: !!agt.rekeningBsi } : null,
    agen: !agt || agt.status !== 'AKTIF' ? label.indexOf('AGEN') > -1 : false,
    poin: { aktif: rp.aktif, tersedia: rp.tersedia, tertahan: rp.tertahan, beku: rp.beku, akanHangus: rp.akanHangus, tglHangus: rp.tglHangus,
      daftar: poin.slice(0, 40).map(function (x) { return { tanggal: x.tanggal, sumber: x.sumber, jumlah: x.jumlah, status: x.status, keterangan: x.keterangan }; }) },
    riwayat: riw.map(function (r) { const g = grup[r.grupId] || {}, s2 = peserta[r.pesertaId] || {}; return { nama: g.nama || '', tanggal: g.tanggal || '', tanggalPulang: g.tanggalPulang || '', peran: r.peran, paket: s2.paket || g.jenisPaket || '', akan: (g.tanggal || '') >= hari }; })
      .sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }),
    keluarga: terbatas ? null : keluarga,
    agenda: agenda.filter(function (a) { return a.tanggal >= hari; }).sort(function (a, b) { return a.waktu < b.waktu ? -1 : 1; }).slice(0, 6)
      .map(function (a) { return { nama: a.nama, tanggal: a.tanggal, jamMulai: String(a.waktu).slice(11, 16), lokasi: a.lokasi, jenis: a.jenis }; }),
    hadir: hadir.slice(0, 30), jumlahHadir: hadir.length,
    pengajuan: pj ? { id: pj.id, jenis: pj.jenis, status: pj.status, dibuat: pj.dibuat, catatan: pj.status === 'DITOLAK' ? pj.catatan : '' } : null,
    aturan: { biaya: aturan.biayaTravelpreneur, agenBayar: !!aturan.agenBayar, rekeningTujuan: aturan.rekeningTujuan },
    kartu: aturan.kartu, template: { aturan: jsonAman_(pengaturan_('kartuAnggota'), {}), aset: asetKartu_() }, fitur: { klaim: !!aturanKlaim_().aktif }, wajibGanti: !terbatas && s.akun.wajibGanti === 'YA'
  };
  CacheX.put(kc, out, 600);
  return out;
}
/* template kartu 85×54: id berkas (untuk cache di HP) & isinya */
function asetKartu_() { const a = asetPeta_(), o = {}; ['kartuDepan', 'kartuBelakang'].forEach(function (j) { if (a[j]) o[j] = { id: a[j].id }; }); return o; }
function portalAset_(p, sesi) {
  sesiAnggota_(sesi); if (['kartuDepan', 'kartuBelakang'].indexOf(p.jenis) < 0) throw galat_('FORBIDDEN', 'Berkas ini tidak tersedia.');
  return asetAmbil_({ jenis: p.jenis });
}
/* leaderboard portal: 10 besar (nama disingkat) + peringkat sendiri */
function portalPapan_(p, sesi) {
  const s = sesiAnggota_(sesi), at = aturanPoin_(), hari = hariIniServer_();
  const pilihan = [{ id: 'semua', nama: 'Selama ini' }, { id: 'bulan', nama: 'Bulan ini' }, { id: 'tahun', nama: 'Tahun ini' }].concat(at.periode.filter(function (x) { return x.dari <= hari; }).slice(-6).reverse().map(function (x) { return { id: x.id, nama: x.nama }; }));
  const id = pilihan.some(function (x) { return x.id === p.periode; }) ? p.periode : pilihan.some(function (x) { return x.id === at.papan; }) ? at.papan : 'semua';
  const d = poinPapan_({ periode: id }), saya = d.daftar.filter(function (x) { return x.profilId === s.profil.id; })[0];
  return { periode: d.periode, pilihan: pilihan, jumlah: d.daftar.length, saya: saya ? { peringkat: saya.peringkat, poin: saya.poin } : null,
    daftar: d.daftar.slice(0, 10).map(function (x) { return { peringkat: x.peringkat, nama: Bersama.namaSingkat(x.nama), jenis: x.jenis, poin: x.poin, saya: x.profilId === s.profil.id }; }) };
}
/* agen yang belum aktivasi mengajukan diri menjadi Shahib Travelpreneur */
function portalAjukan_(p, sesi) {
  const s = sesiAnggota_(sesi, true), prof = s.profil, aturan = aturanAnggota_();
  const a = anggotaAktif_(prof.id);
  if (a && a.jenis === 'TRAVELPRENEUR') throw galat_('VALIDATION', 'Anda sudah aktif sebagai Shahib Travelpreneur.');
  if (pengajuanMenunggu_(prof.id, 'TRAVELPRENEUR')) throw galat_('VALIDATION', 'Pengajuan Anda sedang diverifikasi.');
  const bayar = aturan.agenBayar && aturan.biayaTravelpreneur > 0;
  if (bayar && !(p.bukti && p.bukti.data)) throw galat_('VALIDATION', 'Unggah bukti pembayaran terlebih dahulu.', { bukti: 'Bukti bayar wajib.' });
  const buktiId = p.bukti && p.bukti.data ? simpanBukti_('PENGAJUAN', p.bukti.data, p.bukti.mime, prof.id + ' ' + prof.nama + ' bukti bayar', 5 * 1024 * 1024) : '';
  return denganKunci_(function () {
    if (pengajuanMenunggu_(prof.id, 'TRAVELPRENEUR')) throw galat_('VALIDATION', 'Pengajuan Anda sedang diverifikasi.');
    const row = { id: seq_('PJN', 'PJN-', 5), profilId: prof.id, jenis: 'TRAVELPRENEUR', dataPemohon: '', buktiBayarId: buktiId, status: 'MENUNGGU', verifikator: '',
      catatan: String(p.catatan || '').slice(0, 300), dibuat: stempel_(), diubah: Date.now(), sumber: 'PORTAL', oleh: sesi.username, nominal: bayar ? aturan.biayaTravelpreneur : 0,
      diverifikasiPada: '', kodeIti: '' };
    tambah_('Pengajuan', [row]);
    catat_(sesi, 'PENGAJUAN_PORTAL', 'Profil', prof.id, prof.nama + ' mengajukan aktivasi Travelpreneur (' + row.id + ')');
    return { pengajuan: { id: row.id, jenis: row.jenis, status: row.status, dibuat: row.dibuat } };
  });
}

/* ---------------- Formulir Shahib Travelpreneur (pendaftar luar, tanpa login) ---------------- */
function publikInfoDaftar_() {
  const a = aturanAnggota_();
  return { aktif: a.daftarLuarAktif !== false, biaya: a.biayaTravelpreneur, rekeningTujuan: a.biayaTravelpreneur > 0 ? a.rekeningTujuan : null, namaAplikasi: pengaturan_('namaAplikasi') };
}
function publikDaftar_(p) {
  const a = aturanAnggota_();
  if (a.daftarLuarAktif === false) throw galat_('VALIDATION', 'Pendaftaran Travelpreneur sedang ditutup. Hubungi admin Rihlana.');
  if (String(p.situs || '')) return { nomor: 'PJN-00000', pesan: 'Terima kasih.' };          /* jebakan robot: diam-diam diabaikan */
  batasPublik_('daftar', 30);
  const d = p.data || {}, f = {};
  const nama = String(d.nama || '').trim().replace(/\s+/g, ' ');
  if (nama.length < 3 || nama.length > 80) f.nama = 'Nama lengkap 3–80 huruf.';
  const nik = Bersama.normNik(d.nik); if (!Bersama.nikValid(nik)) f.nik = 'NIK harus 16 angka.';
  const hp = Bersama.normHp(d.hp); if (!Bersama.hpValid(hp)) f.hp = 'Nomor HP tidak sah.';
  const jk = Bersama.normJk(d.jk); if (!jk) f.jk = 'Pilih jenis kelamin.';
  const tgl = Bersama.parseTanggal(d.tglLahir); if (!tgl || tgl > hariIniServer_()) f.tglLahir = 'Tanggal lahir tidak sah.';
  if (String(d.tempatLahir || '').trim().length < 2) f.tempatLahir = 'Isi tempat lahir.';
  if (String(d.alamat || '').trim().length < 8) f.alamat = 'Isi alamat lengkap.';
  if (String(d.kabupaten || '').trim().length < 3) f.kabupaten = 'Isi kabupaten/kota.';
  if (d.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(d.email).trim())) f.email = 'Alamat email tidak sah.';
  if (!p.setuju) f.setuju = 'Setujui pernyataan terlebih dahulu.';
  const bayar = a.biayaTravelpreneur > 0;
  if (bayar && !(p.bukti && p.bukti.data)) f.bukti = 'Unggah bukti pembayaran.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  const c = CacheService.getScriptCache();
  if (c.get('dft_' + nik) || c.get('dft_' + hp)) throw galat_('VALIDATION', 'Pengajuan dengan data ini baru saja dikirim. Cek status pengajuan Anda.');
  /* sudah menunggu / sudah anggota? */
  const menunggu = bacaKolom_('Pengajuan', ['dataPemohon', 'status']).some(function (x) { return x.status === 'MENUNGGU' && x.dataPemohon && jsonAman_(x.dataPemohon, {}).nik === nik; });
  if (menunggu) throw galat_('VALIDATION', 'Pengajuan dengan NIK ini sedang diverifikasi. Cek status pengajuan Anda.');
  const profNik = cariSemuaBaris_('Profil', 'nik', nik).map(function (r) { return bacaBaris_('Profil', r); }).filter(function (x) { return x.arsip !== 'YA'; });
  if (profNik.some(function (x) { const g = anggotaAktif_(x.id); return g && g.jenis === 'TRAVELPRENEUR'; })) throw galat_('VALIDATION', 'Data ini sudah terdaftar sebagai Travelpreneur. Hubungi admin Rihlana.');
  const buktiId = bayar ? simpanBukti_('PENGAJUAN', p.bukti.data, p.bukti.mime, nik + ' ' + nama + ' bukti bayar', 5 * 1024 * 1024) : '';
  const data = { nama: nama.toUpperCase(), nik: nik, hp: hp, jk: jk, tempatLahir: String(d.tempatLahir).trim().toUpperCase().slice(0, 60), tglLahir: tgl,
    alamat: String(d.alamat).trim().slice(0, 300), kabupaten: String(d.kabupaten).trim().toUpperCase().slice(0, 60), email: String(d.email || '').trim().toLowerCase().slice(0, 80),
    pekerjaan: String(d.pekerjaan || '').trim().slice(0, 60), pengajak: String(d.pengajak || '').trim().slice(0, 80) };
  return denganKunci_(function () {
    const row = { id: seq_('PJN', 'PJN-', 5), profilId: '', jenis: 'TRAVELPRENEUR', dataPemohon: JSON.stringify(data), buktiBayarId: buktiId, status: 'MENUNGGU',
      verifikator: '', catatan: '', dibuat: stempel_(), diubah: Date.now(), sumber: 'LUAR', oleh: 'publik', nominal: bayar ? a.biayaTravelpreneur : 0, diverifikasiPada: '', kodeIti: '' };
    tambah_('Pengajuan', [row]);
    c.put('dft_' + nik, '1', 600); c.put('dft_' + hp, '1', 600);
    catat_(null, 'PENGAJUAN_LUAR', 'Pengajuan', row.id, data.nama + ' mendaftar sebagai Travelpreneur');
    return { nomor: row.id, pesan: 'Pengajuan Anda diterima dan menunggu verifikasi admin.' };
  });
}
function publikStatus_(p) {
  batasPublik_('status', 60);
  const nomor = String(p.nomor || '').trim().toUpperCase(), hp = Bersama.normHp(p.hp);
  const row = /^PJN-\d{5}$/.test(nomor) ? ambil_('Pengajuan', nomor) : null;
  let cocok = false;
  if (row) {
    const d = jsonAman_(row.dataPemohon, {});
    if (d.hp && d.hp === hp) cocok = true;
    else if (row.profilId) { const pr = ambil_('Profil', row.profilId); cocok = !!(pr && Bersama.normHp(pr.hp) === hp); }
  }
  if (!cocok) throw galat_('NOT_FOUND', 'Pengajuan tidak ditemukan. Periksa nomor pengajuan dan nomor HP.');
  return { nomor: row.id, status: row.status, dibuat: row.dibuat, catatan: row.status === 'DITOLAK' ? row.catatan : '', kodeIti: row.status === 'DISETUJUI' ? row.kodeIti : '' };
}

/* ===== 24_Prospek.gs ===== */
/* =====================================================================
 * 24_Prospek.gs — database mentah / cold prospek (Rilis 7)
 * Calon yang BUKAN berasal dari database jamaah: hasil pameran, iklan,
 * rekomendasi, atau Google Kontak. Di-follow up sampai bersedia, lalu
 * dibuatkan profil jamaah dan dilanjutkan ke Shahib Membership /
 * Travelpreneur lewat alur pengajuan yang sudah ada.
 * ===================================================================== */
const STATUS_PROSPEK = { BELUM: 'Belum dihubungi', DIHUBUNGI: 'Sudah dihubungi', BERSEDIA: 'Bersedia', MENOLAK: 'Menolak / menunda', JAMAAH: 'Sudah jadi jamaah' };
const MINAT_PROSPEK = { MEMBERSHIP: 'Shahib Membership', TRAVELPRENEUR: 'Shahib Travelpreneur', UMRAH: 'Umrah / Haji' };
const SUMBER_PROSPEK = ['Pameran', 'Iklan', 'Rekomendasi', 'Majelis', 'Google Kontak', 'Impor Excel', 'Lainnya'];

function rapikanProspek_(d) {
  const teks = function (v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); };
  return {
    nama: teks(d.nama, 80), hp: d.hp ? (Bersama.normHp(d.hp) || teks(d.hp, 20)) : '', kota: teks(d.kota, 60),
    sumber: teks(d.sumber, 40), minat: MINAT_PROSPEK[d.minat] ? String(d.minat) : '', catatan: teks(d.catatan, 500)
  };
}
function validasiProspek_(o) {
  const f = {};
  if (!o.nama) f.nama = 'Nama wajib diisi.';
  if (o.hp && !Bersama.hpValid(o.hp)) f.hp = 'Nomor HP tidak sah.';
  return f;
}
/* nomor HP yang sudah ada di database jamaah atau prospek lain → ditandai, bukan ditolak */
function hpSudahAda_(hp, kecualiId) {
  if (!Bersama.hpValid(hp)) return '';
  const n = Bersama.normHp(hp);
  const prof = bacaKolom_('Profil', ['id', 'nama', 'hp', 'arsip']).filter(function (p) { return p.arsip !== 'YA' && Bersama.normHp(p.hp) === n; })[0];
  if (prof) return 'JAMAAH:' + prof.id + ':' + prof.nama;
  const pr = bacaKolom_('Prospek', ['id', 'nama', 'hp', 'arsip']).filter(function (x) { return x.arsip !== 'YA' && x.id !== kecualiId && Bersama.normHp(x.hp) === n; })[0];
  return pr ? 'PROSPEK:' + pr.id + ':' + pr.nama : '';
}

function prospekSimpan_(p, sesi) {
  const d = p.data || {}, id = String(d.id || ''), o = rapikanProspek_(d);
  const f = validasiProspek_(o);
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  let lama = null, baru;
  if (id) {
    lama = ambil_('Prospek', id);
    if (!lama) throw galat_('NOT_FOUND', 'Prospek tidak ditemukan.');
    if (lama.profilId) throw galat_('VALIDATION', 'Prospek ini sudah menjadi jamaah ' + lama.profilId + '. Ubah datanya di profil jamaah.');
    baru = Object.assign({}, lama, o);
  } else {
    baru = Object.assign({ id: seq_('PRS', 'PRS-', 4), status: 'BELUM', profilId: '', arsip: '', oleh: sesi.username,
      dibuat: stempel_(), dibuatOleh: sesi.username, imporId: '' }, o);
  }
  baru.diubah = Date.now();
  if (lama) perbarui_('Prospek', baru); else tambah_('Prospek', [baru]);
  catat_(sesi, lama ? 'PROSPEK_UBAH' : 'PROSPEK_BARU', 'Prospek', baru.id, baru.nama, lama ? selisih_(lama, baru, ['nama', 'hp', 'kota', 'sumber', 'minat', 'catatan']) : null);
  return { prospek: bersihkan_(baru), peringatan: hpSudahAda_(baru.hp, baru.id) };
}

/* impor massal (Excel/CSV atau Google Kontak): maksimal 300 baris sekali kirim */
function prospekImpor_(p, sesi) {
  const baris = (p.baris || []).slice(0, 300);
  if (!baris.length) throw galat_('VALIDATION', 'Tidak ada baris untuk diimpor.');
  const imporId = String(p.imporId || uid_('IMP-')).slice(0, 20), sumber = String(p.sumber || 'Impor Excel').slice(0, 40);
  const adaHp = {};
  bacaKolom_('Profil', ['hp', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA' && Bersama.hpValid(x.hp)) adaHp[Bersama.normHp(x.hp)] = 'jamaah'; });
  bacaKolom_('Prospek', ['hp', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA' && Bersama.hpValid(x.hp)) adaHp[Bersama.normHp(x.hp)] = 'prospek'; });
  const now = Date.now(), baru = [], galat = [];
  baris.forEach(function (d, i) {
    const o = rapikanProspek_(Object.assign({ sumber: sumber }, d)), f = validasiProspek_(o), no = d.i != null ? d.i : i;
    if (Object.keys(f).length) { galat.push({ i: no, pesan: Object.keys(f).map(function (k) { return f[k]; }).join(' ') }); return; }
    if (o.hp && adaHp[Bersama.normHp(o.hp)]) { galat.push({ i: no, pesan: 'Nomor HP sudah ada di data ' + adaHp[Bersama.normHp(o.hp)] + '.', lewati: true }); return; }
    if (o.hp) adaHp[Bersama.normHp(o.hp)] = 'prospek';
    baru.push(Object.assign({ id: seq_('PRS', 'PRS-', 4), status: 'BELUM', profilId: '', arsip: '', oleh: sesi.username,
      dibuat: stempel_(), dibuatOleh: sesi.username, diubah: now, imporId: imporId }, o));
  });
  if (baru.length) tambah_('Prospek', baru);
  if (baru.length) catat_(sesi, 'PROSPEK_IMPOR', 'Prospek', imporId, baru.length + ' prospek diimpor dari ' + sumber);
  return { prospek: baru.map(bersihkan_), galat: galat, imporId: imporId };
}

function prospekHapus_(p, sesi) {
  const x = ambil_('Prospek', wajib_(p.id, 'Prospek belum dipilih.'));
  if (!x) throw galat_('NOT_FOUND', 'Prospek tidak ditemukan.');
  const fu = ambilBanyak_('FollowUp', 'prospekId', x.id);
  if (fu.length) hapusBanyak_('FollowUp', 'id', fu.map(function (r) { return r.id; }));
  hapusBanyak_('Prospek', 'id', [x.id]);
  catat_(sesi, 'PROSPEK_HAPUS', 'Prospek', x.id, x.nama + ' dihapus permanen (' + fu.length + ' catatan follow up)', { lama: bersihkan_(x) });
  return { id: x.id, followup: fu.length };
}

/* prospek bersedia → dibuatkan profil jamaah; riwayat follow up ikut pindah */
function prospekKonversi_(p, sesi) {
  const x = ambil_('Prospek', wajib_(p.id, 'Prospek belum dipilih.'));
  if (!x) throw galat_('NOT_FOUND', 'Prospek tidak ditemukan.');
  if (x.profilId) throw galat_('VALIDATION', 'Prospek ini sudah menjadi jamaah ' + x.profilId + '.');
  const d = Object.assign({ nama: x.nama, hp: x.hp, alamat: x.kota, catatan: x.catatan }, p.data || {});
  const hasil = profilSimpan_({ data: d }, sesi);
  const prof = hasil.profil;
  const fu = ambilBanyak_('FollowUp', 'prospekId', x.id);
  if (fu.length) { fu.forEach(function (r) { r.profilId = prof.id; r.diubah = Date.now(); }); perbaruiBanyak_('FollowUp', fu); }
  x.profilId = prof.id; x.status = 'JAMAAH'; x.diubah = Date.now(); x.oleh = sesi.username;
  perbarui_('Prospek', x);
  catat_(sesi, 'PROSPEK_KONVERSI', 'Prospek', x.id, x.nama + ' menjadi jamaah ' + prof.id);
  return { prospek: bersihkan_(x), profil: prof, cek: hasil.cek, followup: fu.map(bersihkan_) };
}

/* ===== 25_Kode.gs ===== */
/* =====================================================================
 * 25_Kode.gs — v2.3.0: kode anggota SFN-SM-00001 / SFN-ST-00001,
 * penyusunan kode untuk anggota lama (pratinjau dulu, aman diulang),
 * dan aktivasi massal dari Excel.
 * - kodeIti  : kunci tetap di database, tidak pernah berubah
 * - kode     : kode yang berlaku sekarang; naik ke Travelpreneur = nomor ST baru
 * - kodeLama : kode yang dipensiunkan (tetap bisa dicari); nomor tidak dipakai ulang
 * - kodeQr   : akhiran acak pada QR kartu supaya kode tidak bisa ditebak
 * ===================================================================== */
const SEQ_KODE = { MEMBERSHIP: 'SM', TRAVELPRENEUR: 'ST' };
const HURUF_QR = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function kodeBaruAktif_() { return prop_('KODE_SMST') === 'YA'; }
/* dipanggil saat pemasangan/pembaruan: tanpa anggota berkode lama, kode baru langsung dipakai */
function kodeSiapkan_() {
  const rows = bacaKolom_('Anggota', ['kodeIti', 'kode', 'kodeLama']), maks = { SM: Number(prop_('SEQ_SM', 0)), ST: Number(prop_('SEQ_ST', 0)) };
  rows.forEach(function (a) {
    (a.kode + ',' + a.kodeLama + ',' + a.kodeIti).split(',').forEach(function (k) { const m = k.match(/^SFN-(S[MT])-(\d+)$/); if (m) maks[m[1]] = Math.max(maks[m[1]], Number(m[2])); });
  });
  const o = {}; if (String(maks.SM) !== prop_('SEQ_SM')) o.SEQ_SM = maks.SM; if (String(maks.ST) !== prop_('SEQ_ST')) o.SEQ_ST = maks.ST;
  if (!kodeBaruAktif_() && rows.every(function (a) { return a.kode; })) o.KODE_SMST = 'YA';
  if (Object.keys(o).length) setProps_(o);
}
/* beri kode baru sesuai jenis; kode sebelumnya dipensiunkan. Dipanggil di dalam kunci. */
function terbitkanKode_(a) {
  pensiunkanKode_(a);
  a.kode = seq_(SEQ_KODE[a.jenis], Bersama.AWALAN_KODE[a.jenis], 5);
  a.kodeQr = acak_(4, HURUF_QR);
}
function pensiunkanKode_(a) {
  const lama = Bersama.kodeAnggota(a), daftar = String(a.kodeLama || '').split(',').filter(Boolean);
  if (lama && daftar.indexOf(lama) < 0) daftar.push(lama);
  a.kodeLama = daftar.join(',');
}
/* cari anggota dari kode apa pun → { a, lama:true bila kode sudah dipensiunkan } */
function anggotaDariKode_(kode) {
  const a = ambil_('Anggota', kode, 'kode') || ambil_('Anggota', kode, 'kodeIti');
  if (a) return { a: a, lama: Bersama.kodeAnggota(a) !== kode };
  const r = bacaKolom_('Anggota', ['kodeLama']).filter(function (x) { return x.kodeLama && x.kodeLama.split(',').indexOf(kode) > -1; })[0];
  return r ? { a: bacaBaris_('Anggota', r._r), lama: true } : null;
}

/* ---------------- penyusunan kode anggota lama ----------------
 * urut tanggal aktivasi, lalu kode lama; anggota nonaktif ikut diberi kode */
function kodeRencana_() {
  const nama = {}; bacaKolom_('Profil', ['id', 'nama']).forEach(function (p) { nama[p.id] = p.nama; });
  const urut = { MEMBERSHIP: Number(prop_('SEQ_SM', 0)), TRAVELPRENEUR: Number(prop_('SEQ_ST', 0)) };
  const rows = bacaSemua_('Anggota').filter(function (a) { return !a.kode; })
    .sort(function (a, b) { const x = a.tanggalAktif || '9999', y = b.tanggalAktif || '9999'; return x < y ? -1 : x > y ? 1 : a.kodeIti < b.kodeIti ? -1 : 1; });
  return { rows: rows, urut: urut, daftar: rows.map(function (a) {
    const j = JENIS_ANGGOTA[a.jenis] ? a.jenis : 'MEMBERSHIP'; urut[j]++;
    return { kodeIti: a.kodeIti, profilId: a.profilId, nama: nama[a.profilId] || a.profilId, jenis: j, status: a.status, tanggalAktif: a.tanggalAktif,
      nomorLama: a.nomorLama, baru: Bersama.AWALAN_KODE[j] + ('0000' + urut[j]).slice(-5) };
  }) };
}
function sidikRencana_(daftar) { return sha256Hex_(Utilities.newBlob(daftar.map(function (x) { return x.kodeIti + '>' + x.baru; }).join(',')).getBytes()).slice(0, 16); }
function kodePratinjau_() {
  const r = kodeRencana_();
  return { aktif: kodeBaruAktif_(), jumlah: r.daftar.length, sidik: sidikRencana_(r.daftar), daftar: r.daftar };
}
function kodeTerapkan_(p, sesi) {
  const r = kodeRencana_();
  if (r.daftar.length && sidikRencana_(r.daftar) !== String(p.sidik || '')) throw galat_('CONFLICT', 'Data anggota berubah sejak pratinjau dibuka. Lihat pratinjau lagi, lalu terapkan.');
  const now = Date.now();
  /* nomor dicatat lebih dulu: bila proses terputus, nomor yang sama tidak akan terpakai dua kali */
  setProps_({ SEQ_SM: r.urut.MEMBERSHIP, SEQ_ST: r.urut.TRAVELPRENEUR });
  r.rows.forEach(function (a, i) { pensiunkanKode_(a); a.jenis = r.daftar[i].jenis; a.kode = r.daftar[i].baru; a.kodeQr = acak_(4, HURUF_QR); a.diubah = now; });
  if (r.rows.length) perbaruiBanyak_('Anggota', r.rows);
  setProp_('KODE_SMST', 'YA');
  catat_(sesi, 'KODE_SUSUN', 'Anggota', '', 'Kode SFN-SM/SFN-ST disusun untuk ' + r.rows.length + ' anggota');
  return { jumlah: r.rows.length, anggota: r.rows.map(bersihkan_) };
}

/* ---------------- aktivasi massal (Excel; pencocokan nama dilakukan di layar, diperiksa lagi di sini) ---------------- */
function anggotaMassal_(p, sesi) {
  const baris = p.baris || [], hasil = [], out = { hasil: hasil, profil: [], anggota: [] }, ids = [];
  if (!baris.length || baris.length > 40) throw galat_('VALIDATION', 'Kirim 1 sampai 40 baris sekali jalan.');
  baris.forEach(function (b) {
    const x = { no: b.no, status: 'OK', pesan: '' };
    try {
      let pid = String(b.profilId || '');
      if (!pid) {
        const d = b.baru || {};
        if (String(d.nama || '').trim().length < 3) throw galat_('VALIDATION', 'Nama minimal 3 huruf.');
        const baru = profilDariPemohon_(d, sesi, { label: b.jenis === 'TRAVELPRENEUR' ? 'AGEN' : '', catatan: 'Dari aktivasi massal' });
        pid = baru.id; out.profil.push(bersihkan_(baru));
      }
      const r = aktivasiInti_(pid, String(b.jenis || ''), { rekeningBsi: b.rekeningBsi, tanggalGabung: b.tanggalGabung, nomorLama: b.nomorLama, catatan: 'Aktivasi massal', tanpaPoin: true }, sesi);
      out.anggota.push(r.anggota); ids.push(pid); x.kode = Bersama.kodeAnggota(r.anggota); x.profilId = pid;
    } catch (e) { if (!e.code) throw e; x.status = 'GAGAL'; x.pesan = e.message; }
    hasil.push(x);
  });
  out.poin = ids.length ? poinAktifkan_(ids) : [];
  catat_(sesi, 'ANGGOTA_MASSAL', 'Anggota', '', 'Aktivasi massal: ' + ids.length + ' berhasil, ' + (hasil.length - ids.length) + ' gagal');
  return out;
}

/* ===== 26_Resepsi.gs ===== */
/* =====================================================================
 * 26_Resepsi.gs — v2.3.0: Meja Resepsionis (peran PANITIA & Operational).
 * Panitia tidak menyalin database: ia hanya menerima daftar ringkas
 * (kode, nama, jenis) untuk tanda instan, dan pencarian dengan HP tersamar.
 * Setiap catatan punya kid (ID dari HP) sehingga antrean offline aman dikirim ulang.
 * ===================================================================== */
function samarHp_(hp) { hp = Bersama.normHp(hp); return hp ? hp.slice(0, 4) + '••••' + hp.slice(-3) : ''; }
/* batas Panitia diatur admin di Pengaturan → Majelis & absensi; Operational bebas */
function aturanPanitia_() {
  const v = Object.assign({ sebelum: 1, sesudah: 1, samarHp: true }, (jsonAman_(pengaturan_('majelis'), {}) || {}).panitia || {});
  return { sebelum: Math.max(0, Number(v.sebelum) || 0), sesudah: Math.max(0, Number(v.sesudah) || 0), samarHp: v.samarHp !== false };
}
function dalamBatasPanitia_(tanggal, hari) { const at = aturanPanitia_(), n = Bersama.selisihHari(hari, tanggal); return n >= -at.sebelum && n <= at.sesudah; }
function agendaResepsi_(id, sesi) {
  const ag = ambil_('Agenda', wajib_(id, 'Agenda belum dipilih.'));
  if (!ag || ag.status === 'BATAL') throw galat_('NOT_FOUND', 'Agenda tidak ditemukan atau dibatalkan.');
  if (sesi.peran === 'PANITIA' && !dalamBatasPanitia_(ag.tanggal, hariIniServer_())) throw galat_('FORBIDDEN', 'Agenda tanggal ' + Bersama.fmtTanggal(ag.tanggal, 'pendek') + ' di luar batas yang dibuka untuk Panitia. Hubungi admin.');
  return ag;
}
function resepsiData_(p, sesi) {
  const hari = hariIniServer_(), out = { hari: hari, nama: sesi.nama };
  out.agenda = bacaSemua_('Agenda').filter(function (a) { if (a.status === 'BATAL') return false; const dekat = dalamBatasPanitia_(a.tanggal, hari); return dekat || (sesi.peran !== 'PANITIA' && (a.id === p.agendaId || Math.abs(Bersama.selisihHari(hari, a.tanggal)) <= 1)); })
    .sort(function (a, b) { const x = Math.abs(Bersama.selisihHari(hari, a.tanggal)), y = Math.abs(Bersama.selisihHari(hari, b.tanggal)); return x - y || (a.waktu < b.waktu ? -1 : 1); }).slice(0, 60)      /* hari ini paling atas */
    .map(function (a) { return { id: a.id, nama: a.nama, jenis: JENIS_AGENDA[a.jenis] || '', tanggal: a.tanggal, jamMulai: String(a.waktu).slice(11, 16), lokasi: a.lokasi, jendela: jendelaAbsen_(a) }; });
  if (!p.agendaId) return out;
  const ag = agendaResepsi_(p.agendaId, sesi), nama = {};
  bacaKolom_('Profil', ['id', 'nama', 'arsip']).forEach(function (x) { if (x.arsip !== 'YA') nama[x.id] = x.nama; });
  /* [profilId, nama, kode, akhiran QR, kode lama, jenis, aktif] */
  out.anggota = bacaSemua_('Anggota').filter(function (a) { return nama[a.profilId]; }).map(function (a) {
    const k = Bersama.kodeAnggota(a);
    return [a.profilId, nama[a.profilId], k, a.kodeQr, [a.kodeLama, a.kodeIti !== k ? a.kodeIti : ''].filter(Boolean).join(','), a.jenis === 'TRAVELPRENEUR' ? 'ST' : 'SM', a.status === 'AKTIF' ? 1 : 0];
  });
  out.hadir = ambilBanyak_('Kehadiran', 'agendaId', ag.id).filter(function (k) { return k.status !== 'BATAL'; }).map(function (k) { return [k.profilId, String(k.waktu).slice(11, 16), k.status === 'MENUNGGU' ? 1 : 0]; });
  return out;
}
/* catat sampai 50 kehadiran sekaligus. items: { kid, kode | profilId | tamu:{nama,hp,pengajak}, cara, waktu(ms), tetap } */
function resepsiCatat_(p, sesi) {
  const items = p.items || [], ag = agendaResepsi_(p.agendaId, sesi);
  if (!items.length || items.length > 50) throw galat_('VALIDATION', 'Kirim 1 sampai 50 kehadiran sekali jalan.');
  const ada = {}, hadir = {}, hpTamu = {}, baru = [], poin = [];
  ambilBanyak_('Kehadiran', 'agendaId', ag.id).forEach(function (k) {
    ada[k.id] = k; if (k.status === 'BATAL') return;
    if (k.profilId) hadir[k.profilId] = k; else if (k.hp) hpTamu[k.hp] = k;
  });
  const hasil = items.map(function (it) {
    const kid = String(it.kid || '');
    if (!/^[A-Z0-9]{12}$/.test(kid)) return { kid: kid, tanda: 'MERAH', pesan: 'Catatan tidak sah.' };
    const id = 'KHD-' + kid, dulu = ada[id];
    if (dulu) return { kid: kid, tanda: 'HIJAU', nama: dulu.profilId ? (ambil_('Profil', dulu.profilId) || {}).nama || '' : jsonAman_(dulu.dataTamu, {}).nama || '', jam: String(dulu.waktu).slice(11, 16), pesan: 'Sudah tersimpan' };
    /* waktu dari HP dipakai bila masih di tanggal agenda (antrean yang terlambat terkirim) */
    let waktu = stempel_(); const w = Number(it.waktu);
    if (w && w <= Date.now() + 120000) { const s = Utilities.formatDate(new Date(w), TZ, 'yyyy-MM-dd HH:mm:ss'); if (s.slice(0, 10) === ag.tanggal) waktu = s; }
    const row = { id: id, agendaId: ag.id, profilId: '', waktu: waktu, cara: 'MANUAL', jarak: 0, fotoId: '', status: 'SAH', diubah: Date.now(), hp: '', dataTamu: '', akurasi: 0,
      oleh: sesi.username, catatan: '', sumber: 'RESEPSIONIS', pengajak: '' };
    try {
      let prof = null, catatan = '';
      if (it.tamu) {
        const nama = String(it.tamu.nama || '').trim().replace(/\s+/g, ' ').toUpperCase().slice(0, 80), hp = Bersama.normHp(it.tamu.hp), f = {};
        if (nama.length < 3) f.nama = 'Nama minimal 3 huruf.';
        if (!Bersama.hpValid(hp)) f.hp = 'Nomor HP tidak sah.';
        if (Object.keys(f).length) throw galat_('VALIDATION', f.nama || f.hp, f);
        if (hpTamu[hp]) return { kid: kid, tanda: 'KUNING', nama: nama, jam: String(hpTamu[hp].waktu).slice(11, 16), pesan: 'Nomor ini sudah tercatat' };
        if (!it.tetap) {
          const calon = cariSemuaBaris_('Profil', 'hp', hp).map(function (r) { return bacaBaris_('Profil', r); }).filter(function (x) { return x.arsip !== 'YA'; });
          if (calon.length) return { kid: kid, tanda: 'TANYA', pesan: 'Nomor ini sudah terdaftar', calon: calon.slice(0, 5).map(function (x) { return { profilId: x.id, nama: x.nama }; }) };
        }
        /* kode pengajak yang salah tidak menahan tamu masuk saat antrean dikirim belakangan */
        if (it.tamu.pengajak) { try { row.pengajak = pengajakDariKode_(it.tamu.pengajak, ''); } catch (e) { if (!it.tetap) throw e; catatan = 'Kode pengajak tidak dikenal: ' + String(it.tamu.pengajak).slice(0, 30); } }
        Object.assign(row, { cara: 'TAMU', status: 'MENUNGGU', hp: hp, dataTamu: JSON.stringify({ nama: nama }), catatan: catatan });
        hpTamu[hp] = row; baru.push(row);
        return { kid: kid, tanda: 'HIJAU', nama: nama, jam: waktu.slice(11, 16), pesan: 'Tamu baru tercatat', tamu: true };
      }
      let pid = String(it.profilId || '');
      if (!pid) { const k = profilDariKode_(it.kode); pid = k.profilId; catatan = k.catatan; row.cara = it.cara === 'NFC' ? 'NFC' : 'KARTU'; }
      prof = ambil_('Profil', pid);
      if (!prof || prof.arsip === 'YA') throw galat_('NOT_FOUND', 'Data orang ini tidak ditemukan.');
      const agt = anggotaAktif_(prof.id), info = { kid: kid, profilId: prof.id, nama: prof.nama, kode: Bersama.kodeAnggota(agt), jenis: agt ? agt.jenis : '' };
      if (hadir[prof.id]) return Object.assign(info, { tanda: 'KUNING', jam: String(hadir[prof.id].waktu).slice(11, 16), pesan: 'Sudah absen pukul ' + String(hadir[prof.id].waktu).slice(11, 16) });
      row.profilId = prof.id; row.catatan = catatan; hadir[prof.id] = row; row._prof = prof; baru.push(row);
      return Object.assign(info, { tanda: 'HIJAU', jam: waktu.slice(11, 16), pesan: catatan || 'Tercatat hadir' });
    } catch (e) {
      if (!e.code) throw e;
      return { kid: kid, tanda: 'MERAH', pesan: e.message, fields: e.fields };
    }
  });
  if (baru.length) {
    tambah_('Kehadiran', baru);
    baru.forEach(function (row) { if (!row._prof) return; const pn = poinHadir_(row, row._prof); if (pn) poin.push(pn); });
    catat_(sesi, 'HADIR_RESEPSIONIS', 'Agenda', ag.id, baru.length + ' kehadiran di ' + ag.nama);
  }
  return { hasil: hasil, jumlah: Object.keys(hadir).length + Object.keys(hpTamu).length };
}
/* cari orang untuk absen manual: nama, nomor HP, atau kode; nomor HP disamarkan kecuali admin membukanya */
function resepsiCari_(p) {
  const q = Bersama.normTeks(p.q || '').toUpperCase(), angka = String(p.q || '').replace(/\D/g, '');
  if (q.length < 3) throw galat_('VALIDATION', 'Ketik minimal 3 huruf.');
  const agt = {}, samar = aturanPanitia_().samarHp; bacaSemua_('Anggota').forEach(function (a) { agt[a.profilId] = a; });
  const out = [];
  bacaKolom_('Profil', ['id', 'nama', 'hp', 'kabupaten', 'arsip']).forEach(function (x) {
    if (x.arsip === 'YA') return;
    const a = agt[x.id], n = Bersama.normTeks(x.nama).toUpperCase(), pos = n.indexOf(q);
    const kena = pos > -1 || (angka.length >= 4 && String(x.hp).indexOf(angka) > -1) || (a && (Bersama.kodeAnggota(a) + ',' + a.kodeLama).indexOf(q) > -1);
    if (kena) out.push({ profilId: x.id, nama: x.nama, hp: samar ? samarHp_(x.hp) : Bersama.fmtHp(x.hp), kota: x.kabupaten, kode: a && a.status === 'AKTIF' ? Bersama.kodeAnggota(a) : '', u: pos === 0 ? 0 : pos > 0 ? 1 : 2 });
  });
  out.sort(function (a, b) { return a.u - b.u || (a.nama < b.nama ? -1 : 1); });
  return { daftar: out.slice(0, 15), lagi: Math.max(0, out.length - 15) };
}

/* ===== 27_UltahWa.gs ===== */
/* =====================================================================
 * 27_UltahWa.gs — v2.3.0: ucapan ulang tahun otomatis lewat Fonnte.
 * Bawaan MATI. Pemicu harian menyusun antrean (AntrianNotif), pengiriman
 * dilakukan prosesAntrianWa dengan jeda acak agar nomor tidak diblokir.
 * Satu orang satu ucapan per tahun; yang sudah dikirimi manual dilewati.
 * ===================================================================== */
function aturanUltahWa_() {
  const d = jsonAman_(PENGATURAN_BAWAAN.ultahWa[0], {}), o = Object.assign({}, d, jsonAman_(pengaturan_('ultahWa'), {}) || {});
  o.template = (Array.isArray(o.template) ? o.template : []).filter(function (x) { return String(x || '').trim(); });
  if (!o.template.length) o.template = [pengaturan_('ucapanUltah')];
  return o;
}
function isiUcapan_(teks, p) { return Bersama.isiTemplate(teks, { sapaan: Bersama.sapaan(p), nama: Bersama.judul(p.nama), usia: p.usia }); }
/* daftar hari ini beserta alasan yang dilewati (tanpa menulis apa pun) */
function ultahRencana_(hari) {
  const at = aturanUltahWa_(), th = hari.slice(0, 4), list = daftarUltah_(hari, 0), out = [];
  if (!list.length) return out;
  const riw = {}, grup = {}; bacaKolom_('Grup', ['id', 'tanggal', 'arsip']).forEach(function (g) { if (g.arsip !== 'YA') grup[g.id] = g.tanggal; });
  const profil = {}; bacaKolom_('Profil', ['id', 'label', 'anggotaMajelis', 'optOut']).forEach(function (x) { profil[x.id] = x; });
  const pakaiLabel = at.penerima === 'LABEL', agt = {};
  if (pakaiLabel) {
    bacaKolom_('Peserta', ['profilId', 'grupId', 'peran']).forEach(function (s) { if (grup[s.grupId] !== undefined) (riw[s.profilId] = riw[s.profilId] || []).push({ tanggal: grup[s.grupId], peran: s.peran }); });
    bacaKolom_('Anggota', ['profilId', 'jenis', 'status']).forEach(function (a) { if (a.status === 'AKTIF') agt[a.profilId] = a; });
  }
  const manual = {}; bacaKolom_('TugasSelesai', ['kunci']).forEach(function (x) { const m = String(x.kunci).split('|'); if (m[0] === 'ultah' && m[2] === hari) manual[m[1]] = m[3]; });
  const antre = {}; bacaKolom_('AntrianNotif', ['refId', 'status']).forEach(function (x) { if (x.status !== 'LEWATI') antre[x.refId] = 1; });
  list.forEach(function (p, i) {
    const x = profil[p.id] || {}, o = { profilId: p.id, nama: p.nama, hp: Bersama.normHp(p.hp), refId: 'ULTAH|' + p.id + '|' + th, lewat: '' };
    if (pakaiLabel) { const lab = Bersama.labelAnggota(Bersama.labelProfil(x, riw[p.id] || [], hari), agt[p.id]); if (!lab.some(function (l) { return (at.label || []).indexOf(l) > -1; })) return; }
    if (antre[o.refId]) return;                                   /* sudah masuk antrean atau terkirim tahun ini */
    if (!Bersama.hpValid(p.hp)) o.lewat = 'Nomor HP belum ada atau tidak sah';
    else if (x.optOut === 'YA') o.lewat = 'Tidak bersedia menerima pesan otomatis';
    else if (manual[p.id]) o.lewat = 'Sudah dikirimi ucapan secara manual';
    o.pesan = isiUcapan_(at.template[(Number(hari.replace(/-/g, '')) + i) % at.template.length], p);
    out.push(o);
  });
  return out;
}
/* pemicu harian (jam diatur admin) */
function ultahWaHarian() { pemicu_('ultahWaHarian', ultahWaHarian_); }
function ultahWaHarian_() {
  const at = aturanUltahWa_(); if (!at.aktif || !waSiap_()) return;
  const hari = hariIniServer_();
  denganKunci_(function () {
    const lewatDulu = {}; bacaKolom_('AntrianNotif', ['refId', 'status']).forEach(function (x) { if (x.status === 'LEWATI') lewatDulu[x.refId] = 1; });
    const list = ultahRencana_(hari).filter(function (o) { return !(o.lewat && lewatDulu[o.refId]); });
    if (!list.length) return;
    tambah_('AntrianNotif', list.map(function (o) {
      return { id: uid_('ANT-'), kanal: 'WA', tujuan: o.lewat ? '' : Bersama.hp62(o.hp), nama: o.nama, pesan: o.pesan, refId: o.refId, status: o.lewat ? 'LEWATI' : 'ANTRI', percobaan: 0,
        respon: o.lewat, dibuat: stempel_(), dikirim: '', oleh: 'otomatis', jadwal: '' };
    }));
    /* tanda di Beranda & halaman Ulang Tahun semua staf, supaya tidak dikirim dua kali */
    const kirim = list.filter(function (o) { return !o.lewat; });
    if (kirim.length) {
      setProp_('ANTRIAN_ADA', '1');
      tambah_('TugasSelesai', kirim.map(function (o) { return { kunci: 'ultah|' + o.profilId + '|' + hari + '|otomatis', user: 'otomatis', waktu: stempel_(), diubah: Date.now() }; }));
    }
    catat_(null, 'ULTAH_WA', 'AntrianNotif', '', 'Ucapan ulang tahun otomatis: ' + kirim.length + ' diantrekan, ' + (list.length - kirim.length) + ' dilewati');
  });
}
function aturPemicuUltah_() {
  const at = aturanUltahWa_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'ultahWaHarian') ScriptApp.deleteTrigger(t); });
  if (at.aktif) ScriptApp.newTrigger('ultahWaHarian').timeBased().everyDays(1).atHour(Number(at.jam) || 8).inTimezone(TZ).create();
}

/* ---------------- untuk layar Ulang Tahun & Pengaturan ---------------- */
function ultahWaInfo_() {
  const hari = hariIniServer_(), at = aturanUltahWa_();
  return { aktif: !!at.aktif, siap: waSiap_(), hari: hari, rencana: ultahRencana_(hari).map(function (o) { return { profilId: o.profilId, nama: o.nama, lewat: o.lewat }; }) };
}
function ultahWaUji_(p, sesi) {
  if (!prop_('FONNTE_TOKEN')) throw galat_('VALIDATION', 'Isi token Fonnte terlebih dahulu di Pengaturan → WhatsApp otomatis.');
  const hp = Bersama.normHp(p.hp); if (!Bersama.hpValid(hp)) throw galat_('VALIDATION', 'Nomor HP uji tidak sah.', { hp: 'Nomor HP tidak sah.' });
  const teks = String(p.pesan || aturanUltahWa_().template[0]).slice(0, 2000);
  const r = fonnteKirim_(Bersama.hp62(hp), isiUcapan_(teks, { nama: 'Fulanah binti Fulan', jk: 'P', usia: 40 }));
  catat_(sesi, 'ULTAH_WA_UJI', 'Pengaturan', 'ultahWa', (r.ok ? 'Berhasil' : 'Gagal') + ' kirim uji ucapan ke ' + Bersama.fmtHp(hp));
  if (!r.ok) throw galat_('VALIDATION', 'Fonnte menolak: ' + r.respon);
  return { terkirim: true };
}
/* riwayat antrean WhatsApp (jenis: awalan refId, mis. ULTAH atau KLAIM) */
function waRiwayat_(p) {
  const awal = String(p.jenis || '').replace(/[^A-Z]/g, ''), st = String(p.status || ''), hal = Math.max(0, Number(p.halaman) || 0);
  const rows = bacaSemua_('AntrianNotif').filter(function (x) { return (!awal || String(x.refId).indexOf(awal + '|') === 0) && (!st || x.status === st); }).reverse();
  const n = { ANTRI: 0, TERKIRIM: 0, GAGAL: 0, LEWATI: 0 };
  bacaKolom_('AntrianNotif', ['refId', 'status']).forEach(function (x) { if (!awal || String(x.refId).indexOf(awal + '|') === 0) n[x.status] = (n[x.status] || 0) + 1; });
  return { jumlah: n, total: rows.length, baris: rows.slice(hal * 50, hal * 50 + 50).map(function (x) { return { id: x.id, nama: x.nama, tujuan: x.tujuan ? samarHp_('0' + String(x.tujuan).slice(2)) : '', status: x.status, respon: x.respon, dibuat: x.dibuat, dikirim: x.dikirim, percobaan: x.percobaan, refId: x.refId, pesan: x.pesan }; }) };
}
function waUlang_(p, sesi) {
  if (!waSiap_()) throw galat_('VALIDATION', 'Nyalakan pengiriman WhatsApp lewat Fonnte terlebih dahulu.');
  const x = ambil_('AntrianNotif', wajib_(p.id, 'Pesan belum dipilih.'));
  if (!x) throw galat_('NOT_FOUND', 'Pesan tidak ditemukan.');
  if (x.status === 'ANTRI') throw galat_('VALIDATION', 'Pesan ini masih dalam antrean.');
  if (x.status === 'TERKIRIM' && !p.paksa) throw galat_('VALIDATION', 'Pesan ini sudah terkirim.');
  const pid = String(x.refId).split('|')[1], prof = /^(ULTAH|KLAIM)\|/.test(x.refId) ? ambil_('Profil', pid) : null, hp = prof ? Bersama.normHp(prof.hp) : '0' + String(x.tujuan).slice(2);
  if (!Bersama.hpValid(hp)) throw galat_('VALIDATION', 'Lengkapi nomor HP ' + x.nama + ' terlebih dahulu.');
  if (prof && prof.optOut === 'YA') throw galat_('VALIDATION', x.nama + ' tidak bersedia menerima pesan otomatis.');
  x.tujuan = Bersama.hp62(hp); x.status = 'ANTRI'; x.percobaan = 0; x.respon = ''; x.dikirim = '';
  perbarui_('AntrianNotif', x); setProp_('ANTRIAN_ADA', '1');
  catat_(sesi, 'WA_ULANG', 'AntrianNotif', x.id, 'Kirim ulang pesan ke ' + x.nama);
  return { id: x.id, status: 'ANTRI' };
}

/* ===== 28_Tautan.gs ===== */
/* =====================================================================
 * 28_Tautan.gs — v2.3.0: magic link & kartu NFC Portal Anggota.
 * Token = HMAC(profil | versi) dengan kunci MAGIC_SECRET di Script Properties,
 * jadi token tidak pernah disimpan di Sheets: yang disimpan hanya sidiknya (SHA-256).
 * Ganti/cabut = versi naik atau status DICABUT; sesi yang sudah terbuka ikut berakhir.
 * Token tidak pernah ditulis ke Log.
 * ===================================================================== */
function magicSecret_() { let s = prop_('MAGIC_SECRET'); if (!s) { s = acak_(64); setProp_('MAGIC_SECRET', s); } return s; }
function tokenTautan_(profilId, versi) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('tautan|' + profilId + '|' + versi, magicSecret_())).replace(/=+$/, '').slice(0, 40);
}
function sidikTautan_(token) { return sha256Hex_(Utilities.newBlob(String(token)).getBytes()); }
function aturanPortal_() { return Object.assign({}, jsonAman_(PENGATURAN_BAWAAN.portal[0], {}), jsonAman_(pengaturan_('portal'), {}) || {}); }
function pecahTautan_(teks) { const m = String(teks || '').match(/(?:\/k\/|[#?&]k[=\/])([\w-]{20,})/) || String(teks || '').match(/^([\w-]{40})$/); return m ? m[1] : ''; }
function tautanBersih_(t) { const x = bersihkan_(t); delete x.sidik; return x; }

/* token → { t: baris, anggota } atau galat. Dipakai portal dan Meja Resepsionis. */
function tautanDariToken_(token) {
  const t = token ? ambil_('TautanPortal', sidikTautan_(token), 'sidik') : null;
  if (!t || !samaAman_(tokenTautan_(t.profilId, t.versi), token)) throw galat_('AUTH_GAGAL', 'Tautan atau kartu ini tidak berlaku. Mintalah yang baru ke admin Rihlana.');
  if (t.status !== 'AKTIF') { aktivitas_(t.profilId, 'GAGAL_MASUK', 'Tautan sudah dicabut'); throw galat_('AUTH_GAGAL', 'Tautan ini sudah dicabut. Hubungi admin Rihlana.'); }
  const a = anggotaAktif_(t.profilId);
  if (!a) { aktivitas_(t.profilId, 'GAGAL_MASUK', 'Keanggotaan nonaktif'); throw galat_('AUTH_GAGAL', 'Keanggotaan sedang nonaktif. Hubungi admin Rihlana.'); }
  return { t: t, anggota: a };
}

/* ---------------- dikelola Operational ---------------- */
function tautanBuat_(p, sesi) {
  const ids = (p.profilIds || []).filter(function (x, i, a) { return x && a.indexOf(x) === i; });
  if (!ids.length || ids.length > 300) throw galat_('VALIDATION', 'Pilih 1 sampai 300 anggota.');
  const aktif = {}, ada = {}; bacaKolom_('Anggota', ['profilId', 'status']).forEach(function (a) { if (a.status === 'AKTIF') aktif[a.profilId] = 1; });
  bacaSemua_('TautanPortal').forEach(function (t) { ada[t.profilId] = t; });
  const baru = [], ubah = [], now = Date.now(); let lewat = 0;
  ids.forEach(function (pid) {
    if (!aktif[pid]) { lewat++; return; }
    const x = ada[pid]; if (x && x.status === 'AKTIF') return;
    const versi = x ? Number(x.versi) + 1 : 1, isi = { versi: versi, sidik: sidikTautan_(tokenTautan_(pid, versi)), status: 'AKTIF', dibuat: stempel_(), oleh: sesi.username, diubah: now };
    if (x) ubah.push(Object.assign(x, isi)); else baru.push(Object.assign({ profilId: pid, kartu: '', kartuPada: '', terakhirDipakai: '' }, isi));
  });
  if (lewat && !baru.length && !ubah.length && ids.length === 1) throw galat_('VALIDATION', 'Magic link hanya untuk anggota aktif.');
  if (baru.length) tambah_('TautanPortal', baru);
  if (ubah.length) perbaruiBanyak_('TautanPortal', ubah);
  if (baru.length + ubah.length) catat_(sesi, 'TAUTAN_BUAT', ids.length === 1 ? 'Profil' : 'Portal', ids.length === 1 ? ids[0] : '', 'Magic link dibuat untuk ' + (baru.length + ubah.length) + ' anggota');
  return { tautanPortal: baru.concat(ubah).map(tautanBersih_), jumlah: baru.length + ubah.length, lewat: lewat };
}
function tautanAmbil_(pid) { const t = ambil_('TautanPortal', wajib_(pid, 'Anggota belum dipilih.')); if (!t) throw galat_('NOT_FOUND', 'Magic link belum dibuat.'); return t; }
/* hanya Operational yang menerima token, untuk disalin atau ditulis ke kartu */
function tautanSalin_(p, sesi) {
  const t = tautanAmbil_(p.profilId); if (t.status !== 'AKTIF') throw galat_('VALIDATION', 'Magic link sudah dicabut. Buat yang baru.');
  catat_(sesi, p.kartu ? 'TAUTAN_TULIS' : 'TAUTAN_SALIN', 'Profil', t.profilId, p.kartu ? 'Menyiapkan penulisan kartu NFC' : 'Magic link disalin');
  return { token: tokenTautan_(t.profilId, t.versi) };
}
function tautanGanti_(p, sesi) {
  const t = tautanAmbil_(p.profilId);
  if (!anggotaAktif_(t.profilId)) throw galat_('VALIDATION', 'Magic link hanya untuk anggota aktif.');
  t.versi = Number(t.versi) + 1; t.sidik = sidikTautan_(tokenTautan_(t.profilId, t.versi)); t.status = 'AKTIF'; t.dibuat = stempel_(); t.oleh = sesi.username; t.diubah = Date.now();
  if (t.kartu === 'AKTIF') t.kartu = 'DICABUT';
  perbarui_('TautanPortal', t); catat_(sesi, 'TAUTAN_GANTI', 'Profil', t.profilId, 'Magic link diganti, tautan dan kartu lama tidak berlaku');
  return { tautanPortal: [tautanBersih_(t)] };
}
function tautanCabut_(p, sesi) {
  const t = tautanAmbil_(p.profilId); if (t.status === 'DICABUT') throw galat_('VALIDATION', 'Magic link sudah dicabut.');
  t.status = 'DICABUT'; if (t.kartu === 'AKTIF') t.kartu = 'DICABUT'; t.diubah = Date.now();
  perbarui_('TautanPortal', t); catat_(sesi, 'TAUTAN_CABUT', 'Profil', t.profilId, 'Magic link dan kartu dicabut');
  return { tautanPortal: [tautanBersih_(t)] };
}
/* dipanggil setelah Web NFC berhasil menulis kartu */
function tautanKartu_(p, sesi) {
  const t = tautanAmbil_(p.profilId); if (t.status !== 'AKTIF') throw galat_('VALIDATION', 'Magic link sudah dicabut.');
  t.kartu = 'AKTIF'; t.kartuPada = stempel_(); t.diubah = Date.now();
  perbarui_('TautanPortal', t); catat_(sesi, 'TAUTAN_KARTU', 'Profil', t.profilId, 'Kartu NFC ditulis');
  return { tautanPortal: [tautanBersih_(t)] };
}

/* ---------------- masuk portal lewat tautan atau kartu ---------------- */
function portalTautan_(p) {
  batasPublik_('ptautan', 120);
  if (aturanPortal_().tautanAktif === false) throw galat_('AUTH_GAGAL', 'Masuk lewat tautan sedang dimatikan. Gunakan nomor HP dan password.');
  const x = tautanDariToken_(pecahTautan_(p.k)), prof = ambil_('Profil', x.t.profilId);
  if (!prof || prof.arsip === 'YA') throw galat_('AUTH_GAGAL', 'Data Anda tidak ditemukan. Hubungi admin Rihlana.');
  const nfc = !!p.c, u = { username: 'agt:' + prof.id, peran: 'ANGGOTA', nama: prof.nama, profilId: prof.id, jam: SESI_ANGGOTA_JAM, tautan: x.t.versi, lewat: nfc ? 'NFC' : 'LINK' };
  denganKunci_(function () {
    const t = ambil_('TautanPortal', prof.id); if (!t) return;
    /* kartu yang ditulis dengan aplikasi lain ikut dikenali begitu dipakai */
    if (nfc && t.kartu !== 'AKTIF') { t.kartu = 'AKTIF'; t.kartuPada = t.kartuPada || stempel_(); }
    t.terakhirDipakai = stempel_(); t.diubah = Date.now(); perbarui_('TautanPortal', t);
  });
  aktivitas_(prof.id, nfc ? 'MASUK_NFC' : 'MASUK_LINK', '', p.perangkat);
  return { token: buatSesi_(u), pengguna: { nama: prof.nama, profilId: prof.id, wajibGanti: false, terbatas: true } };
}
/* sesi dari tautan: masukkan password untuk membuka data pribadi */
function portalBuka_(p, sesi) {
  const pid = sesi.profilId, akun = ambil_('AkunPortal', pid), c = CacheService.getScriptCache();
  if (!akun || akun.aktif !== 'YA') throw galat_('VALIDATION', 'Password portal Anda belum dibuat. Mintalah ke admin Rihlana.', { password: 'Belum ada password.' });
  const kGagal = 'pgagal_' + akun.hp, gagal = Number(c.get(kGagal) || 0);
  if (gagal >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.');
  if (!samaAman_(hashPass_(String(p.password || ''), akun.salt), akun.hash)) {
    c.put(kGagal, String(gagal + 1), 900); aktivitas_(pid, 'GAGAL_MASUK', 'Password salah', p.perangkat);
    throw galat_('VALIDATION', 'Password salah.' + (gagal + 1 >= 5 ? ' Dikunci 15 menit.' : ''), { password: 'Password salah.' });
  }
  c.remove(kGagal); aktivitas_(pid, 'MASUK_SANDI', 'Membuka data pribadi', p.perangkat);
  const u = { username: 'agt:' + pid, peran: 'ANGGOTA', nama: sesi.nama, profilId: pid, wajibGanti: akun.wajibGanti === 'YA', jam: SESI_ANGGOTA_JAM };
  return { token: buatSesi_(u), pengguna: { nama: sesi.nama, profilId: pid, wajibGanti: u.wajibGanti } };
}

/* ===== 29_Tugas.gs ===== */
/* =====================================================================
 * 29_Tugas.gs — v2.3.0: Tugas Poin (dibuat Operational, dikerjakan anggota di
 * portal, diverifikasi satu per satu atau massal) dan "Ajak taklim" otomatis.
 * Poin tugas : refId TUGAS|<kirimId> · ajak taklim : refId AJAK|<profil yang diajak>
 * ===================================================================== */
const JENIS_TUGAS = { FOTO: 'Kirim foto', VIDEO: 'Kirim video', FOLLOW: 'Follow Instagram', AJAK: 'Ajak taklim', BAGIKAN: 'Bagikan postingan', LAIN: 'Lainnya' };
const BUKTI_TUGAS = { FOTO: 1, TAUTAN: 1, USERNAME: 1, TEKS: 1 };
const KATEGORI_ANGGOTA = { '': 1, MEMBERSHIP: 1, TRAVELPRENEUR: 1 };

function bulat_(v, min, maks) { const n = Number(String(v === undefined || v === null ? '' : v).replace(/\./g, '')); return isFinite(n) && Math.floor(n) === n && n >= min && n <= maks ? n : null; }
function tautanSah_(v) { return /^https?:\/\/[^\s<>"']{4,500}$/i.test(String(v || '')); }
function periodeForm_(d, f) {
  const m = d.mulai ? Bersama.parseTanggal(d.mulai) : '', s = d.selesai ? Bersama.parseTanggal(d.selesai) : '';
  if (d.mulai && !m) f.mulai = 'Tanggal tidak sah.'; if (d.selesai && !s) f.selesai = 'Tanggal tidak sah.'; if (m && s && s < m) f.selesai = 'Harus sesudah tanggal mulai.';
  return { mulai: m || '', selesai: s || '' };
}
function sedangTampil_(x, hari) { return x.status === 'AKTIF' && (!x.mulai || x.mulai <= hari) && (!x.selesai || x.selesai >= hari); }

/* ---------------- CRUD Tugas (Operational) ---------------- */
function tugasSimpan_(p, sesi) {
  const d = p.data || {}, f = {}, per = periodeForm_(d, f), judul = String(d.judul || '').trim();
  if (judul.length < 3 || judul.length > 120) f.judul = 'Judul 3 sampai 120 huruf.';
  if (!JENIS_TUGAS[d.jenis]) f.jenis = 'Pilih jenis tugas.';
  const poin = bulat_(d.poin, 1, 100000), kuota = bulat_(d.kuota || 0, 0, 100000), batas = bulat_(d.batasAnggota === '' || d.batasAnggota === undefined ? 1 : d.batasAnggota, 0, 1000);
  if (poin === null) f.poin = 'Isi angka 1 sampai 100.000.'; if (kuota === null) f.kuota = 'Isi angka, 0 = tanpa batas.'; if (batas === null) f.batasAnggota = 'Isi angka, 0 = tanpa batas.';
  if (!KATEGORI_ANGGOTA[d.kategori || '']) f.kategori = 'Pilih kategori.';
  const bukti = d.jenis === 'AJAK' ? [] : String(d.bukti || '').split(',').filter(function (x) { return BUKTI_TUGAS[x]; });
  if (d.jenis !== 'AJAK' && !bukti.length) f.bukti = 'Pilih minimal satu bentuk bukti.';
  if (d.tautan && !tautanSah_(d.tautan)) f.tautan = 'Tautan harus diawali https://';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  const isi = { judul: judul, jenis: d.jenis, deskripsi: String(d.deskripsi || '').trim().slice(0, 1500), poin: poin, mulai: per.mulai, selesai: per.selesai, kuota: kuota, batasAnggota: batas, kategori: d.kategori || '',
    bukti: bukti.join(','), tautan: String(d.tautan || '').trim(), otomatis: d.jenis === 'AJAK' || d.otomatis === 'YA' ? 'YA' : '', status: d.status === 'AKTIF' ? 'AKTIF' : d.status === 'ARSIP' ? 'ARSIP' : 'DRAF', urutan: bulat_(d.urutan || 0, 0, 999) || 0, diubah: Date.now() };
  let row = d.id ? ambil_('Tugas', d.id) : null;
  if (d.id && !row) throw galat_('NOT_FOUND', 'Tugas tidak ditemukan.');
  if (row) { Object.assign(row, isi); perbarui_('Tugas', row); } else { row = Object.assign({ id: seq_('TGS', 'TGS-', 4), dibuat: stempel_(), oleh: sesi.username }, isi); tambah_('Tugas', [row]); }
  catat_(sesi, d.id ? 'TUGAS_UBAH' : 'TUGAS_BARU', 'Tugas', row.id, row.judul + ' (' + row.poin + ' poin, ' + row.status + ')');
  return { tugasPoin: [bersihkan_(row)] };
}
function tugasHapus_(p, sesi) {
  const row = ambil_('Tugas', wajib_(p.id, 'Tugas belum dipilih.')); if (!row) throw galat_('NOT_FOUND', 'Tugas tidak ditemukan.');
  if (ambilBanyak_('TugasKirim', 'tugasId', row.id).length) throw galat_('VALIDATION', 'Tugas ini sudah pernah dikerjakan anggota. Pindahkan ke Arsip supaya riwayat poinnya tetap ada.');
  hapusBanyak_('Tugas', 'id', [row.id]); catat_(sesi, 'TUGAS_HAPUS', 'Tugas', row.id, row.judul);
  return { hapus: { Tugas: [row.id] } };
}
/* setujui / tolak satu atau banyak kiriman; alasan wajib saat menolak */
function tugasPutuskan_(p, sesi) {
  const ids = (p.ids || []).filter(function (x, i, a) { return x && a.indexOf(x) === i; }), setuju = !!p.setuju, alasan = String(p.alasan || '').trim().slice(0, 300);
  if (!ids.length || ids.length > 100) throw galat_('VALIDATION', 'Pilih 1 sampai 100 kiriman.');
  if (!setuju && alasan.length < 5) throw galat_('VALIDATION', 'Tuliskan alasan penolakan.', { alasan: 'Alasan wajib diisi (minimal 5 huruf).' });
  const peta = {}; ids.forEach(function (i) { peta[i] = 1; });
  const rows = (ids.length > 3 ? bacaSemua_('TugasKirim') : ids.map(function (i) { return ambil_('TugasKirim', i); }).filter(Boolean)).filter(function (x) { return peta[x.id] && x.status === 'MENUNGGU'; });
  if (!rows.length) throw galat_('VALIDATION', 'Kiriman ini sudah diputuskan.');
  const tugas = {}, now = Date.now(), poin = [];
  rows.forEach(function (x) {
    x.status = setuju ? 'DISETUJUI' : 'DITOLAK'; x.alasan = setuju ? '' : alasan; x.verifikator = sesi.username; x.diverifikasiPada = stempel_(); x.diubah = now;
    if (setuju) { const t = tugas[x.tugasId] || (tugas[x.tugasId] = ambil_('Tugas', x.tugasId) || {}); poin.push(barisPoinTugas_(x, 'TUGAS|' + x.id, t.judul, sesi.username)); }
  });
  perbaruiBanyak_('TugasKirim', rows); if (poin.length) tambah_('Poin', poin);
  catat_(sesi, setuju ? 'TUGAS_SETUJU' : 'TUGAS_TOLAK', 'TugasKirim', rows.length === 1 ? rows[0].id : '', rows.length + ' kiriman ' + (setuju ? 'disetujui' : 'ditolak: ' + alasan.slice(0, 80)));
  return { tugasKirim: rows.map(bersihkan_), poin: poin.map(bersihkan_), jumlah: rows.length };
}
function barisPoinTugas_(x, ref, judul, oleh, sumber) {
  const hari = hariIniServer_();
  return { id: uid_('PON-'), profilId: x.profilId, sumber: sumber || 'TUGAS', jumlah: Number(x.poin) || 0, status: 'AKTIF', tanggal: hari, refId: ref, diubah: Date.now(), keterangan: String(judul || 'Tugas poin').slice(0, 80), aktifPada: hari, oleh: oleh || 'sistem' };
}

/* ---------------- portal: daftar tugas & kiriman ---------------- */
function kirimMenurutTugas_() {
  const per = {}; bacaKolom_('TugasKirim', ['tugasId', 'profilId', 'status']).forEach(function (x) { if (x.status !== 'MENUNGGU' && x.status !== 'DISETUJUI') return; const o = per[x.tugasId] = per[x.tugasId] || { n: 0, orang: {} }; o.n++; o.orang[x.profilId] = (o.orang[x.profilId] || 0) + 1; });
  return per;
}
/* alasan tugas tidak bisa dikerjakan ('' = bisa) */
function halanganTugas_(t, a, hitung, hari) {
  const o = hitung || { n: 0, orang: {} }, n = o.orang[a.profilId] || 0;
  if (!sedangTampil_(t, hari)) return 'Tugas ini sudah ditutup.';
  if (t.kategori && t.kategori !== a.jenis) return 'Tugas ini khusus ' + JENIS_ANGGOTA[t.kategori] + '.';
  if (Number(t.batasAnggota) && n >= Number(t.batasAnggota)) return n > 1 ? 'Sudah ' + n + ' kali dikerjakan.' : 'Sudah Anda kerjakan.';
  if (Number(t.kuota) && o.n >= Number(t.kuota)) return 'Kuota sudah penuh.';
  return '';
}
function portalTugas_(p, sesi) {
  const s = sesiAnggota_(sesi), a = anggotaAktif_(s.profil.id); if (!a) return { anggota: false, daftar: [], kiriman: [] };
  const hari = hariIniServer_(), hit = kirimMenurutTugas_(), semua = bacaSemua_('Tugas'), nama = {}; semua.forEach(function (t) { nama[t.id] = t.judul; });
  const daftar = semua.filter(function (t) { return sedangTampil_(t, hari) && (!t.kategori || t.kategori === a.jenis); })
    .sort(function (x, y) { return x.urutan - y.urutan || (x.id < y.id ? 1 : -1); }).map(function (t) {
      const h = hit[t.id] || { n: 0, orang: {} };
      return { id: t.id, judul: t.judul, jenis: t.jenis, deskripsi: t.deskripsi, poin: t.poin, selesai: t.selesai, bukti: t.bukti, tautan: t.tautan, sisaKuota: Number(t.kuota) ? Math.max(0, t.kuota - h.n) : null,
        kali: h.orang[s.profil.id] || 0, batas: t.batasAnggota, halangan: halanganTugas_(t, a, h, hari) };
    });
  const kiriman = ambilBanyak_('TugasKirim', 'profilId', s.profil.id).sort(function (x, y) { return x.dibuat < y.dibuat ? 1 : -1; }).slice(0, 40)
    .map(function (x) { return { id: x.id, judul: nama[x.tugasId] || 'Tugas', poin: x.poin, status: x.status, alasan: x.alasan, dibuat: x.dibuat }; });
  return { anggota: true, daftar: daftar, kiriman: kiriman, kodePengajak: Bersama.kodeAnggota(a) };
}
function portalTugasKirim_(p, sesi) {
  batasPublik_('ptugas', 200);
  const s = sesiAnggota_(sesi), pid = s.profil.id, a = anggotaAktif_(pid); if (!a) throw galat_('FORBIDDEN', 'Tugas poin hanya untuk anggota aktif.');
  const t = ambil_('Tugas', wajib_(p.tugasId, 'Tugas belum dipilih.')); if (!t || t.jenis === 'AJAK') throw galat_('NOT_FOUND', 'Tugas tidak ditemukan.');
  const h0 = halanganTugas_(t, a, kirimMenurutTugas_()[t.id], hariIniServer_()); if (h0) throw galat_('VALIDATION', h0);
  const butuh = t.bukti.split(','), d = p.data || {}, isi = {}, f = {};
  if (butuh.indexOf('TAUTAN') > -1) { isi.tautan = String(d.tautan || '').trim(); if (!tautanSah_(isi.tautan)) f.tautan = 'Tempel tautan yang diawali https://'; }
  if (butuh.indexOf('USERNAME') > -1) { isi.username = String(d.username || '').trim().replace(/^@/, '').toLowerCase(); if (!/^[a-z0-9._]{2,30}$/.test(isi.username)) f.username = 'Isi username tanpa spasi, mis. namaanda.'; }
  if (butuh.indexOf('TEKS') > -1) { isi.teks = String(d.teks || '').trim().slice(0, 1000); if (isi.teks.length < 5) f.teks = 'Tuliskan keterangan (minimal 5 huruf).'; }
  if (butuh.indexOf('FOTO') > -1 && !(p.foto && p.foto.data)) f.foto = 'Pilih foto atau tangkapan layar.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Lengkapi isian yang ditandai.', f);
  const fotoId = butuh.indexOf('FOTO') > -1 ? simpanBukti_('TUGAS', p.foto.data, p.foto.mime, t.id + ' ' + pid + ' ' + s.profil.nama, 5 * 1024 * 1024) : '';
  const hasil = denganKunci_(function () {
    const h = halanganTugas_(ambil_('Tugas', t.id), a, kirimMenurutTugas_()[t.id], hariIniServer_()); if (h) throw galat_('VALIDATION', h);
    /* username atau tautan yang sama tidak bisa dipakai dua kali untuk tugas yang sama */
    const kembar = (isi.username || isi.tautan) && ambilBanyak_('TugasKirim', 'tugasId', t.id).some(function (x) { const y = jsonAman_(x.data, {}); return x.status !== 'DITOLAK' && x.status !== 'BATAL' && ((isi.username && y.username === isi.username) || (isi.tautan && y.tautan === isi.tautan)); });
    if (kembar) throw galat_('VALIDATION', 'Bukti yang sama sudah pernah dikirim untuk tugas ini.');
    const oto = t.otomatis === 'YA', row = { id: seq_('TKR', 'TKR-', 6), tugasId: t.id, profilId: pid, data: JSON.stringify(isi), fotoId: fotoId, poin: t.poin, status: oto ? 'DISETUJUI' : 'MENUNGGU', alasan: '', verifikator: oto ? 'otomatis' : '',
      diverifikasiPada: oto ? stempel_() : '', dibuat: stempel_(), diubah: Date.now() };
    tambah_('TugasKirim', [row]); if (oto) tambah_('Poin', [barisPoinTugas_(row, 'TUGAS|' + row.id, t.judul, 'otomatis')]);
    return { status: row.status, poin: row.poin };
  });
  aktivitas_(pid, 'KIRIM_TUGAS', t.judul, p.perangkat);
  return hasil;
}

/* ---------------- ajak taklim otomatis ----------------
 * Orang yang diajak absen sah untuk pertama kali → pengajak (anggota aktif) mendapat poin dari tugas "Ajak taklim" yang sedang tampil. */
function ajakTaklim_(k, prof) {
  if (!k.pengajak || !k.profilId || k.pengajak === k.profilId || k.status !== 'SAH') return null;
  const ref = 'AJAK|' + k.profilId; if (cariBaris_('Poin', 'refId', ref)) return null;
  if (ambilBanyak_('Kehadiran', 'profilId', k.profilId).some(function (x) { return x.id !== k.id && x.status === 'SAH'; })) return null;
  const a = anggotaAktif_(k.pengajak); if (!a) return null;
  const hari = hariIniServer_(), hit = kirimMenurutTugas_();
  const t = bacaSemua_('Tugas').filter(function (x) { return x.jenis === 'AJAK' && !halanganTugas_(x, a, hit[x.id], hari); }).sort(function (x, y) { return y.poin - x.poin; })[0]; if (!t) return null;
  const row = { id: seq_('TKR', 'TKR-', 6), tugasId: t.id, profilId: k.pengajak, data: JSON.stringify({ diajak: k.profilId, nama: prof.nama, kehadiranId: k.id }), fotoId: '', poin: t.poin, status: 'DISETUJUI', alasan: '', verifikator: 'otomatis',
    diverifikasiPada: stempel_(), dibuat: stempel_(), diubah: Date.now() };
  tambah_('TugasKirim', [row]);
  const pn = barisPoinTugas_(row, ref, 'Mengajak ' + prof.nama + ' ke majelis', 'otomatis', 'AJAK'); tambah_('Poin', [pn]);
  return bersihkan_(pn);
}
/* kehadiran dibatalkan → poin ajakan yang berasal dari kehadiran itu ikut batal */
function ajakBatal_(k) {
  const r = k.profilId ? cariBaris_('Poin', 'refId', 'AJAK|' + k.profilId) : 0; if (!r) return null;
  const pn = bacaBaris_('Poin', r), x = ambilBanyak_('TugasKirim', 'profilId', pn.profilId).filter(function (y) { return y.status === 'DISETUJUI' && jsonAman_(y.data, {}).kehadiranId === k.id; })[0]; if (!x) return null;
  x.status = 'BATAL'; x.alasan = 'Kehadiran dibatalkan'; x.diubah = Date.now(); perbarui_('TugasKirim', x);
  /* refId dilepas supaya ajakan bisa dihitung lagi pada kehadiran berikutnya */
  pn.status = 'BATAL'; pn.refId = 'AJAKBATAL|' + pn.id; pn.diubah = Date.now(); perbarui_('Poin', pn);
  return bersihkan_(pn);
}

/* ===== 30_Klaim.gs ===== */
/* =====================================================================
 * 30_Klaim.gs — v2.3.0: Katalog Klaim & penukaran poin.
 * Alur: Diajukan → Disetujui → Diproses / Dikirim / Siap diambil → Selesai,
 * atau Ditolak / Dibatalkan (poin dan stok kembali).
 * Poin dipotong saat diajukan (baris negatif, refId KLAIM|<id>); saat ditolak
 * atau dibatalkan barisnya dibatalkan sehingga saldo kembali.
 * ===================================================================== */
const JENIS_HADIAH = { BARANG: 'Barang', VOUCHER: 'Voucher potongan umrah', LAYANAN: 'Layanan', TIKET: 'Tiket event' };
const STATUS_KLAIM = { DIAJUKAN: 'Diajukan', DISETUJUI: 'Disetujui', DIPROSES: 'Diproses', DIKIRIM: 'Dikirim', SIAP: 'Siap diambil', SELESAI: 'Selesai', DITOLAK: 'Ditolak', DIBATALKAN: 'Dibatalkan' };
const ALUR_KLAIM = { DIAJUKAN: ['DISETUJUI', 'DITOLAK', 'DIBATALKAN'], DISETUJUI: ['DIPROSES', 'DIKIRIM', 'SIAP', 'SELESAI', 'DIBATALKAN'], DIPROSES: ['DIKIRIM', 'SIAP', 'SELESAI', 'DIBATALKAN'], DIKIRIM: ['SELESAI', 'DIBATALKAN'], SIAP: ['SELESAI', 'DIBATALKAN'] };
const CARA_SERAH = { AMBIL: 'Ambil di kantor', KIRIM: 'Dikirim', DIGITAL: 'Voucher digital' };
function klaimHidup_(s) { return s !== 'DITOLAK' && s !== 'DIBATALKAN'; }
function aturanKlaim_() { const o = Object.assign({}, jsonAman_(PENGATURAN_BAWAAN.klaim[0], {}), jsonAman_(pengaturan_('klaim'), {}) || {}); if (!Array.isArray(o.cara) || !o.cara.length) o.cara = ['AMBIL']; return o; }
function stokHabis_(h) { return h.stok !== '' && Number(h.stok) <= 0; }

/* ---------------- Katalog (Operational) ---------------- */
function hadiahSimpan_(p, sesi) {
  const d = p.data || {}, f = {}, per = periodeForm_(d, f), nama = String(d.nama || '').trim();
  if (nama.length < 3 || nama.length > 100) f.nama = 'Nama 3 sampai 100 huruf.';
  if (!JENIS_HADIAH[d.jenis]) f.jenis = 'Pilih jenis.';
  const poin = bulat_(d.poin, 1, 10000000), nilai = bulat_(d.nilaiRp || 0, 0, 1000000000), stok = d.stok === '' || d.stok === undefined || d.stok === null ? '' : bulat_(d.stok, 0, 100000), batas = bulat_(d.batasAnggota || 0, 0, 1000), masa = bulat_(d.masaVoucher || 180, 1, 1095);
  if (poin === null) f.poin = 'Isi angka poin.'; if (nilai === null) f.nilaiRp = 'Isi angka rupiah.'; if (stok === null) f.stok = 'Isi angka, atau kosongkan bila tanpa batas.'; if (batas === null) f.batasAnggota = 'Isi angka, 0 = tanpa batas.'; if (masa === null) f.masaVoucher = 'Isi 1 sampai 1.095 hari.';
  if (d.jenis === 'VOUCHER' && !nilai) f.nilaiRp = 'Nilai potongan wajib diisi.'; if (!KATEGORI_ANGGOTA[d.kategori || '']) f.kategori = 'Pilih kategori.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  if (d.id && !ambil_('Hadiah', d.id)) throw galat_('NOT_FOUND', 'Hadiah tidak ditemukan.');
  const g = p.gambar && p.gambar.data ? unggahPublik_('HADIAH', p.gambar, nama, { 'image/jpeg': 'jpg', 'image/png': 'png' }, 5 * 1024 * 1024) : null;
  return denganKunci_(function () {
    const isi = { nama: nama, jenis: d.jenis, deskripsi: String(d.deskripsi || '').trim().slice(0, 1000), syarat: String(d.syarat || '').trim().slice(0, 1000), poin: poin, nilaiRp: nilai, stok: stok, kategori: d.kategori || '', batasAnggota: batas, mulai: per.mulai, selesai: per.selesai,
      otomatis: d.otomatis === 'YA' ? 'YA' : '', masaVoucher: masa, status: d.status === 'AKTIF' ? 'AKTIF' : 'DRAF', urutan: bulat_(d.urutan || 0, 0, 999) || 0, diubah: Date.now() };
    let row = d.id ? ambil_('Hadiah', d.id) : null; const lama = row && g ? row.gambarId : ''; if (g) isi.gambarId = g.id;
    if (row) { Object.assign(row, isi); perbarui_('Hadiah', row); } else { row = Object.assign({ id: seq_('HDH', 'HDH-', 4), gambarId: '', dibuat: stempel_(), oleh: sesi.username }, isi); tambah_('Hadiah', [row]); }
    if (lama) buangBerkas_(lama, 'HADIAH');
    catat_(sesi, d.id ? 'HADIAH_UBAH' : 'HADIAH_BARU', 'Hadiah', row.id, row.nama + ' (' + row.poin + ' poin, ' + row.status + ')');
    return { hadiah: [bersihkan_(row)], pesan: g ? g.pesan : '' };
  });
}
function hadiahHapus_(p, sesi) {
  const row = ambil_('Hadiah', wajib_(p.id, 'Hadiah belum dipilih.')); if (!row) throw galat_('NOT_FOUND', 'Hadiah tidak ditemukan.');
  if (ambilBanyak_('Klaim', 'hadiahId', row.id).length) throw galat_('VALIDATION', 'Hadiah ini sudah pernah diklaim. Ubah statusnya menjadi Draf supaya tidak tampil lagi.');
  hapusBanyak_('Hadiah', 'id', [row.id]); buangBerkas_(row.gambarId, 'HADIAH'); catat_(sesi, 'HADIAH_HAPUS', 'Hadiah', row.id, row.nama);
  return { hapus: { Hadiah: [row.id] } };
}

/* ---------------- portal: katalog, ajukan, batalkan ---------------- */
function hitungKlaim_(rows, hadiahId, bulan) {
  return { punya: rows.filter(function (x) { return x.hadiahId === hadiahId && klaimHidup_(x.status); }).length, bulan: rows.filter(function (x) { return klaimHidup_(x.status) && String(x.dibuat).slice(0, 7) === bulan; }).length };
}
/* alasan hadiah belum bisa ditukar ('' = bisa) */
function halanganKlaim_(h, a, saldo, milik, aturan, hari) {
  if (!aturan.aktif) return 'Penukaran poin sedang ditutup.';
  if (!sedangTampil_(h, hari)) return 'Hadiah ini sudah tidak tersedia.';
  if (h.kategori && h.kategori !== a.jenis) return 'Khusus ' + JENIS_ANGGOTA[h.kategori] + '.';
  if (stokHabis_(h)) return 'Stok habis.';
  const n = hitungKlaim_(milik, h.id, hari.slice(0, 7));
  if (Number(h.batasAnggota) && n.punya >= Number(h.batasAnggota)) return 'Batas ' + h.batasAnggota + ' kali per anggota sudah tercapai.';
  if (Number(aturan.batasBulan) && n.bulan >= Number(aturan.batasBulan)) return 'Batas ' + aturan.batasBulan + ' klaim per bulan sudah tercapai.';
  if (saldo < Number(h.poin)) return 'Kurang ' + (Number(h.poin) - saldo).toLocaleString('id-ID') + ' poin lagi.';
  return '';
}
function klaimPortal_(x) {
  return { id: x.id, nama: x.namaHadiah, jenis: x.jenis, poin: x.poin, nilaiRp: x.nilaiRp, status: x.status, cara: x.cara, resi: x.resi, voucher: x.voucher, voucherSampai: x.voucherSampai, dipakaiPada: x.dipakaiPada, alasan: x.alasan, catatan: x.catatan, dibuat: x.dibuat,
    riwayat: jsonAman_(x.riwayat, []).map(function (r) { return { w: r.w, s: r.s, ket: r.ket || '' }; }) };
}
function portalHadiah_(p, sesi) {
  const s = sesiAnggota_(sesi), a = anggotaAktif_(s.profil.id); if (!a) return { anggota: false, daftar: [], klaim: [] };
  const hari = hariIniServer_(), aturan = aturanKlaim_(), r = ringkasPoin_(a.profilId), milik = ambilBanyak_('Klaim', 'profilId', a.profilId);
  return { anggota: true, aktif: !!aturan.aktif, cara: aturan.cara, saldo: { tersedia: r.tersedia, ditahan: milik.filter(function (x) { return x.status === 'DIAJUKAN'; }).reduce(function (n, x) { return n + Number(x.poin); }, 0), akanHangus: r.akanHangus, tglHangus: r.tglHangus },
    daftar: bacaSemua_('Hadiah').filter(function (h) { return sedangTampil_(h, hari) && (!h.kategori || h.kategori === a.jenis); }).sort(function (x, y) { return x.urutan - y.urutan || x.poin - y.poin; })
      .map(function (h) { return { id: h.id, nama: h.nama, jenis: h.jenis, deskripsi: h.deskripsi, syarat: h.syarat, poin: h.poin, nilaiRp: h.nilaiRp, stok: h.stok === '' ? null : Number(h.stok), selesai: h.selesai, gambarId: h.gambarId, masaVoucher: h.masaVoucher, halangan: halanganKlaim_(h, a, r.tersedia, milik, aturan, hari) }; }),
    klaim: milik.sort(function (x, y) { return x.dibuat < y.dibuat ? 1 : -1; }).slice(0, 30).map(klaimPortal_) };
}
function portalKlaim_(p, sesi) {
  batasPublik_('pklaim', 100);
  const s = sesiAnggota_(sesi), a = anggotaAktif_(s.profil.id); if (!a) throw galat_('FORBIDDEN', 'Penukaran poin hanya untuk anggota aktif.');
  const aturan = aturanKlaim_(), hari = hariIniServer_(), alamat = String(p.alamat || '').trim().slice(0, 400);
  const hasil = denganKunci_(function () {
    const h = ambil_('Hadiah', wajib_(p.hadiahId, 'Hadiah belum dipilih.')); if (!h) throw galat_('NOT_FOUND', 'Hadiah tidak ditemukan.');
    const digital = h.jenis === 'VOUCHER', cara = digital ? 'DIGITAL' : String(p.cara || '');
    if (!digital && (cara === 'DIGITAL' || aturan.cara.indexOf(cara) < 0)) throw galat_('VALIDATION', 'Pilih cara menerima hadiah.', { cara: 'Pilih salah satu.' });
    if (cara === 'KIRIM' && alamat.length < 12) throw galat_('VALIDATION', 'Isi alamat pengiriman lengkap.', { alamat: 'Isi alamat lengkap.' });
    const milik = ambilBanyak_('Klaim', 'profilId', a.profilId), hl = halanganKlaim_(h, a, ringkasPoin_(a.profilId).tersedia, milik, aturan, hari); if (hl) throw galat_('VALIDATION', hl);
    const oto = h.otomatis === 'YA' || aturan.persetujuan === false, row = { id: seq_('KLM', 'KLM-', 5), profilId: a.profilId, hadiahId: h.id, namaHadiah: h.nama, jenis: h.jenis, poin: h.poin, nilaiRp: h.nilaiRp, status: 'DIAJUKAN', cara: cara, alamat: cara === 'KIRIM' ? alamat : '', resi: '',
      voucher: '', voucherSampai: '', dipakaiPada: '', dipakaiGrup: '', buktiId: '', catatan: String(p.catatan || '').trim().slice(0, 300), alasan: '', riwayat: '[]', dibuat: stempel_(), oleh: sesi.username, diubah: Date.now() };
    langkahKlaim_(row, 'DIAJUKAN', 'anggota', '');
    if (h.stok !== '') { h.stok = Number(h.stok) - 1; h.diubah = Date.now(); perbarui_('Hadiah', h); }
    if (oto) setujuiKlaim_(row, h, 'otomatis');
    tambah_('Klaim', [row]);
    tambah_('Poin', [{ id: uid_('PON-'), profilId: a.profilId, sumber: 'KLAIM', jumlah: -Number(h.poin), status: 'AKTIF', tanggal: hari, refId: 'KLAIM|' + row.id, diubah: Date.now(), keterangan: h.nama.slice(0, 80), aktifPada: hari, oleh: 'sistem' }]);
    return klaimPortal_(row);
  });
  aktivitas_(a.profilId, 'KLAIM', hasil.nama, p.perangkat);
  return { klaim: hasil };
}
function portalKlaimBatal_(p, sesi) {
  const s = sesiAnggota_(sesi);
  const n = denganKunci_(function () {
    const x = ambil_('Klaim', wajib_(p.id, 'Klaim belum dipilih.')); if (!x || x.profilId !== s.profil.id) throw galat_('NOT_FOUND', 'Klaim tidak ditemukan.');
    if (x.status !== 'DIAJUKAN') throw galat_('VALIDATION', 'Klaim ini sudah diproses. Hubungi admin untuk membatalkan.');
    batalkanKlaim_(x, 'DIBATALKAN', 'anggota', 'Dibatalkan anggota'); return x.namaHadiah;
  });
  aktivitas_(s.profil.id, 'BATAL_KLAIM', n, p.perangkat);
  return { ok: true };
}

/* ---------------- proses klaim ---------------- */
function langkahKlaim_(x, status, oleh, ket) { const r = jsonAman_(x.riwayat, []); r.push({ w: stempel_(), s: status, oleh: oleh, ket: String(ket || '').slice(0, 200) }); x.riwayat = JSON.stringify(r.slice(-20)); x.status = status; x.diubah = Date.now(); }
/* voucher langsung mendapat kode unik dan siap dipakai */
function setujuiKlaim_(x, h, oleh) {
  langkahKlaim_(x, 'DISETUJUI', oleh, '');
  if (x.jenis !== 'VOUCHER') return;
  const pakai = {}; bacaKolom_('Klaim', ['voucher']).forEach(function (k) { if (k.voucher) pakai[k.voucher] = 1; });
  do { x.voucher = 'Rihlana-VC-' + acak_(6, HURUF_QR); } while (pakai[x.voucher]);
  x.voucherSampai = Bersama.tambahHari(hariIniServer_(), Number((h || {}).masaVoucher) || 180);
  langkahKlaim_(x, 'SIAP', oleh, 'Voucher terbit');
}
/* poin dan stok kembali. Dipanggil di dalam kunci. */
function batalkanKlaim_(x, status, oleh, alasan) {
  x.alasan = String(alasan || '').slice(0, 300); langkahKlaim_(x, status, oleh, x.alasan); perbarui_('Klaim', x);
  const pn = poinBatalRef_('KLAIM|' + x.id), h = ambil_('Hadiah', x.hadiahId);
  if (h && h.stok !== '') { h.stok = Number(h.stok) + 1; h.diubah = Date.now(); perbarui_('Hadiah', h); }
  return { poin: pn ? [pn] : [], hadiah: h ? [bersihkan_(h)] : [] };
}
function klaimUbah_(p, sesi) {
  const ke = String(p.status || ''), alasan = String(p.alasan || '').trim(), resi = String(p.resi || '').trim().slice(0, 60);
  if (!STATUS_KLAIM[ke]) throw galat_('VALIDATION', 'Status tidak dikenal.');
  if ((ke === 'DITOLAK' || ke === 'DIBATALKAN') && alasan.length < 5) throw galat_('VALIDATION', 'Tuliskan alasannya.', { alasan: 'Alasan wajib diisi (minimal 5 huruf).' });
  const x0 = ambil_('Klaim', wajib_(p.id, 'Klaim belum dipilih.')); if (!x0) throw galat_('NOT_FOUND', 'Klaim tidak ditemukan.');
  const buktiId = ke === 'SELESAI' && p.bukti && p.bukti.data ? simpanBukti_('KLAIM', p.bukti.data, p.bukti.mime, x0.id + ' bukti serah', 5 * 1024 * 1024) : '';
  const out = denganKunci_(function () {
    const x = ambil_('Klaim', x0.id); if ((ALUR_KLAIM[x.status] || []).indexOf(ke) < 0) throw galat_('CONFLICT', 'Klaim ini sudah berstatus ' + STATUS_KLAIM[x.status] + '. Muat ulang halaman.');
    if (x.jenis === 'VOUCHER' && ke !== 'DISETUJUI' && ke !== 'DITOLAK' && ke !== 'DIBATALKAN') throw galat_('VALIDATION', 'Voucher diselesaikan lewat tombol "Tandai sudah dipakai".');
    let lain = {};
    if (ke === 'DISETUJUI') setujuiKlaim_(x, ambil_('Hadiah', x.hadiahId), sesi.username);
    else if (ke === 'DITOLAK' || ke === 'DIBATALKAN') lain = batalkanKlaim_(x, ke, sesi.username, alasan);
    else { if (ke === 'DIKIRIM') { if (!resi) throw galat_('VALIDATION', 'Isi nomor resi atau nama kurir.', { resi: 'Wajib diisi.' }); x.resi = resi; } if (buktiId) x.buktiId = buktiId; langkahKlaim_(x, ke, sesi.username, ke === 'DIKIRIM' ? resi : String(p.ket || '')); }
    if (ke !== 'DITOLAK' && ke !== 'DIBATALKAN') perbarui_('Klaim', x);
    catat_(sesi, 'KLAIM_' + ke, 'Klaim', x.id, x.namaHadiah + ' · ' + STATUS_KLAIM[x.status] + (alasan ? ': ' + alasan.slice(0, 80) : ''));
    kabarKlaim_(x, sesi);
    return Object.assign({ klaim: [bersihkan_(x)] }, lain);
  });
  return out;
}
function klaimVoucher_(p, sesi) {
  const x = ambil_('Klaim', wajib_(p.id, 'Klaim belum dipilih.')); if (!x || x.jenis !== 'VOUCHER') throw galat_('NOT_FOUND', 'Voucher tidak ditemukan.');
  if (x.status !== 'SIAP' || !x.voucher) throw galat_('VALIDATION', x.dipakaiPada ? 'Voucher ini sudah dipakai ' + Bersama.fmtTanggal(x.dipakaiPada.slice(0, 10)) + '.' : 'Voucher ini tidak bisa dipakai.');
  if (x.voucherSampai < hariIniServer_() && !p.tetap) throw galat_('KEDALUWARSA', 'Masa berlaku voucher habis ' + Bersama.fmtTanggal(x.voucherSampai) + '.');
  const g = ambil_('Grup', wajib_(p.grupId, 'Pilih grup keberangkatannya.')); if (!g) throw galat_('NOT_FOUND', 'Grup tidak ditemukan.');
  x.dipakaiPada = stempel_(); x.dipakaiGrup = g.id; langkahKlaim_(x, 'SELESAI', sesi.username, 'Dipakai untuk ' + g.nama); perbarui_('Klaim', x);
  catat_(sesi, 'VOUCHER_PAKAI', 'Klaim', x.id, x.voucher + ' dipakai untuk ' + g.nama);
  return { klaim: [bersihkan_(x)] };
}
/* kabar WhatsApp ke anggota (bila dinyalakan di Pengaturan → Klaim poin) */
function kabarKlaim_(x, sesi) {
  if (!aturanKlaim_().notifWa || !waSiap_()) return;
  const p = ambil_('Profil', x.profilId); if (!p || p.optOut === 'YA' || !Bersama.hpValid(p.hp)) return;
  const isi = { DISETUJUI: 'disetujui dan sedang kami siapkan.', DIPROSES: 'sedang diproses.', DIKIRIM: 'sudah dikirim. Resi/kurir: ' + x.resi + '.', SIAP: x.voucher ? 'disetujui. Kode voucher: *' + x.voucher + '*, berlaku sampai ' + Bersama.fmtTanggal(x.voucherSampai) + '.' : 'sudah siap diambil di kantor Rihlana.',
    SELESAI: 'sudah selesai. Jazakumullahu khairan.', DITOLAK: 'belum dapat kami setujui: ' + x.alasan + ' Poin Anda sudah kembali.', DIBATALKAN: 'dibatalkan: ' + x.alasan + ' Poin Anda sudah kembali.' }[x.status]; if (!isi) return;
  tambah_('AntrianNotif', [{ id: uid_('ANT-'), kanal: 'WA', tujuan: Bersama.hp62(p.hp), nama: p.nama, refId: 'KLAIM|' + p.id + '|' + x.id + '|' + x.status, status: 'ANTRI', percobaan: 0, respon: '', dibuat: stempel_(), dikirim: '', oleh: sesi.username, jadwal: '',
    pesan: Bersama.isiTemplate(pengaturan_('sapaanWa'), { sapaan: Bersama.sapaan(p), nama: Bersama.judul(p.nama) }).trim() + '\n\nKlaim ' + x.namaHadiah + ' (' + x.id + ') ' + isi }]);
  setProp_('ANTRIAN_ADA', '1');
}

/* ===== 31_Aktivitas.gs ===== */
/* =====================================================================
 * 31_Aktivitas.gs — v2.3.0: catatan aktivitas anggota di portal.
 * Hanya kejadian penting: masuk (password/tautan/kartu), gagal masuk, unduh,
 * kirim tugas, klaim, ganti password. Diarsipkan per bulan sesuai masa simpan.
 * ===================================================================== */
const JENIS_AKTIVITAS = { MASUK_SANDI: 'Masuk dengan password', MASUK_LINK: 'Masuk lewat magic link', MASUK_NFC: 'Tempel kartu NFC', GAGAL_MASUK: 'Gagal masuk', GANTI_SANDI: 'Ganti password',
  UNDUH_KARTU: 'Unduh kartu anggota', UNDUH_MATERI: 'Unduh materi', KIRIM_TUGAS: 'Kirim tugas', KLAIM: 'Mengajukan klaim', BATAL_KLAIM: 'Membatalkan klaim' };
/* satu baris, tidak boleh menggagalkan aksi utamanya. perangkat = teks singkat dari HP, mis. "Android · Chrome" */
function aktivitas_(profilId, jenis, ket, perangkat) {
  if (!profilId || !JENIS_AKTIVITAS[jenis]) return;
  try {
    sh_('Aktivitas').appendRow(keBaris_(hdr_('Aktivitas'), { id: uid_('AKT-'), waktu: stempel_(), profilId: profilId, jenis: jenis, ket: String(ket || '').slice(0, 120),
      perangkat: String(perangkat || '').replace(/[^\w .·\/-]/g, '').slice(0, 40) }));
    CacheService.getScriptCache().put('akt_rev', String(Date.now()), 21600);
  } catch (e) { console.error('Aktivitas gagal: ' + e.message); }
}
/* unduhan dilaporkan portal; unduhan yang sama dalam 10 menit dicatat sekali */
function portalCatat_(p, sesi) {
  const s = sesiAnggota_(sesi), jenis = p.jenis === 'MATERI' ? 'UNDUH_MATERI' : 'UNDUH_KARTU', c = CacheService.getScriptCache();
  let ket = String(p.ket || '').slice(0, 60);
  if (jenis === 'UNDUH_MATERI') { const m = ambil_('Materi', String(p.id || '')); if (!m) return { ok: true }; ket = m.judul; }
  const k = 'akt_' + s.profil.id + '_' + jenis + '_' + String(p.id || '').slice(0, 40);
  if (c.get(k)) return { ok: true }; c.put(k, '1', 600);
  aktivitas_(s.profil.id, jenis, ket, p.perangkat);
  return { ok: true };
}
/* linimasa semua anggota atau satu anggota (Operational & Direktur) */
function aktivitasDaftar_(p) {
  const n = jumlahBaris_('Aktivitas'), ukuran = 60, hal = Math.max(0, Number(p.halaman) || 0); let rows;
  if (!n) return { baris: [], total: 0, lagi: false };
  if (p.profilId) rows = cariSemuaBaris_('Aktivitas', 'profilId', p.profilId).map(function (r) { return bacaBaris_('Aktivitas', r); });
  else { const h = hdr_('Aktivitas'), awal = Math.max(2, n + 2 - 5000); rows = sh_('Aktivitas').getRange(awal, 1, n + 2 - awal, h.list.length).getValues().map(function (r) { return keObj_(h, r); }); }
  const pilih = p.jenis === 'MASUK' ? /^MASUK_/ : p.jenis === 'UNDUH' ? /^UNDUH_/ : p.jenis === 'KLAIM' ? /KLAIM$/ : p.jenis === 'GAGAL' ? /^GAGAL/ : p.jenis === 'TUGAS' ? /TUGAS$/ : null;
  if (pilih) rows = rows.filter(function (x) { return pilih.test(x.jenis); });
  if (p.ids) { const peta = {}; [].concat(p.ids).slice(0, 500).forEach(function (i) { peta[i] = 1; }); rows = rows.filter(function (x) { return peta[x.profilId]; }); }
  rows.sort(function (a, b) { return a.waktu < b.waktu ? 1 : a.waktu > b.waktu ? -1 : 0; });
  return { baris: rows.slice(hal * ukuran, (hal + 1) * ukuran).map(function (x) { return { id: x.id, waktu: x.waktu, profilId: x.profilId, jenis: x.jenis, nama: JENIS_AKTIVITAS[x.jenis] || x.jenis, ket: x.ket, perangkat: x.perangkat }; }),
    total: rows.length, lagi: rows.length > (hal + 1) * ukuran };
}
/* anggota aktif: siapa yang membuka portal 7/30 hari terakhir dan siapa yang belum pernah */
function aktivitasRingkas_() {
  const kc = 'akt_ringkas_' + [CacheService.getScriptCache().get('akt_rev') || 0, prop_('REVT_Anggota', 0), prop_('REVT_AkunPortal', 0), prop_('REVT_TautanPortal', 0), hariIniServer_()].join('_'), ada = CacheX.get(kc); if (ada) return ada;
  const akhir = {}, per = {}, batas30 = Bersama.tambahHari(hariIniServer_(), -30), batas7 = Bersama.tambahHari(hariIniServer_(), -7);
  const catat = function (pid, w) { if (w && String(w) > (akhir[pid] || '')) akhir[pid] = String(w); };
  bacaKolom_('AkunPortal', ['profilId', 'terakhirMasuk']).forEach(function (x) { catat(x.profilId, x.terakhirMasuk); });
  bacaKolom_('TautanPortal', ['profilId', 'terakhirDipakai']).forEach(function (x) { catat(x.profilId, x.terakhirDipakai); });
  bacaKolom_('Aktivitas', ['waktu', 'profilId', 'jenis']).forEach(function (x) { if (/^MASUK_/.test(x.jenis)) catat(x.profilId, x.waktu); if (String(x.waktu).slice(0, 10) > batas30) per[x.jenis] = (per[x.jenis] || 0) + 1; });
  const out = { anggota: 0, aktif7: 0, aktif30: 0, belum: [], terakhir: akhir, perJenis: Object.keys(per).map(function (k) { return { jenis: k, nama: JENIS_AKTIVITAS[k] || k, jumlah: per[k] }; }).sort(function (a, b) { return b.jumlah - a.jumlah; }) };
  bacaKolom_('Anggota', ['profilId', 'status']).forEach(function (a) {
    if (a.status !== 'AKTIF') return; out.anggota++; const w = (akhir[a.profilId] || '').slice(0, 10);
    if (!w) out.belum.push(a.profilId); else { if (w > batas30) out.aktif30++; if (w > batas7) out.aktif7++; }
  });
  CacheX.put(kc, out, 3600);
  return out;
}
/* pemicu bulanan: baris yang melewati masa simpan dipindah ke spreadsheet arsip per bulan */
function aktivitasArsip_() {
  const bulan = Math.max(1, Number(aturanPortal_().retensiAktivitas) || 12), batas = Bersama.tambahBulan(hariIniServer_().slice(0, 7) + '-01', -bulan);
  return arsipkan_('Aktivitas', 'waktu', batas, 'Arsip Aktivitas Anggota');
}
/* pindahkan baris lama suatu sheet ke spreadsheet arsip (satu lembar per bulan), lalu rapikan sheet asal. Dipanggil di dalam kunci. */
function arsipkan_(nama, kolomTgl, batas, judul) {
  const semua = bacaSemua_(nama), tua = semua.filter(function (x) { return String(x[kolomTgl]).slice(0, 10) < batas; }); if (!tua.length) return 0;
  const h = hdr_(nama), folder = folderProp_('BACKUP'), it = folder.getFilesByName(judul);
  const ss = it.hasNext() ? SpreadsheetApp.open(it.next()) : (function () { const s = SpreadsheetApp.create(judul); DriveApp.getFileById(s.getId()).moveTo(folder); return s; })();
  const per = {}; tua.forEach(function (x) { const b = String(x[kolomTgl]).slice(0, 7); (per[b] = per[b] || []).push(keBaris_(h, x)); });
  Object.keys(per).sort().forEach(function (b) {
    let sh = ss.getSheetByName(b); if (!sh) { sh = ss.insertSheet(b); sh.getRange(1, 1, 1, h.list.length).setValues([h.list]); }
    sh.getRange(sh.getLastRow() + 1, 1, per[b].length, h.list.length).setValues(per[b]);
  });
  const sisa = semua.filter(function (x) { return String(x[kolomTgl]).slice(0, 10) >= batas; }), sh = sh_(nama), n = jumlahBaris_(nama);
  if (sisa.length) sh.getRange(2, 1, sisa.length, h.list.length).setValues(sisa.map(function (o) { return keBaris_(h, o); }));
  sh.getRange(2 + sisa.length, 1, n - sisa.length, h.list.length).clearContent();
  return tua.length;
}

/* ===== 32_Materi.gs ===== */
/* =====================================================================
 * 32_Materi.gs — v2.3.0: Pustaka Materi untuk anggota: foto, video, PDF,
 * dan caption siap salin. Berkas kecil diunggah ke folder "Pustaka Materi";
 * berkas besar cukup tautan Drive. Keduanya dibagikan "siapa saja yang punya link".
 * ===================================================================== */
const JENIS_MATERI = { FOTO: 'Foto', VIDEO: 'Video', PDF: 'PDF', CAPTION: 'Caption' };
const MIME_MATERI = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf', 'video/mp4': 'mp4' };
function idDrive_(v) { const m = String(v || '').match(/(?:\/d\/|[?&]id=)([\w-]{20,})/); return m && /(^|\/\/|\.)(drive|docs)\.google\.com/.test(String(v)) ? m[1] : ''; }
/* → '' bila berhasil, atau pesan yang bisa ditampilkan ke admin */
function bagikanBerkas_(id) {
  try { DriveApp.getFileById(id).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); return ''; }
  catch (e) { return 'Berkas belum bisa dibagikan otomatis. Buka berkasnya di Drive, klik Bagikan, lalu pilih "Siapa saja yang memiliki link".'; }
}
/* berkas gambar/dokumen → { id, mime, ukuran } di folder tertentu, dibagikan lewat link. Di luar kunci. */
function unggahPublik_(folder, b, nama, boleh, batas) {
  if (!boleh[b.mime]) throw galat_('VALIDATION', 'Format berkas tidak didukung.', { berkas: 'Gunakan ' + Object.keys(boleh).map(function (k) { return boleh[k].toUpperCase(); }).join(', ') + '.' });
  const bytes = Utilities.base64Decode(String(b.data || '')); if (!bytes.length) throw galat_('VALIDATION', 'Berkas kosong.', { berkas: 'Berkas kosong.' });
  if (bytes.length > batas) throw galat_('VALIDATION', 'Berkas lebih dari ' + Math.round(batas / 1048576) + ' MB. Unggah ke Drive, lalu tempel tautannya.', { berkas: 'Terlalu besar.' });
  const f = folderPastikan_(folder).createFile(Utilities.newBlob(bytes, b.mime, String(nama).replace(/[\\\/:*?"<>|]+/g, ' ').slice(0, 90) + '.' + boleh[b.mime]));
  return { id: f.getId(), mime: b.mime, ukuran: bytes.length, pesan: bagikanBerkas_(f.getId()) };
}
function buangBerkas_(id, kunciFolder) {
  if (!id) return; try { const f = DriveApp.getFileById(id), pr = f.getParents(); if (pr.hasNext() && pr.next().getId() === prop_('FOLDER_' + kunciFolder)) f.setTrashed(true); } catch (e) { }
}
function materiSimpan_(p, sesi) {
  const d = p.data || {}, f = {}, per = periodeForm_({ mulai: d.terbit, selesai: d.berakhir }, {}), judul = String(d.judul || '').trim(), tautan = String(d.tautan || '').trim();
  if (judul.length < 3 || judul.length > 120) f.judul = 'Judul 3 sampai 120 huruf.';
  if (!JENIS_MATERI[d.jenis]) f.jenis = 'Pilih jenis materi.';
  if (!KATEGORI_ANGGOTA[d.akses || '']) f.akses = 'Pilih siapa yang boleh melihat.';
  if (d.terbit && !per.mulai) f.terbit = 'Tanggal tidak sah.'; if (d.berakhir && !per.selesai) f.berakhir = 'Tanggal tidak sah.'; if (per.mulai && per.selesai && per.selesai < per.mulai) f.berakhir = 'Harus sesudah tanggal terbit.';
  if (tautan && !tautanSah_(tautan)) f.tautan = 'Tautan harus diawali https://';
  const lama = d.id ? ambil_('Materi', d.id) : null; if (d.id && !lama) throw galat_('NOT_FOUND', 'Materi tidak ditemukan.');
  const caption = String(d.caption || '').trim().slice(0, 4000), berkas = p.berkas && p.berkas.data ? p.berkas : null;
  if (d.jenis === 'CAPTION' ? caption.length < 5 : !berkas && !tautan && !(lama && (lama.fileId || lama.tautan))) f[d.jenis === 'CAPTION' ? 'caption' : 'tautan'] = d.jenis === 'CAPTION' ? 'Isi caption.' : 'Unggah berkas atau tempel tautan.';
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Periksa kembali isian yang ditandai.', f);
  let naik = null, pesan = '';
  if (berkas) { naik = unggahPublik_('MATERI', berkas, judul, MIME_MATERI, BATAS_BERKAS); pesan = naik.pesan; }
  const idT = !berkas && tautan ? idDrive_(tautan) : ''; if (idT && (!lama || lama.tautan !== tautan)) pesan = bagikanBerkas_(idT);
  return denganKunci_(function () {
    const isi = { judul: judul, jenis: d.jenis, kategori: String(d.kategori || '').trim().slice(0, 40), caption: caption, akses: d.akses || '', terbit: per.mulai, berakhir: per.selesai, sematkan: d.sematkan === 'YA' ? 'YA' : '', status: d.status === 'AKTIF' ? 'AKTIF' : 'DRAF', diubah: Date.now() };
    if (naik) Object.assign(isi, { fileId: naik.id, tautan: '', mime: naik.mime, ukuran: naik.ukuran }); else if (tautan) Object.assign(isi, { fileId: idT, tautan: tautan, mime: '', ukuran: 0 });
    let row = d.id ? ambil_('Materi', d.id) : null; const lamaId = row && (naik || tautan) && row.fileId !== isi.fileId ? row.fileId : '';
    if (row) { Object.assign(row, isi); perbarui_('Materi', row); } else { row = Object.assign({ id: seq_('MTR', 'MTR-', 4), dibuat: stempel_(), oleh: sesi.username, fileId: '', tautan: '', mime: '', ukuran: 0 }, isi); tambah_('Materi', [row]); }
    catat_(sesi, d.id ? 'MATERI_UBAH' : 'MATERI_BARU', 'Materi', row.id, row.judul + ' (' + JENIS_MATERI[row.jenis] + ')');
    if (lamaId) buangBerkas_(lamaId, 'MATERI');
    return { materi: [bersihkan_(row)], pesan: pesan };
  });
}
function materiHapus_(p, sesi) {
  const row = ambil_('Materi', wajib_(p.id, 'Materi belum dipilih.')); if (!row) throw galat_('NOT_FOUND', 'Materi tidak ditemukan.');
  hapusBanyak_('Materi', 'id', [row.id]); if (!row.tautan) buangBerkas_(row.fileId, 'MATERI');
  catat_(sesi, 'MATERI_HAPUS', 'Materi', row.id, row.judul);
  return { hapus: { Materi: [row.id] } };
}
function portalMateri_(p, sesi) {
  const s = sesiAnggota_(sesi), a = anggotaAktif_(s.profil.id); if (!a) return { anggota: false, daftar: [] };
  const hari = hariIniServer_();
  return { anggota: true, daftar: bacaSemua_('Materi').filter(function (m) { return m.status === 'AKTIF' && (!m.terbit || m.terbit <= hari) && (!m.berakhir || m.berakhir >= hari) && (!m.akses || m.akses === a.jenis); })
    .sort(function (x, y) { return (y.sematkan === 'YA') - (x.sematkan === 'YA') || ((x.terbit || x.dibuat) < (y.terbit || y.dibuat) ? 1 : -1); })
    .map(function (m) { return { id: m.id, judul: m.judul, jenis: m.jenis, kategori: m.kategori, caption: m.caption, fileId: m.fileId, tautan: m.tautan, mime: m.mime, ukuran: m.ukuran, tanggal: m.terbit || String(m.dibuat).slice(0, 10), sematkan: m.sematkan === 'YA' }; }) };
}

/* ===== 33_Monitor.gs ===== */
/* =====================================================================
 * 33_Monitor.gs — v2.3.0: Monitoring sistem.
 * - Setiap permintaan hanya menambah angka di CacheService (laci per 15
 *   menit), lalu pemicu tiap jam memindahkannya ke sheet Kinerja dan
 *   GalatSistem. Isi permintaan, token, dan password TIDAK pernah dicatat.
 * - Kuota harian dihitung aplikasi sendiri; Google hanya memberi tahu sisa
 *   email. Angkanya perkiraan, bukan tagihan resmi Google.
 * ===================================================================== */
const MON = { slotMs: 15 * 60000, laci: 6, lambatMs: 4000, simpanHari: 90, batasSel: 10000000 };
/* batas harian menurut dokumentasi kuota Google Apps Script */
const KUOTA = { GMAIL: { email: 100, url: 20000, pemicuMenit: 90 }, WORKSPACE: { email: 1500, url: 100000, pemicuMenit: 360 } };

/* ---------------- 1. pencatatan ringan (dipanggil di setiap eksekusi) ---------------- */
let _MON = null;
function mon_() { return _MON || (_MON = { a: {}, q: {}, u: {}, g: [] }); }
function monKode_(err) { const k = err && err.code ? err.code : 'SERVER'; return ['SERVER', 'SIBUK', 'SETUP'].indexOf(k) > -1 ? k : ''; }   /* salah isi, salah password, dan sejenisnya bukan galat sistem */
function monAksi_(aksi, peran, ms, err) {
  const m = mon_(), r = m.a[aksi] || (m.a[aksi] = [0, 0, 0, 0, 0]), kode = err ? monKode_(err) : '';
  r[0]++; r[1] += ms; r[2] = Math.max(r[2], ms); if (kode) r[3]++; if (ms >= MON.lambatMs) r[4]++;
  if (kode && m.g.length < 20) m.g.push([stempel_(), aksi, kode, monBersih_(err && err.message ? err.message : err), peran || '']);
}
function monPengguna_(sesi) { mon_().u[sesi.peran === 'ANGGOTA' ? 'P|' + sesi.profilId : sesi.username] = Date.now(); }
function kuota_(jenis, n) { const q = mon_().q; q[jenis] = (q[jenis] || 0) + (n === undefined ? 1 : n); }
/* pesan galat tanpa rahasia dan tanpa data pribadi */
function monBersih_(s) {
  return tanpaRahasia_(s).replace(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g, '[email]').replace(/[A-Za-z0-9_-]{24,}/g, '[DISAMARKAN]').replace(/\d{7,}/g, '•••••••').slice(0, 300);
}
function monSlot_(ms) { return Math.floor((ms || Date.now()) / MON.slotMs); }
function monGabung_(ke, x) {
  Object.keys(x.a || {}).forEach(function (k) { const s = x.a[k], r = ke.a[k] || (ke.a[k] = [0, 0, 0, 0, 0]); r[0] += s[0]; r[1] += s[1]; r[2] = Math.max(r[2], s[2]); r[3] += s[3]; r[4] += s[4]; });
  Object.keys(x.q || {}).forEach(function (k) { ke.q[k] = (ke.q[k] || 0) + x.q[k]; });
  Object.keys(x.u || {}).forEach(function (k) { ke.u[k] = Math.max(ke.u[k] || 0, x.u[k]); });
  ke.g = ke.g.concat(x.g || []);
  return ke;
}
/* akhir eksekusi: satu baca + satu tulis cache. Laci dipilih acak supaya permintaan bersamaan jarang saling menimpa. */
function monSimpan_() {
  if (!_MON) return;
  const isi = _MON; _MON = null;
  try {
    const c = CacheService.getScriptCache(), k = 'mon|' + monSlot_() + '|' + Math.floor(Math.random() * MON.laci), ada = jsonAman_(c.get(k), null);
    const o = monGabung_(ada || { a: {}, q: {}, u: {}, g: [] }, isi); o.g = o.g.slice(-20);
    c.put(k, JSON.stringify(o), 21600);
  } catch (e) { console.error('Monitoring: ' + e.message); }
}
/* isi laci dari slot a sampai b → { slot: gabungan } */
function monBaca_(a, b) {
  const kunci = [], out = {};
  for (let s = a; s <= b; s++) for (let i = 0; i < MON.laci; i++) kunci.push('mon|' + s + '|' + i);
  if (!kunci.length) return out;
  const v = CacheService.getScriptCache().getAll(kunci);
  Object.keys(v).forEach(function (k) { const s = k.split('|')[1], x = jsonAman_(v[k], null); if (x) out[s] = monGabung_(out[s] || { a: {}, q: {}, u: {}, g: [] }, x); });
  return out;
}

/* ---------------- 2. pemicu terjadwal: catat kapan jalan, berapa lama, berhasil atau gagal ---------------- */
const PEMICU_INFO = [
  { fn: 'monitorJam', nama: 'Monitoring', jadwal: 'Tiap jam', jam: 3 },
  { fn: 'cadanganHarian', nama: 'Cadangan database & hitung poin', jadwal: 'Tiap hari sekitar 02.00', jam: 27 },
  { fn: 'ultahHarian', nama: 'Ringkasan ulang tahun ke email kantor', jadwal: 'Tiap hari sekitar 06.00', jam: 27 },
  { fn: 'rawatBulanan', nama: 'Arsip & perawatan bulanan', jadwal: 'Tiap tanggal 1 sekitar 03.00', jam: 32 * 24 },
  { fn: 'ultahWaHarian', nama: 'Ucapan ulang tahun WhatsApp', jadwal: 'Tiap hari', jam: 27, perlu: function () { return !!aturanUltahWa_().aktif; } },
  { fn: 'prosesAntrianWa', nama: 'Kirim antrean WhatsApp', jadwal: 'Tiap menit', jam: 1, perlu: function () { return pengaturan_('waAktif') === 'YA'; } }
];
function pemicu_(fn, kerja) {
  const t0 = Date.now(); let pesan = '';
  try { return kerja(); } catch (e) { pesan = monBersih_(e.message || e) || 'Gagal'; monAksi_('pemicu ' + fn, 'PEMICU', Date.now() - t0, { message: pesan }); if (e && e.message) e.message = tanpaRahasia_(e.message); throw e; }
  finally {
    try {
      const ms = Date.now() - t0, lama = jsonAman_(prop_('PMC_' + fn), {});
      kuota_('pemicu', ms);
      /* pemicu tiap menit cukup dicatat tiap 10 menit, kecuali gagal atau baru pulih */
      if (fn !== 'prosesAntrianWa' || pesan || lama.pesan || t0 - (lama.t || 0) > 600000) setProp_('PMC_' + fn, JSON.stringify({ t: t0, ms: ms, pesan: pesan }));
    } catch (e2) { console.error('Monitoring pemicu: ' + e2.message); }
    monSimpan_();
  }
}
function aturPemicuMonitor_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'monitorJam') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('monitorJam').timeBased().everyHours(1).create();
  if (!prop_('MON_MULAI')) setProp_('MON_MULAI', Date.now());
}
/* pemicu tiap jam */
function monitorJam() { pemicu_('monitorJam', function () { monTuang_(); monPeringatkan_(); }); }

/* pindahkan laci yang sudah selesai ke sheet (satu baris per aksi per hari) */
function monTuang_() {
  const akhir = monSlot_() - 1, awal = Math.max(Number(prop_('MON_SLOT', 0)) + 1, akhir - 23);
  if (awal > akhir) return;
  const isi = monBaca_(awal, akhir), per = {}, galat = [], staf = jsonAman_(prop_('MON_STAF'), {});
  Object.keys(isi).forEach(function (s) {
    const x = isi[s], tgl = Utilities.formatDate(new Date(Number(s) * MON.slotMs), TZ, 'yyyy-MM-dd');
    const tambah = function (aksi, r) { const k = tgl + '|' + aksi, o = per[k] || (per[k] = { kunci: k, tanggal: tgl, aksi: aksi, r: [0, 0, 0, 0, 0] }); [0, 1, 3, 4].forEach(function (i) { o.r[i] += r[i]; }); o.r[2] = Math.max(o.r[2], r[2]); };
    Object.keys(x.a).forEach(function (k) { tambah(k, x.a[k]); });
    Object.keys(x.q).forEach(function (k) { tambah('kuota:' + k, k === 'pemicu' ? [1, x.q[k], 0, 0, 0] : [x.q[k], 0, 0, 0, 0]); });
    Object.keys(x.u).forEach(function (k) { if (k.indexOf('P|') !== 0) staf[k] = Math.max(staf[k] || 0, x.u[k]); });
    x.g.forEach(function (g) { galat.push({ waktu: g[0], aksi: g[1], kode: g[2], pesan: g[3], peran: g[4], versi: APP_VERSI }); });
  });
  denganKunci_(function () {
    if (Object.keys(per).length) {
      const ada = {}, baru = [], ubah = [];
      bacaSemua_('Kinerja').forEach(function (x) { if (per[x.kunci]) ada[x.kunci] = x; });
      Object.keys(per).forEach(function (k) {
        const p = per[k], o = ada[k] || { kunci: k, tanggal: p.tanggal, aksi: p.aksi, jumlah: 0, totalMs: 0, maksMs: 0, galat: 0, lambat: 0 };
        o.jumlah += p.r[0]; o.totalMs += p.r[1]; o.maksMs = Math.max(o.maksMs, p.r[2]); o.galat += p.r[3]; o.lambat += p.r[4]; o.diubah = Date.now();
        (ada[k] ? ubah : baru).push(o);
      });
      perbaruiBanyak_('Kinerja', ubah); tambah_('Kinerja', baru);
    }
    if (galat.length) tambah_('GalatSistem', galat.sort(function (a, b) { return a.waktu < b.waktu ? -1 : 1; }).slice(-200));
    setProps_({ MON_SLOT: akhir, MON_STAF: JSON.stringify(staf) });
  });
}
/* dipanggil rawatBulanan (di dalam kunci): yang lebih lama dari 90 hari pindah ke spreadsheet arsip */
function monArsip_() {
  const batas = Bersama.tambahHari(hariIniServer_(), -MON.simpanHari);
  arsipkan_('Kinerja', 'tanggal', batas, 'Arsip Kinerja Sistem'); arsipkan_('GalatSistem', 'waktu', batas, 'Arsip Galat Sistem');
}

/* ---------------- 3. pemeriksaan ---------------- */
function aturanMonitor_() { return Object.assign({}, jsonAman_(PENGATURAN_BAWAAN.monitor[0], {}), jsonAman_(pengaturan_('monitor'), {}) || {}); }
/* ukuran sheet, ruang Drive, cadangan terakhir (disimpan 5 jam karena membacanya agak lama) */
function monUkuran_(segar) {
  let o = segar ? null : CacheX.get('mon_ukuran'); if (o) return o;
  o = { waktu: Date.now(), sheet: [], sel: 0, batasSel: MON.batasSel, drive: null, cadangan: null };
  ss_().getSheets().forEach(function (sh) { const b = sh.getMaxRows(), k = sh.getMaxColumns(); o.sheet.push({ nama: sh.getName(), baris: Math.max(0, sh.getLastRow() - 1), kolom: k, sel: b * k }); o.sel += b * k; });
  o.sheet.sort(function (a, b) { return b.sel - a.sel; });
  try { o.drive = { pakai: DriveApp.getStorageUsed(), batas: DriveApp.getStorageLimit() }; } catch (e) { o.drive = { galat: monBersih_(e.message) }; }
  try {
    const it = folderProp_('BACKUP').getFiles(); let n = 0, baru = null;
    while (it.hasNext()) { const f = it.next(); if (!/^Cadangan Database /.test(f.getName())) continue; n++; const t = f.getDateCreated().getTime(); if (!baru || t > baru.t) baru = { t: t, nama: f.getName() }; }
    o.cadangan = { jumlah: n, terakhir: baru };
  } catch (e) { o.cadangan = { galat: monBersih_(e.message) }; }
  CacheX.put('mon_ukuran', o, 18000);
  return o;
}
function monPemicu_() {
  const pasang = {}; ScriptApp.getProjectTriggers().forEach(function (t) { pasang[t.getHandlerFunction()] = 1; });
  const mulai = Number(prop_('MON_MULAI', 0)) || Date.now();
  return PEMICU_INFO.map(function (p) {
    const x = jsonAman_(prop_('PMC_' + p.fn), {}), perlu = p.perlu ? p.perlu() : true;
    const o = { fn: p.fn, nama: p.nama, jadwal: p.jadwal, t: x.t || 0, ms: x.ms || 0, pesan: x.pesan || '', terpasang: !!pasang[p.fn] };
    o.status = !perlu ? 'MATI' : !o.terpasang ? 'TIDAK_ADA' : o.pesan ? 'GAGAL' : Date.now() - Math.max(o.t, mulai) > p.jam * 3600e3 ? 'TELAT' : o.t ? 'OK' : 'MENUNGGU';
    return o;
  });
}
function monPersen_(a, b) { return b > 0 ? Math.round(a / b * 1000) / 10 : 0; }
function monAngka_(n) { return String(n).replace('.', ','); }
function monGalatSejam_() { const k = monSlot_(), x = monBaca_(k - 4, k); let n = 0; Object.keys(x).forEach(function (s) { Object.keys(x[s].a).forEach(function (a) { n += x[s].a[a][3]; }); }); return n; }
/* hal yang perlu diperhatikan admin sekarang */
function monMasalah_(uk, pemicu, galat) {
  const at = aturanMonitor_(), out = [];
  if (galat >= at.galatPerJam) out.push({ kunci: 'galat', judul: 'Galat sistem melonjak', isi: galat + ' galat dalam satu jam terakhir (ambang ' + at.galatPerJam + ').', ulangJam: 6 });
  const s = monPersen_(uk.sel, uk.batasSel); if (s >= at.persen) out.push({ kunci: 'sheet', judul: 'Database hampir penuh', isi: 'Spreadsheet memakai ' + monAngka_(s) + '% dari batas 10 juta sel (ambang ' + at.persen + '%).', ulangJam: 24 });
  if (uk.drive && uk.drive.batas > 0) { const d = monPersen_(uk.drive.pakai, uk.drive.batas); if (d >= at.persen) out.push({ kunci: 'drive', judul: 'Ruang Google Drive hampir penuh', isi: 'Terpakai ' + monAngka_(d) + '% (ambang ' + at.persen + '%).', ulangJam: 24 }); }
  pemicu.forEach(function (p) {
    if (p.status === 'GAGAL') out.push({ kunci: 'pemicu:' + p.fn, judul: 'Tugas terjadwal gagal', isi: p.nama + ': ' + p.pesan, ulangJam: 24 });
    if (p.status === 'TELAT') out.push({ kunci: 'pemicu:' + p.fn, judul: 'Tugas terjadwal tidak jalan', isi: p.nama + (p.t ? ' terakhir jalan ' + Utilities.formatDate(new Date(p.t), TZ, 'dd/MM/yyyy HH:mm') + '.' : ' belum pernah jalan.'), ulangJam: 24 });
    if (p.status === 'TIDAK_ADA') out.push({ kunci: 'pemicu:' + p.fn, judul: 'Tugas terjadwal belum terpasang', isi: p.nama + '. Jalankan setupAppEnvironment sekali lagi di Apps Script.', ulangJam: 24 });
  });
  return out;
}
/* kirim peringatan; masalah yang sama tidak dikirim berulang (galat 6 jam, lainnya 24 jam) */
function monPeringatkan_() {
  const kini = Date.now(), lalu = jsonAman_(prop_('MON_PERINGATAN'), {}), semua = monMasalah_(monUkuran_(), monPemicu_(), monGalatSejam_());
  const kirim = semua.filter(function (m) { return kini - (lalu[m.kunci] || 0) >= m.ulangJam * 3600e3 - 600000; });
  if (!kirim.length) return;
  if (!monKirim_(kirim, false).length) return;                       /* belum ada tujuan: dicoba lagi jam berikutnya */
  const baru = {}; Object.keys(lalu).forEach(function (k) { if (kini - lalu[k] < 7 * 864e5) baru[k] = lalu[k]; }); kirim.forEach(function (m) { baru[m.kunci] = kini; });
  setProp_('MON_PERINGATAN', JSON.stringify(baru));
  catat_(null, 'PERINGATAN', 'Monitoring', '', kirim.map(function (m) { return m.judul; }).join('; '));
}
function monKirim_(list, uji) {
  const at = aturanMonitor_(), ke = pengaturan_('emailKantor'), ok = [], judul = (uji ? '[Uji] ' : '') + 'Peringatan sistem Rihlana: ' + (list.length > 1 ? list.length + ' hal' : list[0].judul);
  if (at.email && ke) {
    MailApp.sendEmail({ to: ke, subject: judul, name: 'Rihlana Ecosystem', htmlBody: '<div style="font-family:Arial,sans-serif;color:#282828"><p>Berikut hal yang perlu diperiksa di Rihlana Ecosystem:</p><ul>' +
      list.map(function (m) { return '<li style="margin-bottom:8px"><b>' + htmlEsc_(m.judul) + '</b><br>' + htmlEsc_(m.isi) + '</li>'; }).join('') + '</ul><p>Rinciannya ada di aplikasi, menu <b>Sistem</b>, halaman <b>Monitoring</b>.</p></div>' });
    kuota_('email'); ok.push('email');
  }
  if (at.wa && at.nomorWa && waSiap_()) {
    const r = fonnteKirim_(Bersama.hp62(Bersama.normHp(at.nomorWa)), '*' + judul + '*\n\n' + list.map(function (m) { return '• ' + m.judul + '\n  ' + m.isi; }).join('\n') + '\n\nRinciannya ada di menu Sistem, halaman Monitoring.');
    if (r.ok) ok.push('WhatsApp'); else console.error('Peringatan WhatsApp ditolak: ' + monBersih_(r.respon));
  }
  return ok;
}
function monitorUji_(p, sesi) {
  const at = aturanMonitor_();
  if (at.email && !pengaturan_('emailKantor')) throw galat_('VALIDATION', 'Isi email kantor dulu di Pengaturan → Pesan & ulang tahun.');
  if (at.wa && !waSiap_()) throw galat_('VALIDATION', 'WhatsApp lewat Fonnte belum aktif. Nyalakan dulu di Pengaturan → WhatsApp otomatis.');
  if (!at.email && !at.wa) throw galat_('VALIDATION', 'Nyalakan email atau WhatsApp dulu, lalu simpan.');
  const ok = monKirim_([{ judul: 'Ini pesan uji', isi: 'Peringatan Monitoring sampai dengan benar.' }], true);
  catat_(sesi, 'MONITOR_UJI', 'Pengaturan', 'monitor', 'Peringatan uji dikirim lewat ' + (ok.join(' dan ') || '-'));
  if (!ok.length || (at.wa && ok.indexOf('WhatsApp') < 0)) throw galat_('VALIDATION', 'WhatsApp ditolak Fonnte. Periksa token, perangkat, dan nomor tujuan.');
  return { lewat: ok };
}

/* ---------------- 4. Fonnte ---------------- */
function fonnteStatus_(segar) {
  const o = { ada: !!prop_('FONNTE_TOKEN'), aktif: pengaturan_('waAktif') === 'YA', antre: { ANTRI: 0, GAGAL: 0, TERKIRIM: 0 } }, hari = hariIniServer_();
  bacaKolom_('AntrianNotif', ['status', 'dibuat']).forEach(function (x) { if (x.status === 'ANTRI' || String(x.dibuat).slice(0, 10) === hari) o.antre[x.status] = (o.antre[x.status] || 0) + 1; });
  if (!o.ada) return o;
  let d = segar ? null : CacheX.get('mon_fonnte');
  if (!d) {
    try {
      kuota_('url');
      const res = UrlFetchApp.fetch('https://api.fonnte.com/device', { method: 'post', muteHttpExceptions: true, headers: { Authorization: prop_('FONNTE_TOKEN') } }), j = jsonAman_(res.getContentText(), {});
      d = j.status === true ? { ok: true, terhubung: j.device_status === 'connect', nama: String(j.name || '').slice(0, 60), nomor: samarHp_(String(j.device || '')), paket: String(j.package || '').slice(0, 40), kuota: String(j.quota === undefined ? '' : j.quota).slice(0, 20), terkirim: String(j.messages === undefined ? '' : j.messages).slice(0, 20), berakhir: String(j.expired || '').slice(0, 40) }
        : { ok: false, alasan: monBersih_(j.reason || 'Fonnte tidak menjawab (kode ' + res.getResponseCode() + ').') };
    } catch (e) { d = { ok: false, alasan: monBersih_(e.message) }; }
    d.waktu = Date.now(); CacheX.put('mon_fonnte', d, 600);
  }
  return Object.assign(o, { perangkat: d });
}

/* ---------------- 5. data untuk halaman Monitoring ---------------- */
function monitorStatus_(p) {
  const hari = hariIniServer_(), nHari = [1, 7, 30].indexOf(Number(p.hari)) > -1 ? Number(p.hari) : 1, awal = Bersama.tambahHari(hari, 1 - nHari), awal14 = Bersama.tambahHari(hari, -13), segar = !!p.segar;
  const slot = monSlot_(), sudah = Number(prop_('MON_SLOT', 0)), hidup = monBaca_(Math.max(sudah + 1, slot - 23), slot);
  const baris = bacaSemua_('Kinerja').filter(function (x) { return x.tanggal >= (awal < awal14 ? awal : awal14); }).map(function (x) { return { tgl: x.tanggal, aksi: x.aksi, r: [x.jumlah, x.totalMs, x.maksMs, x.galat, x.lambat] }; });
  const galat = [], lihat = jsonAman_(prop_('MON_STAF'), {}), agt = {};
  Object.keys(hidup).forEach(function (s) {
    const x = hidup[s], tgl = Utilities.formatDate(new Date(Number(s) * MON.slotMs), TZ, 'yyyy-MM-dd');
    Object.keys(x.a).forEach(function (k) { baris.push({ tgl: tgl, aksi: k, r: x.a[k] }); });
    Object.keys(x.q).forEach(function (k) { baris.push({ tgl: tgl, aksi: 'kuota:' + k, r: k === 'pemicu' ? [1, x.q[k], 0, 0, 0] : [x.q[k], 0, 0, 0, 0] }); });
    x.g.forEach(function (g) { galat.push({ waktu: g[0], aksi: g[1], kode: g[2], pesan: g[3], peran: g[4], versi: APP_VERSI }); });
  });
  /* pengguna aktif: 1 jam terakhir dibaca dari laci, juga yang sudah dipindahkan ke sheet */
  const sejam = monBaca_(slot - 4, slot); let nGalat = 0;
  Object.keys(sejam).forEach(function (s) {
    Object.keys(sejam[s].u).forEach(function (k) { if (k.indexOf('P|') === 0) agt[k] = Math.max(agt[k] || 0, sejam[s].u[k]); else lihat[k] = Math.max(lihat[k] || 0, sejam[s].u[k]); });
    Object.keys(sejam[s].a).forEach(function (a) { nGalat += sejam[s].a[a][3]; });
  });
  const per = {}, harian = {}, pakai = { email: 0, url: 0, pemicu: 0 }; let nEks = 0;
  baris.forEach(function (b) {
    if (b.aksi.indexOf('kuota:') === 0) { const j = b.aksi.slice(6); if (b.tgl === hari && pakai[j] !== undefined) pakai[j] += j === 'pemicu' ? b.r[1] : b.r[0]; return; }
    if (b.aksi.indexOf('pemicu ') !== 0) { const h = harian[b.tgl] || (harian[b.tgl] = [0, 0, 0]); h[0] += b.r[0]; h[1] += b.r[1]; h[2] += b.r[3]; if (b.tgl === hari) nEks += b.r[0]; }
    if (b.tgl < awal) return;
    const r = per[b.aksi] || (per[b.aksi] = [0, 0, 0, 0, 0]); [0, 1, 3, 4].forEach(function (i) { r[i] += b.r[i]; }); r[2] = Math.max(r[2], b.r[2]);
  });
  const nG = jumlahBaris_('GalatSistem'), nAmbil = Math.min(nG, 60);
  if (nAmbil) { const h = hdr_('GalatSistem'); sh_('GalatSistem').getRange(nG + 2 - nAmbil, 1, nAmbil, h.list.length).getValues().forEach(function (r) { if (r.join('') !== '') galat.push(keObj_(h, r)); }); }
  const uk = monUkuran_(segar), pemicu = monPemicu_(), kini = Date.now();
  const surel = Session.getEffectiveUser().getEmail(), sisa = MailApp.getRemainingDailyQuota(), jenis = /@(gmail|googlemail)\.com$/i.test(surel) || (!surel && sisa <= 100) ? 'GMAIL' : 'WORKSPACE';
  const staf = bacaKolom_('Pengguna', ['username', 'nama', 'peran', 'aktif', 'terakhirMasuk']).filter(function (u) { return u.aktif === 'YA'; }).map(function (u) { return { username: u.username, nama: u.nama, peran: u.peran, masuk: u.terakhirMasuk, terakhir: lihat[u.username] || 0 }; });
  return {
    versi: { backend: APP_VERSI, skema: prop_('SKEMA_VERSI') }, waktu: kini, hari: nHari, sejak: Number(prop_('MON_MULAI', 0)), lambatMs: MON.lambatMs, aturan: { galatPerJam: aturanMonitor_().galatPerJam, persen: aturanMonitor_().persen },
    masalah: monMasalah_(uk, pemicu, nGalat).map(function (m) { return { judul: m.judul, isi: m.isi }; }), galatSejam: nGalat,
    aksi: Object.keys(per).map(function (k) { return { aksi: k, jumlah: per[k][0], rata: Math.round(per[k][1] / Math.max(1, per[k][0])), maks: per[k][2], galat: per[k][3], lambat: per[k][4] }; }),
    harian: Object.keys(harian).sort().slice(-14).map(function (t) { return { tanggal: t, jumlah: harian[t][0], rata: Math.round(harian[t][1] / Math.max(1, harian[t][0])), galat: harian[t][2] }; }),
    galat: galat.sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).slice(0, 60),
    kuota: { akun: jenis, batas: KUOTA[jenis], email: pakai.email, sisaEmail: sisa, url: pakai.url, pemicuMs: pakai.pemicu, permintaan: nEks },
    fonnte: fonnteStatus_(segar), ukuran: uk, pemicu: pemicu, staf: staf, anggotaSejam: Object.keys(agt).length
  };
}


  /* ---- bootstrap mode demo ---- */
  var KUNCI = 'demo:rihlana:v1';
  function simpan() { try { localStorage.setItem(KUNCI, GAS.__GAS_DUMP()); } catch (e) {} }
  function muat() { try { var s = localStorage.getItem(KUNCI); if (s) { GAS.__GAS_LOAD(s); return true; } } catch (e) {} return false; }
  var sudahAda = muat();
  if (!sudahAda) {
    try { setupAppEnvironment(); } catch (e) { (GAS.console||console).warn('setup demo:', e && e.message); }
    try {  } catch (e) { (GAS.console||console).warn('seed demo:', e && e.message); }
    try { /* data contoh Rihlana — nama, kota, dan angka seluruhnya fiktif */
(function () {
  function p2(n){ n=String(n); return n.length<2?'0'+n:n; }
  function tgl(d){ return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate()); }
  function mundur(h){ var d=new Date(); d.setDate(d.getDate()-h); return d; }
  function maju(h){ var d=new Date(); d.setDate(d.getDate()+h); return d; }
  var NAMA=['Ahmad Fauzan','Siti Rahmawati','Bambang Prasetyo','Nurul Hidayati','Dedi Kurniawan','Ratna Dewi Anggraini',
   'Hendra Gunawan','Lilis Suryani','Agus Setiawan','Maya Puspita','Rizal Fahmi','Dewi Lestari','Imam Syafii',
   'Fitriani Rahayu','Sugeng Riyadi','Umi Kulsum','Yusuf Maulana','Khodijah Amalia','Bagus Wicaksono','Sri Wahyuni',
   'Taufik Hidayat','Indah Permatasari','Zainal Abidin','Hanifah Zahra'];
  var KOTA=['Jember','Bondowoso','Lumajang','Banyuwangi','Situbondo','Probolinggo','Pasuruan','Malang'];
  var PEKERJAAN=['Wiraswasta','Guru','Petani','Pedagang','PNS','Pensiunan','Karyawan Swasta','Ibu Rumah Tangga'];
  var prof=[];
  for (var i=0;i<NAMA.length;i++){
    var id='PRF-'+p2(i+1)+'-'+(1000+i);
    prof.push({ id:id, nama:NAMA[i], namaAyah:'H. '+NAMA[(i+5)%NAMA.length].split(' ')[0], jk:(i%3===0?'P':(i%2?'P':'L')),
      nik:'35'+String(90000000000000+i*7919).slice(0,14), tempatLahir:KOTA[i%KOTA.length],
      tglLahir:(1958+(i*3)%38)+'-'+p2(1+(i%12))+'-'+p2(1+(i%27)), alamat:'Jl. Melati No. '+(10+i),
      kabupaten:KOTA[i%KOTA.length], provinsi:'Jawa Timur', hp:'0812'+String(30000000+i*13577).slice(0,8),
      email:'', kewarganegaraan:'WNI', statusNikah:(i%4?'Menikah':'Belum Menikah'),
      pendidikan:['SD','SMP','SMA','D3','S1'][i%5], pekerjaan:PEKERJAAN[i%PEKERJAAN.length],
      paspor:(i%3?'C'+String(1234567+i*31):''), pasporKota:(i%3?'Jember':''),
      pasporTerbit:(i%3?tgl(mundur(400+i*5)):''), pasporHabis:(i%3?tgl(maju(1500-i*9)):''),
      dibuat:tgl(mundur(200-i*4)) });
  }
  tambah_('Profil', prof);

  var grup=[
    { id:'GRP-01', tahun:String(new Date().getFullYear()), tanggal:tgl(maju(21)), tanggalPulang:tgl(maju(33)),
      nama:'Umrah Reguler Februari', jenisPaket:'Reguler 12 Hari', maskapai:'Saudia', penerbangan:'SV 817',
      hotel:'Grand Al Massa', pic:'Admin Operational', hotelMakkah:'Grand Al Massa', hotelMadinah:'Durrat Al Eiman',
      tourLeader:'Ust. Hanif', muthawwif:'Ust. Salim', dibuat:tgl(mundur(60)) },
    { id:'GRP-02', tahun:String(new Date().getFullYear()), tanggal:tgl(maju(55)), tanggalPulang:tgl(maju(64)),
      nama:'Umrah Plus Turki Maret', jenisPaket:'Plus Turki 9 Hari', maskapai:'Turkish Airlines', penerbangan:'TK 57',
      hotel:'Rotana Makkah', pic:'Admin Operational', hotelMakkah:'Rotana Makkah', hotelMadinah:'Shaza Al Madinah',
      tourLeader:'Ust. Ridho', muthawwif:'Ust. Faiz', dibuat:tgl(mundur(30)) },
    { id:'GRP-03', tahun:String(new Date().getFullYear()-1), tanggal:tgl(mundur(120)), tanggalPulang:tgl(mundur(108)),
      nama:'Umrah Akhir Tahun', jenisPaket:'Reguler 12 Hari', maskapai:'Garuda Indonesia', penerbangan:'GA 982',
      hotel:'Swissotel Makkah', pic:'Admin Operational', hotelMakkah:'Swissotel Makkah', hotelMadinah:'Anwar Al Madinah',
      tourLeader:'Ust. Hanif', muthawwif:'Ust. Salim', dibuat:tgl(mundur(240)) }
  ];
  tambah_('Grup', grup);

  var pes=[], k=0;
  for (var g=0; g<3; g++){
    var n = g===0?9:(g===1?7:8);
    for (var j=0;j<n;j++){
      var pr = prof[k % prof.length]; k++;
      pes.push({ id:'PST-'+p2(g+1)+p2(j+1), grupId:grup[g].id, profilId:pr.id, peran:(j===0?'Ketua Rombongan':'Jamaah'),
        paket:grup[g].jenisPaket, kamar:['Quad','Triple','Double'][j%3], hubungan:(j%4?'':'Suami/Istri'),
        visaNo:(g<2?'':'V'+String(778800+k)), hadir:'YA', bagasi:'23 kg', kabin:'7 kg', dibuat:tgl(mundur(80-g*20)) });
    }
  }
  tambah_('Peserta', pes);

  var ang=[];
  for (var a=0;a<12;a++){
    ang.push({ kodeIti:'SFN-'+(a%2?'ST':'SM')+'-'+String(10001+a).slice(1), profilId:prof[a].id,
      jenis:(a%2?'Travelpreneur':'Shahib Membership'), status:'AKTIF', rekeningBsi:'71'+String(60000000+a*4321),
      tanggalAktif:tgl(mundur(150-a*8)), dibuat:tgl(mundur(150-a*8)), oleh:'admin' });
  }
  tambah_('Anggota', ang);

  var set=[];
  for (var s=0;s<34;s++){
    set.push({ id:'STR-'+String(1001+s), profilId:prof[s%prof.length].id, jenis:(s%3?'Tabungan':'DP Paket'),
      tanggal:tgl(mundur(120-s*3)), nominal:(s%3?500000+(s%7)*250000:2500000+(s%4)*1000000),
      status:'DITERIMA', dibuat:tgl(mundur(120-s*3)), oleh:'admin',
      keterangan:(s%3?'Setoran rutin bulanan':'Uang muka keberangkatan') });
  }
  tambah_('Setoran', set);

  var fu=[], CARA=['WhatsApp','Telepon','Kunjungan','Pesan'], ST=['Tertarik','Menimbang','Siap Daftar','Belum Merespons'];
  for (var f=0;f<22;f++){
    fu.push({ id:'FU-'+String(2001+f), profilId:prof[f%prof.length].id, tanggal:tgl(mundur(45-f)),
      cara:CARA[f%4], status:ST[f%4], catatan:'Menanyakan jadwal keberangkatan dan rincian paket.',
      jadwalBerikutnya:tgl(maju(3+(f%10))), oleh:'admin', dibuat:tgl(mundur(45-f)) });
  }
  tambah_('FollowUp', fu);

  var pro=[], SUM=['Instagram','Referal Jamaah','Walk-in','Majelis Taklim','WhatsApp'];
  for (var q=0;q<14;q++){
    pro.push({ id:'PRS-'+String(3001+q), nama:NAMA[(q+9)%NAMA.length], hp:'0813'+String(45000000+q*911).slice(0,8),
      kota:KOTA[q%KOTA.length], sumber:SUM[q%5], minat:(q%2?'Umrah Reguler':'Umrah Plus'),
      catatan:'Meminta brosur dan simulasi tabungan.', status:['BARU','PROSES','DIHUBUNGI'][q%3],
      oleh:'admin', dibuat:tgl(mundur(30-q)), arsip:'' });
  }
  tambah_('Prospek', pro);

  var ag=[];
  for (var m=0;m<5;m++){
    ag.push({ id:'AGD-'+p2(m+1), jenis:'Majelis Taklim', nama:['Kajian Ahad Pagi','Tausiyah Bulanan','Manasik Umrah',
      'Kajian Tafsir','Silaturahmi Alumni'][m], waktu:'08:00', lat:-8.17+m*0.01, lng:113.70+m*0.01, radius:120,
      jamBuka:'07:30', jamTutup:'10:00', tanggal:tgl(m<3?mundur(7*(3-m)):maju(7*(m-2))),
      lokasi:'Aula Kantor Rihlana', status:'AKTIF', dibuat:tgl(mundur(40)), oleh:'admin' });
  }
  tambah_('Agenda', ag);

  var poin=[];
  for (var y=0;y<46;y++){
    poin.push({ id:'PN-'+String(4001+y), profilId:prof[y%12].id,
      sumber:['Kehadiran Majelis','Menabung','Referal','Repeat Order'][y%4], jumlah:[10,25,50,100][y%4],
      status:'AKTIF', tanggal:tgl(mundur(90-y)), dibuat:tgl(mundur(90-y)), oleh:'sistem' });
  }
  tambah_('Poin', poin);
})();
 } catch (e) { (GAS.console||console).warn('tambahan demo:', e && e.message); }
    try { /* samakan sandi akun demo menjadi demo1234 */
(function () {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Pengguna');
  if (!sh) return;
  var v = sh.getDataRange().getValues(); if (v.length < 2) return;
  var H = v[0];
  var iHash = H.indexOf('sandi_hash') >= 0 ? H.indexOf('sandi_hash') : H.indexOf('hash');
  var iSalt = H.indexOf('salt'), iWajib = H.indexOf('wajibGanti');
  if (iHash < 0 || iSalt < 0) return;
  for (var r = 1; r < v.length; r++) {
    if (!v[r][0]) continue;
    v[r][iHash] = hashPass_('demo1234', v[r][iSalt]);
    if (iWajib >= 0) v[r][iWajib] = (String(v[r][iWajib]).toUpperCase() === 'YA') ? 'TIDAK' : v[r][iWajib];
  }
  sh.getRange(1, 1, v.length, H.length).setValues(v);
  try { if (typeof bersihkanCache === 'function') bersihkanCache(); } catch (e) {}
  try { if (typeof CacheService !== 'undefined') CacheService.getScriptCache().removeAll([]); } catch (e) {}
})();
 } catch (e) { (GAS.console||console).warn('tambahan demo:', e && e.message); }

    simpan();
  }
  var tunda = null;
  function simpanNanti() { if (tunda) clearTimeout(tunda); tunda = setTimeout(simpan, 400); }

  function tanganiGet(url) {
    var u = new URL(url, location.href);
    var par = {}; u.searchParams.forEach(function (v, k) { par[k] = v; });
    return doGet({ parameter: par, parameters: {}, queryString: u.search.slice(1) });
  }
  function tanganiPost(url, body) {
    var u = new URL(url, location.href);
    var par = {}; u.searchParams.forEach(function (v, k) { par[k] = v; });
    return doPost({ postData: { contents: body || '{}', type: 'text/plain', length: (body || '').length },
                    parameter: par, parameters: {}, queryString: u.search.slice(1) });
  }
  function isiDari(r) { return r && r.getContent ? r.getContent() : (typeof r === 'string' ? r : JSON.stringify(r)); }

  var fetchAsli = window.fetch ? window.fetch.bind(window) : null;
  function sasaranDemo(url) { return /script\.google\.com\/(a\/)?macros\//.test(String(url)); }
  window.fetch = function (input, init) {
    var url = typeof input === 'string' ? input : (input && input.url) || '';
    if (!sasaranDemo(url)) return fetchAsli ? fetchAsli(input, init) : Promise.reject(new Error('fetch tidak tersedia'));
    init = init || {};
    var metode = (init.method || (typeof input !== 'string' && input.method) || 'GET').toUpperCase();
    var body = init.body;
    return new Promise(function (resolve) {
      setTimeout(function () {
        var teks;
        try { teks = isiDari(metode === 'POST' ? tanganiPost(url, body) : tanganiGet(url)); }
        catch (e) { teks = JSON.stringify({ success: false, ok: false, error: String(e && e.message || e) }); }
        simpanNanti();
        resolve(new Response(teks, { status: 200, headers: { 'Content-Type': 'application/json' } }));
      }, 60);
    });
  };
  window.__demoReset = function () { try { localStorage.removeItem(KUNCI); } catch (e) {} location.reload(); };
  window.__demoSiap = true;

  /* pita penanda mode demo */
  function pita() {
    if (document.getElementById('pita-demo')) return;
    var d = document.createElement('div');
    d.id = 'pita-demo';
    d.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483000;background:#111827;color:#e5e7eb;'
      + 'font:500 12px/1.45 Inter,system-ui,sans-serif;padding:5px 12px;display:flex;gap:10px;align-items:center;'
      + 'justify-content:space-between;letter-spacing:.1px';
    d.innerHTML = '<span><b style="color:#fff">Mode Demo</b> · data contoh tersimpan di peramban ini, tanpa backend</span>';
    var b = document.createElement('button');
    b.textContent = 'Reset data';
    b.style.cssText = 'background:#374151;color:#fff;border:0;border-radius:6px;padding:3px 10px;font:inherit;cursor:pointer';
    b.onclick = function () { window.__demoReset(); };
    d.appendChild(b);
    document.body.appendChild(d);
    document.body.style.paddingTop = (d.offsetHeight || 26) + 'px';
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', function(){ setTimeout(pita, 300); });
  else setTimeout(pita, 300);

  }
})();
