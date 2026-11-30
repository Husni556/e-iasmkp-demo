/* Layanan Google Apps Script tiruan (di dalam browser) — hanya untuk DEMO. Data hidup di memori halaman. */
(function () {
  const enc = new TextEncoder(), dec = new TextDecoder();
  const toBytes = s => Array.isArray(s) ? Uint8Array.from(s.map(b => b & 255)) : enc.encode(String(s));
  const signed = u => Array.from(u).map(b => b > 127 ? b - 256 : b);
  /* SHA-256 sinkron */
  const K = new Uint32Array([0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2]);
  function sha256(msg) {
    const l = msg.length, nb = ((l + 9 + 63) >> 6) << 6, p = new Uint8Array(nb); p.set(msg); p[l] = 0x80;
    const dv = new DataView(p.buffer); dv.setUint32(nb - 4, (l * 8) >>> 0); dv.setUint32(nb - 8, Math.floor(l * 8 / 4294967296));
    const H = new Uint32Array([0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19]), w = new Uint32Array(64);
    for (let o = 0; o < nb; o += 64) {
      for (let i = 0; i < 16; i++) w[i] = dv.getUint32(o + i * 4);
      for (let i = 16; i < 64; i++) { const a = w[i-15], b = w[i-2]; w[i] = (w[i-16] + (((a>>>7)|(a<<25))^((a>>>18)|(a<<14))^(a>>>3)) + w[i-7] + (((b>>>17)|(b<<15))^((b>>>19)|(b<<13))^(b>>>10))) >>> 0; }
      let [a,b,c,d,e,f,g,h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (((e>>>6)|(e<<26))^((e>>>11)|(e<<21))^((e>>>25)|(e<<7))) + ((e&f)^(~e&g)) + K[i] + w[i]) >>> 0;
        const t2 = ((((a>>>2)|(a<<30))^((a>>>13)|(a<<19))^((a>>>22)|(a<<10))) + ((a&b)^(a&c)^(b&c))) >>> 0;
        h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = b; b = a; a = (t1 + t2) >>> 0;
      }
      H[0]=(H[0]+a)>>>0;H[1]=(H[1]+b)>>>0;H[2]=(H[2]+c)>>>0;H[3]=(H[3]+d)>>>0;H[4]=(H[4]+e)>>>0;H[5]=(H[5]+f)>>>0;H[6]=(H[6]+g)>>>0;H[7]=(H[7]+h)>>>0;
    }
    const out = new Uint8Array(32), od = new DataView(out.buffer); H.forEach((v, i) => od.setUint32(i * 4, v)); return out;
  }
  function hmac(key, msg) {
    if (key.length > 64) key = sha256(key); const k = new Uint8Array(64); k.set(key);
    const ip = new Uint8Array(64 + msg.length), op = new Uint8Array(96);
    for (let i = 0; i < 64; i++) { ip[i] = k[i] ^ 0x36; op[i] = k[i] ^ 0x5c; }
    ip.set(msg, 64); op.set(sha256(ip), 64); return sha256(op);
  }
  const b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(s); };
  const unb64 = s => { s = String(s).replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; const r = atob(s), u = new Uint8Array(r.length); for (let i = 0; i < r.length; i++) u[i] = r.charCodeAt(i); return u; };
  const pad = n => String(n).padStart(2, '0');

  function create() {
    const props = {}, cache = {}, sheets = {}, files = {}; let seq = 0;
    class Range { constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
      getValues() { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const v = (this.sh.d[this.r - 1 + i] || [])[this.c - 1 + j]; row.push(v === undefined ? '' : v); } o.push(row); } return o; }
      setValues(v) { v.forEach((row, i) => { const R = this.r - 1 + i; this.sh.d[R] = this.sh.d[R] || []; row.forEach((x, j) => { this.sh.d[R][this.c - 1 + j] = x; }); }); return this; }
      clearContent() { for (let i = 0; i < this.nr; i++) { const row = this.sh.d[this.r - 1 + i]; if (row) for (let j = 0; j < this.nc; j++) row[this.c - 1 + j] = ''; } return this; }
      setFontWeight() { return this; } setBackground() { return this; } setFontColor() { return this; } setNumberFormat() { return this; } }
    class Sheet { constructor(n) { this.n = n; this.d = []; }
      getLastRow() { let l = 0; this.d.forEach((r, i) => { if (r && r.some(x => x !== '' && x !== undefined)) l = i + 1; }); return l; }
      getLastColumn() { return Math.max(0, ...this.d.map(r => r ? r.length : 0)); }
      getMaxRows() { return 1000; } getMaxColumns() { return 26; } deleteRows(a, n) { this.d.splice(a - 1, n); }
      getRange(r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); } setFrozenRows() { } deleteRow(r) { this.d.splice(r - 1, 1); } }
    const ss = { getId: () => 'SS1', getUrl: () => '#', getName: () => 'db', getSheetByName: n => sheets[n] || null, insertSheet: n => sheets[n] = new Sheet(n), getSheets: () => Object.values(sheets), deleteSheet() { } };
    class Blob { constructor(b, m, n) { this.b = b; this.mime = m || ''; this.name = n || ''; }
      getBytes() { return signed(this.b); } getDataAsString() { return dec.decode(this.b); }
      setContentType(t) { this.mime = t; return this; } getContentType() { return this.mime; } setName(n) { this.name = n; return this; } getName() { return this.name; } }
    const mkBlob = (b, m, n) => new Blob(b, m, n);
    const mkfile = (id, name, text, blob) => { files[id] = { id, name, text: text || '', blob }; return fileObj(id); };
    const fileObj = id => ({ getId: () => id, getUrl: () => '#', getName: () => files[id].name, moveTo() { }, getBlob: () => files[id].blob, makeCopy: n => mkfile('COPY' + (++seq), n, files[id].text), setTrashed() { }, getAs: () => ({ name: '', setName(n) { this.name = n; return this; }, getBytes: () => [] }) });
    const fo = id => ({ getId: () => id, getUrl: () => '#', getFoldersByName: () => ({ hasNext: () => false }), createFolder: m => fo('F' + m), createFile: b => mkfile('F' + (++seq), (b && b.name) || 'x', null, b) });
    const ctx = {
      console, Logger: { log() { } },
      SpreadsheetApp: { create: () => ss, openById: () => ss },
      PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] === undefined ? null : props[k], setProperty: (k, v) => { props[k] = String(v); }, getProperties: () => Object.assign({}, props), deleteProperty: k => { delete props[k]; }, setProperties: o => { Object.keys(o).forEach(k => { props[k] = String(o[k]); }); } }) },
      CacheService: { getScriptCache: () => ({ get: k => cache[k] === undefined ? null : cache[k], put: (k, v) => { cache[k] = v; }, putAll: o => Object.assign(cache, o), getAll: ks => { const o = {}; ks.forEach(k => { if (cache[k] !== undefined) o[k] = cache[k]; }); return o; }, remove: k => { delete cache[k]; }, removeAll: ks => ks.forEach(k => delete cache[k]) }) },
      LockService: { getScriptLock: () => ({ waitLock() { }, releaseLock() { } }) },
      Session: { getEffectiveUser: () => ({ getEmail: () => 'demo@contoh.id' }), getScriptTimeZone: () => 'Asia/Makassar' },
      DriveApp: { createFolder: n => fo('F' + n), getFolderById: fo, getFileById: id => { if (!files[id]) files[id] = { id, name: 'F' + id, text: '' }; return fileObj(id); }, createFile: b => mkfile('F' + (++seq), (b && b.name) || 'x', null, b) },
      DocumentApp: { create: n => { throw new Error('Pembuatan dokumen Word tidak tersedia di mode demo.'); }, openById: () => { throw new Error('Tidak tersedia di mode demo.'); }, HorizontalAlignment: { JUSTIFY: 1, LEFT: 2, CENTER: 3 } },
      ContentService: { createTextOutput: s => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
      ScriptApp: { getProjectTriggers: () => [], deleteTrigger() { }, newTrigger: () => ({ timeBased: () => ({ everyMinutes: () => ({ create() { } }) }) }), getOAuthToken: () => 't' },
      MailApp: { sendEmail() { } }, UrlFetchApp: {}, HtmlService: {},
      Utilities: {
        getUuid: () => crypto.randomUUID(),
        formatDate: (d, tz, f) => { const s = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); return f.indexOf('HH') > -1 ? s + 'T' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()) : s; },
        computeDigest: (a, s) => { const h = sha256(toBytes(s)); return signed(a === 'MD5' ? h.subarray(0, 16) : h); },
        computeHmacSha256Signature: (s, k) => signed(hmac(toBytes(k), toBytes(s))),
        base64Encode: b => b64(toBytes(b)),
        base64EncodeWebSafe: b => b64(toBytes(b)).replace(/\+/g, '-').replace(/\//g, '_'),
        base64Decode: s => signed(unb64(s)), base64DecodeWebSafe: s => signed(unb64(s)),
        newBlob: (d, m, n) => mkBlob(typeof d === 'string' ? enc.encode(d) : toBytes(Array.from(d)), m, n),
        zip() { throw new Error('Tidak tersedia di mode demo.'); }, unzip() { throw new Error('Tidak tersedia di mode demo.'); },
        DigestAlgorithm: { MD5: 'MD5', SHA_256: 'SHA_256' }, Charset: { UTF_8: 'u' }
      }
    };
    return { ctx, sheets, props, cache };
  }
  /** Jalankan backend (fungsi pabrik hasil build, tanpa eval) dengan layanan tiruan. */
  function boot(factory) { const env = create(); env.x = factory(env.ctx); return env; }
  window.GasMock = { boot };
})();
