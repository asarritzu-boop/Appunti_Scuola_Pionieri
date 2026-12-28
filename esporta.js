/* Esportazione in Word (.docx) e backup JSON - Appunti Scuola Pionieri
   Nessuna libreria esterna: il file .docx viene assemblato qui (XML + archivio ZIP). */

/* ---------- Utilità ---------- */
const enc = new TextEncoder();
const MARCA = 'appunti-scuola-pionieri';
const BRAND = '017C7B';
const COL = { 'c-red': 'C62828', 'c-blue': '1565C0', 'c-green': '2E7D32', 'c-purple': '8E44AD', 'c-mustard': 'F39C12' };

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
const escAttr = (s) => esc(s).replace(/"/g, '&quot;');
const etichetta = (L) => L.lettera ? `Lezione ${L.numero} (${L.lettera})` : `Lezione ${L.numero}`;
const norm = (s) => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

/* ---------- ZIP (senza compressione) ---------- */
let TAB = null;
function crc32(buf) {
  if (!TAB) {
    TAB = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; TAB[n] = c >>> 0; }
  }
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = TAB[(c ^ buf[i]) & 255] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}
export function creaZip(files) {
  const d = new Date();
  const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  const parts = [], central = [];
  let offset = 0;
  for (const f of files) {
    const name = enc.encode(f.name), data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
    const crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
    lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    parts.push(new Uint8Array(lh.buffer), name, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
    ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true);
    ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
    ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const cdSize = central.reduce((a, p) => a + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
  const all = [...parts, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((a, p) => a + p.length, 0));
  let o = 0; for (const p of all) { out.set(p, o); o += p.length; }
  return out;
}

/* ---------- Da HTML dell'appunto a paragrafi Word ---------- */
function htmlToParas(html) {
  const d = new DOMParser().parseFromString('<body>' + (html || '') + '</body>', 'text/html');
  const paras = []; let cur = [];
  const flush = () => {
    while (cur.length && cur[cur.length - 1].br) cur.pop();
    paras.push(cur); cur = [];
  };
  (function walk(node, st) {
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { if (n.nodeValue) cur.push({ t: n.nodeValue, ...st }); }
      else if (n.nodeType === 1) {
        const tag = n.tagName.toLowerCase();
        if (tag === 'br') cur.push({ br: true });
        else if (tag === 'div' || tag === 'p') {
          if (cur.length && !cur[cur.length - 1].seg) flush();
          const prima = paras.length;
          walk(n, st);
          if (cur.length) flush(); else if (paras.length === prima) paras.push([]);
        }
        else if (tag === 'li') {
          if (cur.length) flush();
          const p = n.parentElement;
          const segno = p && p.tagName === 'OL' ? ([...p.children].indexOf(n) + 1) + '.' : '•';
          cur.push({ t: segno + '\u00a0', seg: true });
          walk(n, st);
          if (cur.length) flush();
        }
        else if (tag === 'b' || tag === 'strong') walk(n, { ...st, b: true });
        else if (tag === 'i' || tag === 'em') walk(n, { ...st, i: true });
        else if (tag === 'u') walk(n, { ...st, u: true });
        else if (tag === 'a') walk(n, { ...st, href: n.getAttribute('href') || '' });
        else if (tag === 'span') {
          const c = [...n.classList].map(x => COL[x]).find(Boolean);
          walk(n, c ? { ...st, col: c } : st);
        }
        else walk(n, st);
      }
    }
  })(d.body, {});
  if (cur.length) flush();
  return paras;
}

/* ---------- XML del documento ---------- */
function runXml(r, ctx) {
  if (r.br) return '<w:r><w:br/></w:r>';
  let rpr = '';
  if (ctx.stile) rpr += `<w:rStyle w:val="${ctx.stile}"/>`;
  if (r.href) rpr += '<w:rStyle w:val="Hyperlink"/>';
  if (r.b) rpr += '<w:b/>';
  if (r.i || ctx.corsivo) rpr += '<w:i/>';
  if (r.col && !r.href) rpr += `<w:color w:val="${r.col}"/>`;
  if (r.u && !r.href) rpr += '<w:u w:val="single"/>';
  return `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(r.t)}</w:t></w:r>`;
}
function runsXml(runs, ctx) {
  let out = '', i = 0;
  while (i < runs.length) {
    const r = runs[i];
    if (r.href && /^(https?:|mailto:|tel:)/i.test(r.href)) {
      let j = i, inner = '';
      while (j < runs.length && runs[j].href === r.href) { inner += runXml(runs[j], ctx); j++; }
      let id = ctx.links.get(r.href);
      if (!id) { id = 'rIdL' + (ctx.links.size + 1); ctx.links.set(r.href, id); }
      out += `<w:hyperlink r:id="${id}" w:history="1">${inner}</w:hyperlink>`;
      i = j;
    } else { out += runXml({ ...r, href: null }, ctx); i++; }
  }
  return out;
}
function para(stile, contenuto, ppr = '') {
  return `<w:p><w:pPr><w:pStyle w:val="${stile}"/>${ppr}</w:pPr>${contenuto}</w:p>`;
}
const testoRun = (t, extra = {}) => runXml({ t, ...extra }, { links: new Map() });

/* ---------- Documento Word ---------- */
export function creaDocx({ lezioni, note, tutte = false, titolo = 'Appunti Scuola Pionieri' }) {
  const per = new Map();
  for (const n of note) {
    if (!((n.testo || '').trim() || /<a\b/.test(n.html || ''))) continue;
    const k = n.l + '|' + n.q;
    if (!per.has(k)) per.set(k, []);
    per.get(k).push(n);
  }
  per.forEach(a => a.sort((x, y) => (x.creato || 0) - (y.creato || 0)));
  const ctx = { links: new Map() };
  let nNote = 0, nLezioni = 0;
  const corpo = [];

  const noteXml = (l, q) => {
    const lista = per.get(l + '|' + q) || [];
    let x = '';
    for (const n of lista) {
      nNote++;
      const conAutore = !!(n.autoreNome && String(n.autoreNome).trim());
      if (conAutore) x += para('Autore', testoRun(String(n.autoreNome).trim()));
      let ps = htmlToParas(n.html);
      if (!ps.length) ps = String(n.testo || '').split('\n').map(t => [{ t }]);
      ps.forEach((runs, idx) => {
        x += para('Nota', runsXml(runs, ctx), (idx === 0 && !conAutore) ? '<w:spacing w:before="100"/>' : '');
      });
    }
    return x;
  };

  for (const L of lezioni) {
    const sezioniXml = [];
    for (const sz of (L.sezioni || [])) {
      const voci = sz.voci || [];
      const conNote = voci.filter(v => per.has(L.id + '|' + v.id));
      const mostra = tutte ? voci : conNote;
      if (!mostra.length && !(tutte && sz.titolo)) continue;
      let x = '';
      const doppio = voci[0] && norm(voci[0].t) === norm(sz.titolo || '');
      if (sz.titolo && !doppio) {
        x += para('Heading2', testoRun(sz.titolo));
        if (sz.sottotitolo) x += para('Sottotitolo', testoRun(sz.sottotitolo));
      }
      for (const v of mostra) {
        x += para(v.liv ? 'Domanda2' : 'Domanda', testoRun(v.t, v.tipo === 'r' ? { i: true } : {}));
        for (const e of (v.el || [])) x += para('Voce', testoRun('•\t' + e));
        x += noteXml(L.id, v.id);
      }
      sezioniXml.push(x);
    }
    const haGen = per.has(L.id + '|gen');
    if (!sezioniXml.length && !haGen && !tutte) continue;
    nLezioni++;
    let x = para('Heading1', testoRun(etichetta(L) + ' — ' + L.titolo), nLezioni === 1 ? '<w:pageBreakBefore w:val="0"/>' : '');
    if (L.pagina) x += para('Sottotitolo', testoRun('Libro, pagina ' + L.pagina));
    x += sezioniXml.join('');
    if (haGen || tutte) {
      x += para('Heading2', testoRun('Appunti generali'));
      x += noteXml(L.id, 'gen');
    }
    corpo.push(x);
  }

  const data = new Date().toLocaleDateString('it-IT', { day: 'numeric', month: 'long', year: 'numeric' });
  const intro =
    para('Titolo', testoRun(titolo)) +
    para('Sottotitolo', testoRun(`Esportato il ${data} · ${nNote} ${nNote === 1 ? 'appunto' : 'appunti'} in ${nLezioni} ${nLezioni === 1 ? 'lezione' : 'lezioni'}`));

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const documento = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${W}><w:body>${intro}${corpo.join('')}<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`;

  let rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`;
  for (const [url, id] of ctx.links) rels += `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escAttr(url)}" TargetMode="External"/>`;
  rels += '</Relationships>';

  const files = [
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>` },
    { name: 'docProps/core.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(titolo)}</dc:title><dc:creator>${esc(titolo)}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().replace(/\.\d+Z$/, 'Z')}</dcterms:created></cp:coreProperties>` },
    { name: 'word/document.xml', data: documento },
    { name: 'word/_rels/document.xml.rels', data: rels },
    { name: 'word/styles.xml', data: STILI },
    { name: 'word/footer1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr ${W}><w:p><w:pPr><w:pStyle w:val="Piede"/></w:pPr><w:r><w:t xml:space="preserve">${esc(titolo)} · pagina </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>` }
  ];
  return { dati: creaZip(files), nNote, nLezioni };
}

const STILI = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="it-IT" w:eastAsia="it-IT" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>
<w:style w:type="paragraph" w:styleId="Titolo"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:b/><w:color w:val="${BRAND}"/><w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Sottotitolo"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="120"/></w:pPr><w:rPr><w:color w:val="526462"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="${BRAND}"/></w:pBdr><w:spacing w:before="0" w:after="60"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:b/><w:color w:val="${BRAND}"/><w:sz w:val="34"/><w:szCs w:val="34"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:b/><w:color w:val="0B5958"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Domanda"><w:name w:val="Domanda"/><w:basedOn w:val="Normal"/><w:next w:val="Nota"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:shd w:val="clear" w:color="auto" w:fill="E2F0EF"/><w:spacing w:before="240" w:after="40"/><w:ind w:left="85" w:right="85"/></w:pPr><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Domanda2"><w:name w:val="Domanda 2"/><w:basedOn w:val="Domanda"/><w:next w:val="Nota"/><w:qFormat/><w:pPr><w:ind w:left="480" w:right="85"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Voce"><w:name w:val="Voce elenco"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:tabs><w:tab w:val="left" w:pos="480"/></w:tabs><w:spacing w:after="20"/><w:ind w:left="480" w:hanging="283"/></w:pPr><w:rPr><w:color w:val="526462"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Nota"><w:name w:val="Nota"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="6" w:color="${BRAND}"/></w:pBdr><w:spacing w:after="40"/><w:ind w:left="283"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Autore"><w:name w:val="Autore nota"/><w:basedOn w:val="Normal"/><w:next w:val="Nota"/><w:pPr><w:keepNext/><w:spacing w:before="100" w:after="0"/><w:ind w:left="283"/></w:pPr><w:rPr><w:b/><w:color w:val="526462"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Piede"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="526462"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
</w:styles>`;

/* ---------- Backup JSON ---------- */
export function creaBackup(lezioni, note) {
  return JSON.stringify({
    app: MARCA, versione: 1, esportato: new Date().toISOString(),
    lezioni,
    note: note.map(n => { const o = { id: n.id, l: n.l, q: n.q, html: n.html || '', testo: n.testo || '', creato: n.creato || 0, aggiornato: n.aggiornato || 0 }; if (n.autore) o.autore = n.autore; if (n.autoreNome) o.autoreNome = n.autoreNome; return o; })
  }, null, 1);
}
export function leggiBackup(testo) {
  let j;
  try { j = JSON.parse(testo); } catch (e) { throw new Error('Il file non è un JSON valido.'); }
  if (!j || j.app !== MARCA || !Array.isArray(j.lezioni) || !Array.isArray(j.note)) throw new Error('Il file non è un backup di questa app.');
  const idOk = /^[A-Za-z0-9_-]{1,64}$/;
  const lezioni = [];
  for (const L of j.lezioni) {
    if (!L || typeof L.id !== 'string' || !idOk.test(L.id) || !Array.isArray(L.sezioni)) throw new Error('Backup non valido: lezione non riconosciuta.');
    lezioni.push(L);
  }
  const note = [];
  for (const n of j.note) {
    if (!n || !idOk.test(String(n.id)) || !idOk.test(String(n.l)) || !idOk.test(String(n.q)) || typeof n.html !== 'string' || n.html.length > 200000)
      throw new Error('Backup non valido: appunto non riconosciuto.');
    const nn = { id: String(n.id), l: String(n.l), q: String(n.q), html: n.html, creato: Number(n.creato) || 0, aggiornato: Number(n.aggiornato) || 0 };
    if (typeof n.autore === 'string' && /^[A-Za-z0-9_-]{1,128}$/.test(n.autore)) nn.autore = n.autore;
    if (typeof n.autoreNome === 'string' && n.autoreNome.trim()) nn.autoreNome = n.autoreNome.trim().slice(0, 60);
    note.push(nn);
  }
  return { lezioni, note, esportato: j.esportato || '' };
}
