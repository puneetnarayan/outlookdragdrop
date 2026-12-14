/*
 * Tiny dependency-free PDF writer + HTML-to-text, used by content.js.
 * Text only (Helvetica, WinAnsi). Characters outside Windows-1252 print as "?".
 * Exposes window.__oddPdf = { buildPdf, htmlToText, winAnsi, stripLinks }.
 */
(() => {
  const W = { h: [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584, 761, 556, 761, 222, 556, 333, 1000, 556, 556, 333, 1000, 667, 333, 1000, 761, 611, 761, 761, 222, 222, 333, 333, 350, 556, 1000, 333, 1000, 500, 333, 944, 761, 500, 667, 278, 333, 556, 556, 556, 556, 260, 556, 333, 737, 370, 556, 584, 333, 737, 333, 400, 584, 333, 333, 333, 556, 537, 278, 333, 333, 365, 556, 834, 834, 834, 611, 667, 667, 667, 667, 667, 667, 1000, 722, 667, 667, 667, 667, 278, 278, 278, 278, 722, 722, 778, 778, 778, 778, 778, 584, 778, 722, 722, 722, 722, 667, 667, 611, 556, 556, 556, 556, 556, 556, 889, 500, 556, 556, 556, 556, 278, 278, 278, 278, 556, 556, 556, 556, 556, 556, 556, 584, 611, 556, 556, 556, 556, 500, 556, 500],
    b: [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584, 761, 556, 761, 278, 556, 500, 1000, 556, 556, 333, 1000, 667, 333, 1000, 761, 611, 761, 761, 278, 278, 500, 500, 350, 556, 1000, 333, 1000, 556, 333, 944, 761, 500, 667, 278, 333, 556, 556, 556, 556, 280, 556, 333, 737, 370, 556, 584, 333, 737, 333, 400, 584, 333, 333, 333, 611, 556, 278, 333, 333, 365, 556, 834, 834, 834, 611, 722, 722, 722, 722, 722, 722, 1000, 722, 667, 667, 667, 667, 278, 278, 278, 278, 722, 722, 778, 778, 778, 778, 778, 584, 778, 722, 722, 722, 722, 667, 667, 611, 556, 556, 556, 556, 556, 556, 889, 556, 556, 556, 556, 556, 278, 278, 278, 278, 611, 611, 611, 611, 611, 611, 611, 584, 611, 611, 611, 611, 611, 556, 611, 556] };

  // Unicode -> Windows-1252 byte (only the commonly seen ones outside Latin-1).
  const CP = { 0x20AC: 128, 0x201A: 130, 0x0192: 131, 0x201E: 132, 0x2026: 133, 0x2020: 134, 0x2021: 135, 0x02C6: 136, 0x2030: 137,
    0x0160: 138, 0x2039: 139, 0x0152: 140, 0x017D: 142, 0x2018: 145, 0x2019: 146, 0x201C: 147, 0x201D: 148, 0x2022: 149,
    0x2013: 150, 0x2014: 151, 0x02DC: 152, 0x2122: 153, 0x0161: 154, 0x203A: 155, 0x0153: 156, 0x017E: 158, 0x0178: 159 };
  function winAnsi(s) {
    let o = '';
    for (const ch of String(s)) {
      const c = ch.codePointAt(0);
      if (c === 0xA0 || c === 0x202F || c === 0x2007 || c === 0x2009) o += ' ';
      else if (c >= 0x2010 && c <= 0x2012) o += '-';
      else if (c === 10) o += '\n';
      else if (c < 32 || c === 127) o += (c === 9 ? '    ' : ' ');
      else if (c < 128 || (c >= 160 && c < 256)) o += String.fromCharCode(c);
      else if (CP[c]) o += String.fromCharCode(CP[c]);
      else if (c === 0x200B || c === 0x200C || c === 0x200D || c === 0xFEFF || (c >= 0x200E && c <= 0x200F) || (c >= 0x202A && c <= 0x202E) || (c >= 0x2066 && c <= 0x2069)) o += '';
      else o += '?';
    }
    return o;
  }
  const cw = (ch, bold) => { const c = ch.charCodeAt(0); return ((bold ? W.b : W.h)[c - 32] || 556); };
  const width = (s, size, bold) => { let t = 0; for (let i = 0; i < s.length; i++) t += cw(s[i], bold); return t * size / 1000; };
  const esc = s => s.replace(/[\\()]/g, m => '\\' + m);

  function wrap(text, size, bold, maxW) {
    const out = [];
    for (const para of winAnsi(text).split('\n')) {
      if (!para.trim()) { out.push(''); continue; }
      let line = '';
      for (const word of para.split(/ +/)) {
        if (!word) continue;
        const cand = line ? line + ' ' + word : word;
        if (width(cand, size, bold) <= maxW) { line = cand; continue; }
        if (line) { out.push(line); line = ''; }
        let w = word;                                   // very long word: hard-break
        while (width(w, size, bold) > maxW) { let k = w.length; while (k > 1 && width(w.slice(0, k), size, bold) > maxW) k--; out.push(w.slice(0, k)); w = w.slice(k); }
        line = w;
      }
      out.push(line);
    }
    return out;
  }

  // blocks: [{type:'title'|'head'|'text'|'rule'|'gap'|'pagebreak', text, bold}]
  function buildPdf(blocks, footerLeft) {
    const PW = 595, PH = 842, M = 54, maxW = PW - 2 * M, FOOT = 40;
    const pages = [];
    let ops = [], y = 0;
    const newPage = () => { ops = []; pages.push(ops); y = PH - M; };
    newPage();
    const need = h => { if (y - h < M + FOOT / 2) newPage(); };
    for (const b of blocks) {
      if (b.type === 'pagebreak') { newPage(); continue; }
      if (b.type === 'gap') { y -= b.h || 8; continue; }
      if (b.type === 'rule') { need(10); y -= 4; ops.push(`0.6 w 0.7 G ${M} ${y} m ${PW - M} ${y} l S`); y -= 8; continue; }
      const size = b.type === 'title' ? 15 : 10, bold = b.type === 'title' || b.type === 'head' || !!b.bold, lead = size * 1.35;
      const indent = b.indent || 0;
      const lines = wrap(stripLinks(b.text || ''), size, bold, maxW - indent);   // last safeguard: no web link ever reaches the PDF
      for (const ln of lines) {
        need(lead);
        y -= lead;
        if (ln) ops.push(`BT /${bold ? 'F2' : 'F1'} ${size} Tf ${M + indent} ${y.toFixed(2)} Td (${esc(ln)}) Tj ET`);
      }
    }
    const n = pages.length;
    pages.forEach((p, i) => {
      const f = winAnsi(`${footerLeft || ''}${footerLeft ? '   |   ' : ''}Page ${i + 1} of ${n}`);
      p.push(`BT /F1 8 Tf 0.4 g ${M} ${M - 22} Td (${esc(f)}) Tj ET 0 g`);
    });
    // objects: 1 catalog, 2 pages, 3 F1, 4 F2, then (content, page) pairs
    const objs = [];
    objs[1] = '<< /Type /Catalog /Pages 2 0 R >>';
    const kids = pages.map((_, i) => `${6 + i * 2} 0 R`).join(' ');
    objs[2] = `<< /Type /Pages /Kids [${kids}] /Count ${n} >>`;
    objs[3] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>';
    objs[4] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>';
    pages.forEach((p, i) => {
      const stream = p.join('\n');
      objs[5 + i * 2] = `<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`;
      objs[6 + i * 2] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PW} ${PH}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${5 + i * 2} 0 R >>`;
    });
    let out = '%PDF-1.4\n%\xE2\xE3\xCF\xD3\n';
    const offs = [];
    for (let i = 1; i < objs.length; i++) { offs[i] = out.length; out += `${i} 0 obj\n${objs[i]}\nendobj\n`; }
    const xref = out.length;
    out += `xref\n0 ${objs.length}\n0000000000 65535 f \n`;
    for (let i = 1; i < objs.length; i++) out += String(offs[i]).padStart(10, '0') + ' 00000 n \n';
    out += `trailer\n<< /Size ${objs.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`;
    const bytes = new Uint8Array(out.length);
    for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i) & 255;
    return bytes;
  }

  // HTML -> plain text without touching the DOM (Outlook may enforce Trusted Types).
  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', ndash: '–', mdash: '—', hellip: '…', rsquo: '’', lsquo: '‘', rdquo: '”', ldquo: '“', bull: '•', copy: '©', reg: '®', trade: '™', euro: '€' };
  function htmlToText(html) {
    let s = String(html || '');
    s = s.replace(/<!--[\s\S]*?-->/g, '').replace(/<(head|style|script|title)\b[\s\S]*?<\/\1\s*>/gi, '');
    s = s.replace(/\r?\n/g, ' ');
    s = s.replace(/<br\s*\/?>/gi, '\n').replace(/<li\b[^>]*>/gi, '\n• ').replace(/<\/(td|th)\s*>/gi, '  ');
    s = s.replace(/<\/(p|div|tr|h[1-6]|ul|ol|table|blockquote|pre|section|article)\s*>/gi, '\n').replace(/<(p|div|h[1-6]|table|blockquote|pre)\b[^>]*>/gi, '\n');
    s = s.replace(/<[^>]+>/g, '');
    s = s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) => {
      if (e[0] === '#') { const c = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); try { return String.fromCodePoint(c); } catch (_) { return ''; } }
      const v = ENT[e.toLowerCase()]; return v === undefined ? m : v;
    });
    return s.replace(/[ \t ]+\n/g, '\n').replace(/\n[ \t]+/g, '\n').replace(/[ \t]{3,}/g, '  ').replace(/\n{3,}/g, '\n\n').trim();
  }

  // Remove web links from text (PDF bodies): "name<https://safelinks...>" keeps "name"; bare URLs are dropped.
  function stripLinks(t) {
    return String(t || '')
      .replace(/\[\s*cid:[^\]]*\]|<\s*cid:[^>]*>/gi, '')   // inline-picture placeholders such as [cid:image001.png@01DC...]
      .replace(/<\s*(?:https?|ftp):\/\/[^>]*>/gi, '')
      .replace(/\b(?:https?|ftp):\/\/[^\s<>"')\]]+/gi, '')
      .replace(/\(\s*\)|\[\s*\]/g, '')
      .replace(/[ \t]{2,}/g, ' ').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  }

  (typeof window !== 'undefined' ? window : globalThis).__oddPdf = { buildPdf, htmlToText, winAnsi, stripLinks };
})();
