/**
 * Word (.docx) → MedCommand protocol converter.
 *
 * Built around how protocol books are laid out in Word (see A114 Protocol
 * Formatting Guide):
 *   - Each protocol starts at a Heading 2 ("M406: Hyperglycemia and ...").
 *     Heading 1 marks a book section ("IV. Medical"), used to suggest a tag.
 *   - The protocol body is a table. Its header rows hold the title, the
 *     protocol number and "Last Modified"; each body row has a scope label
 *     in the left cell (ALL, EMT, MEDIC, OH, KY - ALL, ...) and the content
 *     in the right cell. Those rows become `::: level` sections.
 *   - Outlines use Word multi-level numbering (I, A, 1, a, i). Markdown can
 *     only number 1, 2, 3, so the real labels are computed from numbering.xml
 *     and written as literal text, the same way hand-converted protocols
 *     already look in MedCommand.
 *   - Internal hyperlinks (bookmarks) between protocols become
 *     `protocol:@ref` links, resolved to real ids by the admin client.
 *   - Embedded images become reference-style image definitions, which the
 *     admin client compresses before saving.
 *
 * A document with no Heading 2s is treated as a single protocol.
 */

'use strict';

const mammoth  = require('mammoth');
const documents = require('mammoth/lib/documents');
const numberingXml = require('mammoth/lib/docx/numbering-xml');
const domino   = require('@mixmark-io/domino');
const JSZip    = require('jszip');
const TurndownService = require('turndown');
const { gfm }  = require('turndown-plugin-gfm');

// ─────────────────────────────────────────────────
// Word numbering → literal outline labels
// ─────────────────────────────────────────────────
// mammoth only tells us whether a list level is ordered. Wrap its numbering
// reader so each level also carries numId, abstractNumId, format, label
// template and start value, which is everything needed to compute the label
// Word would display. Other mammoth behaviour is unchanged.
const originalReadNumberingXml = numberingXml.readNumberingXml;
numberingXml.readNumberingXml = function (root, options) {
  const base = originalReadNumberingXml(root, options);
  const abstractNums = {};
  root.getElementsByTagName('w:abstractNum').forEach(el => {
    const levels = {};
    el.getElementsByTagName('w:lvl').forEach(lvl => {
      const ilvl = lvl.attributes['w:ilvl'] || '0';
      levels[ilvl] = {
        fmt:   lvl.firstOrEmpty('w:numFmt').attributes['w:val'] || 'decimal',
        text:  lvl.firstOrEmpty('w:lvlText').attributes['w:val'],
        start: parseInt(lvl.firstOrEmpty('w:start').attributes['w:val'] || '1', 10),
        paragraphStyleId: lvl.firstOrEmpty('w:pStyle').attributes['w:val'],
      };
    });
    abstractNums[el.attributes['w:abstractNumId']] = {
      levels,
      numStyleLink: el.firstOrEmpty('w:numStyleLink').attributes['w:val'],
    };
  });
  const nums = {};
  root.getElementsByTagName('w:num').forEach(el => {
    const overrides = {};
    el.getElementsByTagName('w:lvlOverride').forEach(o => {
      const so = o.firstOrEmpty('w:startOverride').attributes['w:val'];
      if (so !== undefined) overrides[o.attributes['w:ilvl'] || '0'] = parseInt(so, 10);
    });
    nums[el.attributes['w:numId']] = {
      abstractNumId: el.first('w:abstractNumId').attributes['w:val'],
      overrides,
    };
  });

  function findLevel(numId, level, depth = 0) {
    const num = nums[numId];
    if (!num || depth > 5) return null;
    const abs = abstractNums[num.abstractNumId];
    if (!abs) return null;
    if (abs.numStyleLink) {
      const style = options.styles.findNumberingStyleById(abs.numStyleLink);
      return style && style.numId ? findLevel(style.numId, level, depth + 1) : null;
    }
    const lvl = abs.levels[level];
    if (!lvl) return null;
    return {
      isOrdered: lvl.fmt !== 'bullet',
      level: String(level),
      paragraphStyleId: lvl.paragraphStyleId,
      mc: { ...lvl, level: String(level), numId, abstractNumId: num.abstractNumId, abs, overrides: num.overrides },
    };
  }

  return { findLevel, findLevelByParagraphStyleId: base.findLevelByParagraphStyleId };
};

function toRoman(n) {
  if (n <= 0 || n >= 4000) return String(n);
  const map = [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
  let out = '';
  for (const [v, s] of map) while (n >= v) { out += s; n -= v; }
  return out;
}

function toLetters(n) {
  // Word repeats the letter past z: a … z, aa … zz, aaa …
  if (n <= 0) return String(n);
  const ch = String.fromCharCode(97 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}

function formatNumber(n, fmt) {
  switch (fmt) {
    case 'upperRoman':  return toRoman(n);
    case 'lowerRoman':  return toRoman(n).toLowerCase();
    case 'upperLetter': return toLetters(n).toUpperCase();
    case 'lowerLetter': return toLetters(n);
    case 'decimalZero': return n < 10 ? '0' + n : String(n);
    case 'none':        return '';
    default:            return String(n);
  }
}

// Tracks Word's list counters across the whole document. Counters belong to
// the abstract list, so separate table cells that share a list continue the
// outline (I, II in an ALL row, then III in the next MEDIC row), exactly as
// Word shows it.
function createNumberer() {
  const counters = {};      // abstractNumId -> { ilvl: count }
  const seenNum = new Set();

  return function label(mc) {
    const lvl = parseInt(mc.level, 10) || 0;
    const c = counters[mc.abstractNumId] || (counters[mc.abstractNumId] = {});
    // "Restart numbering" in Word creates a new w:num with a startOverride.
    if (!seenNum.has(mc.numId)) {
      seenNum.add(mc.numId);
      for (const [ilvl, start] of Object.entries(mc.overrides)) c[ilvl] = start - 1;
    }
    // A sub-item that appears before any item of a parent level counts as
    // having used the parent's first number, so the parent's next item is
    // its second one (Word shows "B." there, not "A.").
    for (let k = 0; k < lvl; k++) {
      if (c[k] === undefined) c[k] = (mc.abs.levels[k] || {}).start || 1;
    }
    const start = mc.start;
    c[lvl] = (c[lvl] === undefined ? start - 1 : c[lvl]) + 1;
    for (const k of Object.keys(c)) if (parseInt(k, 10) > lvl) delete c[k];

    if (mc.fmt === 'bullet') return null;
    const template = mc.text === undefined ? `%${lvl + 1}.` : mc.text;
    return template.replace(/%(\d)/g, (_, d) => {
      const i = parseInt(d, 10) - 1;
      const info = mc.abs.levels[i] || {};
      const n = c[i] === undefined ? (info.start || 1) : c[i];
      return formatNumber(n, i === lvl ? mc.fmt : (info.fmt || 'decimal'));
    }).trim();
  };
}

// ─────────────────────────────────────────────────
// Markdown conversion
// ─────────────────────────────────────────────────
function createTurndown() {
  const td = new TurndownService({ headingStyle: 'atx', codeBlockStyle: 'fenced', bulletListMarker: '-' });
  td.use(gfm);
  // Mammoth emits empty <a id> bookmarks everywhere; drop them.
  td.addRule('bookmark', {
    filter: node => node.nodeName === 'A' && !node.getAttribute('href'),
    replacement: content => content,
  });
  return td;
}

const LABEL_NORM = s => s.toUpperCase().replace(/[\s ]+/g, ' ').replace(/\s*[-–—]\s*/g, '-').trim();

// Map a table row label ("KY - ALL", "MEDIC", "OH") to a skill level id.
function makeLevelMatcher(levels) {
  const byKey = new Map();
  for (const l of levels) {
    byKey.set(LABEL_NORM(l.id), l.id);
    byKey.set(LABEL_NORM(l.name), l.id);
  }
  return function match(text) {
    const key = LABEL_NORM(text || '');
    if (!key || key.length > 20) return null;
    const flipped = key.split('-').reverse().join('-');     // "EMT-OH" → "OH-EMT"
    return byKey.get(key) || byKey.get(key + '-ALL') || byKey.get(flipped) || null;
  };
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

// Suggest a tag from the book section heading ("IV. Medical" → medical,
// "III. Cardiac" → cardiology).
function makeTagMatcher(tags) {
  return function match(section) {
    const words = (section || '').toLowerCase()
      .replace(/^[ivxlc]+\.\s*/, '').replace(/\bob\b|\bgyn\b/g, ' obstetrics ')
      .replace(/[^a-z\s]/g, ' ').split(/\s+/).filter(w => w.length >= 4);
    for (const t of tags) {
      const names = [t.id, t.name].map(s => String(s || '').toLowerCase());
      for (const w of words) {
        for (const n of names) {
          if (n === w || n.startsWith(w.slice(0, 5)) || w.startsWith(n.slice(0, 5))) return t.id;
        }
      }
    }
    return null;
  };
}

// "M406: …", "SB200 - …", "App A: …", "Appendix K: …"
const CODE_RE = /^\s*([A-Z]{1,3}\s?-?\d{2,4}[A-Z]?|App(?:endix)?\.?\s+[A-Z0-9]{1,2})\s*[:.\-–—]\s*(\S.*)$/i;

// One spelling per protocol number, used for links and for matching
// against protocols already in MedCommand ("Appendix A" == "APP A").
function normalizeCode(code) {
  return String(code || '').toUpperCase().replace(/^APP(ENDIX)?\.?/, 'APP').replace(/[\s\-.]/g, '');
}

function cleanText(s) {
  return (s || '').replace(/[\s ]+/g, ' ').trim();
}

// ─────────────────────────────────────────────────
// Drawn flowcharts
// ─────────────────────────────────────────────────
// Flowcharts drawn with Word shapes are groups of text boxes. Mammoth can
// only pull out their text, unordered and often twice, which reads as a
// jumble of fragments. Replace each such drawing with a marker so the
// protocol says plainly that a flowchart is missing. A lone text box (one
// box, which Word stores twice inside mc:AlternateContent) is kept as text.
const DIAGRAM_MARK = 'MCDRAWNFLOWCHARTMARK';

function replaceOutermost(xml, tags, fn) {
  const open = new RegExp(`<(${tags.join('|')})[\\s>/]`, 'g');
  let out = '', pos = 0, m;
  open.lastIndex = 0;
  while ((m = open.exec(xml))) {
    const tag = m[1], start = m.index;
    const re = new RegExp(`<${tag}[\\s>/]|</${tag}>`, 'g');
    re.lastIndex = start;
    let depth = 0, end = -1, t;
    while ((t = re.exec(xml))) {
      if (t[0].startsWith('</')) { if (--depth === 0) { end = t.index + t[0].length; break; } }
      else if (!xml.startsWith('/>', xml.indexOf('>', t.index) - 1)) depth++;
      else if (depth === 0) { end = xml.indexOf('>', t.index) + 1; break; }
    }
    if (end < 0) break;
    out += xml.slice(pos, start) + fn(xml.slice(start, end), start);
    pos = end;
    open.lastIndex = end;
  }
  return out + xml.slice(pos);
}

async function markDrawnDiagrams(buffer) {
  let zip;
  try { zip = await JSZip.loadAsync(buffer); } catch { return buffer; }
  const file = zip.file('word/document.xml');
  if (!file) return buffer;
  const xml = await file.async('string');
  let count = 0;
  const next = replaceOutermost(xml, ['mc:AlternateContent', 'w:drawing', 'w:pict'], (el, start) => {
    const boxes = (el.match(/<w:txbxContent[\s>]/g) || []).length;
    if (boxes <= (el.startsWith('<mc:') ? 2 : 1)) return el;
    count++;
    // Inside a run a bare <w:t> is valid; elsewhere it needs its own run.
    const inRun = Math.max(xml.lastIndexOf('<w:r>', start), xml.lastIndexOf('<w:r ', start)) > xml.lastIndexOf('</w:r>', start);
    return inRun ? `<w:t>${DIAGRAM_MARK}</w:t>` : `<w:r><w:t>${DIAGRAM_MARK}</w:t></w:r>`;
  });
  if (!count) return buffer;
  zip.file('word/document.xml', next);
  return zip.generateAsync({ type: 'nodebuffer' });
}

// ─────────────────────────────────────────────────
// Main entry
// ─────────────────────────────────────────────────
async function convertDocx(buffer, { levels = [], tags = [], filename = '' } = {}) {
  const warnings = new Set();
  const images = [];        // index -> { dataUrl, alt }
  const numberer = createNumberer();

  buffer = await markDrawnDiagrams(buffer);
  const result = await mammoth.convertToHtml({ buffer }, {
    styleMap: [
      "p[style-name='TOC Heading'] => !",
      "p[style-name='toc 1'] => !",
      "p[style-name='toc 2'] => !",
      "p[style-name='toc 3'] => !",
    ],
    ignoreEmptyParagraphs: true,
    // Replace ordered list numbering with the literal label Word displays.
    transformDocument: mammoth.transforms.paragraph(p => {
      const mc = p.numbering && p.numbering.mc;
      if (!mc) return p;
      const label = numberer(mc);
      if (label === null) return p;           // bullet: keep as a Markdown list
      const children = label ? [documents.run([documents.text(label + ' ')]), ...p.children] : p.children;
      return { ...p, children, numbering: null };
    }),
    convertImage: mammoth.images.imgElement(async image => {
      const type = image.contentType || '';
      if (!/^image\/(png|jpe?g|gif|bmp|webp)$/i.test(type)) {
        warnings.add(`An image in ${type || 'an unknown format'} could not be converted (re-save it in Word as PNG or JPEG).`);
        return { src: 'mcimg:skip' };
      }
      const b64 = await image.read('base64');
      images.push({ dataUrl: `data:${type};base64,${b64}` });
      return { src: `mcimg:${images.length - 1}`, alt: image.altText || '' };
    }),
  });

  for (const m of result.messages) {
    if (/Unrecognised (paragraph|run|table) style|unrecognised element/i.test(m.message)) continue;
    if (/image\/x-(emf|wmf)/i.test(m.message)) continue;   // reported above
    warnings.add(m.message);
  }

  const doc = domino.createDocument(`<!doctype html><html><body>${result.value}</body></html>`);
  const body = doc.body;
  const matchLevel = makeLevelMatcher(levels);
  const matchTag = makeTagMatcher(tags);
  const td = createTurndown();

  // Drop images that could not be converted.
  Array.from(body.querySelectorAll('img[src="mcimg:skip"]')).forEach(img => img.remove());

  // Mammoth puts every footnote/endnote in one list at the end of the
  // document. Pull them out so each can follow the protocol that cites it.
  const notes = new Map();   // "footnote-3" -> text
  Array.from(body.querySelectorAll('li[id^="footnote-"], li[id^="endnote-"]')).forEach(li => {
    Array.from(li.querySelectorAll('a[href^="#footnote-ref-"], a[href^="#endnote-ref-"]')).forEach(a => a.remove());
    notes.set(li.id, cleanText(li.textContent));
    const list = li.parentNode;
    li.remove();
    if (list && !list.querySelector('li')) list.remove();
  });

  // ── Split the top-level nodes into protocols at each Heading 2 ──
  const top = Array.from(body.childNodes);
  const hasH2 = !!body.querySelector('h2');
  const groups = [];
  let section = '';
  let current = null;
  const skipped = { frontMatter: false };

  for (const node of top) {
    if (node.nodeType !== 1) continue;
    if (hasH2 && node.nodeName === 'H1') {
      section = cleanText(node.textContent);
      current = null;
      continue;
    }
    const h2 = node.nodeName === 'H2' ? node : node.querySelector && node.querySelector('h2');
    if (hasH2 && h2) {
      current = { section, heading: cleanText(h2.textContent), nodes: [] };
      groups.push(current);
    }
    if (!current) {
      if (hasH2) { skipped.frontMatter = true; continue; }
      current = { section: '', heading: '', nodes: [] };
      groups.push(current);
    }
    current.nodes.push(node);
  }

  // Bookmark id → group index, for cross-protocol links.
  const anchorOwner = new Map();
  groups.forEach((g, i) => {
    for (const n of g.nodes) {
      if (n.id) anchorOwner.set(n.id, i);
      n.querySelectorAll && Array.from(n.querySelectorAll('[id]')).forEach(a => anchorOwner.set(a.id, i));
    }
  });

  const refs = groups.map((g, i) => {
    const m = g.heading.match(CODE_RE);
    return m ? normalizeCode(m[1]) : 'IMPORT' + (i + 1);
  });

  const protocols = groups.map((g, i) => {
    const pWarnings = [];
    const m = g.heading.match(CODE_RE);
    const code = m ? normalizeCode(m[1]) : '';
    let revised = '';
    const chunks = [];      // { level|null, html }

    function pushChunk(level, html) {
      if (!html || !cleanText(html.replace(/<(?!img)[^>]+>/g, ' ')) && !/<img/i.test(html)) return;
      const last = chunks[chunks.length - 1];
      if (last && last.level === level) last.html += '\n' + html;
      else chunks.push({ level, html });
    }

    for (const node of g.nodes) {
      if (node.nodeName === 'H2') continue;
      if (node.nodeName !== 'TABLE') { pushChunk(null, node.outerHTML); continue; }

      // The protocol's header block (title, number, agency, effective year,
      // "Last Modified:" with its value in the same cell or the next row)
      // is the leading rows of its table. Read the date, then drop them.
      let rows = Array.from(node.querySelectorAll('tr')).filter(r => r.closest('table') === node);
      const cellsOf = r => Array.from(r.children).filter(c => /^T[DH]$/.test(c.nodeName));
      const isLevelRow = r => { const c = cellsOf(r); return c.length >= 2 && !!matchLevel(cleanText(c[0].textContent)); };
      const DATE_RE = /^[\d/.\-\s]{4,12}$/;
      let headerEnd = 0, afterLastModified = false;
      for (const r of rows) {
        if (isLevelRow(r)) break;
        const texts = cellsOf(r).map(c => cleanText(c.textContent));
        const lmCell = texts.map(t => t.match(/^last (?:modified|review(?:ed)?|revised)\s*:?\s*(.*)$/i)).find(Boolean);
        const isHeader = (r.parentNode && r.parentNode.nodeName === 'THEAD') || r.querySelector('h2') || lmCell ||
                         (code && texts.some(t => normalizeCode(t) === code)) ||
                         (afterLastModified && texts.length === 1 && DATE_RE.test(texts[0]));
        if (!isHeader) break;
        if (lmCell && !revised && DATE_RE.test(lmCell[1])) revised = lmCell[1];
        if (afterLastModified && !revised && texts.length === 1 && DATE_RE.test(texts[0])) revised = texts[0];
        afterLastModified = !!lmCell;
        headerEnd++;
      }
      rows.slice(0, headerEnd).forEach(r => r.remove());
      rows = rows.slice(headerEnd);
      if (!rows.length) continue;

      if (!rows.some(isLevelRow)) {
        const thead = node.querySelector('thead');
        if (thead && !thead.querySelector('tr')) thead.remove();
        pushChunk(null, node.outerHTML);
        continue;
      }
      const rowCells = rows.map(cellsOf);

      for (let r = 0; r < rows.length; r++) {
        const cells = rowCells[r];
        const label = cells.length >= 2 ? cleanText(cells[0].textContent) : '';
        const level = label ? matchLevel(label) : null;
        if (level) {
          pushChunk(level, cells.slice(1).map(c => c.innerHTML).join('\n'));
        } else if (label && label.length <= 20) {
          pWarnings.push(`Row label "${label}" doesn't match a skill level, so it was kept as regular content. Wrap it in the right ::: section.`);
          pushChunk(null, `<p><strong>${escapeHtml(label)}</strong></p>` + cells.slice(1).map(c => c.innerHTML).join('\n'));
        } else {
          pushChunk(null, cells.map(c => c.innerHTML).join('\n'));
        }
      }
    }

    // ── HTML fragment → Markdown ──
    const imageIds = new Map();   // image index -> ref id
    const cited = [];             // footnote texts, in order of first citation
    let diagrams = 0;             // drawn flowcharts replaced by a notice
    function toMarkdown(html) {
      const frag = domino.createDocument(`<!doctype html><html><body>${html}</body></html>`).body;
      Array.from(frag.querySelectorAll('a[href^="#footnote-"], a[href^="#endnote-"]')).forEach(a => {
        const text = notes.get(a.getAttribute('href').slice(1));
        const sup = a.closest('sup') || a;
        if (!text) { sup.remove(); return; }
        let n = cited.indexOf(text) + 1;
        if (!n) n = cited.push(text);
        sup.replaceWith(frag.ownerDocument.createTextNode(`[${n}]`));
      });
      Array.from(frag.querySelectorAll('a[href^="#"]')).forEach(a => {
        const target = anchorOwner.get(a.getAttribute('href').slice(1));
        if (target !== undefined && target !== i) a.setAttribute('href', 'protocol:@' + refs[target]);
        else a.replaceWith(...Array.from(a.childNodes));           // TOC / same-protocol / dead links
      });
      Array.from(frag.querySelectorAll('img')).forEach(img => {
        const mm = (img.getAttribute('src') || '').match(/^mcimg:(\d+)$/);
        if (!mm) { img.remove(); return; }
        const idx = parseInt(mm[1], 10);
        if (!imageIds.has(idx)) imageIds.set(idx, 'img-' + code.toLowerCase().replace(/[^a-z0-9]/g, '') + 'x' + imageIds.size);
        img.setAttribute('src', 'mcimgref:' + imageIds.get(idx));
      });
      // Simple data tables (no merged cells, one paragraph per cell): treat the
      // first row as the header so they come out as Markdown tables.
      Array.from(frag.querySelectorAll('table')).forEach(t => {
        if (t.querySelector('thead, th')) return;
        const cells = Array.from(t.querySelectorAll('td'));
        const simple = cells.every(c => !c.getAttribute('colspan') && !c.getAttribute('rowspan') &&
          !c.querySelector('ol, ul, table') && c.querySelectorAll('p').length <= 1);
        const first = t.querySelector('tr');
        if (!simple || !first) return;
        Array.from(first.children).forEach(td0 => {
          const th = frag.ownerDocument.createElement('th');
          th.innerHTML = td0.innerHTML;
          td0.replaceWith(th);
        });
      });
      let md = td.turndown(frag.innerHTML);
      md = md.replace(new RegExp(`(?:${DIAGRAM_MARK}\\s*)+`, 'g'), () => {
        diagrams++;
        return '\n\n> **⚠ Flowchart not imported.** This part of the Word protocol is a flowchart drawn with shapes. ' +
          'In Word, right-click the flowchart and choose Save as Picture, then add it here with **+ Image**.\n\n';
      });
      md = md.replace(/!\[([^\]]*)\]\(mcimgref:([^)]+)\)/g, (_, alt, id) => `![${alt.replace(/[\[\]]/g, '') || 'Image'}][${id}]`);
      return md.replace(/\n{3,}/g, '\n\n').trim();
    }

    const parts = [];
    if (g.heading) parts.push('## ' + g.heading);
    for (const c of chunks) {
      const md = toMarkdown(c.html);
      if (!md) continue;
      parts.push(c.level ? `::: ${c.level}\n${md}\n:::` : md);
    }
    if (cited.length) {
      parts.push('**Footnotes**\n\n' + cited.map((t, k) => `[${k + 1}] ${td.escape(t)}`).join('\n\n'));
    }
    let content = parts.join('\n\n');
    if (imageIds.size) {
      content += '\n\n' + [...imageIds].map(([idx, id]) => `[${id}]: <${images[idx].dataUrl}>`).join('\n') + '\n';
    }

    if (diagrams) pWarnings.unshift(`${diagrams === 1 ? 'A flowchart' : diagrams + ' flowcharts'} drawn with Word shapes could not be converted. Add ${diagrams === 1 ? 'it' : 'them'} as ${diagrams === 1 ? 'an image' : 'images'} after importing.`);
    const levelsUsed = [...new Set(chunks.map(c => c.level).filter(Boolean))];
    if (!levelsUsed.length && groups.length > 1) pWarnings.push('No skill-level rows (ALL / EMT / MEDIC …) were found.');

    return {
      ref: refs[i],
      code,
      title: g.heading || titleFromFilename(filename),
      section: g.section,
      tags: [matchTag(g.section)].filter(Boolean),
      revised,
      levelsUsed,
      imageCount: imageIds.size,
      warnings: pWarnings,
      content,
    };
  }).filter(p => p.content.replace(/^##.*$/m, '').trim());

  if (skipped.frontMatter) warnings.add('Title page and table of contents before the first protocol were skipped.');
  return { protocols, warnings: [...warnings] };
}

function titleFromFilename(name) {
  return (name || 'Imported protocol').replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ').replace(/\s+/g, ' ').trim()
    .replace(/\b\w/g, c => c.toUpperCase());
}

module.exports = { convertDocx, titleFromFilename, normalizeCode, CODE_RE, _internal: { formatNumber, createNumberer, makeLevelMatcher, makeTagMatcher } };
