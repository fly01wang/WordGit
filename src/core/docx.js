'use strict';

const crypto = require('crypto');
const path = require('path');
const AdmZip = require('adm-zip');
const { XMLParser } = require('fast-xml-parser');

const XML_OPTIONS = {
  preserveOrder: true,
  removeNSPrefix: true,
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  parseTagValue: false,
  trimValues: false,
  processEntities: true,
  htmlEntities: false,
};

const parser = new XMLParser(XML_OPTIONS);

const CJK_RE = /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/g;
const LATIN_WORD_RE = /[A-Za-z0-9]+(?:['’\-][A-Za-z0-9]+)*/g;

const SKIP_TEXT_TAGS = new Set([
  'pPr', 'rPr', 'del', 'moveFrom', 'delText', 'instrText', 'drawing', 'pict',
  'object', 'footnoteReference', 'endnoteReference', 'commentRangeStart',
  'commentRangeEnd', 'commentReference', 'proofErr', 'bookmarkStart',
  'bookmarkEnd', 'lastRenderedPageBreak', 'sectPr', 'tblPr', 'trPr', 'tcPr',
  'numPr', 'tblGrid', 'tblPrEx', 'rPrChange', 'pPrChange', 'moveFromRangeStart',
  'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
]);

function sha256(data) {
  return crypto.createHash('sha256').update(data).digest('hex');
}

function tagOf(node) {
  if (!node || typeof node !== 'object') return null;
  for (const key of Object.keys(node)) {
    if (key !== ':@' && key !== '#text') return key;
  }
  return null;
}

function getChildren(node, tag) {
  if (!node) return [];
  const value = node[tag];
  return Array.isArray(value) ? value : [];
}

function findChild(node, tag) {
  return getChildren(node, tag)[0] || null;
}

function getAttr(node, name) {
  const attrs = node && node[':@'];
  if (!attrs) return undefined;
  return attrs['@_' + name];
}

function textOfNode(node) {
  if (!node) return '';
  if (typeof node['#text'] === 'string') return node['#text'];
  if (typeof node['#text'] === 'number') return String(node['#text']);
  return '';
}

function normalizeText(text) {
  return String(text || '')
    .replace(/\u00a0/g, ' ')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/ {2,}/g, ' ')
    .trim();
}

function normalizeStyleName(name, id) {
  let s = String(name || id || '正文').trim();
  if (/^(normal|正文|body text)$/i.test(s)) return '正文';
  let m = s.match(/^heading\s*([1-9])$/i) || s.match(/^标题\s*([1-9])$/);
  if (m) return `标题 ${m[1]}`;
  if (/^Title$/i.test(s) || s === '标题') return '标题';
  if (/^Subtitle$/i.test(s) || s === '副标题') return '副标题';
  if (/^(header|footer)$/i.test(s)) return '正文';
  return s || '正文';
}

function parseStyleMap(stylesXml) {
  const map = new Map();
  if (!stylesXml) return map;
  try {
    const root = parser.parse(stylesXml);
    const stylesNode = root.find(n => n.styles || n.style);
    const styles = stylesNode ? getChildren(stylesNode, 'styles') : [];
    for (const style of styles) {
      if (!style || !style.style) continue;
      const type = getAttr(style, 'type');
      const id = getAttr(style, 'styleId');
      if (!id || (type && type !== 'paragraph')) continue;
      const nameNode = style.style.find(n => n && n.name);
      const name = nameNode ? getAttr(nameNode, 'val') : id;
      map.set(id, normalizeStyleName(name, id));
    }
  } catch (_) {
    // A damaged styles.xml should not prevent text extraction.
  }
  return map;
}

function collectText(nodes, out) {
  if (!Array.isArray(nodes)) return;
  for (const node of nodes) {
    const tag = tagOf(node);
    if (!tag) continue;
    if (tag === 't') {
      const tNode = getChildren(node, 't')[0];
      out.push(textOfNode(tNode));
    } else if (tag === 'tab') {
      out.push('\t');
    } else if (tag === 'br' || tag === 'cr') {
      out.push(' ');
    } else if (tag === 'noBreakHyphen') {
      out.push('-');
    } else if (tag === 'softHyphen' || tag === 'sym') {
      // invisible / symbol font glyphs are intentionally skipped
    } else if (!SKIP_TEXT_TAGS.has(tag)) {
      collectText(node[tag], out);
    }
  }
}

function paragraphStyle(pNode, styleMap) {
  const pChildren = (pNode && pNode.p) || [];
  const pPrWrapper = pChildren.find(n => n && n.pPr);
  const pPrChildren = pPrWrapper ? pPrWrapper.pPr : [];
  let style = '正文';
  if (pPrChildren.length) {
    const pStyleWrapper = pPrChildren.find(n => n && n.pStyle);
    const id = pStyleWrapper ? getAttr(pStyleWrapper, 'val') : null;
    if (id) style = styleMap.get(id) || normalizeStyleName(null, id);
    const numPrWrapper = pPrChildren.find(n => n && n.numPr);
    if (numPrWrapper && style === '正文') {
      const numIdWrapper = (numPrWrapper.numPr || []).find(n => n && n.numId);
      const numId = numIdWrapper ? getAttr(numIdWrapper, 'val') : null;
      if (numId !== '0') style = '列表';
    }
    const outlineWrapper = pPrChildren.find(n => n && n.outlineLvl);
    if (outlineWrapper) {
      const lvl = Number(getAttr(outlineWrapper, 'val'));
      if (Number.isFinite(lvl) && lvl >= 0 && lvl <= 8 && style === '正文') {
        style = lvl === 0 ? '标题' : `标题 ${lvl + 1}`;
      }
    }
  }
  return style;
}

function parseParagraph(pNode, styleMap, section) {
  const parts = [];
  collectText(getChildren(pNode, 'p'), parts);
  const text = normalizeText(parts.join(''));
  if (!text) return null;
  return {
    type: 'paragraph',
    style: paragraphStyle(pNode, styleMap),
    text,
    section: section || null,
  };
}

function collectCellText(tcNode, styleMap) {
  const parts = [];
  const visitBlocks = (nodes) => {
    for (const node of nodes) {
      const tag = tagOf(node);
      if (!tag) continue;
      if (tag === 'p') {
        const p = parseParagraph(node, styleMap, null);
        if (p) parts.push(p.text);
      } else if (tag === 'tbl') {
        const tbl = parseTable(node, styleMap, null);
        if (tbl) {
          for (const row of tbl.rows) parts.push(row.join(' | '));
        }
      } else if (tag === 'sdt' || tag === 'sdtContent' || tag === 'customXml') {
        visitBlocks(node[tag] || []);
      }
    }
  };
  visitBlocks(getChildren(tcNode, 'tc'));
  return parts.join('\n').replace(/[ \t]+\n/g, '\n').trim();
}

function parseTable(tblNode, styleMap, section) {
  const rows = [];
  const tblChildren = (tblNode && tblNode.tbl) || [];
  for (const tr of tblChildren) {
    if (!tr || !tr.tr) continue;
    const cells = [];
    for (const tc of tr.tr) {
      if (!tc || !tc.tc) continue;
      cells.push(collectCellText(tc, styleMap));
    }
    if (cells.some(c => c.trim())) rows.push(cells);
  }
  if (!rows.length) return null;
  return { type: 'table', rows, section: section || null };
}

const IMAGE_EXT_RE = /\.(png|jpe?g|gif|bmp|webp|tiff?|emf|wmf|svg)$/i;
const BROWSER_IMAGE_RE = /\.(png|jpe?g|gif|bmp|webp|svg)$/i;

function mediaMime(mediaPath) {
  const ext = String(mediaPath || '').toLowerCase().split('.').pop();
  switch (ext) {
    case 'png': return 'image/png';
    case 'jpg':
    case 'jpeg': return 'image/jpeg';
    case 'gif': return 'image/gif';
    case 'bmp': return 'image/bmp';
    case 'webp': return 'image/webp';
    case 'svg': return 'image/svg+xml';
    case 'tif':
    case 'tiff': return 'image/tiff';
    default: return 'application/octet-stream';
  }
}

function parseRelsXml(xml) {
  const map = new Map();
  if (!xml) return map;
  const re = /<Relationship\b([^>]*)\/?>/g;
  let m;
  while ((m = re.exec(String(xml)))) {
    const attrs = m[1];
    const id = (attrs.match(/\bId="([^"]*)"/) || [])[1];
    const target = (attrs.match(/\bTarget="([^"]*)"/) || [])[1];
    const mode = (attrs.match(/\bTargetMode="([^"]*)"/) || [])[1];
    if (!id || !target) continue;
    if (mode && mode.toLowerCase() === 'external') continue;
    map.set(id, target);
  }
  return map;
}

function buildPartRels(entryMap, partName) {
  const parts = String(partName || '').split('/');
  const base = parts.pop();
  const relsName = parts.concat('_rels', base + '.rels').join('/');
  const entry = entryMap.get(relsName);
  if (!entry) return new Map();
  try {
    return parseRelsXml(entry.getData().toString('utf8'));
  } catch (_) {
    return new Map();
  }
}

function resolveMediaTarget(target) {
  let t = String(target || '').replace(/\\/g, '/').trim();
  if (!t) return null;
  if (t.startsWith('/')) return t.replace(/^\/+/, '');
  t = t.replace(/^\.\//, '');
  const resolved = path.posix.normalize('word/' + t);
  if (resolved.startsWith('..')) return null;
  return resolved;
}

function lookupMediaHash(mediaHashes, media) {
  if (!mediaHashes || !media) return null;
  if (mediaHashes[media]) return { media, hash: mediaHashes[media] };
  try {
    const decoded = decodeURIComponent(media);
    if (decoded !== media && mediaHashes[decoded]) return { media: decoded, hash: mediaHashes[decoded] };
  } catch (_) { /* ignore malformed escape */ }
  return null;
}

function collectImageRIds(nodes, out) {
  if (!Array.isArray(nodes)) return;
  for (const node of nodes) {
    const tag = tagOf(node);
    if (!tag) continue;
    if (tag === 'blip') {
      const rid = getAttr(node, 'embed') || getAttr(node, 'link');
      if (rid) out.push(rid);
    } else if (tag === 'imagedata') {
      const rid = getAttr(node, 'id') || getAttr(node, 'embed');
      if (rid) out.push(rid);
    } else if (tag === 'pPr' || tag === 'rPr' || tag === 'tblPr' || tag === 'trPr' || tag === 'tcPr' || tag === 'sectPr') {
      // skip properties / section properties
    } else if (node[tag]) {
      collectImageRIds(node[tag], out);
    }
  }
}

function extractParagraphImages(pNode, styleMap, section, ctx) {
  if (!ctx || !ctx.relMap || !ctx.mediaHashes) return [];
  const rids = [];
  collectImageRIds(getChildren(pNode, 'p'), rids);
  const out = [];
  const seen = new Set();
  for (const rid of rids) {
    if (seen.has(rid)) continue;
    seen.add(rid);
    const target = ctx.relMap.get(rid);
    if (!target) continue;
    const media = resolveMediaTarget(target);
    if (!media) continue;
    const found = lookupMediaHash(ctx.mediaHashes, media);
    if (!found) continue;
    out.push({ type: 'image', media: found.media, hash: found.hash, section: section || null });
  }
  return out;
}

function appendUnreferencedMedia(blocks, mediaHashes, section) {
  if (!mediaHashes) return;
  const used = new Set();
  for (const block of blocks) {
    if (block && block.type === 'image' && block.media) used.add(block.media);
  }
  for (const media of Object.keys(mediaHashes)) {
    if (used.has(media)) continue;
    if (!IMAGE_EXT_RE.test(media)) continue;
    if (!BROWSER_IMAGE_RE.test(media) && !/\.(tiff?|emf|wmf)$/i.test(media)) continue;
    blocks.push({ type: 'image', media, hash: mediaHashes[media], section: section || null });
    used.add(media);
  }
}

function visitBlockNodes(nodes, styleMap, section, blocks, ctx) {
  for (const node of nodes) {
    const tag = tagOf(node);
    if (!tag) continue;
    if (tag === 'p') {
      const block = parseParagraph(node, styleMap, section);
      if (block) blocks.push(block);
      const imgs = extractParagraphImages(node, styleMap, section, ctx);
      for (const img of imgs) blocks.push(img);
    } else if (tag === 'tbl') {
      const block = parseTable(node, styleMap, section);
      if (block) blocks.push(block);
    } else if (tag === 'sdt' || tag === 'sdtContent' || tag === 'customXml') {
      visitBlockNodes(node[tag] || [], styleMap, section, blocks, ctx);
    }
  }
}

function parseDocumentXml(documentXml, styleMap, section, ctx) {
  const blocks = [];
  const root = parser.parse(documentXml);
  const wrapper = root.find(n => n.document || n.hdr || n.ftr || n.footnotes || n.endnotes);
  if (!wrapper) return blocks;
  let content = null;
  if (wrapper.document) {
    const bodyNode = (wrapper.document || []).find(n => n.body);
    content = bodyNode ? bodyNode.body : wrapper.document;
  } else if (wrapper.hdr) {
    content = wrapper.hdr;
  } else if (wrapper.ftr) {
    content = wrapper.ftr;
  } else if (wrapper.footnotes) {
    content = wrapper.footnotes;
  } else if (wrapper.endnotes) {
    content = wrapper.endnotes;
  }
  visitBlockNodes(content || [], styleMap || new Map(), section || null, blocks, ctx || null);
  return blocks;
}

function normalizeXmlForLayout(xml) {
  if (!xml) return '';
  return String(xml)
    .replace(/<\?xml[^?]*\?>/g, '')
    .replace(/\s+[\w.-]*rsid[\w.-]*="[^"]*"/gi, '')
    .replace(/\s+w14:paraId="[^"]*"/gi, '')
    .replace(/\s+w14:textId="[^"]*"/gi, '')
    .replace(/<w:proofErr\b[^>]*\/>/g, '')
    .replace(/<w:lastRenderedPageBreak\b[^>]*\/>/g, '')
    .replace(/>\s+</g, '><')
    .trim();
}

function blockText(block) {
  if (!block) return '';
  if (block.type === 'paragraph') return block.text || '';
  if (block.type === 'table') return (block.rows || []).map(r => r.join('\t')).join('\n');
  return '';
}

function computeMeta(blocks, extras = {}) {
  let allText = '';
  let paragraphCount = 0;
  let tableCount = 0;
  let headingCount = 0;
  for (const block of blocks) {
    if (block.type === 'paragraph') {
      paragraphCount += 1;
      if (/^标题/.test(block.style || '')) headingCount += 1;
      allText += block.text + '\n';
    } else if (block.type === 'table') {
      tableCount += 1;
      for (const row of block.rows) allText += row.join(' ') + '\n';
    }
  }
  const cjk = allText.match(CJK_RE) || [];
  const latin = allText.match(LATIN_WORD_RE) || [];
  const wordCount = cjk.length + latin.length;
  const charCount = allText.replace(/\s/g, '').length;
  return {
    wordCount,
    charCount,
    paragraphCount,
    tableCount,
    headingCount,
    imageCount: extras.imageCount || 0,
    charCountWithSpaces: allText.replace(/\n/g, '').length,
  };
}

function contentSignatureFromBlocks(blocks) {
  const normalized = blocks.map(b => {
    if (b.type === 'table') {
      return ['t', b.section || '', b.rows];
    }
    if (b.type === 'image') {
      return ['i', b.section || '', b.hash || ''];
    }
    return ['p', b.section || '', b.style || '', b.text || ''];
  });
  return sha256(JSON.stringify(normalized));
}

function prepareParsed({ blocks, mediaHashes, layoutMaterial, imageCount, mediaDataUrls }) {
  const contentSig = contentSignatureFromBlocks(blocks);
  const hashes = mediaHashes || {};
  const mediaSig = sha256(JSON.stringify(Object.keys(hashes).sort().map(k => [k, hashes[k]])));
  const semanticSig = sha256(contentSig + ':' + mediaSig);
  const layoutSig = sha256(normalizeXmlForLayout(layoutMaterial || '') + ':' + mediaSig);
  // layoutMaterial is supplied separately for saved packages. For flat OPC drafts
  // it is derived from document.xml, which is enough to detect layout-only edits.
  const meta = computeMeta(blocks, { imageCount });
  const parsed = {
    blocks,
    meta,
    mediaHashes: hashes,
    contentSig,
    semanticSig,
    layoutSig,
    imageCount: imageCount || 0,
  };
  if (mediaDataUrls) parsed.mediaDataUrls = mediaDataUrls;
  return parsed;
}

function parseDocxBuffer(buffer) {
  let zip;
  try {
    zip = new AdmZip(buffer);
  } catch (err) {
    throw new Error('无法读取这个 Word 文件，文件可能已损坏或正被占用');
  }
  const entries = zip.getEntries();
  const entryMap = new Map(entries.map(e => [e.entryName, e]));

  const docEntry = entryMap.get('word/document.xml');
  if (!docEntry) {
    throw new Error('文件不是有效的 .docx 文档（缺少 word/document.xml）');
  }
  const documentXml = docEntry.getData().toString('utf8');
  const stylesXml = entryMap.has('word/styles.xml')
    ? entryMap.get('word/styles.xml').getData().toString('utf8')
    : '';
  const styleMap = parseStyleMap(stylesXml);

  const media = entries.filter(e => /^word\/media\//i.test(e.entryName) && !e.isDirectory);
  const mediaHashes = {};
  for (const entry of media) {
    mediaHashes[entry.entryName] = sha256(entry.getData());
  }

  const docRelMap = buildPartRels(entryMap, 'word/document.xml');
  const blocks = parseDocumentXml(documentXml, styleMap, null, { relMap: docRelMap, mediaHashes });

  // Headers and footers are included as separate labelled blocks.
  const hfEntries = entries
    .filter(e => /^word\/(header|footer)\d*\.xml$/i.test(e.entryName))
    .sort((a, b) => {
      const ka = (/header/i.test(a.entryName) ? '0' : '1') + a.entryName.replace(/\D/g, '').padStart(4, '0');
      const kb = (/header/i.test(b.entryName) ? '0' : '1') + b.entryName.replace(/\D/g, '').padStart(4, '0');
      return ka.localeCompare(kb);
    });
  for (const entry of hfEntries) {
    const section = /header/i.test(entry.entryName) ? '页眉' : '页脚';
    try {
      const partRels = buildPartRels(entryMap, entry.entryName);
      const relMap = partRels.size ? partRels : docRelMap;
      const hfBlocks = parseDocumentXml(entry.getData().toString('utf8'), styleMap, section, { relMap, mediaHashes });
      blocks.push(...hfBlocks);
    } catch (_) {
      // ignore damaged optional parts
    }
  }
  // Images that only live inside table cells or drawing canvases still need to be
  // visible in diffs even if we cannot attach them to a top-level paragraph.
  appendUnreferencedMedia(blocks, mediaHashes, null);

  const layoutMaterial = [documentXml, stylesXml]
    .concat(hfEntries.map(e => e.getData().toString('utf8')))
    .join('\n');

  return prepareParsed({
    blocks,
    mediaHashes,
    layoutMaterial,
    imageCount: media.filter(e => IMAGE_EXT_RE.test(e.entryName)).length,
  });
}

function extractFlatOpcPart(xml, partName) {
  const escaped = partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`<pkg:part\\b[^>]*pkg:name="${escaped}"[^>]*>([\\s\\S]*?)<\\/pkg:part>`);
  const match = String(xml || '').match(re);
  if (!match) return '';
  const inner = match[1];
  const dataMatch = inner.match(/<pkg:xmlData\b[^>]*>([\s\S]*?)<\/pkg:xmlData>/);
  return (dataMatch ? dataMatch[1] : inner).trim();
}

function extractFlatOpcMedia(xml) {
  const mediaHashes = {};
  const mediaDataUrls = {};
  const partRe = /<pkg:part\b([^>]*)>([\s\S]*?)<\/pkg:part>/g;
  let m;
  while ((m = partRe.exec(String(xml || '')))) {
    const attrs = m[1];
    const nameMatch = attrs.match(/\bpkg:name="([^"]+)"/);
    if (!nameMatch) continue;
    const partName = nameMatch[1];
    if (!/^\/word\/media\//i.test(partName)) continue;
    const media = partName.replace(/^\/+/, '');
    const inner = m[2];
    const bd = inner.match(/<pkg:binaryData[^>]*>([\s\S]*?)<\/pkg:binaryData>/);
    if (!bd) continue;
    const b64 = bd[1].replace(/\s+/g, '');
    let buf;
    try {
      buf = Buffer.from(b64, 'base64');
    } catch (_) {
      continue;
    }
    mediaHashes[media] = sha256(buf);
    if (BROWSER_IMAGE_RE.test(media)) {
      mediaDataUrls[media] = `data:${mediaMime(media)};base64,${b64}`;
    }
  }
  return { mediaHashes, mediaDataUrls };
}

function parseFlatOpc(xml) {
  const xmlText = String(xml || '');
  const documentXml = extractFlatOpcPart(xml, '/word/document.xml');
  if (!documentXml) {
    throw new Error('无法从 Word 草稿中读取正文');
  }
  const stylesXml = extractFlatOpcPart(xml, '/word/styles.xml');
  const styleMap = parseStyleMap(stylesXml);
  const relsXml = extractFlatOpcPart(xml, '/word/_rels/document.xml.rels');
  const docRelMap = parseRelsXml(relsXml);
  const { mediaHashes, mediaDataUrls } = extractFlatOpcMedia(xml);
  const blocks = parseDocumentXml(documentXml, styleMap, null, { relMap: docRelMap, mediaHashes });

  const hfParts = [];
  const hfPartRe = /<pkg:part\b[^>]*pkg:name="(\/word\/(?:header|footer)\d*\.xml)"[^>]*>[\s\S]*?<\/pkg:part>/g;
  const hfNames = [];
  let m;
  while ((m = hfPartRe.exec(xmlText))) hfNames.push(m[1]);
  hfNames.sort((a, b) => {
    const ka = (/header/i.test(a) ? '0' : '1') + a.replace(/\D/g, '').padStart(4, '0');
    const kb = (/header/i.test(b) ? '0' : '1') + b.replace(/\D/g, '').padStart(4, '0');
    return ka.localeCompare(kb);
  });
  for (const name of hfNames) {
    const section = /header/i.test(name) ? '页眉' : '页脚';
    const partXml = extractFlatOpcPart(xml, name);
    if (!partXml) continue;
    try {
      const relName = name.replace(/^\/word\//, '/word/_rels/') + '.rels';
      const relXml = extractFlatOpcPart(xml, relName);
      const relMap = relXml ? parseRelsXml(relXml) : docRelMap;
      blocks.push(...parseDocumentXml(partXml, styleMap, section, { relMap, mediaHashes }));
      hfParts.push(partXml);
    } catch (_) {
      // ignore
    }
  }
  appendUnreferencedMedia(blocks, mediaHashes, null);

  const imageCount = Object.keys(mediaHashes).filter(k => IMAGE_EXT_RE.test(k)).length ||
    (xmlText.match(/pkg:name="\/word\/media\//g) || []).length;
  return prepareParsed({
    blocks,
    mediaHashes,
    layoutMaterial: [documentXml, stylesXml].concat(hfParts).join('\n'),
    imageCount,
    mediaDataUrls,
  });
}

function emptyDocument() {
  return prepareParsed({
    blocks: [],
    mediaHashes: {},
    layoutMaterial: '',
    imageCount: 0,
  });
}

module.exports = {
  parseDocxBuffer,
  parseFlatOpc,
  extractFlatOpcPart,
  emptyDocument,
  normalizeText,
  normalizeXmlForLayout,
  sha256,
  blockText,
  contentSignatureFromBlocks,
  mediaMime,
  IMAGE_EXT_RE,
  BROWSER_IMAGE_RE,
};