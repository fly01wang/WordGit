'use strict';

const { diffArrays } = require('diff');

const TOKEN_RE = /[A-Za-z0-9]+(?:['’\-][A-Za-z0-9]+)*|\s+|[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]|[^\sA-Za-z0-9\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/g;

function tokenize(text) {
  return String(text || '').match(TOKEN_RE) || [];
}

function nonSpaceLength(text) {
  return String(text || '').replace(/\s/g, '').length;
}

function bigramCounts(text) {
  const s = String(text || '').replace(/\s/g, '');
  const counts = new Map();
  if (s.length === 1) {
    counts.set(s, 1);
    return counts;
  }
  for (let i = 0; i < s.length - 1; i++) {
    const g = s.slice(i, i + 2);
    counts.set(g, (counts.get(g) || 0) + 1);
  }
  return counts;
}

function diceFromCounts(a, b) {
  let totalA = 0;
  let totalB = 0;
  let overlap = 0;
  for (const v of a.values()) totalA += v;
  for (const v of b.values()) totalB += v;
  if (!totalA || !totalB) return 0;
  for (const [k, v] of a) {
    if (b.has(k)) overlap += Math.min(v, b.get(k));
  }
  return (2 * overlap) / (totalA + totalB);
}

function textSimilarity(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (sa === sb) return 1;
  if (!sa || !sb) return 0;
  return diceFromCounts(bigramCounts(sa), bigramCounts(sb));
}

function tableSimilarity(a, b) {
  const sa = (a.rows || []).map(r => r.join(' ')).join('\n');
  const sb = (b.rows || []).map(r => r.join(' ')).join('\n');
  return textSimilarity(sa, sb);
}

function blockSimilarity(a, b) {
  if (a.type !== b.type) return 0;
  if ((a.section || '') !== (b.section || '')) return 0;
  if (a.type === 'image') return a.hash === b.hash ? 1 : 0.42;
  if (a.type === 'paragraph') return textSimilarity(a.text, b.text);
  return tableSimilarity(a, b);
}

function mergeSegments(segments) {
  const out = [];
  for (const seg of segments) {
    if (!seg.text) continue;
    const last = out[out.length - 1];
    if (last && last.type === seg.type) last.text += seg.text;
    else out.push({ type: seg.type, text: seg.text });
  }
  return out;
}

function cleanInlineSegments(segments) {
  // Raw character-level Myers diffs often keep a stray shared character inside a
  // rewritten sentence ("前 / 提 / 升 / 下"). Group each replacement between strong
  // common anchors into one readable deletion followed by one insertion.
  const out = [];
  let cluster = [];

  const flush = () => {
    if (!cluster.length) return;
    const hasAdd = cluster.some(s => s.type === 'add');
    const hasDel = cluster.some(s => s.type === 'del');
    if (hasAdd && hasDel) {
      const oldText = cluster.filter(s => s.type !== 'add').map(s => s.text).join('');
      const newText = cluster.filter(s => s.type !== 'del').map(s => s.text).join('');
      if (oldText) out.push({ type: 'del', text: oldText });
      if (newText) out.push({ type: 'add', text: newText });
    } else {
      out.push(...cluster);
    }
    cluster = [];
  };

  for (const seg of segments) {
    if (seg.type === 'same') {
      const contentLen = nonSpaceLength(seg.text);
      const hasWordChar = /[A-Za-z0-9\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]/.test(seg.text);
      const strongAnchor = contentLen >= 3 || (!hasWordChar && contentLen > 0);
      if (strongAnchor) {
        flush();
        out.push(seg);
      } else {
        cluster.push(seg);
      }
    } else {
      cluster.push(seg);
    }
  }
  flush();
  return mergeSegments(out);
}

function inlineDiff(oldText, newText) {
  const a = tokenize(oldText);
  const b = tokenize(newText);
  const parts = diffArrays(a, b);
  const segments = [];
  for (const part of parts) {
    const type = part.added ? 'add' : part.removed ? 'del' : 'same';
    segments.push({ type, text: part.value.join('') });
  }
  return cleanInlineSegments(mergeSegments(segments));
}

function blockKey(block) {
  if (block.type === 'table') {
    return 't|' + (block.section || '') + '|' + JSON.stringify(block.rows || []);
  }
  if (block.type === 'image') {
    return 'i|' + (block.section || '') + '|' + (block.hash || '');
  }
  return 'p|' + (block.section || '') + '|' + (block.style || '') + '|' + (block.text || '');
}

function buildLabelMaps(blocks) {
  let p = 0;
  let t = 0;
  let img = 0;
  return blocks.map(b => {
    let label;
    if (b.type === 'table') {
      t += 1;
      label = `表格 ${t}`;
    } else if (b.type === 'image') {
      img += 1;
      label = `图片 ${img}`;
    } else {
      p += 1;
      label = `段落 ${p}`;
    }
    return b.section ? `${b.section} · ${label}` : label;
  });
}

function emptySummary() {
  return {
    addedChars: 0,
    removedChars: 0,
    paragraphsAdded: 0,
    paragraphsRemoved: 0,
    paragraphsModified: 0,
    tablesAdded: 0,
    tablesRemoved: 0,
    tablesModified: 0,
    imagesAdded: 0,
    imagesRemoved: 0,
    imagesModified: 0,
    styleOnlyChanges: 0,
  };
}

function countSegments(segments, type) {
  let count = 0;
  for (const seg of segments) {
    if (seg.type === type) count += nonSpaceLength(seg.text);
  }
  return count;
}

function segmentsSummary(segments) {
  return {
    addedChars: countSegments(segments, 'add'),
    removedChars: countSegments(segments, 'del'),
  };
}

function makeParagraphResult(kind, block, label, oldIndex, newIndex, extra = {}) {
  return {
    kind,
    type: 'paragraph',
    section: block.section || null,
    style: block.style || '正文',
    text: block.text || '',
    label,
    oldIndex: oldIndex ?? null,
    newIndex: newIndex ?? null,
    ...extra,
  };
}

function makeImageResult(kind, block, label, oldIndex, newIndex, extra = {}) {
  return {
    kind,
    type: 'image',
    section: block.section || null,
    media: block.media || null,
    hash: block.hash || null,
    label,
    oldIndex: oldIndex ?? null,
    newIndex: newIndex ?? null,
    ...extra,
  };
}

function tableRowsBasic(rows, kind, segmentType) {
  return (rows || []).map(row => ({
    kind,
    cells: row.map(text => ({
      text,
      segments: [{ type: segmentType, text }],
    })),
  }));
}

function makeContextTable(block) {
  return {
    kind: 'context',
    type: 'table',
    section: block.section || null,
    rows: tableRowsBasic(block.rows, 'context', 'same'),
  };
}

function makeAddedTable(block) {
  return {
    kind: 'added',
    type: 'table',
    section: block.section || null,
    rows: tableRowsBasic(block.rows, 'added', 'add'),
    rowCount: (block.rows || []).length,
    colCount: (block.rows || []).reduce((m, r) => Math.max(m, r.length), 0),
  };
}

function makeRemovedTable(block) {
  return {
    kind: 'removed',
    type: 'table',
    section: block.section || null,
    rows: tableRowsBasic(block.rows, 'removed', 'del'),
    rowCount: (block.rows || []).length,
    colCount: (block.rows || []).reduce((m, r) => Math.max(m, r.length), 0),
  };
}

function diffRows(oldRows, newRows) {
  const oldKeys = oldRows.map(r => JSON.stringify(r));
  const newKeys = newRows.map(r => JSON.stringify(r));
  const parts = diffArrays(oldKeys, newKeys);
  const outRows = [];
  const stats = { addedChars: 0, removedChars: 0, modifiedRows: 0, addedRows: 0, removedRows: 0 };
  let oldPtr = 0;
  let newPtr = 0;
  let i = 0;

  function similarityCells(a, b) {
    const sa = a.join(' ');
    const sb = b.join(' ');
    return textSimilarity(sa, sb);
  }

  while (i < parts.length) {
    const part = parts[i];
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.count; k++) {
        const row = newRows[newPtr];
        outRows.push({
          kind: 'context',
          cells: row.map(text => ({ text, segments: [{ type: 'same', text }] })),
        });
        oldPtr += 1;
        newPtr += 1;
      }
      i += 1;
      continue;
    }
    const groupOld = [];
    const groupNew = [];
    while (i < parts.length && (parts[i].added || parts[i].removed)) {
      const p = parts[i];
      if (p.removed) {
        for (let k = 0; k < p.count; k++) {
          groupOld.push({ row: oldRows[oldPtr], idx: oldPtr });
          oldPtr += 1;
        }
      } else if (p.added) {
        for (let k = 0; k < p.count; k++) {
          groupNew.push({ row: newRows[newPtr], idx: newPtr });
          newPtr += 1;
        }
      }
      i += 1;
    }
    let oldStart = 0;
    for (const nItem of groupNew) {
      let bestPos = -1;
      let bestScore = -1;
      for (let oi = oldStart; oi < groupOld.length; oi++) {
        const score = similarityCells(groupOld[oi].row, nItem.row);
        if (score > bestScore) {
          bestScore = score;
          bestPos = oi;
        }
      }
      if (bestPos >= 0 && bestScore >= 0.3) {
        for (let oi = oldStart; oi < bestPos; oi++) {
          outRows.push(tableRowsBasic([groupOld[oi].row], 'removed', 'del')[0]);
          for (const c of groupOld[oi].row) stats.removedChars += nonSpaceLength(c);
          stats.removedRows += 1;
        }
        const oldRow = groupOld[bestPos].row;
        const newRow = nItem.row;
        const cols = Math.max(oldRow.length, newRow.length);
        const cells = [];
        for (let c = 0; c < cols; c++) {
          const oldCell = oldRow[c] ?? '';
          const newCell = newRow[c] ?? '';
          const segments = inlineDiff(oldCell, newCell);
          cells.push({ text: newCell, removedText: oldCell, segments });
          stats.addedChars += countSegments(segments, 'add');
          stats.removedChars += countSegments(segments, 'del');
        }
        outRows.push({ kind: 'modified', cells });
        stats.modifiedRows += 1;
        oldStart = bestPos + 1;
      } else {
        outRows.push(tableRowsBasic([nItem.row], 'added', 'add')[0]);
        for (const c of nItem.row) stats.addedChars += nonSpaceLength(c);
        stats.addedRows += 1;
      }
    }
    while (oldStart < groupOld.length) {
      const item = groupOld[oldStart++];
      outRows.push(tableRowsBasic([item.row], 'removed', 'del')[0]);
      for (const c of item.row) stats.removedChars += nonSpaceLength(c);
      stats.removedRows += 1;
    }
  }
  return { rows: outRows, stats };
}

function makeModifiedTable(oldBlock, newBlock) {
  const rowDiff = diffRows(oldBlock.rows || [], newBlock.rows || []);
  return {
    item: {
      kind: 'modified',
      type: 'table',
      section: newBlock.section || null,
      rows: rowDiff.rows,
      rowCount: rowDiff.rows.length,
      colCount: rowDiff.rows.reduce((m, r) => Math.max(m, r.cells.length), 0),
    },
    stats: rowDiff.stats,
  };
}

function diffDocuments(oldDoc, newDoc) {
  const oldBlocks = (oldDoc && oldDoc.blocks) || [];
  const newBlocks = (newDoc && newDoc.blocks) || [];
  const summary = emptySummary();

  if (oldDoc && newDoc && oldDoc.contentSig === newDoc.contentSig) {
    const formatOnly = oldDoc.layoutSig !== newDoc.layoutSig;
    return {
      identical: true,
      formatOnly,
      summary,
      hunks: [],
      oldMeta: oldDoc.meta || null,
      newMeta: newDoc.meta || null,
    };
  }

  const oldLabels = buildLabelMaps(oldBlocks);
  const newLabels = buildLabelMaps(newBlocks);
  const oldKeys = oldBlocks.map(blockKey);
  const newKeys = newBlocks.map(blockKey);
  const parts = diffArrays(oldKeys, newKeys);

  const results = [];
  let oldPtr = 0;
  let newPtr = 0;
  let pi = 0;

  function addContext(oldIdx, newIdx) {
    const block = newBlocks[newIdx];
    const base = {
      kind: 'context',
      type: block.type,
      section: block.section || null,
      label: newLabels[newIdx],
      oldIndex: oldIdx,
      newIndex: newIdx,
    };
    if (block.type === 'table') {
      results.push({ ...base, ...makeContextTable(block) });
    } else if (block.type === 'image') {
      results.push({ ...base, media: block.media || null, hash: block.hash || null });
    } else {
      results.push({ ...base, style: block.style || '正文', text: block.text || '' });
    }
  }

  function pushAddedBlock(block, label, idx) {
    if (block.type === 'table') {
      results.push({
        kind: 'added', type: 'table', section: block.section || null,
        label, oldIndex: null, newIndex: idx,
        ...makeAddedTable(block),
      });
      summary.tablesAdded += 1;
      for (const row of block.rows) for (const c of row) summary.addedChars += nonSpaceLength(c);
    } else if (block.type === 'image') {
      results.push(makeImageResult('added', block, label, null, idx));
      summary.imagesAdded += 1;
    } else {
      results.push(makeParagraphResult('added', block, label, null, idx, {
        style: block.style || '正文', text: block.text || '',
      }));
      summary.paragraphsAdded += 1;
      summary.addedChars += nonSpaceLength(block.text);
    }
  }

  function pushRemovedBlock(block, label, idx) {
    if (block.type === 'table') {
      results.push({
        kind: 'removed', type: 'table', section: block.section || null,
        label, oldIndex: idx, newIndex: null,
        ...makeRemovedTable(block),
      });
      summary.tablesRemoved += 1;
      for (const row of block.rows) for (const c of row) summary.removedChars += nonSpaceLength(c);
    } else if (block.type === 'image') {
      results.push(makeImageResult('removed', block, label, idx, null));
      summary.imagesRemoved += 1;
    } else {
      results.push(makeParagraphResult('removed', block, label, idx, null, {
        style: block.style || '正文', text: block.text || '',
      }));
      summary.paragraphsRemoved += 1;
      summary.removedChars += nonSpaceLength(block.text);
    }
  }

  function processGroup(oldItems, newItems) {
    if (!oldItems.length && !newItems.length) return;
    if (!oldItems.length) {
      for (const n of newItems) {
        pushAddedBlock(n.block, newLabels[n.idx], n.idx);
      }
      return;
    }
    if (!newItems.length) {
      for (const o of oldItems) {
        pushRemovedBlock(o.block, oldLabels[o.idx], o.idx);
      }
      return;
    }

    // Monotonic greedy pairing: similar blocks become "modified" with inline diff.
    let oldStart = 0;
    for (const n of newItems) {
      let bestPos = -1;
      let bestScore = -1;
      for (let oi = oldStart; oi < oldItems.length; oi++) {
        const score = blockSimilarity(oldItems[oi].block, n.block);
        if (score > bestScore) {
          bestScore = score;
          bestPos = oi;
        }
      }

      if (bestPos >= 0 && bestScore >= 0.34) {
        for (let oi = oldStart; oi < bestPos; oi++) {
          const o = oldItems[oi];
          pushRemovedBlock(o.block, oldLabels[o.idx], o.idx);
        }

        const o = oldItems[bestPos];
        const oldBlock = o.block;
        const newBlock = n.block;
        if (newBlock.type === 'table') {
          const { item, stats } = makeModifiedTable(oldBlock, newBlock);
          results.push({
            ...item,
            label: newLabels[n.idx],
            oldIndex: o.idx,
            newIndex: n.idx,
          });
          summary.tablesModified += 1;
          summary.addedChars += stats.addedChars;
          summary.removedChars += stats.removedChars;
        } else if (newBlock.type === 'image') {
          results.push({
            kind: 'modified',
            type: 'image',
            section: newBlock.section || null,
            label: newLabels[n.idx],
            media: newBlock.media || null,
            hash: newBlock.hash || null,
            oldMedia: oldBlock.media || null,
            oldHash: oldBlock.hash || null,
            oldIndex: o.idx,
            newIndex: n.idx,
          });
          summary.imagesModified += 1;
        } else {
          const segments = inlineDiff(oldBlock.text, newBlock.text);
          const segStats = segmentsSummary(segments);
          const styleChange = oldBlock.style !== newBlock.style
            ? { from: oldBlock.style || '正文', to: newBlock.style || '正文' }
            : null;
          results.push(makeParagraphResult('modified', newBlock, newLabels[n.idx], o.idx, n.idx, {
            style: newBlock.style || '正文',
            oldStyle: oldBlock.style || '正文',
            segments,
            styleChange,
            text: newBlock.text || '',
            oldText: oldBlock.text || '',
          }));
          summary.paragraphsModified += 1;
          summary.addedChars += segStats.addedChars;
          summary.removedChars += segStats.removedChars;
          if (styleChange && segStats.addedChars === 0 && segStats.removedChars === 0) {
            summary.styleOnlyChanges += 1;
          }
        }
        oldStart = bestPos + 1;
      } else {
        pushAddedBlock(n.block, newLabels[n.idx], n.idx);
      }
    }
    while (oldStart < oldItems.length) {
      const o = oldItems[oldStart++];
      pushRemovedBlock(o.block, oldLabels[o.idx], o.idx);
    }
  }

  while (pi < parts.length) {
    const part = parts[pi];
    if (!part.added && !part.removed) {
      for (let k = 0; k < part.count; k++) {
        addContext(oldPtr, newPtr);
        oldPtr += 1;
        newPtr += 1;
      }
      pi += 1;
      continue;
    }
    const groupOld = [];
    const groupNew = [];
    while (pi < parts.length && (parts[pi].added || parts[pi].removed)) {
      const p = parts[pi];
      if (p.removed) {
        for (let k = 0; k < p.count; k++) {
          groupOld.push({ block: oldBlocks[oldPtr], idx: oldPtr });
          oldPtr += 1;
        }
      } else if (p.added) {
        for (let k = 0; k < p.count; k++) {
          groupNew.push({ block: newBlocks[newPtr], idx: newPtr });
          newPtr += 1;
        }
      }
      pi += 1;
    }
    processGroup(groupOld, groupNew);
  }

  // Build hunks: every change plus up to 2 context blocks around it.
  const changeIdx = [];
  for (let k = 0; k < results.length; k++) {
    if (results[k].kind !== 'context') changeIdx.push(k);
  }
  const ranges = [];
  const CONTEXT = 2;
  for (const idx of changeIdx) {
    const start = Math.max(0, idx - CONTEXT);
    const end = Math.min(results.length - 1, idx + CONTEXT);
    const last = ranges[ranges.length - 1];
    if (last && start <= last.end + 1) {
      last.end = Math.max(last.end, end);
      last.changeCount += 1;
      last.firstChangeIdx = last.firstChangeIdx ?? idx;
    } else {
      ranges.push({ start, end, changeCount: 1, firstChangeIdx: idx });
    }
  }

  const kindLabel = {
    added: '新增',
    removed: '删除',
    modified: '修改',
  };

  const hunks = ranges.map((range, hunkIdx) => {
    const blocks = results.slice(range.start, range.end + 1);
    const firstChange = results[range.firstChangeIdx];
    let label;
    if (range.changeCount === 1) {
      let suffix = kindLabel[firstChange.kind] || '变化';
      if (firstChange.type === 'image' && firstChange.kind === 'modified') {
        suffix = '替换';
      }
      if (firstChange.styleChange &&
          !(firstChange.segments || []).some(s => s.type !== 'same')) {
        suffix = `样式改为 ${firstChange.styleChange.to}`;
      }
      label = `${firstChange.label} · ${suffix}`;
    } else {
      label = `${firstChange.label} 等 ${range.changeCount} 处变化`;
    }
    return {
      id: `hunk-${hunkIdx + 1}`,
      label,
      changeCount: range.changeCount,
      blocks,
      hasHeaderFooter: blocks.some(b => b.section),
    };
  });

  return {
    identical: false,
    formatOnly: false,
    summary,
    hunks,
    oldMeta: oldDoc ? oldDoc.meta || null : null,
    newMeta: newDoc ? newDoc.meta || null : null,
  };
}

module.exports = {
  diffDocuments,
  tokenize,
  inlineDiff,
  textSimilarity,
};