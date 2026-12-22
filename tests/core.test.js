const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const AdmZip = require('adm-zip');
const { parseDocxBuffer, parseFlatOpc } = require('../src/core/docx');
const { WordRepo } = require('../src/core/repository');
const {
  addWatchedFolder,
  loadWatchConfig,
  startGuiHeartbeat,
  clearGuiHeartbeat,
  isGuiAlive,
} = require('../src/main/background-watcher');
const { inlineDiff, tokenize } = require('../src/core/diff');

const FIXTURES = path.join(__dirname, 'fixtures');
const fixture = name => path.join(FIXTURES, name);

function makeWorkspace() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wordgit-test-'));
  fs.copyFileSync(fixture('paper_v1.docx'), path.join(dir, '课程论文.docx'));
  return dir;
}

function makeFlatOpcFromDocx(docxPath, transformDocumentXml) {
  const zip = new AdmZip(docxPath);
  let documentXml = zip.getEntry('word/document.xml').getData().toString('utf8');
  if (transformDocumentXml) documentXml = transformDocumentXml(documentXml);
  const stylesXml = zip.getEntry('word/styles.xml').getData().toString('utf8');
  const hfParts = zip.getEntries()
    .filter(e => /^word\/(header|footer)\d*\.xml$/i.test(e.entryName))
    .map(e => `<pkg:part pkg:name="/${e.entryName}" pkg:contentType="application/xml"><pkg:xmlData>${e.getData().toString('utf8')}</pkg:xmlData></pkg:part>`)
    .join('\n');
  const relsEntry = zip.getEntry('word/_rels/document.xml.rels');
  const relsPart = relsEntry
    ? `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>${relsEntry.getData().toString('utf8')}</pkg:xmlData></pkg:part>`
    : '';
  const mediaParts = zip.getEntries()
    .filter(e => /^word\/media\//i.test(e.entryName) && !e.isDirectory)
    .map(e => `<pkg:part pkg:name="/${e.entryName}" pkg:contentType="image/png"><pkg:binaryData>${e.getData().toString('base64')}</pkg:binaryData></pkg:part>`)
    .join('\n');
  return `<?xml version="1.0" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${documentXml}</pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"><pkg:xmlData>${stylesXml}</pkg:xmlData></pkg:part>
${relsPart}
${mediaParts}
${hfParts}
</pkg:package>`;
}

test('中文与英文混合分词保留可读的词级差异', () => {
  const tokens = tokenize('WordGit 让 Word 文档 +12 字');
  assert.ok(tokens.includes('WordGit'));
  assert.ok(tokens.includes('文'));
  const segs = inlineDiff('传统设计流程存在效率瓶颈。', '传统设计流程仍存在明显的效率瓶颈。');
  assert.equal(segs.map(s => s.type + ':' + s.text).join('|'),
    'same:传统设计流程|add:仍|same:存在|add:明显的|same:效率瓶颈。');
});

test('解析 docx：标题、表格、页眉页脚与元数据', () => {
  const parsed = parseDocxBuffer(fs.readFileSync(fixture('paper_v1.docx')));
  assert.equal(parsed.blocks[0].style, '标题 1');
  assert.equal(parsed.meta.tableCount, 1);
  assert.equal(parsed.meta.headingCount, 2);
  assert.ok(parsed.blocks.some(b => b.section === '页眉'));
  assert.ok(parsed.blocks.some(b => b.section === '页脚'));
  const table = parsed.blocks.find(b => b.type === 'table');
  assert.deepEqual(table.rows[1], ['质量', '120 g']);
  assert.ok(parsed.meta.wordCount > 100);
});

test('仓库：导入、自动版本、检查点、格式变化、恢复与去重', async () => {
  const dir = makeWorkspace();
  const repo = new WordRepo(dir, { liveDraftsEnabled: false });
  try {
    await repo.init();
    assert.equal(repo.listFiles().length, 1);
    assert.equal(repo.listFiles()[0].versionCount, 1);
    const rel = '课程论文.docx';

    // 自动保存：修改正文、新增段落与表格单元格
    fs.copyFileSync(fixture('paper_v2.docx'), path.join(dir, rel));
    const r2 = await repo.processFile(rel, { type: 'auto' });
    assert.equal(r2.ok, true);
    assert.equal(r2.unchanged, false);
    assert.equal(repo.getHistory(rel).versions.length, 2);
    assert.match(r2.version.message, /^自动保存/);
    assert.ok(r2.version.summary.addedChars > 0);
    assert.ok(r2.version.summary.tablesModified === 1);

    // 同一内容不会产生重复版本
    const dup = await repo.processFile(rel, { type: 'auto' });
    assert.equal(dup.unchanged, true);
    assert.equal(repo.getHistory(rel).versions.length, 2);

    // 版本差异（最新 vs 上一版）
    const versions = repo.getHistory(rel).versions; // newest first
    const diff = repo.getDiff(rel, versions[1].id, versions[0].id);
    assert.equal(diff.identical, false);
    assert.ok(diff.hunks.length >= 1);
    const modifiedPara = diff.hunks.flatMap(h => h.blocks).find(b => b.kind === 'modified' && b.type === 'paragraph');
    assert.ok(modifiedPara);
    assert.ok(modifiedPara.segments.some(s => s.type === 'add'));
    assert.ok(!modifiedPara.segments.some(s => s.type === 'del'), '纯新增文字不应包含删除片段');

    // 仅格式变化也能被记录
    fs.copyFileSync(fixture('paper_v3.docx'), path.join(dir, rel));
    const cp = await repo.checkpoint(rel, '加粗小标题');
    assert.equal(cp.ok, true);
    assert.equal(cp.version.type, 'checkpoint');
    assert.equal(cp.version.formatOnly, true);
    assert.equal(repo.getHistory(rel).versions.length, 3);
    const diff23 = repo.getDiff(rel, versions[0].id, cp.version.id);
    assert.equal(diff23.identical, true);
    assert.equal(diff23.formatOnly, true);

    // 相同内容不重复保存检查点
    const cpSame = await repo.checkpoint(rel, '重复检查点');
    assert.equal(cpSame.unchanged, true);
    assert.equal(repo.getHistory(rel).versions.length, 3);

    // 恢复历史版本会生成一个新版本，旧历史不丢失
    const v1 = repo.getHistory(rel).versions[2];
    const restored = await repo.restore(rel, v1.id);
    assert.equal(restored.ok, true);
    assert.equal(restored.version.type, 'restore');
    assert.equal(restored.version.message, `恢复自 ${v1.id}`);
    assert.equal(repo.getHistory(rel).versions.length, 4);
    assert.deepEqual(fs.readFileSync(path.join(dir, rel)), fs.readFileSync(fixture('paper_v1.docx')));
    const latestId = repo.getHistory(rel).versions[0].id;
    const revertDiff = repo.getDiff(rel, cp.version.id, latestId);
    assert.ok(revertDiff.summary.removedChars > 0, '恢复到旧版应显示相较差量');

    // 删除后仍保留历史，并且可以恢复
    fs.unlinkSync(path.join(dir, rel));
    repo._markDeleted(rel);
    assert.equal(repo.listFiles()[0].exists, false);
    assert.equal(repo.listFiles()[0].versionCount, 4);
    const back = await repo.restore(rel, v1.id);
    assert.equal(back.ok, true);
    assert.equal(repo.listFiles()[0].exists, true);
  } finally {
    repo.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('实时草稿：未保存的 Word 内容可与最新版本对比', async () => {
  const dir = makeWorkspace();
  const repo = new WordRepo(dir, { liveDraftsEnabled: true });
  try {
    await repo.init();
    const rel = '课程论文.docx';
    const abs = path.join(dir, rel);
    const flat = makeFlatOpcFromDocx(fixture('paper_v1.docx'), xml =>
      xml.replace('</w:body>', '<w:p><w:r><w:t>这是尚未保存的新句子。</w:t></w:r></w:p></w:body>')
    );
    let draftEvent = null;
    repo.on('draft', e => { draftEvent = e; });
    repo.updateDraftFromWord(abs, false, flat, parseFlatOpc);
    assert.ok(draftEvent && draftEvent.state.active);
    assert.ok(draftEvent.state.summary.addedChars > 0);
    const state = repo.getHistory(rel).draft;
    assert.equal(state.active, true);
    const latestId = repo.getHistory(rel).versions[0].id;
    const diff = repo.getDiff(rel, latestId, 'draft');
    assert.equal(diff.identical, false);
    const added = diff.hunks.flatMap(h => h.blocks).find(b => b.kind === 'added' && /尚未保存/.test(b.text));
    assert.ok(added, '草稿差异中应包含未保存的新句子');

    // 输入恢复为已保存内容时，草稿不再是活跃改动
    const flatSame = makeFlatOpcFromDocx(fixture('paper_v1.docx'));
    repo.updateDraftFromWord(abs, true, flatSame, parseFlatOpc);
    assert.equal(repo.getHistory(rel).draft.active, false);
  } finally {
    repo.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('监听保存：文件变化后自动生成版本', async () => {
  const dir = makeWorkspace();
  const repo = new WordRepo(dir, { liveDraftsEnabled: false });
  try {
    await repo.init();
    const rel = '课程论文.docx';
    fs.copyFileSync(fixture('paper_v2.docx'), path.join(dir, rel));
    const deadline = Date.now() + 5000;
    let count = 0;
    while (Date.now() < deadline) {
      const history = repo.getHistory(rel);
      count = history ? history.versions.length : 0;
      if (count >= 2) break;
      await new Promise(r => setTimeout(r, 250));
    }
    assert.equal(count, 2, '文件保存后 5 秒内应自动提交新版本');
  } finally {
    repo.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('恢复前会先备份磁盘上尚未提交的最新内容', async () => {
  const dir = makeWorkspace();
  const repo = new WordRepo(dir, { liveDraftsEnabled: false });
  try {
    await repo.init();
    const rel = '课程论文.docx';
    const v1 = repo.getHistory(rel).versions[0];
    repo.close(); // 停掉监听，模拟“保存后监听器还来不及提交”

    fs.copyFileSync(fixture('paper_v2.docx'), path.join(dir, rel));
    const restored = await repo.restore(rel, v1.id);
    assert.equal(restored.ok, true);

    const versions = repo.getHistory(rel).versions;
    assert.equal(versions.length, 3);
    assert.deepEqual(versions.map(v => v.type), ['restore', 'auto', 'import']);
    assert.deepEqual(fs.readFileSync(path.join(dir, rel)), fs.readFileSync(fixture('paper_v1.docx')));

    // 未提交的新内容已进入历史，可以再恢复回去
    const backupV2 = versions[1];
    const back = await repo.restore(rel, backupV2.id);
    assert.equal(back.ok, true);
    assert.deepEqual(fs.readFileSync(path.join(dir, rel)), fs.readFileSync(fixture('paper_v2.docx')));
  } finally {
    repo.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('插入图片会被识别为图片内容变化而不是仅格式变化', () => {
  const v2 = parseDocxBuffer(fs.readFileSync(fixture('paper_v2.docx')));
  const v4 = parseDocxBuffer(fs.readFileSync(fixture('paper_v4.docx')));
  const images = v4.blocks.filter(b => b.type === 'image');
  assert.equal(images.length, 1);
  assert.equal(images[0].media, 'word/media/image1.png');
  assert.notEqual(v2.contentSig, v4.contentSig);

  const diff = require('../src/core/diff').diffDocuments(v2, v4);
  assert.equal(diff.identical, false);
  assert.equal(diff.formatOnly, false);
  assert.equal(diff.summary.imagesAdded, 1);
  assert.equal(diff.summary.addedChars, 0);
  const imageBlock = diff.hunks.flatMap(h => h.blocks).find(b => b.type === 'image');
  assert.equal(imageBlock.kind, 'added');
  assert.equal(imageBlock.label, '图片 1');
  assert.ok(diff.hunks.some(h => /图片 1 · 新增/.test(h.label)));

  // 替换图片应配对为「替换」而不是删除+新增
  const zip = new AdmZip(fixture('paper_v4.docx'));
  const entry = zip.getEntry('word/media/image1.png');
  zip.updateFile(entry, Buffer.concat([entry.getData(), Buffer.from([0])]));
  const v5 = parseDocxBuffer(zip.toBuffer());
  const diffReplace = require('../src/core/diff').diffDocuments(v4, v5);
  assert.equal(diffReplace.summary.imagesModified, 1);
  assert.equal(diffReplace.summary.imagesAdded, 0);
  assert.equal(diffReplace.summary.imagesRemoved, 0);
  assert.ok(diffReplace.hunks.some(h => /图片 1 · 替换/.test(h.label)));
});

test('带图片的实时草稿与已保存文档内容指纹一致，且差异中带出图片预览', async () => {
  const saved = parseDocxBuffer(fs.readFileSync(fixture('paper_v4.docx')));
  const draft = parseFlatOpc(makeFlatOpcFromDocx(fixture('paper_v4.docx')));
  assert.equal(draft.contentSig, saved.contentSig);
  assert.ok(draft.blocks.some(b => b.type === 'image'));
  assert.ok((draft.mediaDataUrls['word/media/image1.png'] || '').startsWith('data:image/png;base64,'));

  const dir = makeWorkspace();
  const repo = new WordRepo(dir, { liveDraftsEnabled: true });
  try {
    await repo.init();
    const rel = '课程论文.docx';
    const v1 = repo.getHistory(rel).versions[0];
    fs.copyFileSync(fixture('paper_v4.docx'), path.join(dir, rel));
    const res = await repo.processFile(rel, { type: 'auto' });
    assert.equal(res.ok, true);
    assert.ok(/新增 1 张图片/.test(res.version.message), res.version.message);

    const v4 = res.version;
    const diff = repo.getDiff(rel, v1.id, v4.id);
    const imageBlock = diff.hunks.flatMap(h => h.blocks).find(b => b.type === 'image');
    assert.equal(imageBlock.kind, 'added');
    assert.ok((imageBlock.dataUrl || '').startsWith('data:image/png;base64,'));
    assert.equal(diff.summary.imagesAdded, 1);
    assert.equal(diff.formatOnly, false);

    // 未保存草稿（比已保存版本多一段文字）的差异同样带图片预览
    const flat = makeFlatOpcFromDocx(fixture('paper_v4.docx'), xml =>
      xml.replace('</w:body>', `<w:p><w:r><w:t>草稿新增一句。</w:t></w:r></w:p></w:body>`));
    repo.updateDraftFromWord(path.join(dir, rel), false, flat, parseFlatOpc);
    const draftDiff = repo.getDiff(rel, v4.id, 'draft');
    const draftImage = draftDiff.hunks.flatMap(h => h.blocks).find(b => b.type === 'image');
    assert.ok(draftImage, '草稿差异里应包含图片上下文');
    assert.ok((draftImage.dataUrl || '').startsWith('data:image/png;base64,'));

    // 替换图片：前后两张图片都应带可渲染预览
    const replacedZip = new AdmZip(fixture('paper_v4.docx'));
    const mediaEntry = replacedZip.getEntry('word/media/image1.png');
    assert.ok(mediaEntry, 'paper_v4 应包含图片');
    mediaEntry.setData(Buffer.concat([fs.readFileSync(fixture('chart.png')), Buffer.from('replaced')]));
    replacedZip.writeZip(path.join(dir, rel));
    const res5 = await repo.processFile(rel, { type: 'auto' });
    assert.equal(res5.unchanged, false);
    assert.match(res5.version.message, /替换 1 张图片/);
    const diff45 = repo.getDiff(rel, v4.id, res5.version.id);
    const changedImage = diff45.hunks.flatMap(h => h.blocks).find(b => b.type === 'image' && b.kind === 'modified');
    assert.ok(changedImage, '应识别为图片替换');
    assert.ok((changedImage.oldDataUrl || '').startsWith('data:image/png;base64,'));
    assert.ok((changedImage.newDataUrl || '').startsWith('data:image/png;base64,'));
    assert.notEqual(changedImage.oldDataUrl, changedImage.newDataUrl);
  } finally {
    repo.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('后台常驻监听：记录工作区路径并区分软件打开/关闭状态', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wordgit-watch-'));
  try {
    const folder = path.join(dir, '论文');
    addWatchedFolder(dir, folder);
    addWatchedFolder(dir, folder);
    assert.deepEqual(loadWatchConfig(dir).folders, [path.resolve(folder)]);
    assert.equal(isGuiAlive(dir), false);
    const timer = startGuiHeartbeat(dir);
    assert.equal(isGuiAlive(dir), true);
    clearInterval(timer);
    clearGuiHeartbeat(dir);
    assert.equal(isGuiAlive(dir), false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});