'use strict';

/**
 * Seed a ready-to-open demo workspace with realistic version history.
 * Usage: node scripts/seed_demo.js
 */
const fs = require('fs');
const path = require('path');
const { WordRepo } = require('../src/core/repository');

const ROOT = path.join(__dirname, '..');
const SRC = path.join(ROOT, 'demo', '_source');
const DEST = path.join(ROOT, 'demo', '论文项目');

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function main() {
  if (fs.existsSync(DEST)) fs.rmSync(DEST, { recursive: true, force: true });
  fs.mkdirSync(path.join(DEST, '附件'), { recursive: true });

  const chapter = '第三章_轻量化结构设计.docx';
  const proposal = '开题报告.docx';
  const outline = '附件/答辩提纲.docx';

  fs.copyFileSync(path.join(SRC, 'chapter_v1.docx'), path.join(DEST, chapter));
  fs.copyFileSync(path.join(SRC, 'proposal_v1.docx'), path.join(DEST, proposal));
  fs.copyFileSync(path.join(SRC, 'outline_v1.docx'), path.join(DEST, outline));

  const repo = new WordRepo(DEST, { liveDraftsEnabled: false });
  await repo.init();

  // chapter v2 = checkpoint
  fs.copyFileSync(path.join(SRC, 'chapter_v2.docx'), path.join(DEST, chapter));
  await repo.checkpoint(chapter, '完成引言与实验数据修改');
  // chapter v3 = auto
  fs.copyFileSync(path.join(SRC, 'chapter_v3.docx'), path.join(DEST, chapter));
  await repo.processFile(chapter, { type: 'auto' });
  // chapter v4 = checkpoint
  fs.copyFileSync(path.join(SRC, 'chapter_v4.docx'), path.join(DEST, chapter));
  await repo.checkpoint(chapter, '按导师意见润色结论');
  // proposal v2 = checkpoint
  fs.copyFileSync(path.join(SRC, 'proposal_v2.docx'), path.join(DEST, proposal));
  await repo.checkpoint(proposal, '补充研究内容与可制造性约束');

  repo.close();

  // Give the demo a realistic-looking timeline (older timestamps).
  const repoFile = path.join(DEST, '.wordgit', 'repo.json');
  const data = JSON.parse(fs.readFileSync(repoFile, 'utf8'));
  const now = Date.now();
  const setTimes = (rel, offsetsMinutes) => {
    const entry = data.files[rel];
    if (!entry) return;
    entry.history.forEach((v, i) => {
      const minutes = offsetsMinutes[Math.min(i, offsetsMinutes.length - 1)];
      v.ts = new Date(now - minutes * 60000).toISOString();
    });
    entry.addedAt = entry.history[0].ts;
  };
  setTimes(chapter, [60 * 32, 60 * 3 + 20, 18, 2]);
  setTimes(proposal, [60 * 74, 60 * 22]);
  setTimes(outline, [60 * 120]);
  fs.writeFileSync(repoFile, JSON.stringify(data, null, 2), 'utf8');

  console.log('Demo workspace ready:', DEST);
  console.log('Documents:', chapter, '|', proposal, '|', outline);
}

main().catch(err => { console.error(err); process.exit(1); });