// Delete readings added more than DAYS days ago (default 30).
// Run by .github/workflows/cleanup-readings.yml every week.
import fs from 'node:fs';
const DAYS = Number(process.env.DAYS || 30);
const idxPath = 'readings/index.json';
if (!fs.existsSync(idxPath)) process.exit(0);
const idx = JSON.parse(fs.readFileSync(idxPath, 'utf8'));
const cutoff = new Date(Date.now() - DAYS * 864e5).toISOString().slice(0, 10);
const keep = [];
for (const it of idx) {
  if (it.added && it.added < cutoff) {
    fs.rmSync('readings/' + it.file, { force: true });
    console.log('deleted', it.file, '(added', it.added + ')');
  } else keep.push(it);
}
if (keep.length !== idx.length) fs.writeFileSync(idxPath, JSON.stringify(keep, null, 1));
console.log(`${idx.length - keep.length} deleted, ${keep.length} kept (cutoff ${cutoff})`);
