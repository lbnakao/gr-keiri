const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const dir = path.join('C:', path.sep, 'Users', 'event', 'OneDrive', 'ドキュメント');
console.log('Dir:', dir);
console.log('Dir exists:', fs.existsSync(dir));

const files = fs.readdirSync(dir).filter(f => f.includes('経費一覧'));
console.log('Matching files:', files);

if (files.length > 0) {
  const fp = path.join(dir, files[0]);
  console.log('Reading:', fp);
  const wb = XLSX.readFile(fp);
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    const ref = ws['!ref'] || 'A1';
    const range = XLSX.utils.decode_range(ref);
    console.log('  Sheet: ' + sn + ' (rows: ' + (range.e.r + 1) + ', cols: ' + (range.e.c + 1) + ')');
    const data = XLSX.utils.sheet_to_csv(ws, { FS: '\t' });
    const lines = data.split('\n').slice(0, 50);
    console.log(lines.join('\n'));
    console.log('');
  }
}
