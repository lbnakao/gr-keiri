const XLSX = require('xlsx');
const path = require('path');

const files = [
  path.join('C:', 'Users', 'event', 'OneDrive', 'ドキュメント', '_2026年月別経費一覧【リゾート】.xlsx'),
  path.join('C:', 'Users', 'event', 'OneDrive', 'ドキュメント', '_【原本】親通帳（経費）2026.0104~.xlsx'),
  path.join('C:', 'Users', 'event', 'OneDrive', 'ドキュメント', 'R8.2月請求額_確認用.xlsx')
];

for (const f of files) {
  const name = path.basename(f);
  console.log('=== ' + name + ' ===');
  try {
    const wb = XLSX.readFile(f);
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn];
      const ref = ws['!ref'] || 'A1';
      const range = XLSX.utils.decode_range(ref);
      console.log('  Sheet: ' + sn + ' (rows: ' + (range.e.r + 1) + ', cols: ' + (range.e.c + 1) + ')');
      const data = XLSX.utils.sheet_to_csv(ws, { FS: '\t' });
      const lines = data.split('\n').slice(0, 40);
      console.log(lines.join('\n'));
      console.log('');
    }
  } catch (e) {
    console.log('  Error: ' + e.message);
  }
  console.log('');
}
