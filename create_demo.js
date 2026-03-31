const ExcelJS = require('exceljs');

async function main() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GR経理デモ';

  // ============================================================
  // Common styles
  // ============================================================
  const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
  const headerFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const greenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF92D050' } };
  const greenHeaderFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const darkGreenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF548235' } };
  const redFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC00000' } };
  const redFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const grayFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7F7F7F' } };
  const grayFont = { color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const lightRedFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF5F5' } };
  const lightGreenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF0FFF4' } };
  const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
  const orangeFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFED7D31' } };
  const peachFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFBE5D6' } };
  const blueFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0984E3' } };
  const tealFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00B894' } };
  const bodyFont = { size: 10, name: 'Meiryo UI' };
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    right: { style: 'thin', color: { argb: 'FFD9D9D9' } },
  };
  const yenFormat = '#,##0';

  // ============================================================
  // All invoice data (from db.js seed)
  // ============================================================
  // [状態, 概要, 科目, 方法, 期日, 請求先, 取引日, 金額, 前月, 前々, 前々々, 備考]
  const invoiceData = [
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'デルーネ', '2/2', 9141, 0, 0, 0, ''],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'ビュー', '2/2', 7282, 0, 0, 0, ''],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', '温井', '2/2', 6443, 0, 0, 0, ''],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'たけはら', '2/2', 5141, 0, 0, 0, ''],
    ['済', 'Aカードホテルシステム', 'システム利用料', '振替', '2/4', 'デルーネ', '2/4', 21392, 0, 0, 0, ''],
    ['済', '楽天トラベル', 'システム利用料', '振替', '2/12', 'ビュー', '2/16', 14080, 0, 0, 0, ''],
    ['未', 'NTTファイナンス', '通信費', 'コンビニ', '2/2', 'デルーネ', '2/10', 103438, 0, 0, 0, ''],
    ['未', 'オーチスエレベータ', '設備費', '振替', '2/6', '温井', '2/6', 37400, 0, 0, 0, ''],
    ['未', 'RETTY', '広告宣伝費', '振替', '2/20', '', '2/20', 84810, 0, 0, 0, ''],
    ['未', '中国電力', '水道光熱費', '振替', '2/2', '温井', '2/2', 438531, 0, 0, 0, ''],
    ['未', '広島ガス第一プロパン', '水道光熱費', '振込', '2/10', '温井', '2/16', 284269, 0, 0, 0, ''],
    ['未', 'イワタニ山陽（12月不能分）', '水道光熱費', '振込', '2/6', 'デルーネ西館', '2/16', 0, 32481, 0, 0, '12月分が未払い'],
    ['未', '安芸クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'ビュー', '', 27500, 27500, 0, 0, '2ヶ月遅延'],
    ['未', '竹原クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'たけはら', '', 22000, 22000, 0, 0, '2ヶ月遅延'],
    ['未', 'アイパス（2カ月分）', 'システム利用料', '振込', '2/27', '', '', 152900, 152900, 0, 0, '2ヶ月遅延'],
    ['未', 'クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', 'いこいの村', '', 312400, 693550, 0, 0, '2ヶ月遅延'],
    ['未', 'クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', '温井', '', 273900, 231550, 0, 0, '2ヶ月遅延'],
    ['未', 'ライフサービス（2か月分）', '衛生管理費', '振込', '2/27', '温井', '', 387063, 308644, 0, 0, '2ヶ月遅延'],
    ['未', '川本酒造場（3ヶ月分）', '備品消耗品費', '', '2/27', 'いこいの村', '', 55764, 84351, 103737, 0, '3ヶ月遅延'],
    ['未', '川本酒造場（4ヶ月分）', '備品消耗品費', '', '2/27', '温井', '', 19849, 77840, 32797, 131567, '4ヶ月遅延'],
    ['未', '富田肥料（2ヶ月分）', '備品消耗品費', '振込', '2/27', '温井', '', 76449, 142269, 0, 0, '2ヶ月遅延'],
    ['未', '西部環境（2か月分）', 'ゴミ収集費', '振込', '2/27', '温井', '', 30800, 30800, 0, 0, '2ヶ月遅延'],
    ['未', 'イノベートリンク（温井消防点検）', '設備費', '振込', '2/27', '温井', '', 445500, 0, 0, 0, ''],
    ['未', 'クリンプロ', '衛生管理費', '振込', '2/27', '温井', '', 121000, 0, 0, 0, ''],
    ['未', 'クリンプロ', '衛生管理費', '振込', '2/27', '温井', '', 175535, 0, 0, 0, ''],
    ['未', 'E-MAN', '業務委託費', '振込', '2/27', '', '', 262500, 0, 0, 0, ''],
    ['未', '一幸株式会社', 'その他', '振込', '2/27', '', '', 905000, 0, 0, 0, ''],
  ];

  const DATA_START_ROW = 6;
  const DATA_END_ROW = DATA_START_ROW + invoiceData.length - 1;

  // ============================================================
  // Sheet 1: 使い方
  // ============================================================
  const wsGuide = wb.addWorksheet('① 使い方', { properties: { tabColor: { argb: 'FF0984E3' } } });
  wsGuide.getColumn(1).width = 55;
  wsGuide.getColumn(2).width = 55;

  const guideLines = [
    ['【GR経理 Excelデモ版】', ''],
    ['', ''],
    ['Webアプリ版と同じデータを使った操作デモ用ファイルです。', ''],
    ['クライアントへの提案時に、Excelで現状イメージを共有できます。', ''],
    ['', ''],
    ['■ シート構成', ''],
    ['  ② ダッシュボード', '← 請求総額・未消込額・消込率をリアルタイム集計'],
    ['  ③ 請求一覧（消込用）', '← メインシート。消込状態をドロップダウンで変更可能'],
    ['  ④ 通帳データ（リゾート親）', '← 銀行の入出金データ。照合用'],
    ['  ⑤ 経費集計', '← 施設×勘定科目の集計表（数式で自動集計）'],
    ['', ''],
    ['■ 色のルール', ''],
    ['  グレー背景＋取り消し線', '＝ 消込済み（支払完了）'],
    ['  薄い緑の背景', '＝ 繰越あり（前月分が残っている）'],
    ['  薄い赤の背景', '＝ 長期遅延（3ヶ月以上の繰越がある）'],
    ['', ''],
    ['■ 消込の操作方法', ''],
    ['  1. 「④通帳データ」で支払済みの出金を確認', ''],
    ['  2. 「③請求一覧」の該当行のA列（消込状態）を「済」に変更', ''],
    ['  3. ドロップダウンから「済」「一部済」「未」を選択', ''],
    ['  4. ②ダッシュボードの数値が自動で更新されます', ''],
    ['', ''],
    ['■ Webアプリ版との違い', ''],
    ['  ・Webアプリ版は部分消込（当月のみ・繰越のみ）に対応', ''],
    ['  ・Webアプリ版はリアルタイム複数人同時操作が可能', ''],
    ['  ・このExcel版は提案デモ用の簡易版です', ''],
  ];

  guideLines.forEach((row, i) => {
    const r = wsGuide.addRow(row);
    r.font = { size: 11, name: 'Meiryo UI' };
    if (i === 0) r.font = { size: 16, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } };
    if (row[0].startsWith('■')) r.font = { size: 11, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } };
  });

  // Color samples
  wsGuide.getCell('A13').fill = grayFill;
  wsGuide.getCell('A13').font = { ...grayFont, size: 11 };
  wsGuide.getCell('A14').fill = lightGreenFill;
  wsGuide.getCell('A14').font = { size: 11, name: 'Meiryo UI' };
  wsGuide.getCell('A15').fill = lightRedFill;
  wsGuide.getCell('A15').font = { size: 11, name: 'Meiryo UI' };

  // ============================================================
  // Sheet 2: ダッシュボード
  // ============================================================
  const wsDash = wb.addWorksheet('② ダッシュボード', { properties: { tabColor: { argb: 'FF00B894' } } });

  wsDash.getColumn(1).width = 4;
  wsDash.getColumn(2).width = 22;
  wsDash.getColumn(3).width = 22;
  wsDash.getColumn(4).width = 22;
  wsDash.getColumn(5).width = 22;
  wsDash.getColumn(6).width = 4;
  wsDash.getColumn(7).width = 22;
  wsDash.getColumn(8).width = 22;

  // Title
  wsDash.mergeCells('B2:E2');
  const dashTitle = wsDash.getCell('B2');
  dashTitle.value = 'GR経理　2月　ダッシュボード';
  dashTitle.font = { size: 18, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } };

  // Reference: invoice sheet for formulas
  const sheetRef = "'③ 請求一覧（消込用）'";

  // --- Card 1: 請求総額 ---
  wsDash.getCell('B4').value = '請求総額';
  wsDash.getCell('B4').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('B5').value = { formula: `SUM(${sheetRef}!H${DATA_START_ROW}:H${DATA_END_ROW})+SUM(${sheetRef}!I${DATA_START_ROW}:I${DATA_END_ROW})+SUM(${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW})+SUM(${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW})` };
  wsDash.getCell('B5').numFmt = '¥#,##0';
  wsDash.getCell('B5').font = { size: 24, bold: true, name: 'Meiryo UI', color: { argb: 'FF0984E3' } };
  wsDash.getCell('B5').border = { bottom: { style: 'medium', color: { argb: 'FF0984E3' } } };

  // --- Card 2: 未消込額 ---
  wsDash.getCell('C4').value = '未消込額';
  wsDash.getCell('C4').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('C5').value = { formula: `SUMIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",${sheetRef}!H${DATA_START_ROW}:H${DATA_END_ROW})+SUMIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",${sheetRef}!I${DATA_START_ROW}:I${DATA_END_ROW})+SUMIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW})+SUMIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW})` };
  wsDash.getCell('C5').numFmt = '¥#,##0';
  wsDash.getCell('C5').font = { size: 24, bold: true, name: 'Meiryo UI', color: { argb: 'FFD63031' } };
  wsDash.getCell('C5').border = { bottom: { style: 'medium', color: { argb: 'FFD63031' } } };

  // --- Card 3: 消込済件数 ---
  wsDash.getCell('D4').value = '消込済';
  wsDash.getCell('D4').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('D5').value = { formula: `COUNTIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"済") & " / " & COUNTA(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW}) & " 件"` };
  wsDash.getCell('D5').font = { size: 24, bold: true, name: 'Meiryo UI', color: { argb: 'FF00B894' } };
  wsDash.getCell('D5').border = { bottom: { style: 'medium', color: { argb: 'FF00B894' } } };

  // --- Card 4: 消込率 ---
  wsDash.getCell('E4').value = '消込率';
  wsDash.getCell('E4').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('E5').value = { formula: `COUNTIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"済")/COUNTA(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW})` };
  wsDash.getCell('E5').numFmt = '0.0%';
  wsDash.getCell('E5').font = { size: 24, bold: true, name: 'Meiryo UI', color: { argb: 'FF0984E3' } };
  wsDash.getCell('E5').border = { bottom: { style: 'medium', color: { argb: 'FF0984E3' } } };

  // --- Card 5: 遅延件数 ---
  wsDash.getCell('B7').value = '繰越あり';
  wsDash.getCell('B7').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('B8').value = { formula: `COUNTIF(${sheetRef}!I${DATA_START_ROW}:I${DATA_END_ROW},">"&0)+COUNTIF(${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW},">"&0)+COUNTIF(${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW},">"&0) & " 件"` };
  wsDash.getCell('B8').font = { size: 20, bold: true, name: 'Meiryo UI', color: { argb: 'FFE17055' } };

  // --- Card 6: 長期遅延 ---
  wsDash.getCell('C7').value = '長期遅延（3ヶ月+）';
  wsDash.getCell('C7').font = { size: 11, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };
  wsDash.getCell('C8').value = { formula: `COUNTIF(${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW},">"&0)+COUNTIF(${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW},">"&0) & " 件"` };
  wsDash.getCell('C8').font = { size: 20, bold: true, name: 'Meiryo UI', color: { argb: 'FFC00000' } };

  // --- Status breakdown ---
  wsDash.mergeCells('B10:C10');
  wsDash.getCell('B10').value = 'ステータス別内訳';
  wsDash.getCell('B10').font = { size: 13, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } };

  const statusLabels = ['済', '未', '一部済'];
  statusLabels.forEach((s, i) => {
    const row = 11 + i;
    wsDash.getCell(`B${row}`).value = s;
    wsDash.getCell(`B${row}`).font = { size: 11, bold: true, name: 'Meiryo UI' };
    wsDash.getCell(`B${row}`).border = thinBorder;
    if (s === '済') wsDash.getCell(`B${row}`).fill = grayFill, wsDash.getCell(`B${row}`).font = { ...grayFont, bold: true };
    if (s === '未') wsDash.getCell(`B${row}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE17055' } }, wsDash.getCell(`B${row}`).font = { size: 11, bold: true, name: 'Meiryo UI', color: { argb: 'FFFFFFFF' } };
    if (s === '一部済') wsDash.getCell(`B${row}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDCB6E' } }, wsDash.getCell(`B${row}`).font = { size: 11, bold: true, name: 'Meiryo UI' };

    wsDash.getCell(`C${row}`).value = { formula: `COUNTIF(${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW},"${s}") & " 件"` };
    wsDash.getCell(`C${row}`).font = { size: 11, name: 'Meiryo UI' };
    wsDash.getCell(`C${row}`).border = thinBorder;
  });

  // --- Facility breakdown ---
  wsDash.mergeCells('B15:C15');
  wsDash.getCell('B15').value = '施設別 未消込額';
  wsDash.getCell('B15').font = { size: 13, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } };

  const facilities = ['デルーネ', 'ビュー', '温井', 'たけはら', 'いこいの村', 'デルーネ西館'];
  wsDash.getCell('B16').value = '施設';
  wsDash.getCell('B16').font = headerFont;
  wsDash.getCell('B16').fill = headerFill;
  wsDash.getCell('B16').border = thinBorder;
  wsDash.getCell('C16').value = '未消込額';
  wsDash.getCell('C16').font = headerFont;
  wsDash.getCell('C16').fill = headerFill;
  wsDash.getCell('C16').border = thinBorder;

  facilities.forEach((f, i) => {
    const row = 17 + i;
    wsDash.getCell(`B${row}`).value = f;
    wsDash.getCell(`B${row}`).font = { size: 10, bold: true, name: 'Meiryo UI' };
    wsDash.getCell(`B${row}`).border = thinBorder;
    wsDash.getCell(`C${row}`).value = { formula: `SUMPRODUCT((${sheetRef}!A${DATA_START_ROW}:A${DATA_END_ROW}<>"済")*(${sheetRef}!F${DATA_START_ROW}:F${DATA_END_ROW}="${f}")*(${sheetRef}!H${DATA_START_ROW}:H${DATA_END_ROW}+${sheetRef}!I${DATA_START_ROW}:I${DATA_END_ROW}+${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW}+${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW}))` };
    wsDash.getCell(`C${row}`).numFmt = '¥#,##0';
    wsDash.getCell(`C${row}`).font = { size: 10, name: 'Meiryo UI' };
    wsDash.getCell(`C${row}`).border = thinBorder;
    if (i % 2 === 1) {
      wsDash.getCell(`B${row}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8F9FA' } };
      wsDash.getCell(`C${row}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8F9FA' } };
    }
  });

  // ============================================================
  // Sheet 3: 請求一覧（消込用）
  // ============================================================
  const wsInv = wb.addWorksheet('③ 請求一覧（消込用）', { properties: { tabColor: { argb: 'FF1F4E79' } } });

  // Title
  wsInv.mergeCells('A1:K1');
  const titleCell = wsInv.getCell('A1');
  titleCell.value = 'グローバルリゾート　2月　請求額一覧（統合版）';
  titleCell.font = { size: 14, bold: true, name: 'Meiryo UI' };

  // Subtotals row 3
  wsInv.getCell('A3').value = '請求総額';
  wsInv.getCell('A3').font = { bold: true, size: 10, name: 'Meiryo UI' };
  wsInv.getCell('B3').value = { formula: `SUM(H${DATA_START_ROW}:H${DATA_END_ROW})+SUM(I${DATA_START_ROW}:I${DATA_END_ROW})+SUM(J${DATA_START_ROW}:J${DATA_END_ROW})+SUM(K${DATA_START_ROW}:K${DATA_END_ROW})` };
  wsInv.getCell('B3').numFmt = '¥#,##0';
  wsInv.getCell('B3').font = { bold: true, size: 12, name: 'Meiryo UI', color: { argb: 'FF0984E3' } };

  wsInv.getCell('D3').value = '未消込額';
  wsInv.getCell('D3').font = { bold: true, size: 10, name: 'Meiryo UI' };
  wsInv.getCell('E3').value = { formula: `SUMIF(A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",H${DATA_START_ROW}:H${DATA_END_ROW})+SUMIF(A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",I${DATA_START_ROW}:I${DATA_END_ROW})+SUMIF(A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",J${DATA_START_ROW}:J${DATA_END_ROW})+SUMIF(A${DATA_START_ROW}:A${DATA_END_ROW},"<>済",K${DATA_START_ROW}:K${DATA_END_ROW})` };
  wsInv.getCell('E3').numFmt = '¥#,##0';
  wsInv.getCell('E3').font = { bold: true, size: 12, name: 'Meiryo UI', color: { argb: 'FFD63031' } };

  // Headers - row 5
  const headers = ['消込状態', '概要（業者名）', '勘定科目', '支払方法', '期日', '請求先', '取引日', '金額（込）', '前月繰越', '前々繰越', '前々々月', '備考'];
  const headerRow = wsInv.getRow(5);
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    if (i <= 7 || i === 11) {
      cell.fill = headerFill;
      cell.font = headerFont;
    } else if (i === 8) {
      cell.fill = greenFill;
      cell.font = greenHeaderFont;
    } else if (i === 9) {
      cell.fill = darkGreenFill;
      cell.font = greenHeaderFont;
    } else if (i === 10) {
      cell.fill = redFill;
      cell.font = redFont;
    }
  });
  headerRow.height = 22;

  // Column widths
  wsInv.getColumn(1).width = 10;  // 消込状態
  wsInv.getColumn(2).width = 38;  // 概要
  wsInv.getColumn(3).width = 14;  // 勘定科目
  wsInv.getColumn(4).width = 10;  // 支払方法
  wsInv.getColumn(5).width = 8;   // 期日
  wsInv.getColumn(6).width = 16;  // 請求先
  wsInv.getColumn(7).width = 8;   // 取引日
  wsInv.getColumn(8).width = 14;  // 金額
  wsInv.getColumn(9).width = 14;  // 前月繰越
  wsInv.getColumn(10).width = 14; // 前々
  wsInv.getColumn(11).width = 15; // 前々々
  wsInv.getColumn(12).width = 18; // 備考

  // Data
  invoiceData.forEach((d, idx) => {
    const r = wsInv.getRow(DATA_START_ROW + idx);
    const status = d[0];
    const hasCarry = d[8] > 0 || d[9] > 0 || d[10] > 0;
    const isLongDelay = d[9] > 0 || d[10] > 0;

    for (let c = 0; c < 12; c++) {
      const cell = r.getCell(c + 1);
      cell.value = d[c];
      cell.font = { ...bodyFont };
      cell.border = thinBorder;

      // Number format for money columns
      if (c >= 7 && c <= 10) {
        cell.numFmt = yenFormat;
        cell.alignment = { horizontal: 'right' };
        // Show 0 as empty for carry columns
        if (c >= 8 && d[c] === 0) {
          cell.value = null;
        }
      }

      // Row styling based on status
      if (status === '済') {
        cell.fill = grayFill;
        cell.font = { ...bodyFont, color: { argb: 'FFFFFFFF' }, strike: true };
      } else if (isLongDelay) {
        cell.fill = lightRedFill;
        // Red highlight for the carry columns with values
        if (c >= 8 && d[c] > 0) {
          cell.font = { ...bodyFont, bold: true, color: { argb: 'FFC00000' } };
        }
      } else if (hasCarry) {
        cell.fill = lightGreenFill;
        if (c >= 8 && d[c] > 0) {
          cell.font = { ...bodyFont, bold: true, color: { argb: 'FF548235' } };
        }
      }

      // Status column special formatting
      if (c === 0) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if (status === '済') {
          cell.font = { ...bodyFont, bold: true, color: { argb: 'FFFFFFFF' } };
        } else {
          cell.font = { ...bodyFont, bold: true, color: { argb: 'FFE17055' } };
        }
      }
    }
  });

  // Data validation for 消込状態 column
  for (let row = DATA_START_ROW; row <= DATA_END_ROW; row++) {
    wsInv.getCell(`A${row}`).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"済,未,一部済"'],
      showErrorMessage: true,
      errorTitle: '入力エラー',
      error: '「済」「未」「一部済」のいずれかを選択してください',
    };
  }

  // Auto filter
  wsInv.autoFilter = `A5:L${DATA_END_ROW}`;

  // Freeze panes
  wsInv.views = [{ state: 'frozen', ySplit: 5 }];

  // ============================================================
  // Sheet 4: 通帳データ
  // ============================================================
  const wsBank = wb.addWorksheet('④ 通帳（リゾート親）', { properties: { tabColor: { argb: 'FF6C5CE7' } } });

  // Title
  wsBank.mergeCells('A1:H1');
  wsBank.getCell('A1').value = 'リゾート親口座（広島銀行 本店営業部）2026/1/04～';
  wsBank.getCell('A1').font = { size: 12, bold: true, name: 'Meiryo UI' };

  // Headers
  const bankHeaders = ['勘定日', '出金金額（円）', '入金金額（円）', '残高（円）', '摘要', '勘定科目', '請求先', '済'];
  const bankHeaderRow = wsBank.getRow(3);
  bankHeaders.forEach((h, i) => {
    const cell = bankHeaderRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    if (i <= 4) {
      cell.fill = headerFill;
      cell.font = headerFont;
    } else {
      cell.fill = yellowFill;
      cell.font = { bold: true, size: 10, name: 'Meiryo UI' };
    }
  });

  wsBank.getColumn(1).width = 10;
  wsBank.getColumn(2).width = 14;
  wsBank.getColumn(3).width = 14;
  wsBank.getColumn(4).width = 14;
  wsBank.getColumn(5).width = 40;
  wsBank.getColumn(6).width = 16;
  wsBank.getColumn(7).width = 14;
  wsBank.getColumn(8).width = 6;

  const bankData = [
    ['1/4', 50000, null, 616696, 'EBﾌﾘｶｴ   ｶ)ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄ', '資金移動', 'リゾート', ''],
    ['1/4', 610000, null, 6696, 'EBﾌﾘｺﾐ   ｶ)ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄﾚｼﾞﾃﾞﾝ', '資金移動', 'リゾート', ''],
    ['1/5', 752, null, 41, 'ﾘﾖｳﾀﾞｲｷﾝ RL)Aｶ-ﾄﾞﾎﾃﾙｼｽﾃﾑ', 'システム利用料', 'ビュー', '済'],
    ['1/5', null, 31603, 31644, 'ﾍﾟｲｵﾆｱ ｼﾞﾔﾊﾟﾝ(ｶ 4366185352339057', '', '', ''],
    ['1/5', 21392, null, 8996, 'ﾘﾖｳﾀﾞｲｷﾝ RL)Aｶ-ﾄﾞﾎﾃﾙｼｽﾃﾑ', 'システム利用料', 'デルーネ', '済'],
    ['1/5', 525, null, 8471, 'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ', '衛生管理費', 'サウナ', '済'],
    ['1/5', 7282, null, 1189, 'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ', '衛生管理費', 'ほうらいの里', '済'],
    ['1/5', null, 6743, 7932, 'ﾍﾟｲｵﾆｱ ｼﾞﾔﾊﾟﾝ(ｶ 4366185354020261', '', '', ''],
    ['1/5', 14080, null, 25861, 'ｸﾚｼﾞﾂﾄ   DF.PAID', 'システム利用料', 'リゾート', '済'],
    ['1/5', 14080, null, 11781, 'ｸﾚｼﾞﾂﾄ   DF.PAID', 'システム利用料', 'リゾート', '済'],
    ['1/5', 9141, null, 2640, 'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ', '衛生管理費', 'ビュー', '済'],
    ['1/6', null, 258244, 260884, 'ﾄﾞｲﾂｷﾞﾝｺｳ BOOKI 02-002184350742', '', '', ''],
    ['1/6', 438531, null, 167238, '電気料 51706707763637301110', '水道光熱費', 'ほうらいの里', '済'],
    ['1/6', 37400, null, 101678, 'SMBC(ﾆﾂﾎﾟﾝｵ-ﾁｽ', '設備費', '温井', '済'],
    ['1/6', 4145, null, 97533, 'ガス料 000000242002', '水道光熱費', 'ビュー', '済'],
    ['1/6', 40436, null, 57097, 'ガス料 000000242001', '水道光熱費', 'ビュー', '済'],
    ['1/10', 103438, null, -46341, 'ｺﾝﾋﾞﾆ NTTﾌｧｲﾅﾝｽ', '通信費', 'デルーネ', ''],
    ['1/16', 32481, null, -78822, 'EBﾌﾘｺﾐ ｲﾜﾀﾆｻﾝﾖｳ', '水道光熱費', 'デルーネ西館', ''],
    ['1/20', 84810, null, -163632, 'ｸﾚｼﾞﾂﾄ RETTY', '広告宣伝費', '', ''],
    ['1/27', null, 2000000, 1836368, 'ﾌﾘｺﾐ ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄ', '資金移動', '', ''],
    ['1/27', 262500, null, 1573868, 'EBﾌﾘｺﾐ E-MAN', '業務委託費', '', ''],
    ['1/27', 905000, null, 668868, 'EBﾌﾘｺﾐ ｲﾁｺｳ(ｶ', 'その他', '', ''],
  ];

  bankData.forEach((d, idx) => {
    const r = wsBank.getRow(4 + idx);
    d.forEach((v, c) => {
      const cell = r.getCell(c + 1);
      cell.value = v;
      cell.font = bodyFont;
      cell.border = thinBorder;
      if (c >= 1 && c <= 3 && v !== null) cell.numFmt = yenFormat;
      // 済 column green
      if (c === 7 && v === '済') {
        cell.font = { ...bodyFont, color: { argb: 'FF00B050' }, bold: true };
      }
      // 入金行は薄い青
      if (d[1] === null && d[2] !== null) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
      }
      // Manual-entry columns (F,G,H) yellow background
      if (c >= 5) {
        if (!(d[1] === null && d[2] !== null)) {
          // Don't override blue for deposits
        }
      }
    });
  });

  wsBank.autoFilter = 'A3:H25';
  wsBank.views = [{ state: 'frozen', ySplit: 3 }];

  // ============================================================
  // Sheet 5: 経費集計（SUMPRODUCT formulas）
  // ============================================================
  const wsSummary = wb.addWorksheet('⑤ 経費集計', { properties: { tabColor: { argb: 'FFED7D31' } } });

  wsSummary.mergeCells('A1:L1');
  wsSummary.getCell('A1').value = '2月　施設別経費内訳（自動集計）';
  wsSummary.getCell('A1').font = { size: 12, bold: true, name: 'Meiryo UI' };

  wsSummary.getCell('A2').value = '※ ③請求一覧のデータからSUMPRODUCT関数で自動集計';
  wsSummary.getCell('A2').font = { size: 9, color: { argb: 'FF636E72' }, name: 'Meiryo UI' };

  const categories = ['通信費', 'システム利用料', '設備費', '備品消耗品費', '水道光熱費', '衛生管理費', 'ゴミ収集費', '広告宣伝費', '業務委託費', 'その他'];
  const sumHeaders = ['施設名', ...categories, '総額'];
  const sumHeaderRow = wsSummary.getRow(4);
  sumHeaders.forEach((h, i) => {
    const cell = sumHeaderRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    if (i === 0) {
      cell.fill = headerFill;
      cell.font = headerFont;
    } else if (i === sumHeaders.length - 1) {
      cell.fill = orangeFill;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
    } else if (i % 2 === 0) {
      cell.fill = peachFill;
      cell.font = { bold: true, size: 10, name: 'Meiryo UI' };
    } else {
      cell.font = { bold: true, size: 10, name: 'Meiryo UI' };
    }
  });
  sumHeaderRow.height = 24;

  wsSummary.getColumn(1).width = 16;
  for (let i = 2; i <= sumHeaders.length; i++) wsSummary.getColumn(i).width = 13;

  const allFacilities = ['デルーネ', 'デルーネ西館', 'ビュー', '温井', 'たけはら', 'いこいの村', '（指定なし）'];

  allFacilities.forEach((fac, idx) => {
    const row = 5 + idx;
    const r = wsSummary.getRow(row);

    // Facility name
    r.getCell(1).value = fac;
    r.getCell(1).font = { ...bodyFont, bold: true };
    r.getCell(1).border = thinBorder;

    // Category formulas
    const facCondition = fac === '（指定なし）' ? '""' : `"${fac}"`;

    categories.forEach((cat, ci) => {
      const cell = r.getCell(ci + 2);
      cell.value = { formula: `SUMPRODUCT((${sheetRef}!F${DATA_START_ROW}:F${DATA_END_ROW}=${facCondition})*(${sheetRef}!C${DATA_START_ROW}:C${DATA_END_ROW}="${cat}")*(${sheetRef}!H${DATA_START_ROW}:H${DATA_END_ROW}+${sheetRef}!I${DATA_START_ROW}:I${DATA_END_ROW}+${sheetRef}!J${DATA_START_ROW}:J${DATA_END_ROW}+${sheetRef}!K${DATA_START_ROW}:K${DATA_END_ROW}))` };
      cell.numFmt = yenFormat;
      cell.font = bodyFont;
      cell.border = thinBorder;
      if (ci % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF2E9' } };
      }
    });

    // Total column
    const totalCell = r.getCell(categories.length + 2);
    const startCol = 'B';
    const endCol = String.fromCharCode('A'.charCodeAt(0) + categories.length);
    totalCell.value = { formula: `SUM(B${row}:${endCol}${row})` };
    totalCell.numFmt = yenFormat;
    totalCell.font = { ...bodyFont, bold: true };
    totalCell.fill = yellowFill;
    totalCell.border = thinBorder;

    // Alternating row shade
    if (idx % 2 === 1) {
      r.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8F9FA' } };
    }
  });

  // Grand total row
  const grandRow = 5 + allFacilities.length;
  wsSummary.getCell(`A${grandRow}`).value = '合計';
  wsSummary.getCell(`A${grandRow}`).font = { ...bodyFont, bold: true };
  wsSummary.getCell(`A${grandRow}`).fill = headerFill;
  wsSummary.getCell(`A${grandRow}`).font = headerFont;
  wsSummary.getCell(`A${grandRow}`).border = thinBorder;

  for (let ci = 0; ci < categories.length; ci++) {
    const col = String.fromCharCode('B'.charCodeAt(0) + ci);
    const cell = wsSummary.getCell(`${col}${grandRow}`);
    cell.value = { formula: `SUM(${col}5:${col}${grandRow - 1})` };
    cell.numFmt = yenFormat;
    cell.font = { ...bodyFont, bold: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
    cell.border = thinBorder;
  }

  const totalCol = String.fromCharCode('A'.charCodeAt(0) + categories.length + 1);
  wsSummary.getCell(`${totalCol}${grandRow}`).value = { formula: `SUM(${totalCol}5:${totalCol}${grandRow - 1})` };
  wsSummary.getCell(`${totalCol}${grandRow}`).numFmt = yenFormat;
  wsSummary.getCell(`${totalCol}${grandRow}`).font = { bold: true, size: 11, name: 'Meiryo UI' };
  wsSummary.getCell(`${totalCol}${grandRow}`).fill = orangeFill;
  wsSummary.getCell(`${totalCol}${grandRow}`).font = { bold: true, size: 11, name: 'Meiryo UI', color: { argb: 'FFFFFFFF' } };
  wsSummary.getCell(`${totalCol}${grandRow}`).border = thinBorder;

  wsSummary.views = [{ state: 'frozen', ySplit: 4 }];

  // ============================================================
  // Write
  // ============================================================
  const outPath = 'C:\\Users\\event\\OneDrive\\デスクトップ\\AIクライアント用\\GR経理\\【デモ】GR経理_Excel版.xlsx';
  await wb.xlsx.writeFile(outPath);
  console.log('Created: ' + outPath);
}

main().catch(e => console.error(e));
