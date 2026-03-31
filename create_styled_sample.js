const ExcelJS = require('exceljs');

async function main() {
  const wb = new ExcelJS.Workbook();

  // ============================================================
  // Common styles
  // ============================================================
  const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
  const headerFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const greenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF92D050' } };
  const greenHeaderFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const darkGreenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF548235' } };
  const redFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  const redFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const grayFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF7F7F7F' } };
  const grayFont = { color: { argb: 'FFFFFFFF' }, size: 10, name: 'Meiryo UI' };
  const lightRedFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } };
  const lightGreenFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
  const peachFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFBE5D6' } };
  const orangeFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFED7D31' } };
  const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
  const bodyFont = { size: 10, name: 'Meiryo UI' };
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    right: { style: 'thin', color: { argb: 'FFD9D9D9' } },
  };
  const yenFormat = '#,##0';

  // ============================================================
  // Sheet 1: 使い方
  // ============================================================
  const wsGuide = wb.addWorksheet('① 使い方', { properties: { tabColor: { argb: 'FF0984E3' } } });
  wsGuide.getColumn(1).width = 55;
  wsGuide.getColumn(2).width = 50;

  const guideData = [
    ['【このファイルの概要】', ''],
    ['', ''],
    ['3つのExcelファイル（請求額一覧・親通帳・月別経費）を', ''],
    ['1つのファイルにまとめたサンプルです。', ''],
    ['', ''],
    ['■ シート構成', ''],
    ['  ② 請求一覧（消込用）', '← メインで使うシート。ここで消込状態を管理。'],
    ['  ③ 通帳データ（リゾート親）', '← 銀行の入出金データ。照合用。'],
    ['  ④ 経費集計', '← 施設×勘定科目の集計表。'],
    ['', ''],
    ['■ 色のルール（元ファイルと同じ）', ''],
    ['  グレー背景', '＝ 消込済み（支払完了）'],
    ['  緑の背景', '＝ 2ヶ月分まとめ請求'],
    ['  赤の背景', '＝ 長期遅延（3ヶ月以上）'],
    ['', ''],
    ['■ 消込の流れ', ''],
    ['  1. 「③通帳データ」で支払済みの出金を確認', ''],
    ['  2. 「②請求一覧」の該当行の消込状態を「済」に変更', ''],
    ['  3. 繰越分も同シート内で管理→過去月ファイル不要', ''],
  ];

  guideData.forEach((row, i) => {
    const r = wsGuide.addRow(row);
    r.font = { size: 11, name: 'Meiryo UI' };
    if (i === 0) { r.font = { size: 14, bold: true, name: 'Meiryo UI' }; }
    if (row[0].startsWith('■')) { r.font = { size: 11, bold: true, name: 'Meiryo UI', color: { argb: 'FF1F4E79' } }; }
  });

  // Color sample cells
  const sampleRow12 = wsGuide.getRow(12);
  wsGuide.getCell('A12').fill = grayFill;
  wsGuide.getCell('A12').font = { ...grayFont, size: 11 };
  const sampleRow13 = wsGuide.getRow(13);
  wsGuide.getCell('A13').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF92D050' } };
  wsGuide.getCell('A13').font = { size: 11, name: 'Meiryo UI' };
  const sampleRow14 = wsGuide.getRow(14);
  wsGuide.getCell('A14').fill = redFill;
  wsGuide.getCell('A14').font = { size: 11, name: 'Meiryo UI', color: { argb: 'FFFFFFFF' } };

  // ============================================================
  // Sheet 2: 請求一覧（消込用）
  // ============================================================
  const wsInv = wb.addWorksheet('② 請求一覧（消込用）', { properties: { tabColor: { argb: 'FF1F4E79' } } });

  // Title row
  wsInv.mergeCells('A1:K1');
  const titleCell = wsInv.getCell('A1');
  titleCell.value = 'グローバルリゾート　2月　請求額一覧（統合版）';
  titleCell.font = { size: 14, bold: true, name: 'Meiryo UI' };

  // Subtotal row
  wsInv.getCell('A3').value = '合計';
  wsInv.getCell('A3').font = { bold: true, size: 10, name: 'Meiryo UI' };
  wsInv.getCell('B3').value = 15701978;
  wsInv.getCell('B3').numFmt = '¥#,##0';
  wsInv.getCell('B3').font = { bold: true, size: 12, name: 'Meiryo UI' };

  // Headers - row 5
  const headers = ['消込状態', '概要', '勘定科目', '支払方法', '期日', '請求先', '取引日', '金額（込）', '前月繰越分', '前々繰越分', '前々々月繰越分'];
  const headerRow = wsInv.getRow(5);
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    if (i <= 7) {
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
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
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
  wsInv.getColumn(8).width = 13;  // 金額
  wsInv.getColumn(9).width = 13;  // 前月繰越
  wsInv.getColumn(10).width = 13; // 前々
  wsInv.getColumn(11).width = 15; // 前々々

  // Data
  const invoiceRows = [
    // [状態, 概要, 科目, 方法, 期日, 請求先, 取引日, 金額, 前月, 前々, 前々々, rowType]
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'デルーネ', '2/2', 9141, null, null, null, 'cleared'],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'ビュー', '2/2', 7282, null, null, null, 'cleared'],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', '温井', '2/2', 6443, null, null, null, 'cleared'],
    ['済', 'サニクリーン', '衛生管理費', '振替', '2/2', 'たけはら', '2/2', 5141, null, null, null, 'cleared'],
    ['済', 'Aカードホテルシステム', 'システム利用料', '振替', '2/4', 'デルーネ', '2/4', 21392, null, null, null, 'cleared'],
    ['済', '楽天トラベル', 'システム利用料', '振替', '2/12', 'ビュー', '2/16', 14080, null, null, null, 'cleared'],
    ['', 'NTTファイナンス', '通信費', 'コンビニ', '2/2', 'デルーネ', '2/10', 103438, null, null, null, 'normal'],
    ['', 'オーチスエレベータ', '設備費', '振替', '2/6', '温井', '2/6', 37400, null, null, null, 'normal'],
    ['', 'RETTY', '広告宣伝費', '振替', '2/20', '', '2/20', 84810, null, null, null, 'normal'],
    ['', 'イワタニ山陽（12月不能分）', '水道光熱費', '振込', '2/6', 'デルーネ西館', '2/16', null, 32481, null, null, 'carry'],
    ['', '安芸クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'ビュー', '', 27500, 27500, null, null, 'green'],
    ['', '竹原クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'たけはら', '', 22000, 22000, null, null, 'green'],
    ['', 'アイパス（2カ月分）', 'システム利用料', '振込', '2/27', '', '', 152900, 152900, null, null, 'green'],
    ['', 'クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', 'いこいの村', '', 312400, 693550, null, null, 'green'],
    ['', 'クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', '温井', '', 273900, 231550, null, null, 'green'],
    ['', 'ライフサービス（2か月分）', '衛生管理費', '振込', '2/27', '温井', '', 387063, 308644, null, null, 'green'],
    ['', '川本酒造場（3ヶ月分）', '備品消耗品費', '', '2/27', 'いこいの村', '', 55764, 84351, 103737, null, 'red'],
    ['', '川本酒造場（4ヶ月分）', '備品消耗品費', '', '2/27', '温井', '', 19849, 77840, 32797, 131567, 'red'],
    ['', '富田肥料（2ヶ月分）', '備品消耗品費', '振込', '2/27', '温井', '', 76449, 142269, null, null, 'green'],
    ['', '西部環境（2か月分）', 'ゴミ収集費', '振込', '2/27', '温井', '', 30800, 30800, null, null, 'green'],
  ];

  invoiceRows.forEach((d, idx) => {
    const r = wsInv.getRow(6 + idx);
    const rowType = d[11];

    for (let c = 0; c < 11; c++) {
      const cell = r.getCell(c + 1);
      cell.value = d[c];
      cell.font = bodyFont;
      cell.border = thinBorder;

      // Number format for money columns
      if (c >= 7 && c <= 10 && d[c] !== null) {
        cell.numFmt = yenFormat;
      }

      // Cleared rows = gray
      if (rowType === 'cleared') {
        cell.fill = grayFill;
        cell.font = { ...bodyFont, color: { argb: 'FFFFFFFF' } };
      }

      // Green (2month) rows - apply green to 金額 cell
      if (rowType === 'green' && c === 7 && d[c] !== null) {
        cell.fill = greenFill;
      }

      // Red (3+ month delayed) rows - apply red to amount cells
      if (rowType === 'red' && c >= 7 && d[c] !== null) {
        cell.fill = redFill;
        cell.font = { ...bodyFont, color: { argb: 'FFFFFFFF' }, bold: true };
      }
    }
  });

  // Auto filter
  wsInv.autoFilter = 'A5:K25';

  // Freeze panes
  wsInv.views = [{ state: 'frozen', ySplit: 5 }];

  // ============================================================
  // Sheet 3: 通帳データ
  // ============================================================
  const wsBank = wb.addWorksheet('③ 通帳（リゾート親）', { properties: { tabColor: { argb: 'FF6C5CE7' } } });

  // Title
  wsBank.mergeCells('A1:H1');
  wsBank.getCell('A1').value = 'リゾート親口座（広島銀行 本店営業部）2026/1/04～';
  wsBank.getCell('A1').font = { size: 12, bold: true, name: 'Meiryo UI' };

  // Headers - row 3
  const bankHeaders = ['勘定日', '出金金額（円）', '入金金額（円）', '残高（円）', '摘要', '勘定科目', '請求先', '済'];
  const bankHeaderRow = wsBank.getRow(3);
  bankHeaders.forEach((h, i) => {
    const cell = bankHeaderRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    if (i <= 4) {
      cell.fill = headerFill;
      cell.font = headerFont;
    } else {
      // 手入力列は黄色
      cell.fill = yellowFill;
      cell.font = { bold: true, size: 10, name: 'Meiryo UI' };
    }
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  wsBank.getColumn(1).width = 10;
  wsBank.getColumn(2).width = 14;
  wsBank.getColumn(3).width = 14;
  wsBank.getColumn(4).width = 14;
  wsBank.getColumn(5).width = 38;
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
  ];

  bankData.forEach((d, idx) => {
    const r = wsBank.getRow(4 + idx);
    d.forEach((v, c) => {
      const cell = r.getCell(c + 1);
      cell.value = v;
      cell.font = bodyFont;
      cell.border = thinBorder;
      if (c >= 1 && c <= 3 && v !== null) cell.numFmt = yenFormat;
      // 済 column styling
      if (c === 7 && v === '済') {
        cell.font = { ...bodyFont, color: { argb: 'FF00B050' }, bold: true };
      }
      // 入金行は薄い青
      if (c >= 0 && d[1] === null && d[2] !== null) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
      }
    });
  });

  wsBank.autoFilter = 'A3:H19';
  wsBank.views = [{ state: 'frozen', ySplit: 3 }];

  // ============================================================
  // Sheet 4: 経費集計
  // ============================================================
  const wsSummary = wb.addWorksheet('④ 経費集計', { properties: { tabColor: { argb: 'FFED7D31' } } });

  wsSummary.mergeCells('A1:L1');
  wsSummary.getCell('A1').value = '2026/1/04～　施設別経費内訳';
  wsSummary.getCell('A1').font = { size: 12, bold: true, name: 'Meiryo UI' };

  const sumHeaders = ['施設名', '通信費', 'システム利用料', '設備費', '備品消耗品費', '水道光熱費', '衛生管理費', '食材費', 'ゴミ収集費', '手数料', 'その他', '総額'];
  const sumHeaderRow = wsSummary.getRow(3);
  sumHeaders.forEach((h, i) => {
    const cell = sumHeaderRow.getCell(i + 1);
    cell.value = h;
    cell.border = thinBorder;
    cell.alignment = { horizontal: 'center' };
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

  wsSummary.getColumn(1).width = 16;
  for (let i = 2; i <= 12; i++) wsSummary.getColumn(i).width = 14;

  const sumData = [
    ['リゾート', 0, 154855, 55220, 0, 7026, 46024, 540742, 0, 721718, 812723, 2338308],
    ['ビュー', 0, 14832, 0, 17442, 74240, 32582, 0, 0, 0, 0, 139096],
    ['デルーネ', 103438, 49156, 82060, 461417, 563217, 64273, 0, 38610, 0, 0, 1362171],
    ['温井', 22000, 284269, 1106050, 57272, 2808366, 68722, 0, 0, 0, 0, 4346679],
    ['たけはら', 11000, 0, 319077, 33072, 47740, 20113, 16675, 0, 0, 0, 447677],
    ['フォレスト', 0, 0, 0, 59648, 1094330, 54274, 0, 0, 0, 0, 1208252],
    ['ほうらいの里', 2420, 0, 27500, 0, 540260, 14564, 0, 16610, 0, 0, 601354],
    ['いこいの村', 0, 14080, 0, 77055, 1480236, 0, 0, 0, 0, 0, 1571371],
  ];

  sumData.forEach((d, idx) => {
    const r = wsSummary.getRow(4 + idx);
    d.forEach((v, c) => {
      const cell = r.getCell(c + 1);
      cell.value = v;
      cell.font = bodyFont;
      cell.border = thinBorder;
      if (c >= 1) cell.numFmt = yenFormat;
      // Alternating column colors (same as original)
      if (c >= 1 && c % 2 === 0 && c < sumHeaders.length - 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF2E9' } };
      }
      // Total column
      if (c === sumHeaders.length - 1) {
        cell.font = { ...bodyFont, bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
      }
      // Facility name column
      if (c === 0) {
        cell.font = { ...bodyFont, bold: true };
      }
    });
    // Alternate row shading
    if (idx % 2 === 1) {
      for (let c = 1; c <= sumHeaders.length; c++) {
        const cell = r.getCell(c);
        if (!cell.fill || cell.fill.fgColor?.argb === undefined) {
          // light gray for odd rows only if not already colored
        }
      }
    }
  });

  // ============================================================
  // Write
  // ============================================================
  const outPath = 'C:\\Users\\event\\OneDrive\\デスクトップ\\AIクライアント用\\GR経理\\【サンプル】消込管理_統合版.xlsx';
  await wb.xlsx.writeFile(outPath);
  console.log('Created: ' + outPath);
}

main().catch(e => console.error(e));
