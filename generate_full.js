const ExcelJS = require('exceljs');
const path = require('path');

async function main() {
  const wb = new ExcelJS.Workbook();
  const S = '③ 請求一覧';
  const I = `'${S}'`;
  const DR = 6;
  const BLUE = '2F5496', WHITE = 'FFFFFF', GRAY = 'D9D9D9', GREEN = 'E2EFDA', RED = 'FCE4EC', DARK = '1F3864', LIGHT = 'F2F2F2', NF = '#,##0';

  const invoices = [
    ['済','サニクリーン','衛生管理費','振替','2/2','デルーネ','2/2',9141,null,null,null,''],
    ['済','サニクリーン','衛生管理費','振替','2/2','ビュー','2/2',7282,null,null,null,''],
    ['済','サニクリーン','衛生管理費','振替','2/2','温井','2/2',6443,null,null,null,''],
    ['済','サニクリーン','衛生管理費','振替','2/2','たけはら','2/2',5141,null,null,null,''],
    ['済','Aカードホテルシステム','システム利用料','振替','2/4','デルーネ','2/4',21392,null,null,null,''],
    ['済','楽天トラベル','システム利用料','振替','2/12','ビュー','2/16',14080,null,null,null,''],
    ['未','NTTファイナンス','通信費','コンビニ','2/2','デルーネ','2/10',103438,null,null,null,''],
    ['未','オーチスエレベータ','設備費','振替','2/6','温井','2/6',37400,null,null,null,''],
    ['未','RETTY','広告宣伝費','振替','2/20','','2/20',84810,null,null,null,''],
    ['未','中国電力','水道光熱費','振替','2/2','温井','2/2',438531,null,null,null,''],
    ['未','広島ガス第一プロパン','水道光熱費','振込','2/10','温井','2/16',284269,null,null,null,''],
    ['未','イワタニ山陽（12月不能分）','水道光熱費','振込','2/6','デルーネ西館','2/16',0,32481,null,null,'12月分が未払い'],
    ['未','安芸クリーナー（2ヶ月分）','ゴミ収集費','振込','2/27','ビュー','',27500,27500,null,null,'2ヶ月遅延'],
    ['未','竹原クリーナー（2ヶ月分）','ゴミ収集費','振込','2/27','たけはら','',22000,22000,null,null,'2ヶ月遅延'],
    ['未','アイパス（2カ月分）','システム利用料','振込','2/27','','',152900,152900,null,null,'2ヶ月遅延'],
    ['未','クラフトコーポレーション（2か月分）','設備費','振込','2/27','いこいの村','',312400,693550,null,null,'2ヶ月遅延'],
    ['未','クラフトコーポレーション（2か月分）','設備費','振込','2/27','温井','',273900,231550,null,null,'2ヶ月遅延'],
    ['未','ライフサービス（2か月分）','衛生管理費','振込','2/27','温井','',387063,308644,null,null,'2ヶ月遅延'],
    ['未','川本酒造場（3ヶ月分）','備品消耗品費','','2/27','いこいの村','',55764,84351,103737,null,'3ヶ月遅延'],
    ['未','川本酒造場（4ヶ月分）','備品消耗品費','','2/27','温井','',19849,77840,32797,131567,'4ヶ月遅延'],
    ['未','富田肥料（2ヶ月分）','備品消耗品費','振込','2/27','温井','',76449,142269,null,null,'2ヶ月遅延'],
    ['未','西部環境（2か月分）','ゴミ収集費','振込','2/27','温井','',30800,30800,null,null,'2ヶ月遅延'],
    ['未','イノベートリンク（温井消防点検）','設備費','振込','2/27','温井','',445500,null,null,null,''],
    ['未','クリンプロ','衛生管理費','振込','2/27','温井','',121000,null,null,null,''],
    ['未','クリンプロ','衛生管理費','振込','2/27','温井','',175535,null,null,null,''],
    ['未','E-MAN','業務委託費','振込','2/27','','',262500,null,null,null,''],
    ['未','一幸株式会社','その他','振込','2/27','','',905000,null,null,null,''],
  ];
  const ER = DR + invoices.length - 1;

  const bankData = [
    ['1/4',50000,null,616696,'EBﾌﾘｶｴ   ｶ)ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄ','資金移動','リゾート',''],
    ['1/4',610000,null,6696,'EBﾌﾘｺﾐ   ｶ)ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄﾚｼﾞﾃﾞﾝ','資金移動','リゾート',''],
    ['1/5',752,null,41,'ﾘﾖｳﾀﾞｲｷﾝ RL)Aｶ-ﾄﾞﾎﾃﾙｼｽﾃﾑ','システム利用料','ビュー','済'],
    ['1/5',null,31603,31644,'ﾍﾟｲｵﾆｱ ｼﾞﾔﾊﾟﾝ(ｶ 4366185352339057','','',''],
    ['1/5',21392,null,8996,'ﾘﾖｳﾀﾞｲｷﾝ RL)Aｶ-ﾄﾞﾎﾃﾙｼｽﾃﾑ','システム利用料','デルーネ','済'],
    ['1/5',525,null,8471,'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ','衛生管理費','サウナ','済'],
    ['1/5',7282,null,1189,'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ','衛生管理費','ほうらいの里','済'],
    ['1/5',null,6743,7932,'ﾍﾟｲｵﾆｱ ｼﾞﾔﾊﾟﾝ(ｶ 4366185354020261','','',''],
    ['1/5',14080,null,25861,'ｸﾚｼﾞﾂﾄ   DF.PAID','システム利用料','リゾート','済'],
    ['1/5',14080,null,11781,'ｸﾚｼﾞﾂﾄ   DF.PAID','システム利用料','リゾート','済'],
    ['1/5',9141,null,2640,'ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ','衛生管理費','ビュー','済'],
    ['1/6',null,258244,260884,'ﾄﾞｲﾂｷﾞﾝｺｳ BOOKI 02-002184350742','','',''],
    ['1/6',438531,null,167238,'電気料 51706707763637301110','水道光熱費','ほうらいの里','済'],
    ['1/6',37400,null,101678,'SMBC(ﾆﾂﾎﾟﾝｵ-ﾁｽ','設備費','温井','済'],
    ['1/6',4145,null,97533,'ガス料 000000242002','水道光熱費','ビュー','済'],
    ['1/6',40436,null,57097,'ガス料 000000242001','水道光熱費','ビュー','済'],
    ['1/10',103438,null,-46341,'ｺﾝﾋﾞﾆ NTTﾌｧｲﾅﾝｽ','通信費','デルーネ',''],
    ['1/16',32481,null,-78822,'EBﾌﾘｺﾐ ｲﾜﾀﾆｻﾝﾖｳ','水道光熱費','デルーネ西館',''],
    ['1/20',84810,null,-163632,'ｸﾚｼﾞﾂﾄ RETTY','広告宣伝費','',''],
    ['1/27',null,2000000,1836368,'ﾌﾘｺﾐ ｸﾞﾛ-ﾊﾞﾙﾘｿﾞ-ﾄ','資金移動','',''],
    ['1/27',262500,null,1573868,'EBﾌﾘｺﾐ E-MAN','業務委託費','',''],
    ['1/27',905000,null,668868,'EBﾌﾘｺﾐ ｲﾁｺｳ(ｶ','その他','',''],
  ];

  const vendorMap = [
    ['ｶ)ｻﾆｸﾘ-ﾝﾁﾕｳｺﾞｸ','サニクリーン','衛生管理費の振替'],
    ['RL)Aｶ-ﾄﾞﾎﾃﾙｼｽﾃﾑ','Aカードホテルシステム','システム利用料の振替'],
    ['DF.PAID','楽天トラベル','クレジット経由'],
    ['NTTﾌｧｲﾅﾝｽ','NTTファイナンス','コンビニ払い'],
    ['SMBC(ﾆﾂﾎﾟﾝｵ-ﾁｽ','オーチスエレベータ','SMBC経由振替'],
    ['RETTY','RETTY','クレジット経由'],
    ['ｲﾜﾀﾆｻﾝﾖｳ','イワタニ山陽','振込'],
    ['E-MAN','E-MAN','振込'],
    ['ｲﾁｺｳ(ｶ','一幸株式会社','振込'],
    ['電気料','中国電力','口座振替（電気料で始まる）'],
    ['ガス料','広島ガス第一プロパン','口座振替（ガス料で始まる）'],
  ];

  const facilities = ['デルーネ','デルーネ西館','ビュー','温井','たけはら','いこいの村','（指定なし）'];
  const categories = ['通信費','システム利用料','設備費','備品消耗品費','水道光熱費','衛生管理費','ゴミ収集費','広告宣伝費','業務委託費','その他'];

  function styleHeader(row, count) {
    for (let i = 1; i <= count; i++) {
      const c = row.getCell(i);
      c.font = { bold: true, color: { argb: WHITE }, size: 10 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = { bottom: { style: 'thin', color: { argb: '333333' } } };
    }
  }

  // Create sheets in tab order
  const ws1 = wb.addWorksheet('① 使い方');
  const ws2 = wb.addWorksheet('② ダッシュボード');
  const ws3 = wb.addWorksheet(S, { views: [{ state: 'frozen', ySplit: 5 }] });
  const ws4 = wb.addWorksheet('④ 通帳（リゾート親）', { views: [{ state: 'frozen', ySplit: 3 }] });
  const ws5 = wb.addWorksheet('⑤ 経費集計', { views: [{ state: 'frozen', xSplit: 1, ySplit: 3 }] });
  const ws6 = wb.addWorksheet('⑥ 業者名マッピング');

  // ========== SHEET 1: 使い方 ==========
  ws1.getColumn(1).width = 42; ws1.getColumn(2).width = 52;
  const instr = [
    ['【GR経理 Excel完全網羅版】'],[''],
    ['Webアプリで実現する全機能をExcelに落とし込んだ検証用ファイルです。'],
    ['「Excelでどこまでできるか／見た目ややこしくならないか」を確認できます。'],[''],
    ['■ シート構成（全シートが関数で連動）'],
    ['  ② ダッシュボード','← ③の消込状態を変えると自動で数値が変わる'],
    ['  ③ 請求一覧（消込用）','← メインシート。A列のドロップダウンで消込操作'],
    ['  ④ 通帳（リゾート親）','← 銀行CSVに勘定科目・請求先を手動追記したもの'],
    ['  ⑤ 経費集計','← ③のデータからSUMPRODUCTで施設×科目を自動集計'],
    ['  ⑥ 業者名マッピング','← 通帳カタカナ摘要 → 請求書業者名の対応表'],[''],
    ['■ 色のルール（③に条件付き書式で自動適用）'],
    ['  グレー背景＋取り消し線','＝ 消込済み（A列が「済」）'],
    ['  薄い緑の背景','＝ 繰越あり（I～K列に金額がある）'],
    ['  薄い赤の背景','＝ 長期遅延（J～K列＝3ヶ月以上の繰越あり）'],[''],
    ['■ 操作手順'],
    ['  1. ④通帳で出金を確認 → ⑥マッピング表で業者名を特定'],
    ['  2. ③請求一覧のA列ドロップダウンを「済」に変更'],
    ['  3. → ②ダッシュボードと⑤経費集計が自動更新'],[''],
    ['■ 関数連動のポイント'],
    ['  ・③のA列（消込状態）を変更 → ②の未消込額・消込率が即反映'],
    ['  ・③の金額を修正 → ②ダッシュボード＋⑤経費集計の両方に即反映'],
    ['  ・全て数式なのでマクロ不要・VBA不要'],[''],
    ['■ Excelの限界（Webアプリでしかできないこと）'],
    ['  ・通帳CSVの自動取込＋業者名自動マッチング'],
    ['  ・部分消込（当月のみ・繰越のみを分けて消込）'],
    ['  ・複数人の同時操作'],
    ['  ・消込履歴の自動記録・監査ログ'],
  ];
  instr.forEach((row, i) => {
    ws1.getCell(i+1,1).value = row[0]||'';
    if (row[1]) ws1.getCell(i+1,2).value = row[1];
  });
  ws1.getCell('A1').font = { size: 14, bold: true, color: { argb: DARK } };

  // ========== SHEET 3: 請求一覧 ==========
  ws3.columns = [{width:10},{width:32},{width:14},{width:10},{width:8},{width:14},{width:8},{width:14},{width:14},{width:14},{width:14},{width:20},{width:14}];

  ws3.mergeCells('A1:M1');
  ws3.getCell('A1').value = 'グローバルリゾート　2月　請求額一覧（統合版）';
  ws3.getCell('A1').font = { size: 14, bold: true, color: { argb: DARK } };

  // Summary row 3 (formulas referencing M column = row totals)
  [['A3','請求総額','B3',`SUM(M${DR}:M${ER})`],
   ['D3','未消込額','E3',`SUMPRODUCT((A${DR}:A${ER}<>"済")*M${DR}:M${ER})`],
   ['G3','消込済額','H3',`SUMPRODUCT((A${DR}:A${ER}="済")*M${DR}:M${ER})`],
   ['J3','消込率','K3','IF(B3=0,"",H3/B3)'],
  ].forEach(([lr,label,vr,formula]) => {
    ws3.getCell(lr).value = label;
    ws3.getCell(lr).font = { bold: true, size: 10 };
    ws3.getCell(lr).fill = { type:'pattern',pattern:'solid',fgColor:{argb:LIGHT} };
    const vc = ws3.getCell(vr);
    vc.value = { formula };
    vc.font = { bold: true, size: 14 };
    vc.numFmt = label==='消込率' ? '0.0%' : NF;
    if (label==='未消込額') vc.font = { bold:true, size:14, color:{argb:'CC0000'} };
  });

  // Headers row 5
  ['消込状態','概要（業者名）','勘定科目','支払方法','期日','請求先','取引日','金額（込）','前月繰越','前々繰越','前々々月','備考','行合計'].forEach((h,i) => ws3.getRow(5).getCell(i+1).value = h);
  styleHeader(ws3.getRow(5), 13);

  // Data
  invoices.forEach((row, idx) => {
    const r = DR + idx, eRow = ws3.getRow(r);
    eRow.getCell(1).value = row[0]; eRow.getCell(2).value = row[1]; eRow.getCell(3).value = row[2];
    eRow.getCell(4).value = row[3]; eRow.getCell(5).value = row[4]; eRow.getCell(6).value = row[5];
    eRow.getCell(7).value = row[6]; eRow.getCell(8).value = row[7]; eRow.getCell(8).numFmt = NF;
    if (row[8]!=null) { eRow.getCell(9).value=row[8]; eRow.getCell(9).numFmt=NF; }
    if (row[9]!=null) { eRow.getCell(10).value=row[9]; eRow.getCell(10).numFmt=NF; }
    if (row[10]!=null) { eRow.getCell(11).value=row[10]; eRow.getCell(11).numFmt=NF; }
    eRow.getCell(12).value = row[11];
    eRow.getCell(13).value = { formula: `H${r}+I${r}+J${r}+K${r}` };
    eRow.getCell(13).numFmt = NF;
    eRow.getCell(13).font = { bold: true, color: { argb: '444444' } };
    eRow.getCell(1).dataValidation = { type:'list', allowBlank:true, formulae:['"済,未,一部済"'] };
    eRow.getCell(1).alignment = { horizontal:'center' };
    for (let c=1;c<=13;c++) eRow.getCell(c).border = { bottom:{style:'hair',color:{argb:'D0D0D0'}} };
  });

  ws3.autoFilter = { from:'A5', to:`M${ER}` };

  // Conditional formatting
  const dRef = `A${DR}:M${ER}`;
  ws3.addConditionalFormatting({ ref:dRef, rules:[{ type:'expression', formulae:[`$A${DR}="済"`], priority:3,
    style:{ fill:{type:'pattern',pattern:'solid',bgColor:{argb:GRAY}}, font:{strike:true,color:{argb:'999999'}} } }]});
  ws3.addConditionalFormatting({ ref:dRef, rules:[{ type:'expression', formulae:[`AND($A${DR}<>"済",$J${DR}+$K${DR}>0)`], priority:1,
    style:{ fill:{type:'pattern',pattern:'solid',bgColor:{argb:RED}} } }]});
  ws3.addConditionalFormatting({ ref:dRef, rules:[{ type:'expression', formulae:[`AND($A${DR}<>"済",$I${DR}+$J${DR}+$K${DR}>0)`], priority:2,
    style:{ fill:{type:'pattern',pattern:'solid',bgColor:{argb:GREEN}} } }]});

  // ========== SHEET 2: ダッシュボード ==========
  ws2.getColumn(1).width=3; ws2.getColumn(2).width=20; ws2.getColumn(3).width=18; ws2.getColumn(4).width=18; ws2.getColumn(5).width=14;

  ws2.mergeCells('B2:E2');
  ws2.getCell('B2').value = 'GR経理　2月　ダッシュボード';
  ws2.getCell('B2').font = { size:16, bold:true, color:{argb:DARK} };
  ws2.getCell('B3').value = '※ 全数値は③請求一覧から自動計算。消込状態・金額の変更が即反映。';
  ws2.getCell('B3').font = { italic:true, size:9, color:{argb:'888888'} };

  ['請求総額','未消込額','消込済額','消込率'].forEach((v,i) => {
    const c = ws2.getCell(5,i+2); c.value=v; c.font={bold:true,size:10};
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:LIGHT}};
    c.alignment={horizontal:'center'}; c.border={bottom:{style:'thin',color:{argb:BLUE}}};
  });
  ws2.getCell('B6').value={formula:`SUM(${I}!M${DR}:M${ER})`}; ws2.getCell('B6').numFmt=NF; ws2.getCell('B6').font={size:18,bold:true};
  ws2.getCell('C6').value={formula:`SUMPRODUCT((${I}!A${DR}:A${ER}<>"済")*${I}!M${DR}:M${ER})`}; ws2.getCell('C6').numFmt=NF; ws2.getCell('C6').font={size:18,bold:true,color:{argb:'CC0000'}};
  ws2.getCell('D6').value={formula:`SUMPRODUCT((${I}!A${DR}:A${ER}="済")*${I}!M${DR}:M${ER})`}; ws2.getCell('D6').numFmt=NF; ws2.getCell('D6').font={size:18,bold:true};
  ws2.getCell('E6').value={formula:'IF(B6=0,"",D6/B6)'}; ws2.getCell('E6').numFmt='0.0%'; ws2.getCell('E6').font={size:18,bold:true};

  ['繰越あり','長期遅延（3ヶ月+）'].forEach((v,i) => {
    const c=ws2.getCell(8,i+2); c.value=v; c.font={bold:true,size:10};
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:i===0?GREEN:RED}}; c.alignment={horizontal:'center'};
  });
  ws2.getCell('B9').value={formula:`SUMPRODUCT(1*(${I}!I${DR}:I${ER}+${I}!J${DR}:J${ER}+${I}!K${DR}:K${ER}>0))`};
  ws2.getCell('B9').numFmt='0"件"'; ws2.getCell('B9').font={size:16,bold:true}; ws2.getCell('B9').alignment={horizontal:'center'};
  ws2.getCell('C9').value={formula:`SUMPRODUCT(1*(${I}!J${DR}:J${ER}+${I}!K${DR}:K${ER}>0))`};
  ws2.getCell('C9').numFmt='0"件"'; ws2.getCell('C9').font={size:16,bold:true,color:{argb:'CC0000'}}; ws2.getCell('C9').alignment={horizontal:'center'};

  ws2.getCell('B11').value='ステータス別内訳'; ws2.getCell('B11').font={bold:true,size:12,color:{argb:DARK}};
  ['ステータス','件数','金額'].forEach((v,i) => {
    const c=ws2.getCell(12,i+2); c.value=v; c.font={bold:true,color:{argb:WHITE}};
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:BLUE}}; c.alignment={horizontal:'center'};
  });
  ['済','未','一部済'].forEach((st,idx) => {
    const r=13+idx;
    ws2.getCell(r,2).value=st; ws2.getCell(r,2).font={bold:true};
    ws2.getCell(r,3).value={formula:`COUNTIF(${I}!A${DR}:A${ER},"${st}")`}; ws2.getCell(r,3).alignment={horizontal:'center'};
    ws2.getCell(r,4).value={formula:`SUMPRODUCT((${I}!A${DR}:A${ER}="${st}")*${I}!M${DR}:M${ER})`}; ws2.getCell(r,4).numFmt=NF;
    for(let c=2;c<=4;c++) ws2.getCell(r,c).border={bottom:{style:'hair',color:{argb:'D0D0D0'}}};
  });

  ws2.getCell('B17').value='施設別 未消込額'; ws2.getCell('B17').font={bold:true,size:12,color:{argb:DARK}};
  ['施設','未消込額','件数'].forEach((v,i) => {
    const c=ws2.getCell(18,i+2); c.value=v; c.font={bold:true,color:{argb:WHITE}};
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:BLUE}}; c.alignment={horizontal:'center'};
  });
  facilities.forEach((fac,idx) => {
    const r=19+idx, m=fac==='（指定なし）'?'""':`"${fac}"`;
    ws2.getCell(r,2).value=fac; ws2.getCell(r,2).font={bold:true};
    ws2.getCell(r,3).value={formula:`SUMPRODUCT((${I}!A${DR}:A${ER}<>"済")*(${I}!F${DR}:F${ER}=${m})*${I}!M${DR}:M${ER})`}; ws2.getCell(r,3).numFmt=NF;
    ws2.getCell(r,4).value={formula:`SUMPRODUCT(1*(${I}!A${DR}:A${ER}<>"済")*(${I}!F${DR}:F${ER}=${m}))`}; ws2.getCell(r,4).alignment={horizontal:'center'};
    for(let c=2;c<=4;c++) ws2.getCell(r,c).border={bottom:{style:'hair',color:{argb:'D0D0D0'}}};
  });

  // ========== SHEET 4: 通帳 ==========
  ws4.columns = [{width:8},{width:14},{width:14},{width:14},{width:36},{width:14},{width:14},{width:6}];
  ws4.mergeCells('A1:H1');
  ws4.getCell('A1').value='リゾート親口座（広島銀行 本店営業部）2026/1/04～';
  ws4.getCell('A1').font={size:12,bold:true,color:{argb:DARK}};
  ['勘定日','出金金額（円）','入金金額（円）','残高（円）','摘要','勘定科目','請求先','済'].forEach((h,i) => ws4.getRow(3).getCell(i+1).value=h);
  styleHeader(ws4.getRow(3), 8);

  const bDR = 4;
  bankData.forEach((row,idx) => {
    const r=bDR+idx, eRow=ws4.getRow(r);
    eRow.getCell(1).value=row[0];
    if(row[1]!=null){eRow.getCell(2).value=row[1];eRow.getCell(2).numFmt=NF;}
    if(row[2]!=null){eRow.getCell(3).value=row[2];eRow.getCell(3).numFmt=NF;}
    eRow.getCell(4).value=row[3]; eRow.getCell(4).numFmt=NF;
    eRow.getCell(5).value=row[4]; eRow.getCell(6).value=row[5]; eRow.getCell(7).value=row[6]; eRow.getCell(8).value=row[7];
    eRow.getCell(8).dataValidation={type:'list',allowBlank:true,formulae:['"済"']}; eRow.getCell(8).alignment={horizontal:'center'};
    for(let c=1;c<=8;c++) eRow.getCell(c).border={bottom:{style:'hair',color:{argb:'D0D0D0'}}};
  });
  const bER=bDR+bankData.length-1;
  ws4.autoFilter={from:'A3',to:`H${bER}`};
  ws4.addConditionalFormatting({ref:`A${bDR}:H${bER}`,rules:[{type:'expression',formulae:[`$H${bDR}="済"`],priority:1,
    style:{fill:{type:'pattern',pattern:'solid',bgColor:{argb:GRAY}},font:{color:{argb:'999999'}}}}]});
  const bSR=bER+2;
  ws4.getCell(bSR,1).value='合計'; ws4.getCell(bSR,1).font={bold:true};
  ws4.getCell(bSR,2).value={formula:`SUM(B${bDR}:B${bER})`}; ws4.getCell(bSR,2).numFmt=NF; ws4.getCell(bSR,2).font={bold:true};
  ws4.getCell(bSR,3).value={formula:`SUM(C${bDR}:C${bER})`}; ws4.getCell(bSR,3).numFmt=NF; ws4.getCell(bSR,3).font={bold:true};

  // ========== SHEET 5: 経費集計 ==========
  ws5.getColumn(1).width=14;
  for(let i=2;i<=categories.length+2;i++) ws5.getColumn(i).width=13;

  ws5.mergeCells(1,1,1,categories.length+2);
  ws5.getCell('A1').value='2月　施設別経費内訳（自動集計）';
  ws5.getCell('A1').font={size:14,bold:true,color:{argb:DARK}};
  ws5.getCell('A2').value='※ ③請求一覧の全データ（繰越含む）からSUMPRODUCTで自動集計。③の金額変更が即反映。';
  ws5.getCell('A2').font={italic:true,size:9,color:{argb:'888888'}};

  ['施設名',...categories,'総額'].forEach((h,i) => ws5.getRow(3).getCell(i+1).value=h);
  styleHeader(ws5.getRow(3), categories.length+2);

  facilities.forEach((fac,fIdx) => {
    const r=4+fIdx, fm=fac==='（指定なし）'?'""':`"${fac}"`;
    ws5.getCell(r,1).value=fac; ws5.getCell(r,1).font={bold:true};
    categories.forEach((cat,cIdx) => {
      ws5.getCell(r,2+cIdx).value={formula:`SUMPRODUCT((${I}!$F$${DR}:$F$${ER}=${fm})*(${I}!$C$${DR}:$C$${ER}="${cat}")*${I}!$M$${DR}:$M$${ER})`};
      ws5.getCell(r,2+cIdx).numFmt=NF;
    });
    const eCol=String.fromCharCode(65+categories.length);
    ws5.getCell(r,categories.length+2).value={formula:`SUM(B${r}:${eCol}${r})`};
    ws5.getCell(r,categories.length+2).numFmt=NF; ws5.getCell(r,categories.length+2).font={bold:true};
    for(let c=1;c<=categories.length+2;c++) ws5.getCell(r,c).border={bottom:{style:'hair',color:{argb:'D0D0D0'}}};
  });

  const tRow=4+facilities.length;
  ws5.getCell(tRow,1).value='合計'; ws5.getCell(tRow,1).font={bold:true};
  ws5.getCell(tRow,1).fill={type:'pattern',pattern:'solid',fgColor:{argb:LIGHT}};
  for(let c=2;c<=categories.length+2;c++){
    const cl=String.fromCharCode(64+c);
    ws5.getCell(tRow,c).value={formula:`SUM(${cl}4:${cl}${tRow-1})`};
    ws5.getCell(tRow,c).numFmt=NF; ws5.getCell(tRow,c).font={bold:true};
    ws5.getCell(tRow,c).fill={type:'pattern',pattern:'solid',fgColor:{argb:LIGHT}};
  }

  // ========== SHEET 6: 業者名マッピング ==========
  ws6.getColumn(1).width=36; ws6.getColumn(2).width=28; ws6.getColumn(3).width=32;
  ws6.getCell('A1').value='通帳摘要 → 請求書業者名　対応表';
  ws6.getCell('A1').font={size:12,bold:true,color:{argb:DARK}};
  ws6.getCell('A2').value='※ 通帳のカタカナ摘要から請求一覧の業者名を特定するための参照表。新しい業者は行を追加。';
  ws6.getCell('A2').font={italic:true,size:9,color:{argb:'888888'}};
  ['通帳の摘要（部分一致キーワード）','請求書の業者名','備考'].forEach((h,i) => ws6.getCell(4,i+1).value=h);
  styleHeader(ws6.getRow(4), 3);
  vendorMap.forEach((row,idx) => {
    ws6.getCell(5+idx,1).value=row[0]; ws6.getCell(5+idx,2).value=row[1];
    ws6.getCell(5+idx,3).value=row[2]; ws6.getCell(5+idx,3).font={color:{argb:'888888'}};
    for(let c=1;c<=3;c++) ws6.getCell(5+idx,c).border={bottom:{style:'hair',color:{argb:'D0D0D0'}}};
  });

  // Save
  const outPath = path.join('c:','Users','event','OneDrive','デスクトップ','AIクライアント用','GR経理','【完全版】GR経理_Excel版.xlsx');
  await wb.xlsx.writeFile(outPath);
  console.log('OK:', outPath);
}

main().catch(err => { console.error(err); process.exit(1); });
