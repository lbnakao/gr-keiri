const Database = require('better-sqlite3');
const path = require('path');

const dbPath = process.env.DATABASE_URL || path.join(__dirname, 'data.db');
const db = new Database(dbPath);

// WALモードで高速化
db.pragma('journal_mode = WAL');

// テーブル作成
db.exec(`
  CREATE TABLE IF NOT EXISTS invoices (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    vendor TEXT NOT NULL,
    category TEXT,
    payment_method TEXT,
    due_date TEXT,
    facility TEXT,
    transaction_date TEXT,
    amount INTEGER DEFAULT 0,
    carry_1 INTEGER DEFAULT 0,
    carry_2 INTEGER DEFAULT 0,
    carry_3 INTEGER DEFAULT 0,
    month TEXT,
    note TEXT,
    status TEXT DEFAULT '未',
    cleared_at TEXT,
    created_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS clear_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_id INTEGER,
    clear_type TEXT,
    cleared_at TEXT,
    FOREIGN KEY (invoice_id) REFERENCES invoices(id)
  );

  CREATE TABLE IF NOT EXISTS vendor_map (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    bank_name TEXT NOT NULL UNIQUE,
    invoice_vendor TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS bank_transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account TEXT,
    tx_date TEXT,
    withdrawal INTEGER DEFAULT 0,
    deposit INTEGER DEFAULT 0,
    balance INTEGER DEFAULT 0,
    description TEXT,
    category TEXT,
    facility TEXT,
    is_cleared TEXT DEFAULT '',
    imported_at TEXT DEFAULT (datetime('now'))
  );
`);

// サンプルデータ投入（空の場合のみ）
const count = db.prepare('SELECT COUNT(*) as c FROM invoices').get().c;
if (count === 0) {
  const insert = db.prepare(`INSERT INTO invoices (vendor, category, payment_method, due_date, facility, transaction_date, amount, carry_1, carry_2, carry_3, month, note, status) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`);

  const seed = db.transaction(() => {
    // 消込済み
    insert.run('サニクリーン', '衛生管理費', '振替', '2/2', 'デルーネ', '2/2', 0, 0, 0, 0, '2月', '', '済');
    insert.run('サニクリーン', '衛生管理費', '振替', '2/2', 'ビュー', '2/2', 0, 0, 0, 0, '2月', '', '済');
    insert.run('サニクリーン', '衛生管理費', '振替', '2/2', '温井', '2/2', 0, 0, 0, 0, '2月', '', '済');
    insert.run('サニクリーン', '衛生管理費', '振替', '2/2', 'たけはら', '2/2', 0, 0, 0, 0, '2月', '', '済');
    insert.run('Aカードホテルシステム', 'システム利用料', '振替', '2/4', 'デルーネ', '2/4', 0, 0, 0, 0, '2月', '', '済');
    insert.run('楽天トラベル', 'システム利用料', '振替', '2/12', 'ビュー', '2/16', 0, 0, 0, 0, '2月', '', '済');

    // 未消込（当月のみ）
    insert.run('NTTファイナンス', '通信費', 'コンビニ', '2/2', 'デルーネ', '2/10', 103438, 0, 0, 0, '2月', '', '未');
    insert.run('オーチスエレベータ', '設備費', '振替', '2/6', '温井', '2/6', 37400, 0, 0, 0, '2月', '', '未');
    insert.run('RETTY', '広告宣伝費', '振替', '2/20', '', '2/20', 84810, 0, 0, 0, '2月', '', '未');
    insert.run('中国電力', '水道光熱費', '振替', '2/2', '温井', '2/2', 438531, 0, 0, 0, '2月', '', '未');
    insert.run('広島ガス第一プロパン', '水道光熱費', '振込', '2/10', '温井', '2/16', 284269, 0, 0, 0, '2月', '', '未');

    // 未消込（繰越あり）
    insert.run('イワタニ山陽（12月不能分）', '水道光熱費', '振込', '2/6', 'デルーネ西館', '2/16', 0, 32481, 0, 0, '2月', '12月分が未払い', '未');
    insert.run('安芸クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'ビュー', '', 27500, 27500, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('竹原クリーナー（2ヶ月分）', 'ゴミ収集費', '振込', '2/27', 'たけはら', '', 22000, 22000, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('アイパス（2カ月分）', 'システム利用料', '振込', '2/27', '', '', 152900, 152900, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', 'いこいの村', '', 312400, 693550, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('クラフトコーポレーション（2か月分）', '設備費', '振込', '2/27', '温井', '', 273900, 231550, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('ライフサービス（2か月分）', '衛生管理費', '振込', '2/27', '温井', '', 387063, 308644, 0, 0, '2月', '2ヶ月遅延', '未');

    // 長期遅延（3ヶ月+）
    insert.run('川本酒造場（3ヶ月分）', '備品消耗品費', '', '2/27', 'いこいの村', '', 55764, 84351, 103737, 0, '2月', '3ヶ月遅延', '未');
    insert.run('川本酒造場（4ヶ月分）', '備品消耗品費', '', '2/27', '温井', '', 19849, 77840, 32797, 131567, '2月', '4ヶ月遅延', '未');
    insert.run('富田肥料（2ヶ月分）', '備品消耗品費', '振込', '2/27', '温井', '', 76449, 142269, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('西部環境（2か月分）', 'ゴミ収集費', '振込', '2/27', '温井', '', 30800, 30800, 0, 0, '2月', '2ヶ月遅延', '未');
    insert.run('イノベートリンク（温井消防点検）', '設備費', '振込', '2/27', '温井', '', 445500, 0, 0, 0, '2月', '', '未');
    insert.run('クリンプロ', '衛生管理費', '振込', '2/27', '温井', '', 121000, 0, 0, 0, '2月', '', '未');
    insert.run('クリンプロ', '衛生管理費', '振込', '2/27', '温井', '', 175535, 0, 0, 0, '2月', '', '未');
    insert.run('E-MAN', '業務委託費', '振込', '2/27', '', '', 262500, 0, 0, 0, '2月', '', '未');
    insert.run('一幸株式会社', 'その他', '振込', '2/27', '', '', 905000, 0, 0, 0, '2月', '', '未');
  });
  seed();
  console.log('サンプルデータ投入完了');
}

module.exports = db;
