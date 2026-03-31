const express = require('express');
const path = require('path');
const multer = require('multer');
const XLSX = require('xlsx');
const db = require('./db');
const app = express();
const PORT = process.env.PORT || 3000;

const upload = multer({ storage: multer.memoryStorage() });

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

// ─── 請求一覧 API ───
// 全件取得（フィルタ対応）
app.get('/api/invoices', (req, res) => {
  const { status, facility, month } = req.query;
  let sql = 'SELECT * FROM invoices WHERE 1=1';
  const params = [];
  if (status) { sql += ' AND status = ?'; params.push(status); }
  if (facility) { sql += ' AND facility = ?'; params.push(facility); }
  if (month) { sql += ' AND month = ?'; params.push(month); }
  sql += ' ORDER BY due_date, vendor';
  res.json(db.prepare(sql).all(...params));
});

// 請求登録
app.post('/api/invoices', (req, res) => {
  const { vendor, category, payment_method, due_date, facility, transaction_date, amount, carry_1, carry_2, carry_3, month, note } = req.body;
  const stmt = db.prepare(`INSERT INTO invoices (vendor, category, payment_method, due_date, facility, transaction_date, amount, carry_1, carry_2, carry_3, month, note, status)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '未')`);
  const result = stmt.run(vendor, category, payment_method, due_date, facility, transaction_date, amount || 0, carry_1 || 0, carry_2 || 0, carry_3 || 0, month, note);
  res.json({ id: result.lastInsertRowid });
});

// 消込（単体 or 一括）
app.post('/api/invoices/clear', (req, res) => {
  const { ids, clear_type } = req.body;
  // clear_type: 'all' = 全額消込, 'amount' = 当月分のみ, 'carry_1' = 前月繰越のみ, etc.
  const update = db.transaction(() => {
    for (const id of ids) {
      const row = db.prepare('SELECT * FROM invoices WHERE id = ?').get(id);
      if (!row) continue;

      if (clear_type === 'all') {
        db.prepare(`UPDATE invoices SET status = '済', amount = 0, carry_1 = 0, carry_2 = 0, carry_3 = 0, cleared_at = datetime('now') WHERE id = ?`).run(id);
      } else if (clear_type === 'amount') {
        db.prepare(`UPDATE invoices SET amount = 0, cleared_at = datetime('now') WHERE id = ?`).run(id);
        checkFullyClear(id);
      } else if (clear_type === 'carry_1') {
        db.prepare(`UPDATE invoices SET carry_1 = 0, cleared_at = datetime('now') WHERE id = ?`).run(id);
        checkFullyClear(id);
      } else if (clear_type === 'carry_2') {
        db.prepare(`UPDATE invoices SET carry_2 = 0, cleared_at = datetime('now') WHERE id = ?`).run(id);
        checkFullyClear(id);
      } else if (clear_type === 'carry_3') {
        db.prepare(`UPDATE invoices SET carry_3 = 0, cleared_at = datetime('now') WHERE id = ?`).run(id);
        checkFullyClear(id);
      }

      // 消込履歴を記録
      db.prepare(`INSERT INTO clear_history (invoice_id, clear_type, cleared_at) VALUES (?, ?, datetime('now'))`).run(id, clear_type);
    }
  });
  update();
  res.json({ ok: true });
});

function checkFullyClear(id) {
  const row = db.prepare('SELECT amount, carry_1, carry_2, carry_3 FROM invoices WHERE id = ?').get(id);
  if (row && row.amount === 0 && row.carry_1 === 0 && row.carry_2 === 0 && row.carry_3 === 0) {
    db.prepare(`UPDATE invoices SET status = '済' WHERE id = ?`).run(id);
  } else {
    db.prepare(`UPDATE invoices SET status = '一部済' WHERE id = ?`).run(id);
  }
}

// 行の編集（各フィールドを個別に更新）
app.patch('/api/invoices/:id', (req, res) => {
  const { id } = req.params;
  const allowedFields = ['vendor', 'category', 'payment_method', 'due_date', 'facility', 'transaction_date', 'amount', 'carry_1', 'carry_2', 'carry_3', 'month', 'note', 'status'];
  const updates = [];
  const values = [];
  for (const [key, val] of Object.entries(req.body)) {
    if (allowedFields.includes(key)) {
      updates.push(`${key} = ?`);
      values.push(val);
    }
  }
  if (updates.length === 0) return res.status(400).json({ error: 'No valid fields' });
  values.push(id);
  db.prepare(`UPDATE invoices SET ${updates.join(', ')} WHERE id = ?`).run(...values);

  // ステータス自動判定（金額系が変わった場合）
  const row = db.prepare('SELECT amount, carry_1, carry_2, carry_3, status FROM invoices WHERE id = ?').get(id);
  if (row && row.status !== '済') {
    if (row.amount === 0 && row.carry_1 === 0 && row.carry_2 === 0 && row.carry_3 === 0) {
      db.prepare(`UPDATE invoices SET status = '済' WHERE id = ?`).run(id);
    }
  }

  res.json(db.prepare('SELECT * FROM invoices WHERE id = ?').get(id));
});

// 行の削除
app.delete('/api/invoices/:id', (req, res) => {
  db.prepare('DELETE FROM invoices WHERE id = ?').run(req.params.id);
  res.json({ ok: true });
});

// 消込取り消し
app.post('/api/invoices/undo', (req, res) => {
  const { id } = req.body;
  // 履歴から直近の消込を取り消す（プロトタイプなので簡易版）
  db.prepare(`UPDATE invoices SET status = '未' WHERE id = ?`).run(id);
  res.json({ ok: true });
});

// ─── 集計 API ───
app.get('/api/summary', (req, res) => {
  const { month } = req.query;
  let sql = `SELECT facility, category,
    SUM(amount) as total_amount,
    SUM(carry_1) as total_carry_1,
    SUM(carry_2) as total_carry_2,
    SUM(carry_3) as total_carry_3,
    COUNT(*) as count,
    SUM(CASE WHEN status = '済' THEN 1 ELSE 0 END) as cleared_count
    FROM invoices`;
  const params = [];
  if (month) { sql += ' WHERE month = ?'; params.push(month); }
  sql += ' GROUP BY facility, category ORDER BY facility, category';
  res.json(db.prepare(sql).all(...params));
});

// 施設一覧
app.get('/api/facilities', (req, res) => {
  res.json(db.prepare('SELECT DISTINCT facility FROM invoices WHERE facility IS NOT NULL AND facility != "" ORDER BY facility').all());
});

// 月一覧
app.get('/api/months', (req, res) => {
  res.json(db.prepare('SELECT DISTINCT month FROM invoices ORDER BY month DESC').all());
});

// ─── 通帳アップロード＋自動マッチング ───

// 通帳Excelアップロード
app.post('/api/bank/upload', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'ファイルがありません' });

  const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
  const imported = [];

  for (const sheetName of wb.SheetNames) {
    // CSVシートだけ処理（経費内訳は飛ばす）
    if (!sheetName.includes('CSV')) continue;

    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });

    // 口座名を特定
    let account = sheetName.replace('【CSV】', '').trim();

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length < 13) continue;

      const txDate = String(row[2] || '').trim();
      const withdrawal = parseInt(String(row[4] || '0').replace(/,/g, '')) || 0;
      const deposit = parseInt(String(row[5] || '0').replace(/,/g, '')) || 0;
      const balance = parseInt(String(row[7] || '0').replace(/,/g, '')) || 0;
      const description = String(row[12] || '').trim();
      const category = String(row[13] || '').trim();
      const facility = String(row[14] || '').trim();
      const isCleared = String(row[15] || '').trim();

      if (!txDate || (!withdrawal && !deposit)) continue;

      imported.push({ account, txDate, withdrawal, deposit, balance, description, category, facility, isCleared });
    }
  }

  // DBに保存
  const insertTx = db.prepare(`INSERT INTO bank_transactions (account, tx_date, withdrawal, deposit, balance, description, category, facility, is_cleared) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`);
  const saveTx = db.transaction(() => {
    // 既存データをクリア（同じ口座の再アップロード対応）
    db.prepare('DELETE FROM bank_transactions').run();
    for (const tx of imported) {
      insertTx.run(tx.account, tx.txDate, tx.withdrawal, tx.deposit, tx.balance, tx.description, tx.category, tx.facility, tx.isCleared);
    }
  });
  saveTx();

  res.json({ imported: imported.length, accounts: [...new Set(imported.map(t => t.account))] });
});

// 通帳データ取得
app.get('/api/bank', (req, res) => {
  const { account } = req.query;
  let sql = 'SELECT * FROM bank_transactions WHERE 1=1';
  const params = [];
  if (account) { sql += ' AND account = ?'; params.push(account); }
  sql += ' ORDER BY id';
  res.json(db.prepare(sql).all(...params));
});

// 自動マッチング実行
app.post('/api/bank/match', (req, res) => {
  // 出金で、勘定科目が入力されているもの、かつ未消込のものを取得
  const bankTxs = db.prepare(`SELECT * FROM bank_transactions WHERE withdrawal > 0 AND category != '' AND is_cleared != '済'`).all();
  // 未消込の請求を取得
  const pendingInvoices = db.prepare(`SELECT * FROM invoices WHERE status != '済'`).all();

  const matches = [];

  for (const tx of bankTxs) {
    // マッチング：勘定科目 + 請求先 + 金額
    const candidates = pendingInvoices.filter(inv => {
      // 勘定科目一致
      if (inv.category !== tx.category) return false;
      // 請求先一致（どちらかが空なら無視）
      if (tx.facility && inv.facility && inv.facility !== tx.facility) return false;
      // 金額一致（当月 or 繰越のいずれか）
      const amounts = [inv.amount, inv.carry_1, inv.carry_2, inv.carry_3].filter(a => a > 0);
      if (!amounts.includes(tx.withdrawal)) return false;
      return true;
    });

    if (candidates.length > 0) {
      // 最も良い候補を選ぶ（請求先も一致 > 金額だけ一致）
      const best = candidates.sort((a, b) => {
        const aScore = (a.facility === tx.facility ? 10 : 0) + (a.amount === tx.withdrawal ? 5 : 0);
        const bScore = (b.facility === tx.facility ? 10 : 0) + (b.amount === tx.withdrawal ? 5 : 0);
        return bScore - aScore;
      })[0];

      // どの金額フィールドにマッチしたか
      let clearType = 'amount';
      if (best.amount === tx.withdrawal) clearType = 'amount';
      else if (best.carry_1 === tx.withdrawal) clearType = 'carry_1';
      else if (best.carry_2 === tx.withdrawal) clearType = 'carry_2';
      else if (best.carry_3 === tx.withdrawal) clearType = 'carry_3';

      matches.push({
        bank_tx: tx,
        invoice: best,
        clear_type: clearType,
        confidence: candidates.length === 1 ? 'high' : 'medium',
      });
    }
  }

  res.json({ matches, unmatched_count: bankTxs.length - matches.length });
});

// マッチング結果を確定して消込
app.post('/api/bank/confirm', (req, res) => {
  const { confirmations } = req.body;
  // confirmations: [{ invoice_id, clear_type, bank_tx_id }]

  const exec = db.transaction(() => {
    for (const c of confirmations) {
      const inv = db.prepare('SELECT * FROM invoices WHERE id = ?').get(c.invoice_id);
      if (!inv) continue;

      if (c.clear_type === 'all') {
        db.prepare(`UPDATE invoices SET status = '済', amount = 0, carry_1 = 0, carry_2 = 0, carry_3 = 0, cleared_at = datetime('now') WHERE id = ?`).run(c.invoice_id);
      } else {
        db.prepare(`UPDATE invoices SET ${c.clear_type} = 0, cleared_at = datetime('now') WHERE id = ?`).run(c.invoice_id);
        // 全額消込チェック
        const row = db.prepare('SELECT amount, carry_1, carry_2, carry_3 FROM invoices WHERE id = ?').get(c.invoice_id);
        if (row.amount === 0 && row.carry_1 === 0 && row.carry_2 === 0 && row.carry_3 === 0) {
          db.prepare(`UPDATE invoices SET status = '済' WHERE id = ?`).run(c.invoice_id);
        } else {
          db.prepare(`UPDATE invoices SET status = '一部済' WHERE id = ?`).run(c.invoice_id);
        }
      }

      // 通帳側も消込済みにする
      if (c.bank_tx_id) {
        db.prepare(`UPDATE bank_transactions SET is_cleared = '済' WHERE id = ?`).run(c.bank_tx_id);
      }

      // 履歴
      db.prepare(`INSERT INTO clear_history (invoice_id, clear_type, cleared_at) VALUES (?, ?, datetime('now'))`).run(c.invoice_id, c.clear_type);
    }
  });
  exec();

  res.json({ ok: true, cleared: confirmations.length });
});

// 業者名対応表
app.get('/api/vendor-map', (req, res) => {
  res.json(db.prepare('SELECT * FROM vendor_map ORDER BY invoice_vendor').all());
});

app.post('/api/vendor-map', (req, res) => {
  const { bank_name, invoice_vendor } = req.body;
  db.prepare('INSERT OR REPLACE INTO vendor_map (bank_name, invoice_vendor) VALUES (?, ?)').run(bank_name, invoice_vendor);
  res.json({ ok: true });
});

// ─── サーバー起動 ───
app.listen(PORT, () => {
  console.log(`GR経理システム起動: http://localhost:${PORT}`);
});
