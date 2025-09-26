const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const sqlite3 = require('sqlite3').verbose();
const bodyParser = require('body-parser');
const path = require('path');

const upload = multer();
const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_KEY = process.env.ADMIN_KEY || 'admin123';

app.use(bodyParser.json());
app.use(express.static(path.join(__dirname, 'public')));

const db = new sqlite3.Database(path.join(__dirname, 'data.db'));

// ======================= 初始化表 =======================
db.serialize(() => {
  // 创建 items 表
  db.run(`CREATE TABLE IF NOT EXISTS items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    row_index INTEGER,
    data TEXT
  )`, () => {
    // 自动检查是否有 allocated_to 列
    db.all(`PRAGMA table_info(items)`, (err, columns) => {
      if (err) return console.error(err);
      const hasAllocated = columns.some(col => col.name === 'allocated_to');
      if (!hasAllocated) {
        db.run(`ALTER TABLE items ADD COLUMN allocated_to TEXT DEFAULT NULL`, err2 => {
          if (err2) console.error('添加列 allocated_to 出错:', err2);
          else console.log('已自动添加列: allocated_to');
        });
      }
    });
  });

  // 创建 users 表
  db.run(`CREATE TABLE IF NOT EXISTS users (
    user_key TEXT PRIMARY KEY,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);

  // 创建 allocations 表
  db.run(`CREATE TABLE IF NOT EXISTS allocations (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_key TEXT,
    start_row INTEGER,
    end_row INTEGER,
    count INTEGER,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);
});

// ======================= 管理员上传 Excel =======================
app.post('/upload-excel', upload.single('file'), (req, res) => {
  const adminKey = req.body.adminKey;
  if (adminKey !== ADMIN_KEY) return res.status(403).json({ error: '管理员密码错误' });
  if (!req.file) return res.status(400).json({ error: '缺少文件' });

  try {
    const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = xlsx.utils.sheet_to_json(sheet, { defval: '' });

    db.serialize(() => {
      db.run('BEGIN TRANSACTION');
      db.run('DELETE FROM items'); // 覆盖原数据
      const stmt = db.prepare('INSERT INTO items (row_index, data) VALUES (?, ?)');
      rows.forEach((r, idx) => stmt.run(idx + 1, JSON.stringify(r)));
      stmt.finalize((err) => {
        if (err) { db.run('ROLLBACK'); return res.status(500).json({ error: err.message }); }
        db.run('COMMIT', () => res.json({ ok: true, imported: rows.length }));
      });
    });
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
});

// ======================= 用户获取数据（排他式） =======================
app.post('/get', (req, res) => {
  const key = (req.body.key || '').trim();
  if (!key) return res.status(400).json({ error: '请输入密钥' });

  db.serialize(() => {
    db.run('BEGIN TRANSACTION');

    // 插入用户记录，如果不存在
    db.run('INSERT OR IGNORE INTO users (user_key) VALUES (?)', [key]);

    // 查询未分配的前10条数据
    db.all(
      'SELECT row_index, data FROM items WHERE allocated_to IS NULL ORDER BY row_index ASC LIMIT 10',
      [],
      (err, rows) => {
        if (err) { db.run('ROLLBACK'); return res.status(500).json({ error: err.message }); }
        if (!rows || rows.length === 0) { db.run('COMMIT'); return res.json({ ok: true, data: [], message: '没有更多数据' }); }

        const startRow = rows[0].row_index;
        const endRow = rows[rows.length - 1].row_index;
        const count = rows.length;
        const parsed = rows.map(r => ({ row_index: r.row_index, data: JSON.parse(r.data) }));

        // 更新 items 为已分配给当前用户
        const stmt = db.prepare('UPDATE items SET allocated_to=? WHERE row_index=?');
        rows.forEach(r => stmt.run(key, r.row_index));
        stmt.finalize(err2 => {
          if (err2) { db.run('ROLLBACK'); return res.status(500).json({ error: err2.message }); }

          // 写入分配日志
          db.run(
            'INSERT INTO allocations (user_key,start_row,end_row,count) VALUES (?,?,?,?)',
            [key, startRow, endRow, count],
            err3 => {
              if (err3) { db.run('ROLLBACK'); return res.status(500).json({ error: err3.message }); }
              db.run('COMMIT', () => {
                res.json({
                  ok: true,
                  data: parsed,
                  allocation: { startRow, endRow, count }
                });
              });
            }
          );
        });
      }
    );
  });
});

// ======================= 管理员导出分配日志 =======================
app.get('/admin/allocations', (req, res) => {
  const adminKey = req.query.adminKey;
  if (adminKey !== ADMIN_KEY) return res.status(403).json({ error: '管理员密码错误' });

// UTC -> 北京时间 (UTC+8)
function formatBeijingTime(utcTime) {
  if (!utcTime) return '';
  // 解析为 UTC 时间
  const date = new Date(utcTime + 'Z'); 

  // 获取 UTC 时间毫秒数，加上 8 小时毫秒
  const bjTime = new Date(date.getTime() + 8 * 60 * 60 * 1000);

  const YYYY = bjTime.getUTCFullYear();
  const MM = String(bjTime.getUTCMonth() + 1).padStart(2, '0');
  const DD = String(bjTime.getUTCDate()).padStart(2, '0');
  const hh = String(bjTime.getUTCHours()).padStart(2, '0');
  const mm = String(bjTime.getUTCMinutes()).padStart(2, '0');
  const ss = String(bjTime.getUTCSeconds()).padStart(2, '0');

  return `${YYYY}-${MM}-${DD} ${hh}:${mm}:${ss}`;
}


  db.all('SELECT * FROM allocations ORDER BY created_at DESC', [], (err, allocations) => {
    if (err) return res.status(500).json({ error: err.message });
    if (!allocations || allocations.length === 0) return res.json({ ok: true, rows: [] });

    const queries = allocations.map(a => {
      return new Promise((resolve, reject) => {
        db.all(
          'SELECT row_index, data FROM items WHERE allocated_to=? AND row_index>=? AND row_index<=? ORDER BY row_index ASC',
          [a.user_key, a.start_row, a.end_row],
          (err2, rows) => {
            if (err2) return reject(err2);
            resolve({ allocation: a, rows });
          }
        );
      });
    });

    Promise.all(queries).then(results => {
      const format = req.query.format || 'json';
      if (format === 'csv') {
        let csv = '';
        results.forEach(r => {
          const alloc = r.allocation;
          const allocationTime = formatBeijingTime(alloc.created_at);
          r.rows.forEach(row => {
            const dataObj = JSON.parse(row.data);
            const dataValues = Object.values(dataObj).map(v => `"${v}"`).join(',');
            csv += `${alloc.user_key},${alloc.start_row},${alloc.end_row},${alloc.count},${allocationTime},${row.row_index},${dataValues}\n`;
          });
        });
        const header = 'user_key,start_row,end_row,count,allocation_time,row_index,excel_data_values\n';
        res.setHeader('Content-Type', 'text/csv');
        res.setHeader('Content-Disposition', 'attachment; filename="allocations_with_data.csv"');
        res.send(header + csv);
      } else {
        const jsonResult = results.map(r => ({
          allocation: r.allocation,
          data: r.rows.map(row => ({ row_index: row.row_index, data: JSON.parse(row.data) }))
        }));
        res.json({ ok: true, rows: jsonResult });
      }
    }).catch(err3 => res.status(500).json({ error: err3.message }));
  });
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Server running at http://0.0.0.0:${PORT}`);
});
