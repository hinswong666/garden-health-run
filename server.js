const express = require('express');
const xlsx = require('xlsx');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;
// 导出口令：部署时通过环境变量 ADMIN_PASS 设置；未设置则使用默认口令
const ADMIN_PASS = process.env.ADMIN_PASS || 'garden2026';

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

// 跨域支持：默认允许所有来源，便于前端与后端分离部署；可用 FRONTEND_ORIGIN 环境变量限定
app.use((req, res, next) => {
  res.header('Access-Control-Allow-Origin', process.env.FRONTEND_ORIGIN || '*');
  res.header('Access-Control-Allow-Methods', 'GET,POST,OPTIONS');
  res.header('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  next();
});

// 数据目录：默认放项目内；部署到 Render 等平台时通过 DATA_DIR 指向持久磁盘，避免重启丢数据
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, 'data');
const DATA_FILE = path.join(DATA_DIR, 'registrations.json');

function ensureData() {
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  if (!fs.existsSync(DATA_FILE)) fs.writeFileSync(DATA_FILE, '[]');
}
function readData() {
  ensureData();
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch {
    return [];
  }
}
function writeData(arr) {
  ensureData();
  fs.writeFileSync(DATA_FILE, JSON.stringify(arr, null, 2));
}

// 报名
app.post('/api/register', (req, res) => {
  const { employeeId, department, name, phone, tshirt, meal } = req.body || {};
  if (!employeeId || !department || !name || !phone) {
    return res.status(400).json({ ok: false, msg: '请填写工号、部门、姓名与手机号' });
  }
  if (!/^1[3-9]\d{9}$/.test(String(phone).trim())) {
    return res.status(400).json({ ok: false, msg: '手机号格式不正确' });
  }
  const data = readData();
  if (data.some((r) => r.employeeId === employeeId)) {
    return res.status(409).json({ ok: false, msg: '该工号已报名，请勿重复提交' });
  }
  const record = {
    employeeId: String(employeeId).trim(),
    department: String(department).trim(),
    name: String(name).trim(),
    phone: String(phone).trim(),
    tshirt: tshirt || '未填',
    meal: meal || '否',
    time: new Date().toISOString(),
  };
  data.push(record);
  writeData(data);
  res.json({ ok: true, total: data.length, record });
});

// 实时列表 + 部门统计（公开，供 H5 展示）
app.get('/api/registrations', (req, res) => {
  const data = readData();
  const byDept = {};
  data.forEach((r) => {
    byDept[r.department] = (byDept[r.department] || 0) + 1;
  });
  const deptArr = Object.entries(byDept)
    .map(([dept, count]) => ({ dept, count }))
    .sort((a, b) => b.count - a.count);
  res.json({
    total: data.length,
    list: data.slice().reverse(), // 最新在前
    byDept: deptArr,
  });
});

// 导出 Excel（需管理员口令）
app.get('/api/export', (req, res) => {
  const pass = req.query.pass;
  if (!pass || pass !== ADMIN_PASS) {
    return res.status(403).json({ ok: false, msg: '口令错误，无导出权限' });
  }
  const data = readData();
  const wsData = data.map((r) => ({
    工号: r.employeeId,
    部门: r.department,
    姓名: r.name,
    手机号: r.phone,
    T恤尺码: r.tshirt,
    是否用餐: r.meal,
    报名时间: new Date(r.time).toLocaleString('zh-CN', { hour12: false }),
  }));
  const ws = xlsx.utils.json_to_sheet(wsData);
  const wb = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(wb, ws, '报名名单');
  const buf = xlsx.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader(
    'Content-Disposition',
    "attachment; filename=\"garden_run.xlsx\"; filename*=UTF-8''" +
      encodeURIComponent('嘉顿百年健康跑报名名单.xlsx')
  );
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  res.send(buf);
});

app.listen(PORT, () => {
  console.log('嘉顿百年健康跑报名服务已启动: http://localhost:' + PORT);
});
