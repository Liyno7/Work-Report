const STORAGE_KEY = 'work-report-items';
const fileInput = document.getElementById('file-input');
const mappingEl = document.getElementById('mapping');
const form = document.getElementById('item-form');
const panelButtons = document.querySelectorAll('.chip[data-panel]');
const downloadBtn = document.getElementById('download-json');
const lastUpdatedEl = document.getElementById('last-updated');

const statDone = document.getElementById('stat-done');
const statTwoWeeks = document.getElementById('stat-two-weeks');
const statMonth = document.getElementById('stat-month');
const statTotal = document.getElementById('stat-total');

const insightGrid = document.getElementById('insight-grid');
const deptGrid = document.getElementById('dept-grid');
const opsSection = document.getElementById('ops-section');
const opsList = document.getElementById('ops-list');
const timelineEl = document.getElementById('timeline');

const DEMO_ITEMS = [
  { department: '大产品', title: '仓库抽检查询优化', status: 'done', date: '2026-03-12', category: '' },
  { department: '售后', title: '异常提醒推送至组长', status: 'done', date: '2026-01-08', category: '' },
  { department: '跨境', title: '中台建售后单 RPA', status: 'two_weeks', date: '2026-04', category: '' },
  { department: '跨境', title: '亚马逊商品评价+评论获取', status: 'one_month', date: '2026-04', category: '' },
  { department: '送装', title: '物流催单查询助理优化', status: 'one_month', date: '2026-04', category: '' },
  { department: '人事', title: '培训计划进展表', status: 'done', date: '2月', category: '' },
  { department: '产品', title: '方案投票记录', status: 'done', date: '2026-03-20', category: '' },
  { department: '日常协助', title: '系统故障快速响应', status: 'done', date: '2026-03', category: '日常协助' }
];

let items = loadItems();
if (!items.length) {
  items = DEMO_ITEMS;
  saveItems(items);
}

const headerSynonyms = {
  department: ['部门', '条线', '团队', '业务', '模块'],
  title: ['事项', '需求', '工作', '内容', '描述', '任务', '项目', '标题'],
  status: ['状态', '阶段', '计划', '进度', '类型'],
  date: ['日期', '时间', '月份', '完成时间', '周期'],
  category: ['类别', '分类', '标签']
};

const statusMap = [
  { key: 'done', keywords: ['完成', '已完成'] },
  { key: 'two_weeks', keywords: ['两周', '两周内', '2周'] },
  { key: 'one_month', keywords: ['一月', '一个月', '1月', '一月内', '一个月内'] }
];

const panels = {
  import: document.getElementById('panel-import'),
  form: document.getElementById('panel-form')
};

panelButtons.forEach((btn) => {
  btn.addEventListener('click', () => {
    panelButtons.forEach((b) => b.classList.remove('active'));
    btn.classList.add('active');
    Object.values(panels).forEach((panel) => panel.classList.add('hidden'));
    panels[btn.dataset.panel].classList.remove('hidden');
  });
});

fileInput.addEventListener('change', async (event) => {
  const file = event.target.files[0];
  if (!file) return;
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, { type: 'array' });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  if (!rows.length) return;

  const headers = rows[0].map((h) => String(h || '').trim());
  const mapping = mapHeaders(headers);
  renderMapping(mapping);

  const parsed = rows.slice(1)
    .map((row) => rowToItem(row, headers, mapping))
    .filter(Boolean);

  if (parsed.length) {
    items = [...items, ...parsed];
    saveItems(items);
    render();
  }

  fileInput.value = '';
});

form.addEventListener('submit', (event) => {
  event.preventDefault();
  const data = new FormData(form);
  const item = {
    department: data.get('department').trim(),
    title: data.get('title').trim(),
    status: data.get('status'),
    date: data.get('date').trim(),
    category: data.get('category').trim()
  };
  items = [item, ...items];
  saveItems(items);
  render();
  form.reset();
});

downloadBtn.addEventListener('click', () => {
  const blob = new Blob([JSON.stringify(items, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'work-report.json';
  link.click();
  URL.revokeObjectURL(url);
});

function normalizeHeader(value) {
  return value.toLowerCase().replace(/\s|_|-|\.|\/|\\|\(|\)|\[|\]/g, '');
}

function mapHeaders(headers) {
  const mapping = {};
  Object.keys(headerSynonyms).forEach((field) => {
    const synonyms = headerSynonyms[field].map(normalizeHeader);
    const match = headers.find((h) => synonyms.includes(normalizeHeader(String(h))));
    if (match) mapping[field] = match;
  });
  return mapping;
}

function rowToItem(row, headers, mapping) {
  const getValue = (field) => {
    const header = mapping[field];
    if (!header) return '';
    const index = headers.indexOf(header);
    return index >= 0 ? String(row[index] ?? '').trim() : '';
  };

  const department = getValue('department');
  const title = getValue('title');
  if (!department || !title) return null;

  const statusRaw = getValue('status');
  const dateRaw = getValue('date');
  const category = getValue('category');

  return {
    department,
    title,
    status: normalizeStatus(statusRaw, dateRaw),
    date: dateRaw,
    category
  };
}

function normalizeStatus(statusRaw, dateRaw) {
  const source = `${statusRaw} ${dateRaw}`;
  for (const entry of statusMap) {
    if (entry.keywords.some((k) => source.includes(k))) return entry.key;
  }
  return 'done';
}

function monthLabel(dateRaw) {
  if (!dateRaw) return '完成';
  const match = dateRaw.match(/(\d{1,2})月/);
  if (match) return `${match[1]} 月`;
  const date = new Date(dateRaw);
  if (!isNaN(date)) return `${date.getMonth() + 1} 月`;
  return '完成';
}

function deptColor(name) {
  let hash = 0;
  for (let i = 0; i < name.length; i += 1) {
    hash = name.charCodeAt(i) + ((hash << 5) - hash);
  }
  const hue = Math.abs(hash) % 360;
  return `hsl(${hue}, 70%, 75%)`;
}

function renderMapping(mapping) {
  mappingEl.innerHTML = '';
  const fields = [
    ['department', '部门'],
    ['title', '事项'],
    ['status', '状态'],
    ['date', '日期/月份'],
    ['category', '类别']
  ];
  fields.forEach(([field, label]) => {
    const value = mapping[field] || '未识别';
    const row = document.createElement('div');
    row.textContent = `${label} → ${value}`;
    mappingEl.appendChild(row);
  });
}

function render() {
  const done = items.filter((i) => i.status === 'done');
  const twoWeeks = items.filter((i) => i.status === 'two_weeks');
  const oneMonth = items.filter((i) => i.status === 'one_month');

  statDone.textContent = done.length;
  statTwoWeeks.textContent = twoWeeks.length;
  statMonth.textContent = oneMonth.length;
  statTotal.textContent = items.length;

  lastUpdatedEl.textContent = `更新：${new Date().toLocaleDateString('zh-CN')}`;

  renderInsights(done, twoWeeks, oneMonth);
  renderDepartments(items);
  renderOps(items);
  renderTimeline(done, twoWeeks, oneMonth);
}

function renderInsights(done, twoWeeks, oneMonth) {
  const deptCount = new Set(items.map((i) => i.department)).size;
  const topDept = getTopDepartment(items);
  const cards = [
    {
      title: '交付节奏',
      text: `已完成 ${done.length} 项需求，平均每月 ${Math.max(1, Math.round(done.length / 3))} 项以上。`
    },
    {
      title: '部门覆盖',
      text: `覆盖 ${deptCount} 个部门/条线，重点部门为 ${topDept}。`
    },
    {
      title: '能力聚焦',
      text: '需求形态以自动化与助理/表格双轮驱动，持续提升一线效率与数据可视化。'
    },
    {
      title: '计划推进',
      text: `两周内 ${twoWeeks.length} 项，一月内 ${oneMonth.length} 项，节奏可控。`
    }
  ];

  insightGrid.innerHTML = '';
  cards.forEach((card) => {
    const el = document.createElement('div');
    el.className = 'insight-card';
    el.innerHTML = `<div class="insight-title">${card.title}</div><div class="insight-text">${card.text}</div>`;
    insightGrid.appendChild(el);
  });
}

function getTopDepartment(list) {
  const counts = list.reduce((acc, item) => {
    acc[item.department] = (acc[item.department] || 0) + 1;
    return acc;
  }, {});
  const sorted = Object.entries(counts).sort((a, b) => b[1] - a[1]);
  return sorted[0] ? sorted[0][0] : '—';
}

function renderDepartments(list) {
  const groups = list.reduce((acc, item) => {
    if (!acc[item.department]) acc[item.department] = { done: 0, plan: 0 };
    if (item.status === 'done') acc[item.department].done += 1;
    if (item.status !== 'done') acc[item.department].plan += 1;
    return acc;
  }, {});

  const sorted = Object.entries(groups)
    .sort((a, b) => (b[1].done + b[1].plan) - (a[1].done + a[1].plan));

  deptGrid.innerHTML = '';
  sorted.forEach(([dept, data]) => {
    const card = document.createElement('div');
    card.className = 'dept-card';
    const color = deptColor(dept);
    card.innerHTML = `
      <div class="dept-name" style="color:${color}">${dept}</div>
      <div class="dept-meta">完成 ${data.done} · 计划 ${data.plan}</div>
    `;
    deptGrid.appendChild(card);
  });
}

function renderOps(list) {
  const opsItems = list.filter((item) => {
    const text = `${item.category} ${item.title}`;
    return /日常|协助|咨询|系统|问题/.test(text);
  });

  opsSection.classList.toggle('hidden', opsItems.length === 0);
  opsList.innerHTML = '';
  opsItems.forEach((item) => {
    const li = document.createElement('li');
    li.innerHTML = `${renderDeptTag(item.department)}${item.title}`;
    opsList.appendChild(li);
  });
}

function renderTimeline(done, twoWeeks, oneMonth) {
  timelineEl.innerHTML = '';

  const doneGroups = done.reduce((acc, item) => {
    const label = monthLabel(item.date);
    if (!acc[label]) acc[label] = [];
    acc[label].push(item);
    return acc;
  }, {});

  const order = Object.keys(doneGroups).sort((a, b) => parseInt(a) - parseInt(b));
  order.forEach((label, index) => {
    timelineEl.appendChild(buildTimeCol(`${label} · 完成`, doneGroups[label], index === 0));
  });

  if (twoWeeks.length) {
    timelineEl.appendChild(buildTimeCol('两周内计划', twoWeeks, false));
  }

  if (oneMonth.length) {
    timelineEl.appendChild(buildTimeCol('一月内计划', oneMonth, false));
  }
}

function buildTimeCol(title, list, open) {
  const col = document.createElement('article');
  col.className = `time-col${open ? ' open' : ''}`;
  const head = document.createElement('button');
  head.className = 'time-head';
  head.textContent = title;
  head.addEventListener('click', () => col.classList.toggle('open'));

  const ul = document.createElement('ul');
  ul.className = 'time-list';
  list.forEach((item) => {
    const li = document.createElement('li');
    li.innerHTML = `${renderDeptTag(item.department)}${item.title}`;
    ul.appendChild(li);
  });

  col.appendChild(head);
  col.appendChild(ul);
  return col;
}

function renderDeptTag(dept) {
  const color = deptColor(dept || '未知');
  return `<span class="dept-tag" style="background:${color}">${dept}</span>`;
}

function loadItems() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch (err) {
    return [];
  }
}

function saveItems(data) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
}

render();
