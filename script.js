// ══════════════════════════════════════════════
//  SCHEMAS & DEFINITIONS
// ══════════════════════════════════════════════
const COLS = [
  { key: 'po', label: 'رقم طلب الشراء', type: 'text', filterable: true, sortable: true },
  { key: 'grace', label: 'رقم الطلب على GRACE', type: 'text', filterable: true, sortable: true },
  { key: 'date', label: 'تاريخ الطلب', type: 'date', filterable: true, sortable: true },
  { key: 'desc', label: 'البيان والوصف', type: 'text', filterable: true, sortable: false, truncate: true },
  { key: 'site', label: 'الموقع', type: 'select', filterable: true, sortable: true },
  { key: 'd1', label: 'استلام م. حسن', type: 'date', filterable: true, sortable: true },
  { key: 'd2', label: 'موافقة م. حسن', type: 'date', filterable: true, sortable: true },
  { key: 'd3', label: 'استلام المشتريات', type: 'date', filterable: true, sortable: true },
  { key: 'd4', label: 'موافقة المشتريات', type: 'date', filterable: true, sortable: true },
  { key: 'eng', label: 'المهندس المسؤول', type: 'select', filterable: true, sortable: true },
  { key: 'notesPurch', label: 'ملاحظات المشتريات', type: 'text', filterable: true, sortable: false, truncate: true },
  { key: 'notesDept', label: 'ملاحظات الأقسام', type: 'text', filterable: true, sortable: false, truncate: true },
  { key: 'notesHassan', label: 'ملاحظات م. حسن', type: 'text', filterable: true, sortable: false, truncate: true },
  { key: 'status', label: 'حالة الطلب', type: 'status', filterable: true, sortable: true },
];

// ══════════════════════════════════════════════
//  RICH EXCEL SEEDED ARABIC RECORDS IN-MEMORY
// ══════════════════════════════════════════════

// دالة لتوحيد النصوص المدخلة وتنظيفها
function normalizeText(text) {
  if (typeof text !== 'string') return text;
  return text
    // توحيد صيغ UC بمختلف أشكالها (مثال: UC4, UC -4, UC 4) لتصبح صيغة واحدة موحدة UC-4
    .replace(/UC\s*-?\s*(\d+)/gi, "UC-$1")
    // إزالة المسافات الزائدة والمكررة بين الكلمات
    .replace(/\s{2,}/g, ' ')
    .trim();
}

let records = Array.from({length: 50}, (_, i) => ({
  id: i + 1,
  po: `PO-${1000 + i}`,
  grace: `Req-0${(i%9)+1}0126-1126${i+10}`,
  date: `2026-01-${String((i%30)+1).padStart(2, '0')}`,
  desc: ["PUMP FOR UC -8 HOSTEL", "MAIN GATE FOR FACTPRY", "New kitchen", "AID BOX PROJECT FOR SAFTEY TEAM", "FOR THE FIRE SYSTEM IN THE FACTORY"][i % 5],
  site: ['Factory', 'UC 8', 'العياده الطبية', 'UC-2', 'FG'][i % 5],
  d1: `2026-01-${String((i%28)+2).padStart(2, '0')}`,
  d2: `2026-01-${String((i%28)+3).padStart(2, '0')}`,
  d3: i % 3 === 0 ? "" : `2026-01-${String((i%28)+4).padStart(2, '0')}`,
  d4: i % 4 === 0 ? "" : `2026-01-${String((i%28)+5).padStart(2, '0')}`,
  eng: ['محمد البلوي', 'محمد الصوافطة', 'عاطف ابو مقرب'][i % 3],
  notesPurch: i % 2 === 0 ? "DONE" : "",
  notesDept: "",
  notesHassan: "تمت الموافقة من الإدارة",
  status: ['مكتملة', 'قيد المراجعة', 'بانتظار الموافقة', 'ملغية', 'مرفوض', 'سبب متعلق من قسم اخر'][i % 6]
}));

// Seeded activities timeline linked to real items
let activities = [
  { time: "الآن", icon: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="16"></line><line x1="8" y1="12" x2="16" y2="12"></line></svg>`, type: "add", text: "تمت إضافة وتدقيق طلب الشراء رقم 10 لمعدات الحماية الشخصية للمصنع", user: "م. أحمد الشمري" },
  { time: "قبل ساعتين", icon: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><polyline points="20 6 9 17 4 12"></polyline></svg>`, type: "approve", text: "تم اعتماد الموافقة الفنية النهائية للبوابة الرئيسية للطلب رقم 3", user: "مشتريات المركز" },
  { time: "أمس", icon: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="17 8 12 3 7 8"></polyline><line x1="12" y1="3" x2="12" y2="15"></line></svg>`, type: "upload", text: "تم سحب وجدولة البيانات الجديدة ومطابقتها فنيًا بالكامل", user: "م. حسن" },
  { time: "منذ يومين", icon: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"></circle><line x1="15" y1="9" x2="9" y2="15"></line><line x1="9" y1="9" x2="15" y2="15"></line></svg>`, type: "reject", text: "تم تعليق طلب مضخة شبكة الحريق رقم 8 لحين استكمال صب القاعدة الخرسانية للغرفة", user: "م. خالد الحربي" },
  { time: "منذ 3 أيام", icon: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"></path><path d="M18.5 2.5a2.121 2.121 0 1 1 3 3L12 15l-4 1 1-4z"></path></svg>`, type: "edit", text: "تم تحديث مواصفات ونوع شدة الإضاءة لمكاتب المحاسبين بالطلب رقم 2", user: "م. أحمد الشمري" }
];

// App variables
let editId = null;
let currentPage = 1;
const PAGE_SIZE = 10;
let charts = {};
let rawExcelRows = [];
let excelHeaders = [];
let colFilters = {};
let sortKey = '';
let sortDir = 1; // 1=asc, -1=desc

function save() {
  console.log("In-memory records updated successfully.");
}

// ══════════════════════════════════════════════
//  SYSTEM NOTIFICATIONS (TOASTS)
// ══════════════════════════════════════════════
function notify(msg, type = 'success') {
  const el = document.getElementById('notif-toast');
  el.innerHTML = `
    <span style="display:flex; align-items:center; justify-content:center;">
      ${type === 'success' ? `
        <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="20 6 9 17 4 12"></polyline>
        </svg>
      `: `
        <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
          <circle cx="12" cy="12" r="10"></circle>
          <line x1="12" y1="8" x2="12" y2="12"></line>
          <line x1="12" y1="16" x2="12.01" y2="16"></line>
        </svg>
      `}
    </span> ${msg}`;
  el.className = 'sys-toast show ' + type;
  setTimeout(() => {
    el.className = 'sys-toast';
  }, 3000);
}

// ══════════════════════════════════════════════
//  SIDEBAR TAB NAVIGATION & MOBILE DRAWER
// ══════════════════════════════════════════════
function switchTab(name, el) {
  document.querySelectorAll('.nav-item').forEach(t => t.classList.remove('active'));
  el.classList.add('active');

  const titles = {
    'list': 'نظرة عامة على طلبات الشراء المفتوحة والمكتملة',
    'upload': 'استيراد طلبات شراء جديدة من ملف Excel خارجي',
    'stats': 'الإحصائيات والتحليلات البيانية لعمليات المشتريات والتوريد',
    'calendar': 'جدول المتابعة الزمني لطلبات الشراء'
  };
  document.getElementById('page-display-title').textContent = titles[name] || 'لوحة تحكم طلبات الشراء';

  document.querySelectorAll('.tab-content-panel').forEach(panel => {
    panel.style.display = 'none';
  });

  if (name === 'list') {
    document.getElementById('tab-list').style.display = 'block';
    renderTable();
  } else if (name === 'upload') {
    document.getElementById('tab-upload').style.display = 'block';
    // Update current records count in the import banner
    const countEl = document.getElementById('current-records-count');
    if (countEl) countEl.textContent = records.length;

  } else if (name === 'stats') {
    document.getElementById('tab-stats').style.display = 'block';
    renderMetrics();
    setTimeout(renderCharts, 100);
  } else if (name === 'calendar') {
    document.getElementById('tab-calendar').style.display = 'flex';
    setTimeout(() => {
      if (appCalendar) appCalendar.render();
    }, 150);
  }

  // On mobile: auto-close the sidebar after navigation
  if (window.innerWidth <= 1200) {
    document.getElementById('app-sidebar').classList.add('sidebar-hidden');
    document.querySelector('.main-workspace').classList.add('sidebar-hidden');
  }

}

function toggleMobileSidebar() {
  const sidebar = document.getElementById('app-sidebar');
  const workspace = document.querySelector('.main-workspace');
  const isHidden = sidebar.classList.toggle('sidebar-hidden');
  if (isHidden) {
    workspace.classList.add('sidebar-hidden');
  } else {
    workspace.classList.remove('sidebar-hidden');
  }
}

// ══════════════════════════════════════════════
//  ACTIVITIES DRAWER TOGGLE
// ══════════════════════════════════════════════
function toggleActivitiesDrawer() {
  const drawer = document.getElementById('activities-drawer');
  const overlay = document.getElementById('drawer-overlay');
  const isOpen = drawer.classList.contains('open');
  if (isOpen) {
    drawer.classList.remove('open');
    overlay.classList.remove('open');
    document.body.style.overflow = '';
  } else {
    renderTimeline(); // ensure latest data
    drawer.classList.add('open');
    overlay.classList.add('open');
    document.body.style.overflow = 'hidden';
  }
}

function openActivitiesDrawer() {
  const drawer = document.getElementById('activities-drawer');
  const overlay = document.getElementById('drawer-overlay');
  if (!drawer.classList.contains('open')) {
    renderTimeline();
    drawer.classList.add('open');
    overlay.classList.add('open');
    document.body.style.overflow = 'hidden';
  }
}


// ══════════════════════════════════════════════
//  BUILD TIMELINE (RECENT ACTIVITIES)
// ══════════════════════════════════════════════
function renderTimeline() {
  const container = document.getElementById('activities-timeline');
  if (!container) return;

  if (!activities.length) {
    container.innerHTML = `<div style="text-align:center; padding: 2rem; color: var(--text-muted);">لا توجد نشاطات مسجلة بعد.</div>`;
    return;
  }

  container.innerHTML = activities.map(act => `
    <div class="timeline-item">
      <div class="timeline-marker ${act.type}">${act.icon}</div>
      <div class="timeline-content">
        <div class="timeline-time">${act.time}</div>
        <div class="timeline-text">${act.text}</div>
        <div class="timeline-user"><svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px; color:var(--text-muted);"><path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"></path><circle cx="12" cy="7" r="4"></circle></svg><span>${act.user}</span></div>
      </div>
    </div>
  `).join('');
}

function pushActivity(type, text, user) {
  const customIcons = {
    add: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="16"></line><line x1="8" y1="12" x2="16" y2="12"></line></svg>`,
    approve: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><polyline points="20 6 9 17 4 12"></polyline></svg>`,
    reject: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"></circle><line x1="15" y1="9" x2="9" y2="15"></line><line x1="9" y1="9" x2="15" y2="15"></line></svg>`,
    upload: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="17 8 12 3 7 8"></polyline><line x1="12" y1="3" x2="12" y2="15"></line></svg>`,
    edit: `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"></path><path d="M18.5 2.5a2.121 2.121 0 1 1 3 3L12 15l-4 1 1-4z"></path></svg>`
  };

  activities.unshift({
    time: "الآن",
    icon: customIcons[type] || customIcons.add,
    type: type,
    text: text,
    user: user || "م. حسن"
  });
  if (activities.length > 8) activities.pop();
  renderTimeline();
}

// ══════════════════════════════════════════════
//  BUILD HEADER & FILTERS ROW
// ══════════════════════════════════════════════
function buildHeaderAndFilters() {
  const hrow = document.getElementById('header-row');
  const frow = document.getElementById('filter-row');
  if (!hrow || !frow) return;
  hrow.innerHTML = '';
  frow.innerHTML = '';

  const thIdx = document.createElement('th'); thIdx.textContent = '#'; thIdx.style.width = "40px"; hrow.appendChild(thIdx);
  const tdIdx = document.createElement('th'); frow.appendChild(tdIdx);

  COLS.forEach(col => {
    const th = document.createElement('th');
    th.dataset.key = col.key;
    if (col.sortable) {
      th.classList.add('sortable-th');
      th.innerHTML = `${col.label} <span class="sort-indicator">⇅</span>`;
      th.onclick = () => doSort(col.key, th);
    } else {
      th.textContent = col.label;
    }
    hrow.appendChild(th);

    const td = document.createElement('th');
    td.style.padding = '6px 4px';

    if (col.type === 'select' || col.type === 'status') {
      const sel = document.createElement('select');
      sel.className = 'tbl-filter-select';
      sel.id = 'cf-' + col.key;
      sel.innerHTML = '<option value="">الكل</option>';
      if (col.type === 'status') {
        const statuses = [...new Set(records.map(r => r.status).filter(Boolean))];
        statuses.forEach(s => {
          sel.innerHTML += `<option value="${s}">${s}</option>`;
        });
      }
      sel.onchange = () => {
        colFilters[col.key] = sel.value;
        currentPage = 1;
        renderTable();
      };
      td.appendChild(sel);
    } else if (col.type === 'date') {
      const wrap = document.createElement('div');
      wrap.className = 'date-filter-box';
      wrap.id = 'df-wrap-' + col.key;

      const btn = document.createElement('button');
      btn.className = 'date-trigger';
      btn.id = 'df-btn-' + col.key;
      btn.innerHTML = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> الكل ▾';
      btn.onclick = (e) => {
        e.stopPropagation();
        toggleDateDropdown(col.key);
      };

      const menu = document.createElement('div');
      menu.className = 'date-menu';
      menu.id = 'df-menu-' + col.key;
      menu.onclick = (e) => e.stopPropagation();

      const options = [
        { value: 'all', label: 'الكل (بدون فلتر)' },
        { value: 'today', label: 'اليوم' },
        { value: 'yesterday', label: 'الأمس' },
        { value: 'last7', label: 'آخر 7 أيام' },
        { value: 'thisMonth', label: 'هذا الشهر' },
        { value: 'custom', label: 'نطاق مخصص...' }
      ];

      options.forEach(opt => {
        const item = document.createElement('div');
        item.className = 'date-option' + (opt.value === 'all' ? ' active' : '');
        item.textContent = opt.label;
        item.dataset.value = opt.value;
        item.onclick = () => selectDateOption(col.key, opt.value, item);
        menu.appendChild(item);
      });

      const customBox = document.createElement('div');
      customBox.className = 'date-custom-panel';
      customBox.id = 'df-custom-' + col.key;
      customBox.style.display = 'none';

      const lblFrom = document.createElement('label'); lblFrom.textContent = 'من:';
      const inpFrom = document.createElement('input'); inpFrom.type = 'date';
      inpFrom.id = 'cf-' + col.key + '-from';
      inpFrom.onchange = () => {
        colFilters[col.key + '_from'] = inpFrom.value;
        colFilters[col.key + '_type'] = 'custom';
        btn.classList.add('filtered');
        btn.innerHTML = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> مخصص ▾';
        currentPage = 1;
        renderTable();
      };

      const lblTo = document.createElement('label'); lblTo.textContent = 'إلى:';
      const inpTo = document.createElement('input'); inpTo.type = 'date';
      inpTo.id = 'cf-' + col.key + '-to';
      inpTo.onchange = () => {
        colFilters[col.key + '_to'] = inpTo.value;
        colFilters[col.key + '_type'] = 'custom';
        btn.classList.add('filtered');
        btn.innerHTML = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> مخصص ▾';
        currentPage = 1;
        renderTable();
      };

      customBox.appendChild(lblFrom); customBox.appendChild(inpFrom);
      customBox.appendChild(lblTo); customBox.appendChild(inpTo);
      menu.appendChild(customBox);

      wrap.appendChild(btn);
      wrap.appendChild(menu);
      td.appendChild(wrap);
    } else {
      const inp = document.createElement('input');
      inp.type = 'text'; inp.className = 'tbl-filter-input'; inp.id = 'cf-' + col.key;
      inp.placeholder = 'تصفية...';
      inp.oninput = () => {
        colFilters[col.key] = inp.value;
        currentPage = 1;
        renderTable();
      };
      td.appendChild(inp);
    }
    frow.appendChild(td);
  });

  const thAct = document.createElement('th'); thAct.textContent = 'إجراءات'; thAct.style.width = "90px"; hrow.appendChild(thAct);
  const tdAct = document.createElement('th'); frow.appendChild(tdAct);
}

// ══════════════════════════════════════════════
//  DATE DROPDOWN LOGIC
// ══════════════════════════════════════════════
function toggleDateDropdown(key) {
  const currentMenu = document.getElementById('df-menu-' + key);
  const isOpen = currentMenu.classList.contains('show');
  document.querySelectorAll('.date-menu').forEach(m => m.classList.remove('show'));
  if (!isOpen) {
    currentMenu.classList.add('show');
  }
}

document.addEventListener('click', () => {
  document.querySelectorAll('.date-menu').forEach(m => m.classList.remove('show'));
});

function selectDateOption(key, type, itemEl) {
  const btn = document.getElementById('df-btn-' + key);
  const customBox = document.getElementById('df-custom-' + key);
  itemEl.parentNode.querySelectorAll('.date-option').forEach(i => i.classList.remove('active'));
  itemEl.classList.add('active');

  if (type === 'custom') {
    customBox.style.display = 'flex';
    return;
  } else {
    customBox.style.display = 'none';
    const fInp = document.getElementById('cf-' + key + '-from');
    const tInp = document.getElementById('cf-' + key + '-to');
    if (fInp) fInp.value = '';
    if (tInp) tInp.value = '';
    delete colFilters[key + '_from'];
    delete colFilters[key + '_to'];
  }

  colFilters[key + '_type'] = type;

  if (type === 'all') {
    btn.classList.remove('filtered');
    btn.innerHTML = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> الكل ▾';
  } else {
    btn.classList.add('filtered');
    btn.innerHTML = `<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> ${itemEl.textContent} ▾`;
  }

  document.getElementById('df-menu-' + key).classList.remove('show');
  currentPage = 1;
  renderTable();
}

// ══════════════════════════════════════════════
//  SORT LOGIC
// ══════════════════════════════════════════════
function doSort(key, thEl) {
  if (sortKey === key) sortDir *= -1;
  else { sortKey = key; sortDir = 1; }
  document.querySelectorAll('th.sortable-th .sort-indicator').forEach(ic => ic.textContent = '⇅');
  document.querySelectorAll('th.sortable-th').forEach(t => { t.classList.remove('sort-asc', 'sort-desc'); });
  thEl.classList.add(sortDir === 1 ? 'sort-asc' : 'sort-desc');
  thEl.querySelector('.sort-indicator').textContent = sortDir === 1 ? '↑' : '↓';
  currentPage = 1;
  renderTable();
}

// ══════════════════════════════════════════════
//  FILTERING ENGINE
// ══════════════════════════════════════════════
function filtered() {
  const gq = (document.getElementById('global-search').value || '').toLowerCase();
  const now = new Date();
  const todayStr = now.toISOString().slice(0, 10);
  const yesterday = new Date(); yesterday.setDate(now.getDate() - 1);
  const yesterdayStr = yesterday.toISOString().slice(0, 10);
  const last7Days = new Date(); last7Days.setDate(now.getDate() - 7);
  const last7DaysStr = last7Days.toISOString().slice(0, 10);
  const currentMonthStr = todayStr.slice(0, 7);

  return records.filter(r => {
    if (gq) {
      const allText = COLS.map(c => r[c.key] || '').join(' ').toLowerCase();
      if (!allText.includes(gq)) return false;
    }
    for (const col of COLS) {
      const k = col.key;
      if (col.type === 'date') {
        const filterType = colFilters[k + '_type'] || 'all';
        const val = r[k] || '';

        if (filterType === 'all') {
          // pass
        } else if (filterType === 'today') {
          if (val !== todayStr) return false;
        } else if (filterType === 'yesterday') {
          if (val !== yesterdayStr) return false;
        } else if (filterType === 'last7') {
          if (!val || val < last7DaysStr || val > todayStr) return false;
        } else if (filterType === 'thisMonth') {
          if (!val || val.slice(0, 7) !== currentMonthStr) return false;
        } else if (filterType === 'custom') {
          const from = colFilters[k + '_from'], to = colFilters[k + '_to'];
          if (from && val && val < from) return false;
          if (to && val && val > to) return false;
          if (from && !val) return false;
        }
      } else {
        const fv = (colFilters[k] || '').toLowerCase();
        if (fv && !(r[k] || '').toString().toLowerCase().includes(fv)) return false;
      }
    }
    return true;
  });
}

// ══════════════════════════════════════════════
//  RENDER TABLE BODY
// ══════════════════════════════════════════════
function renderTable() {
  renderMetrics();
  let data = filtered();

  if (sortKey) {
    data = [...data].sort((a, b) => {
      const av = a[sortKey] || '', bv = b[sortKey] || '';
      return av < bv ? -sortDir : av > bv ? sortDir : 0;
    });
  }

  const totalPages = Math.max(1, Math.ceil(data.length / PAGE_SIZE));
  if (currentPage > totalPages) currentPage = 1;
  const paged = data.slice((currentPage - 1) * PAGE_SIZE, currentPage * PAGE_SIZE);
  const tbody = document.getElementById('tbl-body');

  if (!paged.length) {
    const colCount = COLS.length + 2;
    tbody.innerHTML = `<tr><td colspan="${colCount}"><div style="text-align:center; padding:3rem; color:var(--text-muted);"><div style="font-size:32px; margin-bottom:8px">🔍</div>لا توجد نتائج بحث تطابق الفلاتر المحددة</div></td></tr>`;
    document.getElementById('pagination').innerHTML = '';
    return;
  }

  const esc = s => String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const offset = (currentPage - 1) * PAGE_SIZE;

  tbody.innerHTML = paged.map((r, i) => {
    const cells = COLS.map(col => {
      const val = r[col.key] || '';
      if (col.type === 'status') return `<td>${statusBadge(val)}</td>`;
      if (col.truncate) {
        return `<td><div class="cell-trunc" title="انقر مزدوجاً للعرض الفني الكامل" ondblclick="showDetail('${esc(col.label)}','${esc(val).replace(/'/g, "&#39;")}')">${esc(val) || '—'}</div></td>`;
      }
      return `<td>${esc(val) || '—'}</td>`;
    }).join('');

    return `<tr>
      <td style="color:var(--text-muted); font-size:11px; font-weight:700">${offset + i + 1}</td>
      ${cells}
      <td style="display:flex; gap:4px; align-items:center; justify-content:center">
        <button class="btn btn-circle btn-edit-sm" onclick="openModal(${r.id})" title="تعديل">✏️</button>
        <button class="btn btn-circle btn-danger-sm" onclick="deleteRecord(${r.id})" title="حذف">🗑️</button>
      </td>
    </tr>`;
  }).join('');

  renderPagination(totalPages, data.length);
  updateSelectFilters();
}

// ══════════════════════════════════════════════
//  DYNAMIC SELECT FILTERS SYNC
// ══════════════════════════════════════════════
function updateSelectFilters() {
  COLS.filter(c => c.type === 'select' || c.type === 'status').forEach(col => {
    const sel = document.getElementById('cf-' + col.key);
    if (!sel) return;
    const cur = sel.value;
    const vals = [...new Set(records.map(r => r[col.key]).filter(v => v && String(v).trim()))].sort();
    sel.innerHTML = '<option value="">الكل</option>' + vals.map(v => `<option value="${v}">${v}</option>`).join('');
    if (cur) sel.value = cur;
  });
}

// ══════════════════════════════════════════════
//  CLEAR ALL FILTERS BUTTON
// ══════════════════════════════════════════════
function clearAllFilters() {
  colFilters = {};
  const gs = document.getElementById('global-search');
  if (gs) gs.value = '';

  COLS.forEach(col => {
    if (col.type === 'date') {
      const btn = document.getElementById('df-btn-' + col.key);
      const customBox = document.getElementById('df-custom-' + col.key);
      const menu = document.getElementById('df-menu-' + col.key);

      if (btn) { btn.classList.remove('filtered'); btn.innerHTML = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" style="display:inline-block; vertical-align:middle; margin-left:4px;"><rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect><line x1="16" y1="2" x2="16" y2="6"></line><line x1="8" y1="2" x2="8" y2="6"></line><line x1="3" y1="10" x2="21" y2="10"></line></svg> الكل ▾'; }
      if (customBox) customBox.style.display = 'none';
      if (menu) {
        menu.querySelectorAll('.date-option').forEach(i => i.classList.remove('active'));
        const allItem = menu.querySelector('[data-value="all"]');
        if (allItem) allItem.classList.add('active');
      }
      const f = document.getElementById('cf-' + col.key + '-from');
      const t = document.getElementById('cf-' + col.key + '-to');
      if (f) f.value = ''; if (t) t.value = '';
    } else {
      const el = document.getElementById('cf-' + col.key);
      if (el) el.value = '';
    }
  });
  currentPage = 1;
  renderTable();
  notify('تمت إعادة تهيئة ومسح جميع فلاتر البحث والجدول');
}

// ══════════════════════════════════════════════
//  PAGINATION BUILDER
// ══════════════════════════════════════════════
function renderPagination(totalPages, total) {
  const pg = document.getElementById('pagination');
  if (!pg) return;
  if (totalPages <= 1) {
    pg.innerHTML = `<span style="font-weight:600">${total} طلبات شراء مسجلة</span>`;
    return;
  }
  let html = `<span style="margin-left:auto; font-weight:600;">إجمالي الطلبات المصفاة: ${total}</span>`;
  html += `<button class="pg-btn-nav" onclick="goPage(${currentPage - 1})" ${currentPage === 1 ? 'disabled' : ''}>‹ السابق</button>`;

  const start = Math.max(1, currentPage - 2);
  const end = Math.min(totalPages, currentPage + 2);

  if (start > 1) {
    html += `<button class="pg-btn-nav" onclick="goPage(1)">1</button>`;
    if (start > 2) html += `<span style="padding: 0 4px">…</span>`;
  }

  for (let i = start; i <= end; i++) {
    html += `<button class="pg-btn-nav ${i === currentPage ? 'active' : ''}" onclick="goPage(${i})">${i}</button>`;
  }

  if (end < totalPages) {
    if (end < totalPages - 1) html += `<span style="padding: 0 4px">…</span>`;
    html += `<button class="pg-btn-nav" onclick="goPage(${totalPages})">${totalPages}</button>`;
  }

  html += `<button class="pg-btn-nav" onclick="goPage(${currentPage + 1})" ${currentPage === totalPages ? 'disabled' : ''}>التالي ›</button>`;
  pg.innerHTML = html;
}

function goPage(p) {
  const tot = Math.ceil(filtered().length / PAGE_SIZE) || 1;
  currentPage = Math.max(1, Math.min(p, tot));
  renderTable();
}

function statusBadge(s) {
  const cleanS = String(s || '').trim();
  let badgeClass = 'pending';
  if (cleanS === 'موافق عليه' || cleanS === 'مكتملة') badgeClass = 'approved';
  else if (cleanS === 'قيد المراجعة') badgeClass = 'review';
  else if (cleanS === 'بانتظار الموافقة') badgeClass = 'pending';
  else if (cleanS === 'مرفوض' || cleanS === 'ملغية') badgeClass = 'rejected';
  else if (cleanS === 'سبب متعلق من قسم اخر') badgeClass = 'other';
  return `<span class="status-badge ${badgeClass}">${cleanS || '—'}</span>`;
}

// ══════════════════════════════════════════════
//  DETAIL DESCRIPTION DIALOG (DOUBLE CLICK)
// ══════════════════════════════════════════════
function showDetail(colLabel, val) {
  document.getElementById('detail-col-name').textContent = colLabel;
  document.getElementById('detail-content').textContent = val || '(لا يوجد محتوى نصي)';
  document.getElementById('detail-bg').classList.add('open');
}
function closeDetail() {
  document.getElementById('detail-bg').classList.remove('open');
}

// ══════════════════════════════════════════════
//  METRICS CALCULATION & RENDERING
// ══════════════════════════════════════════════
function renderMetrics() {
  const data = records.filter(r => r.po || r.grace);
  const total = data.length;

  const completed = data.filter(r => {
    const s = (r.status || '').trim();
    return s === 'مكتملة' || s === 'موافق عليه';
  }).length;

  const incomplete = data.filter(r => {
    const s = (r.status || '').trim();
    return s === 'غير مكتملة' || s === 'قيد المراجعة' || s === 'بانتظار الموافقة';
  }).length;

  const cancelled = data.filter(r => {
    const s = (r.status || '').trim();
    return s === 'ملغية' || s === 'مرفوض';
  }).length;

  const otherDept = data.filter(r => {
    const s = (r.status || '').trim();
    return s === 'سبب متعلق من قسم اخر';
  }).length;

  // 5 metrics cards only (removed avgDays indigo card)

  const html = `
    <div class="metric-card purple">
      <div class="metric-card-top">
        <div class="metric-icon-holder">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"></path>
          </svg>
        </div>
        <div class="metric-trend">إجمالي</div>
      </div>
      <div class="metric-card-bottom">
        <div class="metric-value">${total}</div>
        <div class="metric-label">إجمالي المعاملات والطلبات</div>
      </div>
    </div>
    
    <div class="metric-card blue">
      <div class="metric-card-top">
        <div class="metric-icon-holder">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path>
            <polyline points="22 4 12 14.01 9 11.01"></polyline>
          </svg>
        </div>
        <div class="metric-trend">منتهية</div>
      </div>
      <div class="metric-card-bottom">
        <div class="metric-value">${completed}</div>
        <div class="metric-label">طلبات معتمدة ومكتملة</div>
      </div>
    </div>
    
    <div class="metric-card orange">
      <div class="metric-card-top">
        <div class="metric-icon-holder">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <circle cx="12" cy="12" r="10"></circle>
            <polyline points="12 6 12 12 16 14"></polyline>
          </svg>
        </div>
        <div class="metric-trend">مفتوحة</div>
      </div>
      <div class="metric-card-bottom">
        <div class="metric-value">${incomplete}</div>
        <div class="metric-label">طلبات قيد الإجراء والمراجعة</div>
      </div>
    </div>
    
    <div class="metric-card red">
      <div class="metric-card-top">
        <div class="metric-icon-holder">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <circle cx="12" cy="12" r="10"></circle>
            <line x1="15" y1="9" x2="9" y2="15"></line>
            <line x1="9" y1="9" x2="15" y2="15"></line>
          </svg>
        </div>
        <div class="metric-trend">ملغاة</div>
      </div>
      <div class="metric-card-bottom">
        <div class="metric-value">${cancelled}</div>
        <div class="metric-label">طلبات مرفوضة أو ملغية</div>
      </div>
    </div>
    
    <div class="metric-card teal">
      <div class="metric-card-top">
        <div class="metric-icon-holder">
          <svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <rect x="4" y="2" width="16" height="20" rx="2" ry="2"></rect>
            <line x1="9" y1="22" x2="9" y2="16"></line>
            <line x1="15" y1="22" x2="15" y2="16"></line>
            <line x1="9" y1="16" x2="15" y2="16"></line>
          </svg>
        </div>
        <div class="metric-trend">خارجية</div>
      </div>
      <div class="metric-card-bottom">
        <div class="metric-value">${otherDept}</div>
        <div class="metric-label">موقوفة متعلقة بأقسام أخرى</div>
      </div>
    </div>
  `;

  document.getElementById('metrics-container').innerHTML = html;
}

// ══════════════════════════════════════════════
//  MODAL SAVE/EDIT CONTROLS
// ══════════════════════════════════════════════
function openModal(id = null) {
  editId = id;
  document.getElementById('modal-title-txt').textContent = id ? '✏️ تعديل وتدقيق طلب الشراء' : '＋ إضافة طلب شراء فني جديد';
  const SK = ['po', 'grace', 'date', 'site', 'eng', 'status', 'd1', 'd2', 'd3', 'd4', 'desc'];
  if (id) {
    const r = records.find(x => x.id === id);
    if (r) {
      SK.forEach(k => {
        const el = document.getElementById('f-' + k);
        if (el) el.value = r[k] || '';
      });
      document.getElementById('f-np').value = r.notesPurch || '';
      document.getElementById('f-nd').value = r.notesDept || '';
      document.getElementById('f-nh').value = r.notesHassan || '';
    }
  } else {
    SK.forEach(k => {
      const el = document.getElementById('f-' + k);
      if (el) el.value = '';
    });
    document.getElementById('f-status').value = 'قيد المراجعة';
    ['f-np', 'f-nd', 'f-nh'].forEach(id => {
      document.getElementById(id).value = '';
    });
  }
  document.getElementById('modal-bg').classList.add('open');
}

function closeModal() {
  document.getElementById('modal-bg').classList.remove('open');
  editId = null;
}

function saveRecord() {
  const po = document.getElementById('f-po').value.trim();
  if (!po) {
    notify('رقم طلب الشراء الأساسي مطلوب إدخاله لحفظ السجل فنيًا', 'error');
    return;
  }
  const r = {
    po,
    grace: normalizeText(document.getElementById('f-grace').value),
    date: document.getElementById('f-date').value,
    desc: normalizeText(document.getElementById('f-desc').value),
    site: normalizeText(document.getElementById('f-site').value),
    eng: normalizeText(document.getElementById('f-eng').value),
    status: document.getElementById('f-status').value,
    d1: document.getElementById('f-d1').value,
    d2: document.getElementById('f-d2').value,
    d3: document.getElementById('f-d3').value,
    d4: document.getElementById('f-d4').value,
    notesPurch: document.getElementById('f-np').value.trim(),
    notesDept: document.getElementById('f-nd').value.trim(),
    notesHassan: document.getElementById('f-nh').value.trim(),
  };

  if (editId) {
    const idx = records.findIndex(x => x.id === editId);
    if (idx !== -1) {
      records[idx] = { ...records[idx], ...r };
    }
    pushActivity('edit', `تم تعديل وتدقيق طلب الشراء رقم ${po}`, r.eng || "م. حسن");
    notify('تم تحديث وحفظ بيانات طلب الشراء بالذاكرة بنجاح');
  } else {
    r.id = Date.now();
    records.unshift(r);
    pushActivity('add', `تم تسجيل وإضافة طلب شراء فني جديد برقم ${po}`, r.eng || "م. حسن");
    notify('تم إضافة وتسجيل طلب الشراء الفني بنجاح بالذاكرة المؤقتة');
  }

  save();
  closeModal();
  renderTable();
  updateSelectFilters();
}

function deleteRecord(id) {
  const record = records.find(x => x.id === id);
  if (!record) return;
  if (!confirm(`هل أنت متأكد تمامًا من حذف الطلب رقم ${record.po} نهائيًا من الذاكرة؟`)) return;

  records = records.filter(x => x.id !== id);
  pushActivity('reject', `تم حذف وإزالة طلب الشراء رقم ${record.po} من النظام`, "م. حسن");

  save();
  renderTable();
  updateSelectFilters();
  notify('تم إزالة وحذف السجل بالكامل من الذاكرة الحالية');
}

// ══════════════════════════════════════════════
//  EXCEL IMPORT OPERATIONS
// ══════════════════════════════════════════════
function onDragOver(e) {
  e.preventDefault();
  document.getElementById('drop-zone').classList.add('dragover');
}
function onDragLeave() {
  document.getElementById('drop-zone').classList.remove('dragover');
}
function onDrop(e) {
  e.preventDefault();
  onDragLeave();
  const f = e.dataTransfer.files[0];
  if (f) handleFile(f);
}

function handleFile(file) {
  if (!file) return;
  const ext = file.name.split('.').pop().toLowerCase();
  const reader = new FileReader();
  reader.onload = e => {
    try {
      let wb;
      if (ext === 'csv') {
        wb = XLSX.read(e.target.result, { type: 'binary' });
      } else {
        wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
      }
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      if (!json.length) {
        notify('ملف الاكسل فارغ ولا يحتوي على صفوف بيانات مقروءة', 'error');
        return;
      }
      excelHeaders = json[0].map(String).map(s => s.trim());
      rawExcelRows = json.slice(1);
      showColMapping();
    } catch (err) {
      notify('فشل قراءة الملف: ' + err.message, 'error');
    }
  };
  if (ext === 'csv') reader.readAsBinaryString(file);
  else reader.readAsArrayBuffer(file);
}

function showColMapping() {
  document.getElementById('detected-cols').textContent = excelHeaders.join(' | ');
  document.getElementById('col-mapping-section').style.display = 'block';

  const patterns = {
    po: ['رقم طلب الشراء', 'رقم طلب', 'po', 'purchase order', 'po number', 'po #', 'po_#'],
    grace: ['رقم الطلب على grace', 'رقم الطلب على ال grace', 'grace', 'رقم الطلب على', 'رقم الطلب', 'grace number', 'grace req'],
    date: ['تاريخ الطلب', 'date', 'التاريخ', 'order date'],
    desc: ['البيان', 'بيان', 'description', 'وصف', 'البيان والوصف'],
    site: ['الموقع', 'موقع', 'site', 'location', 'الموقع الجغرافي'],
    d1: ['تاريخ استلام م. حسن', 'استلام م. حسن', 'استلام حسن', 'd1', 'hassan recv'],
    d2: ['تاريخ موافقة م.حسن', 'تاريخ موافقة م. حسن', 'موافقة م.حسن', 'موافقة حسن', 'd2', 'hassan appr'],
    d3: ['تاريخ استلام المشتريات', 'استلام المشتريات', 'd3', 'purch recv'],
    d4: ['تاريخ موافقة المشتريات', 'موافقة المشتريات', 'd4', 'purch appr'],
    eng: ['المهندس المسؤول', 'مهندس مسؤول', 'مهندس', 'engineer', 'المهندس'],
    notesPurch: ['ملاحظات المشتريات', 'ملاحظات مشتريات', 'notes purch', 'purch notes'],
    notesDept: ['الملاحظات المتعلقة بالقسم', 'ملاحظات القسم', 'ملاحظات متعلقة بالقسم', 'notes dept', 'dept notes'],
    notesHassan: ['ملاحظات م.حسن', 'ملاحظات م. حسن', 'ملاحظات حسن', 'notes hassan', 'hassan notes'],
    status: ['حالة الطلب', 'حالة', 'status', 'الحالة'],
  };

  const autoMatch = key => {
    const pats = patterns[key] || [];
    return excelHeaders.find(h => pats.some(p => h.toLowerCase() === p.toLowerCase() || h.toLowerCase().includes(p.toLowerCase()))) || '';
  };

  const rows = COLS.map(col => {
    const matched = autoMatch(col.key);
    const opts = ['<option value="">-- تجاهل الحقل --</option>',
      ...excelHeaders.map(h => `<option value="${h}"${h === matched ? ' selected' : ''}>${h}</option>`)
    ].join('');
    return `<tr>
      <td style="color:var(--primary); font-weight:700">${col.label}</td>
      <td><select class="tbl-filter-select" style="width:100%" id="map-${col.key}">${opts}</select></td>
    </tr>`;
  });

  document.getElementById('col-map-table').innerHTML = `
    <thead>
      <tr>
        <th>حقل النظام المعتمد</th>
        <th>العمود المطابق بملف Excel المرفوع</th>
      </tr>
    </thead>
    <tbody>
      ${rows.join('')}
    </tbody>
  `;
}

// ══════════════════════════════════════════════
//  EXCEL IMPORT CANCEL & APPLY
// ══════════════════════════════════════════════
function cancelUpload() {
  document.getElementById('col-mapping-section').style.display = 'none';
  rawExcelRows = []; excelHeaders = [];
  const fi = document.getElementById('file-inp');
  if (fi) fi.value = '';
  notify('تم إلغاء عملية رفع وتحديث البيانات بنجاح');
}

function applyMapping(replaceAll = false) {
  const mapping = {};
  COLS.forEach(col => {
    const sel = document.getElementById('map-' + col.key);
    if (sel && sel.value) mapping[col.key] = sel.value;
  });

  if (!mapping.po && !mapping.grace) {
    notify('يجب ربط حقل رقم طلب الشراء (PO) أو رقم الطلب على GRACE كحد أدنى للاستيراد', 'error');
    return;
  }

  const getVal = (colName, row, isDate = false) => {
    const idx = excelHeaders.indexOf(colName);
    if (idx < 0) return '';
    const v = row[idx];
    if (v === null || v === undefined || v === '') return '';
    if (isDate) {
      if (v instanceof Date) return v.toISOString().slice(0, 10);
      if (typeof v === 'number') {
        try {
          const d = XLSX.SSF.parse_date_code(v);
          if (d) return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
        } catch (e) { }
      }
    }
    return normalizeText(String(v));
  };

  // ✅ إذا اختار "استبدال" — امسح كل البيانات الحالية
  if (replaceAll) {
    records = [];
  }

  let added = 0, skipped = 0;
  rawExcelRows.forEach(row => {
    const po = getVal(mapping.po || '', row);
    const grace = getVal(mapping.grace || '', row);
    if (!po && !grace) { skipped++; return; }

    const r = { id: Date.now() + Math.random(), status: '' };
    if (mapping.po) r.po = po;
    if (mapping.grace) r.grace = grace;
    if (mapping.date) r.date = getVal(mapping.date, row, true);
    if (mapping.desc) r.desc = getVal(mapping.desc, row);
    if (mapping.site) r.site = getVal(mapping.site, row);
    if (mapping.eng) r.eng = getVal(mapping.eng, row);
    if (mapping.d1) r.d1 = getVal(mapping.d1, row, true);
    if (mapping.d2) r.d2 = getVal(mapping.d2, row, true);
    if (mapping.d3) r.d3 = getVal(mapping.d3, row, true);
    if (mapping.d4) r.d4 = getVal(mapping.d4, row, true);
    if (mapping.notesPurch) r.notesPurch = getVal(mapping.notesPurch, row);
    if (mapping.notesDept) r.notesDept = getVal(mapping.notesDept, row);
    if (mapping.notesHassan) r.notesHassan = getVal(mapping.notesHassan, row);
    if (mapping.status) {
      const sv = getVal(mapping.status, row).trim();
      if (sv) r.status = sv;
    }
    if (!r.status) r.status = 'غير محدد';
    records.push(r);
    added++;
  });

  save();
  renderTable();
  renderMetrics();
  updateSelectFilters();
  cancelUpload();
  const modeLabel = replaceAll ? 'استبدال كامل' : 'إضافة';
  pushActivity('upload', `تم ${modeLabel} — استيراد ${added} طلب شراء من ملف إكسل`, "م. حسن");
  notify(`✅ تم استيراد ${added} طلب بنجاح ${replaceAll ? '(تم مسح البيانات القديمة)' : '(مضافة للبيانات الحالية)'}${skipped ? ' — تجاهل ' + skipped + ' صف فارغ' : ''}`);
  switchTab('list', document.getElementById('nav-list'));
}

// مسح جميع البيانات من الذاكرة
function clearAllRecords() {
  if (!confirm('⚠️ هل تريد مسح جميع البيانات الحالية نهائياً من الذاكرة؟ لا يمكن التراجع عن هذا الإجراء.')) return;
  records = [];
  save();
  renderTable();
  renderMetrics();
  pushActivity('reject', 'تم مسح جميع بيانات طلبات الشراء من الذاكرة', 'م. حسن');
  notify('تم مسح جميع البيانات بنجاح');
}


// ══════════════════════════════════════════════
//  EXPORT ENGINE (EXCEL & CSV)
// ══════════════════════════════════════════════
function exportCSV() {
  const headers = COLS.map(c => c.label);
  const rows = records.map(r => COLS.map(c => r[c.key] || ''));
  const csv = '\uFEFF' + [headers, ...rows].map(row => row.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\n');
  dl('RPO_Export_' + tod() + '.csv', 'data:text/csv;charset=utf-8,' + encodeURIComponent(csv));
  pushActivity('upload', `تم تصدير ملف البيانات بصيغة CSV للمستخدم`, "م. حسن");
  notify('تم تصدير وتحميل ملف الـ CSV بنجاح');
}

function exportExcel() {
  const headers = COLS.map(c => c.label);
  const rows = records.map(r => COLS.map(c => r[c.key] || ''));
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = headers.map(() => ({ wch: 22 }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'طلبات الشراء');
  XLSX.writeFile(wb, 'RPO_Purchase_Orders_' + tod() + '.xlsx');
  pushActivity('upload', `تم تصدير ملف البيانات بالكامل بصيغة Excel الحجم الكامل`, "م. حسن");
  notify('تم إنشاء وتصدير ملف الـ Excel بنجاح للتنزيل');
}

function tod() { return new Date().toISOString().slice(0, 10); }
function dl(name, href) {
  const a = document.createElement('a');
  a.href = href;
  a.download = name;
  a.click();
}

// ══════════════════════════════════════════════
//  COMPREHENSIVE CHARTS RENDERING & STYLING
// ══════════════════════════════════════════════
function renderCharts() {
  Chart.defaults.font.family = "'IBM Plex Sans Arabic', sans-serif";
  Chart.defaults.color = '#64748b';
  Chart.defaults.font.weight = '600';

  const statuses = [...new Set(records.map(r => (r.status || '').trim()).filter(Boolean))];
  const statusColors = {
    'مكتملة': '#10b981',
    'موافق عليه': '#10b981',
    'غير مكتملة': '#f59e0b',
    'قيد المراجعة': '#6c5ce7',
    'بانتظار الموافقة': '#ff9f43',
    'ملغية': '#ef4444',
    'مرفوض': '#ef4444',
    'سبب متعلق من قسم اخر': '#748ffc',
    'غير محدد': '#94a3b8'
  };
  const colors = statuses.map(s => statusColors[s] || '#94a3b8');

  // Doughnut Label Custom Center Display Plugin
  const doughnutLabelPlugin = {
    id: 'doughnutLabel',
    beforeDraw: function (chart) {
      if (chart.config.type === 'doughnut') {
        const width = chart.width,
          height = chart.height,
          ctx = chart.ctx;
        ctx.restore();
        const fontSize = (height / 150).toFixed(2);
        ctx.font = "bold " + fontSize + "em 'IBM Plex Sans Arabic', sans-serif";
        ctx.textBaseline = "middle";
        ctx.fillStyle = "#1e293b";

        const completed = records.filter(r => {
          const s = (r.status || '').trim();
          return s === 'مكتملة' || s === 'موافق عليه';
        }).length;
        const total = records.filter(r => r.po || r.grace).length;
        const text = total ? Math.round((completed / total) * 100) + "%" : "0%";
        const textX = Math.round((width - ctx.measureText(text).width) / 2);
        const textY = height / 2 - 12;

        ctx.fillText(text, textX, textY);

        ctx.font = "bold " + (fontSize * 0.35) + "em 'IBM Plex Sans Arabic', sans-serif";
        ctx.fillStyle = "#64748b";
        const label = "نسبة الإنجاز الكلية";
        const labelX = Math.round((width - ctx.measureText(label).width) / 2);
        const labelY = height / 2 + 16;
        ctx.fillText(label, labelX, labelY);
        ctx.save();
      }
    }
  };

  // 1. Doughnut Chart (Status Distribution)
  dc('statusChart');
  charts.statusChart = new Chart(document.getElementById('statusChart'), {
    type: 'doughnut',
    data: {
      labels: statuses,
      datasets: [{
        data: statuses.map(s => records.filter(r => (r.status || '').trim() === s).length),
        backgroundColor: colors,
        borderWidth: 2,
        borderColor: '#ffffff'
      }]
    },
    plugins: [doughnutLabelPlugin],
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '72%',
      plugins: {
        legend: {
          position: 'bottom',
          labels: {
            boxWidth: 10,
            padding: 10,
            font: { size: 10 }
          }
        }
      }
    }
  });

  // 2. Bar Chart (Requests per Site)
  const sites = [...new Set(records.map(r => r.site).filter(Boolean))];
  dc('siteChart');
  charts.siteChart = new Chart(document.getElementById('siteChart'), {
    type: 'bar',
    data: {
      labels: sites,
      datasets: [{
        label: 'حجم الطلبات الفنية',
        data: sites.map(s => records.filter(r => r.site === s).length),
        backgroundColor: '#6c5ce7',
        borderRadius: 8,
        barThickness: 20
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        y: { beginAtZero: true, ticks: { stepSize: 1 }, grid: { color: '#f1f5f9' } },
        x: { grid: { display: false } }
      }
    }
  });

  // (timeChart removed — chart deleted per requirements)

  // 4. Monthly Requests Volume Trend
  const months = {};
  records.forEach(r => {
    if (r.date) {
      const m = r.date.slice(0, 7);
      months[m] = (months[m] || 0) + 1;
    }
  });
  const mKeys = Object.keys(months).sort();
  dc('monthChart');
  charts.monthChart = new Chart(document.getElementById('monthChart'), {
    type: 'line',
    data: {
      labels: mKeys,
      datasets: [{
        label: 'تدفق التوريد الشهري',
        data: mKeys.map(k => months[k]),
        borderColor: '#a855f7',
        backgroundColor: 'rgba(168,85,247,0.06)',
        fill: true,
        tension: 0.4,
        pointRadius: 4
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        y: { beginAtZero: true, ticks: { stepSize: 1 }, grid: { color: '#f1f5f9' } },
        x: { grid: { display: false } }
      }
    }
  });

  // 5. Key Insights (4 Cards Instead of Table/Chart)
  const siteCardsContainer = document.getElementById('siteCardsContainer');
  if (siteCardsContainer) {
    const totalCount = records.filter(r => r.po || r.grace).length;

    // Top Site
    const sortedSites = [...sites].sort((a, b) => records.filter(r => r.site === b).length - records.filter(r => r.site === a).length);
    const topSite = sortedSites[0] || 'لا يوجد';
    const topSiteCount = topSite !== 'لا يوجد' ? records.filter(r => r.site === topSite).length : 0;

    // Top Engineer
    const engsList = [...new Set(records.map(r => r.eng).filter(Boolean))];
    const sortedEngs = [...engsList].sort((a, b) => records.filter(r => r.eng === b).length - records.filter(r => r.eng === a).length);
    const topEng = sortedEngs[0] || 'لا يوجد';
    const topEngCount = topEng !== 'لا يوجد' ? records.filter(r => r.eng === topEng).length : 0;

    // Completion Rate
    const compCount = records.filter(r => ['مكتملة', 'موافق عليه'].includes((r.status || '').trim())).length;
    const rate = totalCount ? Math.round((compCount / totalCount) * 100) : 0;

    // Latest Activity / Cancelled
    const cancelledCount = records.filter(r => ['ملغية', 'مرفوض', 'سبب متعلق من قسم اخر'].includes((r.status || '').trim())).length;
    const failRate = totalCount ? Math.round((cancelledCount / totalCount) * 100) : 0;

    siteCardsContainer.innerHTML = `
      <div class="insight-card">
        <div class="insight-title"> الموقع الأكثر طلباً</div>
        <div class="insight-value">${topSite}</div>
        <div class="insight-desc">بإجمالي ${topSiteCount} طلب فني</div>
      </div>
      <div class="insight-card">
        <div class="insight-title"> أنشط مهندس</div>
        <div class="insight-value">${topEng}</div>
        <div class="insight-desc">يشرف على ${topEngCount} طلب</div>
      </div>
      <div class="insight-card">
        <div class="insight-title"> نسبة الإنجاز</div>
        <div class="insight-value">${rate}%</div>
        <div class="insight-desc">من إجمالي ${totalCount} طلبات معتمدة</div>
      </div>
      <div class="insight-card">
        <div class="insight-title"> نسبة التعثر/الإلغاء</div>
        <div class="insight-value">${failRate}%</div>
        <div class="insight-desc">${cancelledCount} طلبات ملغاة أو مرفوضة</div>
      </div>
    `;
  }

  // 6. Horizontal Bar (Requests per Engineer)
  const engineers = [...new Set(records.map(r => r.eng).filter(Boolean))];
  dc('engineerChart');
  charts.engineerChart = new Chart(document.getElementById('engineerChart'), {
    type: 'bar',
    data: {
      labels: engineers,
      datasets: [{
        label: 'مجموع الطلبات المكلف بها',
        data: engineers.map(e => records.filter(r => r.eng === e).length),
        backgroundColor: engineers.map((_, i) => {
          const palette = ['#6c5ce7', '#a855f7', '#3b82f6', '#06b6d4', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'];
          return palette[i % palette.length];
        }),
        borderRadius: 8,
        barThickness: 22

      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { beginAtZero: true, ticks: { stepSize: 1 }, grid: { color: '#f1f5f9' } },
        y: { grid: { display: false } }
      }
    }
  });
}


function dc(id) {
  if (charts[id]) {
    charts[id].destroy();
    delete charts[id];
  }
}

// ══════════════════════════════════════════════
//  INITIALIZATION
// ══════════════════════════════════════════════
buildHeaderAndFilters();
renderMetrics();
renderTable();
renderTimeline();

let appCalendar = null;
function initCalendar() {
  const calendarEl = document.getElementById('calendar');
  if (!calendarEl) return;
  appCalendar = new FullCalendar.Calendar(calendarEl, {
    initialView: 'dayGridMonth',
    direction: 'rtl',
    headerToolbar: {
      left: 'prev,next today',
      center: 'title',
      right: 'dayGridMonth,timeGridWeek,listWeek'
    },
    buttonText: {
      today: 'اليوم',
      month: 'شهر',
      week: 'أسبوع',
      list: 'قائمة'
    },
    locale: 'ar',
    height: '100%',
    events: function(fetchInfo, successCallback, failureCallback) {
      const events = records.map(r => {
        let color = '#3b82f6';
        if (r.status === 'مكتملة') color = '#10b981';
        if (['ملغية', 'مرفوض', 'سبب متعلق من قسم اخر'].includes(r.status)) color = '#ef4444';
        if (r.status === 'قيد المراجعة') color = '#f59e0b';
        
        // Use d1 or date as start date
        let sDate = r.d1 || r.date;
        if (!sDate) return null;
        
        return {
          title: r.desc || ('PO-' + r.po),
          start: sDate,
          color: color,
          allDay: true,
          extendedProps: { ...r }
        };
      }).filter(Boolean);
      successCallback(events);
    },
    eventClick: function(info) {
      // Show details when clicked
      const props = info.event.extendedProps;
      alert(`طلب الشراء: ${props.po}\nالموقع: ${props.site}\nالمهندس: ${props.eng}\nالحالة: ${props.status}`);
    }
  });
  appCalendar.render();
}

initCalendar();

// إخفاء السايدبار تلقائيًا على الشاشات الصغيرة (≤ 1200px)
(function initSidebar() {
  if (window.innerWidth <= 1200) {
    document.getElementById('app-sidebar').classList.add('sidebar-hidden');
    document.querySelector('.main-workspace').classList.add('sidebar-hidden');
  }
})();