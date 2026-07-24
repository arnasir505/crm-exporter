// ── State ─────────────────────────────────────────────────────────────────────
let tables = [];
let selectedCols = new Set();
let mappingRows = [];
let rules = [];
let presets = {};
let activePreset = null;
let exportBase = null;

const BUILTIN_PRESETS = {
  'Бордеро ОСАГО': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: '№ Полиса или договора перестрахования',
        transform: 'extractNumber',
      },
      { targetName: 'Серия', sourceType: 'fixed', sourceValue: 'ОСАГО 06-' },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'Наименование клиента',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала договора',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления полиса',
        sourceType: 'col',
        sourceValue: 'Дата начисления премии',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'fixed',
        sourceValue: '750000',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП 3%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'KGS' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'Наименование клиента',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро КАСКО': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Полис',
        sourceType: 'col',
        sourceValue: 'Полис КАСКО',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'КАСКО-',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления полиса',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
        transform: 'decimalComma',
      },
      {
        targetName: 'Страх,премия в валюте вкл НсП 3%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
      },
      { targetName: 'Валюта', sourceType: 'col', sourceValue: 'Валюта' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро ВЗР': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: 'Полис',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'ВЗР-',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления полиса',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП 2%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'USD' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро ОППП': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: 'Полис',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'ОППП - ',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления полиса',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП 2%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'KGS' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро ОПОГ': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: 'Полис',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'ОПОГ -',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления полиса',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП %',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'KGS' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'ФИО/Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро НСЗ БТ': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: 'Полис',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'НСЗ _ БТ - ',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП 2%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'KGS' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
  'Бордеро MEGAPAY': {
    selectedCols: null,
    exportFormat: 'xls', // старый формат для 1С
    mappingRows: [
      {
        targetName: 'Номер полиса',
        sourceType: 'col',
        sourceValue: 'Полис',
        transform: 'extractNumber',
      },
      {
        targetName: 'Серия',
        sourceType: 'fixed',
        sourceValue: 'ОСАГО 06-',
      },
      {
        targetName: 'Застрахованное лицо',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      {
        targetName: 'Дата начала',
        sourceType: 'col',
        sourceValue: 'Дата начала',
        transform: 'date',
      },
      {
        targetName: 'Дата окончания',
        sourceType: 'col',
        sourceValue: 'Дата окончания',
        transform: 'date',
      },
      {
        targetName: 'Дата оформления',
        sourceType: 'col',
        sourceValue: 'Дата оформления',
        transform: 'date',
      },
      {
        targetName: 'Страх. сумма в валюте',
        sourceType: 'col',
        sourceValue: 'Страховая сумма',
      },
      {
        targetName: 'Страх.премия в валюте вкл НсП 2%',
        sourceType: 'col',
        sourceValue: 'Страховая премия',
        transform: 'decimalComma',
      },
      { targetName: 'Валюта', sourceType: 'fixed', sourceValue: 'KGS' },
      {
        targetName: 'Страхователь',
        sourceType: 'col',
        sourceValue: 'Наименование',
      },
      { targetName: 'ЮЛ/ФЛ', sourceType: 'fixed', sourceValue: 'ФЛ' },
      { targetName: 'Слип', sourceType: 'fixed', sourceValue: '' },
    ],
    rules: [],
    builtin: true,
  },
};

// ── Boot ──────────────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', async () => {
  loadStoredPresets();

  try {
    const [tab] = await chrome.tabs.query({
      active: true,
      currentWindow: true,
    });
    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      files: ['content.js'],
    });
    const resp = await chrome.tabs.sendMessage(tab.id, { action: 'getTables' });
    tables = resp?.tables || [];
    exportBase = resp?.exportBase || null;
  } catch (e) {
    tables = [];
    exportBase = null;
  }

  document.getElementById('loading').style.display = 'none';

  if (!tables.length) {
    document.getElementById('noTables').style.display = 'block';
    return;
  }

  document.getElementById('app').style.display = 'block';
  buildTableSelect();
  populateFilterColumnSelect();
  buildPresetSelect();
  buildColGrid(0);
  renderMapping();
  bindTabs();
  bindPresetButtons();
  bindFilterControls();
  bindExport();
  bindModal();
});

// ── Storage ───────────────────────────────────────────────────────────────────
function loadStoredPresets() {
  try {
    const saved = JSON.parse(
      localStorage.getItem('crm_exporter_presets') || '{}'
    );
    presets = { ...BUILTIN_PRESETS, ...saved };
  } catch {
    presets = { ...BUILTIN_PRESETS };
  }
}
function saveStoredPresets() {
  const userOnly = {};
  for (const [k, v] of Object.entries(presets)) {
    if (!v.builtin) userOnly[k] = v;
  }
  localStorage.setItem('crm_exporter_presets', JSON.stringify(userOnly));
}

// ── Table select ──────────────────────────────────────────────────────────────
function buildTableSelect() {
  const sel = document.getElementById('tableSelect');
  sel.innerHTML = tables
    .map(
      (t, i) =>
        `<option value="${i}">${t.label} (${t.data.length} стр., ${t.headers.length} ст.)</option>`
    )
    .join('');
  sel.addEventListener('change', () => {
    buildColGrid(+sel.value);
    renderMapping();
    populateFilterColumnSelect();
  });
}

function populateFilterColumnSelect() {
  const sel = document.getElementById('filterColumnSelect');
  if (!sel) return;
  const headers = currentHeaders();
  const currentValue = sel.value;
  sel.innerHTML = headers
    .map((h, i) => `<option value="${i}">${h}</option>`)
    .join('');
  if (headers.length) {
    const fallback = currentValue && headers[+currentValue]
      ? currentValue
      : '0';
    sel.value = fallback;
  }
}

function getRowFilter() {
  const sel = document.getElementById('filterColumnSelect');
  const input = document.getElementById('filterValueInput');
  if (!sel || !input) return { active: false, columnIndex: -1, value: '' };

  const columnIndex = Number.parseInt(sel.value, 10);
  const value = String(input.value ?? '').trim();
  return {
    active: Number.isInteger(columnIndex) && value.length > 0,
    columnIndex,
    value,
  };
}

function filterRows(rows, headers) {
  const filter = getRowFilter();
  if (!filter.active || filter.columnIndex < 0) return rows;

  const needle = filter.value.toLowerCase();
  return rows.filter((row) => {
    const cellValue = String(row[filter.columnIndex] ?? '').toLowerCase();
    return cellValue.includes(needle);
  });
}

function bindFilterControls() {
  const input = document.getElementById('filterValueInput');
  const applyBtn = document.getElementById('applyFilterBtn');
  const clearBtn = document.getElementById('clearFilterBtn');
  if (!input || !applyBtn || !clearBtn) return;

  applyBtn.addEventListener('click', () => {
    const filter = getRowFilter();
    if (!filter.active) {
      setStatus('Введите значение для фильтра', 'err');
      return;
    }
    const headers = currentHeaders();
    const columnName = headers[filter.columnIndex] || 'столбец';
    setStatus(`Фильтр активен: ${columnName} содержит «${filter.value}»`, 'ok');
  });

  clearBtn.addEventListener('click', () => {
    input.value = '';
    populateFilterColumnSelect();
    setStatus('Фильтр сброшен', 'ok');
  });

  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      applyBtn.click();
    }
  });
}

// ── Preset select ─────────────────────────────────────────────────────────────
function buildPresetSelect() {
  const sel = document.getElementById('presetSelect');
  const names = ['— Без шаблона —', ...Object.keys(presets)];
  sel.innerHTML = names.map((n) => `<option>${n}</option>`).join('');
  sel.addEventListener('change', () => applyPreset(sel.value));
}

function applyPreset(name) {
  const badge = document.getElementById('presetBadge');
  const info = document.getElementById('presetInfo');

  if (name === '— Без шаблона —') {
    activePreset = null;
    badge.style.display = 'none';
    info.classList.remove('visible');
    document.getElementById('exportBtn').innerHTML =
      `<img src="icons/download.svg" alt="download icon" class="icon dark" />
          Скачать XLSX`;
    return;
  }

  const p = presets[name];
  if (!p) return;

  activePreset = name;
  mappingRows = p.mappingRows.map((r) => ({ ...r }));
  rules = (p.rules || []).map((r) => ({
    ...r,
    id: Date.now() + Math.random(),
  }));

  // Update export button label based on format
  const fmt = p.exportFormat || 'xlsx';
  document.getElementById('exportBtn').innerHTML =
    `<img src="icons/download.svg" alt="download icon" class="icon dark" />
          Скачать ${fmt.toUpperCase()}`;

  badge.style.display = 'inline';
  const colCount = mappingRows.filter((r) => r.sourceType === 'col').length;
  const fixCount = mappingRows.filter((r) => r.sourceType === 'fixed').length;
  info.innerHTML =
    `<strong>${name}</strong> — ${mappingRows.length} столбцов` +
    ` (${colCount} из CRM, ${fixCount} фиксированных). Формат: <strong>${fmt.toUpperCase()}</strong><br>` +
    `Перейдите во вкладку <strong>Маппинг</strong> для просмотра/изменения.`;
  info.classList.add('visible');

  renderMapping();
  renderRules();
}

function bindPresetButtons() {
  document.getElementById('savePresetBtn').addEventListener('click', () => {
    document.getElementById('presetNameInput').value = activePreset || '';
    document.getElementById('modalOverlay').classList.add('visible');
  });

  document.getElementById('delPresetBtn').addEventListener('click', () => {
    const sel = document.getElementById('presetSelect');
    const name = sel.value;
    if (name === '— Без шаблона —') return;
    if (presets[name]?.builtin) {
      setStatus('Встроенный шаблон нельзя удалить', 'err');
      return;
    }
    delete presets[name];
    saveStoredPresets();
    buildPresetSelect();
    applyPreset('— Без шаблона —');
  });
}

// ── Modal ─────────────────────────────────────────────────────────────────────
function bindModal() {
  document.getElementById('modalCancel').addEventListener('click', () => {
    document.getElementById('modalOverlay').classList.remove('visible');
  });
  document.getElementById('modalConfirm').addEventListener('click', () => {
    const name = document.getElementById('presetNameInput').value.trim();
    if (!name) return;
    presets[name] = {
      mappingRows: mappingRows.map((r) => ({ ...r })),
      rules: rules.map((r) => ({ ...r })),
    };
    saveStoredPresets();
    buildPresetSelect();
    document.getElementById('presetSelect').value = name;
    applyPreset(name);
    document.getElementById('modalOverlay').classList.remove('visible');
    setStatus(`Шаблон «${name}» сохранён`, 'ok');
  });
}

// ── Tabs ──────────────────────────────────────────────────────────────────────
function bindTabs() {
  document.querySelectorAll('.tab').forEach((tab) => {
    tab.addEventListener('click', () => {
      document
        .querySelectorAll('.tab')
        .forEach((t) => t.classList.remove('active'));
      document
        .querySelectorAll('.tab-panel')
        .forEach((p) => p.classList.remove('active'));
      tab.classList.add('active');
      document.getElementById('tab-' + tab.dataset.tab).classList.add('active');
    });
  });
}

// ── Column grid ───────────────────────────────────────────────────────────────
function buildColGrid(tableIdx) {
  const t = tables[tableIdx];
  selectedCols = new Set(t.headers.map((_, i) => i));
  renderColGrid(t.headers);
}

function renderColGrid(headers) {
  const grid = document.getElementById('colGrid');
  grid.innerHTML = '';
  headers.forEach((h, i) => {
    const label = document.createElement('label');
    label.className = 'col-check' + (selectedCols.has(i) ? ' active' : '');

    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = selectedCols.has(i);

    const mark = document.createElement('div');
    mark.className = 'checkmark';

    const span = document.createElement('span');
    span.className = 'col-name';
    span.title = h;
    span.textContent = h;

    label.appendChild(cb);
    label.appendChild(mark);
    label.appendChild(span);

    cb.addEventListener('change', () => {
      if (cb.checked) {
        selectedCols.add(i);
        label.classList.add('active');
      } else {
        selectedCols.delete(i);
        label.classList.remove('active');
      }
      updateBadge();
    });

    grid.appendChild(label);
  });
  updateBadge();
}

function updateBadge() {
  document.getElementById('colBadge').textContent = selectedCols.size;
}

document.getElementById('selAll').addEventListener('click', () => {
  const idx = +document.getElementById('tableSelect').value;
  tables[idx].headers.forEach((_, i) => selectedCols.add(i));
  renderColGrid(tables[idx].headers);
});
document.getElementById('selNone').addEventListener('click', () => {
  selectedCols.clear();
  const idx = +document.getElementById('tableSelect').value;
  renderColGrid(tables[idx].headers);
});

// ── Mapping ───────────────────────────────────────────────────────────────────
function currentHeaders() {
  const idx = +document.getElementById('tableSelect').value;
  return tables[idx]?.headers || [];
}

function renderMapping() {
  const tbody = document.getElementById('mappingBody');
  tbody.innerHTML = '';
  mappingRows.forEach((row, idx) => {
    const tr = document.createElement('tr');

    // Target name
    const tdTarget = document.createElement('td');
    const targetInp = document.createElement('input');
    targetInp.type = 'text';
    targetInp.className = 'map-source';
    targetInp.value = row.targetName;
    targetInp.placeholder = 'Название столбца';
    targetInp.addEventListener('input', () => {
      mappingRows[idx].targetName = targetInp.value;
    });
    tdTarget.appendChild(targetInp);

    // Arrow
    const tdArrow = document.createElement('td');
    tdArrow.className = 'map-arrow';
    tdArrow.textContent = '<-';

    // Source
    const tdSource = document.createElement('td');

    if (row.sourceType === 'fixed') {
      const wrap = document.createElement('div');
      wrap.style.cssText = 'display:flex;gap:4px;align-items:center';
      const fixInp = document.createElement('input');
      fixInp.type = 'text';
      fixInp.className = 'map-source';
      fixInp.style.color = 'var(--green)';
      fixInp.value = row.sourceValue;
      fixInp.placeholder = 'Фиксированное значение';
      fixInp.addEventListener('input', () => {
        mappingRows[idx].sourceValue = fixInp.value;
      });
      const toggleBtn = document.createElement('button');
      toggleBtn.className = 'btn-sm';
      toggleBtn.title = 'Переключить на столбец CRM';
      toggleBtn.innerHTML =
        '<img src="icons/repeat.svg" alt="repeat icon" class="icon extra-small" />';
      toggleBtn.style.flexShrink = '0';
      toggleBtn.addEventListener('click', () => {
        mappingRows[idx].sourceType = 'col';
        mappingRows[idx].sourceValue = currentHeaders()[0] || '';
        renderMapping();
      });
      wrap.appendChild(fixInp);
      wrap.appendChild(toggleBtn);
      tdSource.appendChild(wrap);
    } else {
      const wrap = document.createElement('div');
      wrap.style.cssText = 'display:flex;gap:4px;align-items:center';
      const colSel = document.createElement('select');
      colSel.className = 'map-source';
      const headers = currentHeaders();
      colSel.innerHTML = headers
        .map(
          (h) =>
            `<option ${h === row.sourceValue ? 'selected' : ''}>${h}</option>`
        )
        .join('');
      colSel.addEventListener('change', () => {
        mappingRows[idx].sourceValue = colSel.value;
      });
      const toggleBtn = document.createElement('button');
      toggleBtn.className = 'btn-sm';
      toggleBtn.title = 'Переключить на фиксированное значение';
      toggleBtn.innerHTML =
        '<img src="icons/repeat.svg" alt="repeat icon" class="icon extra-small" />';
      toggleBtn.style.flexShrink = '0';
      toggleBtn.addEventListener('click', () => {
        mappingRows[idx].sourceType = 'fixed';
        mappingRows[idx].sourceValue = '';
        renderMapping();
      });
      wrap.appendChild(colSel);
      wrap.appendChild(toggleBtn);
      tdSource.appendChild(wrap);
    }

    // Delete
    const tdDel = document.createElement('td');
    const delBtn = document.createElement('button');
    delBtn.className = 'btn-del';
    delBtn.textContent = '×';
    delBtn.addEventListener('click', () => {
      mappingRows.splice(idx, 1);
      renderMapping();
    });
    tdDel.appendChild(delBtn);

    tr.appendChild(tdTarget);
    tr.appendChild(tdArrow);
    tr.appendChild(tdSource);
    tr.appendChild(tdDel);
    tbody.appendChild(tr);
  });
}

document.getElementById('addMappingRow').addEventListener('click', () => {
  mappingRows.push({
    targetName: '',
    sourceType: 'col',
    sourceValue: currentHeaders()[0] || '',
  });
  renderMapping();
});

// ── Format rules ──────────────────────────────────────────────────────────────
const FORMAT_TYPES = [
  { value: 'trim', label: 'Trim' },
  { value: 'upper', label: 'UPPER' },
  { value: 'lower', label: 'lower' },
  { value: 'replace', label: 'Замена' },
  { value: 'remove', label: 'Удалить символы' },
  { value: 'date', label: 'Дата→ДД.ММ.ГГГГ' },
  { value: 'decimalComma', label: 'Число→с запятой' },
];

function addRuleRow(rule = { col: '*', type: 'trim', find: '', replace: '' }) {
  rules.push({ id: Date.now() + Math.random(), ...rule });
  renderRules();
}

function renderRules() {
  const list = document.getElementById('rulesList');
  list.innerHTML = '';
  rules.forEach((r) => {
    const row = document.createElement('div');
    row.className = 'rule-row';

    const colSel = document.createElement('select');
    colSel.className = 'small';
    const headers = currentHeaders();
    colSel.innerHTML =
      `<option value="*">Все столбцы</option>` +
      headers
        .map(
          (h, i) =>
            `<option value="${i}" ${String(i) === String(r.col) ? 'selected' : ''}>${h}</option>`
        )
        .join('');
    if (r.col === '*') colSel.value = '*';
    colSel.addEventListener('change', () => {
      r.col = colSel.value;
    });

    const typeSel = document.createElement('select');
    typeSel.className = 'small';
    typeSel.innerHTML = FORMAT_TYPES.map(
      (f) =>
        `<option value="${f.value}" ${f.value === r.type ? 'selected' : ''}>${f.label}</option>`
    ).join('');

    const findInp = document.createElement('input');
    findInp.type = 'text';
    findInp.value = r.find || '';
    findInp.addEventListener('input', () => {
      r.find = findInp.value;
    });

    const replInp = document.createElement('input');
    replInp.type = 'text';
    replInp.value = r.replace || '';
    replInp.addEventListener('input', () => {
      r.replace = replInp.value;
    });

    const findWrap = document.createElement('div');
    findWrap.style.cssText = 'display:flex;flex-direction:column;gap:3px;';
    findWrap.appendChild(findInp);
    findWrap.appendChild(replInp);

    function sync() {
      const t = typeSel.value;
      r.type = t;
      const needFind = ['replace', 'remove'].includes(t);
      findInp.disabled = !needFind;
      findInp.placeholder =
        t === 'replace' ? 'Найти' : t === 'remove' ? 'Символы' : '—';
      replInp.disabled = t !== 'replace';
      replInp.placeholder = t === 'replace' ? 'Заменить на' : '—';
    }
    typeSel.addEventListener('change', sync);
    sync();

    const delBtn = document.createElement('button');
    delBtn.className = 'btn-del';
    delBtn.textContent = '×';
    delBtn.addEventListener('click', () => {
      rules = rules.filter((x) => x.id !== r.id);
      renderRules();
    });

    row.appendChild(colSel);
    row.appendChild(typeSel);
    row.appendChild(findWrap);
    row.appendChild(delBtn);
    list.appendChild(row);
  });
}

document
  .getElementById('addRule')
  .addEventListener('click', () => addRuleRow());

// ── Transforms ────────────────────────────────────────────────────────────────
// extractNumber: вытащить последнюю группу цифр из строки
// "ОСАГО - 06 51369" → "51369"
// "68638" → "68638"
function extractNumber(value) {
  const str = String(value ?? '');
  // Если есть формат с дробью через slash, вернуть его целиком (например 25/2192)
  const frac = str.match(/(\d+\/\d+)/);
  if (frac) return frac[1];
  const matches = str.match(/\d+/g);
  if (!matches) return value;
  return matches[matches.length - 1]; // последняя группа цифр
}

function changeDateFormat(value) {
  const str = String(value ?? '').trim();
  if (!str) return str;

  const dmy = str.match(/^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})$/);
  if (dmy) {
    return `${String(dmy[1]).padStart(2, '0')}.${String(dmy[2]).padStart(2, '0')}.${String(dmy[3]).padStart(4, '0')}`;
  }

  const iso = str.match(/^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})$/);
  if (iso) {
    return `${String(iso[3]).padStart(2, '0')}.${String(iso[2]).padStart(2, '0')}.${iso[1]}`;
  }

  const d = new Date(str);
  if (!isNaN(d)) {
    return `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
  }

  return str;
}

function changeDecimalSeparator(value) {
  const str = String(value ?? '').trim();
  if (!str) return str;
  return str.replace(/\./g, ',');
}

function applyTransform(value, transform) {
  if (!transform) return value;
  if (transform === 'extractNumber') return extractNumber(value);
  if (transform === 'date') return changeDateFormat(value);
  if (transform === 'decimalComma') return changeDecimalSeparator(value);
  return value;
}

function parseDateString(value) {
  const str = String(value ?? '').trim();
  if (!str) return null;

  const dmy = str.match(/^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})$/);
  if (dmy) {
    const day = Number(dmy[1]);
    const month = Number(dmy[2]) - 1;
    let year = Number(dmy[3]);
    if (year < 100) year += year < 50 ? 2000 : 1900;
    return new Date(year, month, day);
  }

  const iso = str.match(/^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})$/);
  if (iso) {
    return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  }

  const d = new Date(str);
  return isNaN(d) ? null : d;
}

// ── Apply format rules ────────────────────────────────────────────────────────
function applyRules(value, colIdx) {
  let v = String(value ?? '');
  for (const r of rules) {
    if (r.col !== '*' && +r.col !== colIdx) continue;
    switch (r.type) {
      case 'trim':
        v = v.trim();
        break;
      case 'upper':
        v = v.toUpperCase();
        break;
      case 'lower':
        v = v.toLowerCase();
        break;
      case 'replace':
        if (r.find) v = v.split(r.find).join(r.replace || '');
        break;
      case 'remove':
        if (r.find) {
          for (const ch of r.find) v = v.split(ch).join('');
        }
        break;
      case 'date':
        v = changeDateFormat(v);
        break;
      case 'decimalComma':
        v = changeDecimalSeparator(v);
        break;
    }
  }
  return v;
}

// ── Export ────────────────────────────────────────────────────────────────────
function bindExport() {
  document.getElementById('exportBtn').addEventListener('click', doExport);
}

function doExport() {
  const tableIdx = +document.getElementById('tableSelect').value;
  const t = tables[tableIdx];

  const preset = activePreset ? presets[activePreset] : null;
  const exportFormat = preset?.exportFormat || 'xlsx';
  const filteredRows = filterRows(t.data, t.headers);

  if (getRowFilter().active && filteredRows.length === 0) {
    setStatus('По фильтру не найдено строк', 'err');
    return;
  }

  if (activePreset && mappingRows.length > 0) {
    const currencyRowIdx = mappingRows.findIndex(
      (r) =>
        String(r.targetName).trim().toLowerCase() === 'валюта' ||
        String(r.sourceValue).trim().toLowerCase() === 'валюта'
    );

    if (currencyRowIdx >= 0) {
      // Group rows by currency when a currency mapping exists
      const groups = new Map();
      filteredRows.forEach((row) => {
        const currency = getMappingValue(
          row,
          mappingRows[currencyRowIdx],
          t.headers,
          currencyRowIdx
        );
        const key = String(currency || 'UNKNOWN').trim() || 'UNKNOWN';
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(row);
      });

      if (groups.size > 1) {
        const baseName =
          String(exportBase || t.label)
            .trim()
            .replace(/\s+/g, ' ') || `${t.label}_${yyyymmdd()}`;
        const results = [];
        for (const [currency, rows] of groups.entries()) {
          const wsData = buildPresetWorksheetData(rows, t.headers);
          const wb = XLSX.utils.book_new();
          const ws = XLSX.utils.aoa_to_sheet(wsData, { dateNF: 'dd.mm.yyyy' });
          applyDateFormatting(ws, wsData);
          XLSX.utils.book_append_sheet(wb, ws, 'Лист1');
          const safeCurrency =
            String(currency)
              .trim()
              .replace(/[^a-zA-Z0-9А-Яа-яЁё_\- ]+/g, '')
              .replace(/\s+/g, '_') || 'UNKNOWN';
          const fileName = `${baseName}_${safeCurrency}`;
          if (exportFormat === 'xls') {
            XLSX.writeFile(wb, fileName + '.xls', { bookType: 'xls' });
          } else {
            XLSX.writeFile(wb, fileName + '.xlsx');
          }
          results.push(`${currency}: ${rows.length}`);
        }
        setStatus(`✓ ${groups.size} файла (${results.join(', ')})`, 'ok');
        return;
      }
    }
  }

  let wsData = [];
  if (activePreset && mappingRows.length > 0) {
    // Preset / mapping mode
    wsData = buildPresetWorksheetData(filteredRows, t.headers);
  } else {
    // Free column selection mode
    if (!selectedCols.size) {
      setStatus('Выберите хотя бы один столбец', 'err');
      return;
    }
    const colList = [...selectedCols].sort((a, b) => a - b);
    wsData.push(colList.map((i) => t.headers[i]));
    filteredRows.forEach((row) => {
      wsData.push(colList.map((i) => applyRules(row[i] ?? '', i)));
    });
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(wsData, { dateNF: 'dd.mm.yyyy' });
  if (activePreset && mappingRows.length > 0) {
    applyDateFormatting(ws, wsData);
  }
  XLSX.utils.book_append_sheet(wb, ws, 'Лист1');

  const safeBase = String(exportBase || t.label)
    .trim()
    .replace(/\s+/g, ' ');
  const base = safeBase || `${t.label}_${yyyymmdd()}`;

  if (exportFormat === 'xls') {
    XLSX.writeFile(wb, base + '.xls', { bookType: 'xls' });
  } else {
    XLSX.writeFile(wb, base + '.xlsx');
  }

  setStatus(`✓ ${filteredRows.length} строк → ${exportFormat.toUpperCase()}`, 'ok');
}

function buildPresetWorksheetData(rows, headers) {
  const headerRow = mappingRows.map((r) => r.targetName);
  const wsData = [headerRow];
  rows.forEach((row) => {
    const outRow = mappingRows.map((r, idx) => {
      if (r.sourceType === 'fixed') return r.sourceValue;
      const colIdx = headers.indexOf(r.sourceValue);
      const raw = colIdx >= 0 ? (row[colIdx] ?? '') : '';
      const transformed = applyTransform(raw, r.transform);
      return applyRules(transformed, colIdx);
    });
    wsData.push(outRow);
  });
  return wsData;
}

function getMappingValue(row, mappingRow, headers, columnIndex) {
  if (mappingRow.sourceType === 'fixed') return mappingRow.sourceValue;
  const colIdx = headers.indexOf(mappingRow.sourceValue);
  if (colIdx < 0) return '';
  const raw = row[colIdx] ?? '';
  const transformed = applyTransform(raw, mappingRow.transform);
  return applyRules(transformed, colIdx);
}

function applyDateFormatting(ws, wsData) {
  const dateCols = mappingRows
    .map((r, colIdx) => (r.transform === 'date' ? colIdx : -1))
    .filter((idx) => idx >= 0);
  for (const colIdx of dateCols) {
    for (let rowIdx = 1; rowIdx < wsData.length; rowIdx += 1) {
      const addr = XLSX.utils.encode_cell({ r: rowIdx, c: colIdx });
      const cell = ws[addr];
      if (!cell || typeof cell.v !== 'string') continue;
      const dateObj = parseDateString(cell.v);
      if (!dateObj) continue;
      cell.t = 'd';
      cell.v = dateObj;
      cell.z = 'dd.mm.yyyy';
    }
  }
}

function yyyymmdd() {
  const d = new Date();
  return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
}

function setStatus(msg, type) {
  const el = document.getElementById('status');
  el.textContent = msg;
  el.className = 'status ' + (type || '');
  if (type === 'ok')
    setTimeout(() => {
      el.textContent = '';
      el.className = 'status';
    }, 4000);
}
