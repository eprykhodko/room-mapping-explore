const DATA_FILE = 'RoomMappingResults_HotelId_558818_ModelVSHuman.xlsx';

const state = {
  group: 'human',
  rows: [],
  grouped: { human: new Map(), model: new Map() }
};

const statusEl = document.getElementById('status');
const gridEl = document.getElementById('grid');
const template = document.getElementById('card-template');
const toggleButtons = Array.from(document.querySelectorAll('.toggle-btn'));

function normalizeKey(key) {
  return String(key || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, '_');
}

function normalizeRow(row) {
  const out = {};
  for (const [k, v] of Object.entries(row)) {
    out[normalizeKey(k)] = v;
  }
  return out;
}

function groupRows(rows) {
  const human = new Map();
  const model = new Map();

  for (const row of rows) {
    const hKey = row.human_cluster_id ?? 'missing';
    const mKey = row.model_cluster_id ?? 'missing';

    if (!human.has(hKey)) {
      human.set(hKey, { key: hKey, title: row.rate_description || `Human Cluster ${hKey}`, items: [] });
    }
    if (!model.has(mKey)) {
      model.set(mKey, { key: mKey, title: row.rate_description || `Model Cluster ${mKey}`, items: [] });
    }
    human.get(hKey).items.push(row);
    model.get(mKey).items.push(row);
  }

  state.grouped = { human, model };
}

function clearGrid() {
  while (gridEl.firstChild) gridEl.removeChild(gridEl.firstChild);
}

function makeItemLine(label, value) {
  const p = document.createElement('p');
  p.textContent = `${label}: ${value || '—'}`;
  return p;
}

function render() {
  clearGrid();

  const groups = state.group === 'human' ? state.grouped.human : state.grouped.model;
  const total = Array.from(groups.values()).reduce((sum, g) => sum + g.items.length, 0);

  statusEl.textContent = `Showing ${groups.size} groups, ${total} items grouped by ${state.group === 'human' ? 'HumanClusterId' : 'ModelClusterId'}.`;

  for (const group of groups.values()) {
    const card = template.content.cloneNode(true);
    const titleEl = card.querySelector('.card-title');
    const metaEl = card.querySelector('.card-meta');
    const listEl = card.querySelector('.item-list');

    titleEl.textContent = group.title || `Cluster ${group.key}`;
    const providers = Array.from(
      new Set(group.items.map((item) => item.provider).filter((p) => p && String(p).trim()))
    );
    const providerTags = providers
      .map((p) => `<span class="tag">${p}</span>`)
      .join('');
    metaEl.innerHTML = `<div><span class="badge">Cluster ${group.key}</span> • ${group.items.length} item${group.items.length === 1 ? '' : 's'}</div><div class="tag-row">${providerTags}</div>`;

    for (const item of group.items) {
      const li = document.createElement('li');
      li.className = 'item';

      const h3 = document.createElement('h3');
      h3.textContent = item.room_type_code || item.room_description || 'Room type';
      li.appendChild(h3);

      li.appendChild(makeItemLine('Provider', item.provider));
      li.appendChild(makeItemLine('Rate description', item.rate_description));
      li.appendChild(makeItemLine('Room type', item.room_type_code || item.room_description));

      listEl.appendChild(li);
    }

    gridEl.appendChild(card);
  }
}

function setActiveToggle(group) {
  state.group = group;
  for (const btn of toggleButtons) {
    btn.classList.toggle('is-active', btn.dataset.group === group);
    btn.setAttribute('aria-pressed', btn.dataset.group === group ? 'true' : 'false');
  }
  render();
}

async function loadData() {
  try {
    const res = await fetch(DATA_FILE);
    if (!res.ok) throw new Error(`Failed to fetch ${DATA_FILE}: ${res.status}`);
    const buf = await res.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const sheetName = wb.SheetNames[0];
    const sheet = wb.Sheets[sheetName];
    const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    state.rows = rawRows.map(normalizeRow);
    groupRows(state.rows);
    setActiveToggle('human');
  } catch (err) {
    statusEl.textContent = `Error loading data: ${err.message}`;
    console.error(err);
  }
}

for (const btn of toggleButtons) {
  btn.addEventListener('click', () => setActiveToggle(btn.dataset.group));
}

loadData();
