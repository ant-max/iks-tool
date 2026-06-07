const fileInput   = document.getElementById('file-input');
const emptyState  = document.getElementById('empty-state');
const cardsGrid   = document.getElementById('cards-grid');

fileInput.addEventListener('change', (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      const wb   = XLSX.read(evt.target.result, { type: 'array' });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
      render(rows);
    } catch (err) {
      alert('Помилка читання файлу. Перевірте формат.');
      console.error(err);
    }
  };
  reader.readAsArrayBuffer(file);
  // reset so the same file can be re-loaded
  e.target.value = '';
});

function render(rows) {
  if (!rows.length) {
    alert('Файл не містить даних.');
    return;
  }

  cardsGrid.innerHTML = '';

  rows.forEach((row) => {
    const name       = str(row['Назва ІКС']);
    const status     = str(row['Статус']);
    const users      = num(row['Користувачі']);
    const delta      = num(row['Динаміка']);
    const achievs    = range(row, 'Досягнення', 5);
    const problems   = range(row, 'Проблема', 5);

    const card = buildCard({ name, status, users, delta, achievs, problems });
    cardsGrid.appendChild(card);
  });

  emptyState.hidden = true;
  cardsGrid.hidden  = false;
}

function buildCard({ name, status, users, delta, achievs, problems }) {
  const card = document.createElement('div');
  card.className = 'card';

  const statusClass = resolveStatusClass(status);
  const deltaHtml   = buildDelta(delta);
  const hasDetails  = achievs.length || problems.length;

  card.innerHTML = `
    <div class="card__header">
      <div class="card__top">
        <span class="card__name">${esc(name) || '—'}</span>
        <span class="card__status card__status--${statusClass}">${esc(status) || '—'}</span>
      </div>
      <div class="card__metrics">
        <div>
          <div class="card__users">${formatNumber(users)}</div>
          <div class="card__users-label">користувачів</div>
        </div>
        ${deltaHtml}
      </div>
    </div>
    ${hasDetails ? `
    <button class="card__toggle" aria-expanded="false">
      <span>Деталі</span>
      <svg class="card__toggle-icon" width="16" height="16" viewBox="0 0 16 16" fill="none">
        <path d="M4 6l4 4 4-4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
      </svg>
    </button>
    <div class="card__details">
      ${buildList('Досягнення', achievs, 'achievement')}
      ${buildList('Проблеми', problems, 'problem')}
    </div>` : ''}
  `;

  if (hasDetails) {
    const toggle  = card.querySelector('.card__toggle');
    const details = card.querySelector('.card__details');
    toggle.addEventListener('click', () => {
      const expanded = card.classList.toggle('card--expanded');
      toggle.setAttribute('aria-expanded', expanded);
    });
  }

  return card;
}

function buildDelta(delta) {
  if (delta === 0) {
    return `<span class="card__delta card__delta--zero">— 0</span>`;
  }
  const dir  = delta > 0 ? 'up' : 'down';
  const icon = delta > 0
    ? `<svg width="12" height="12" viewBox="0 0 12 12" fill="none"><path d="M6 10V2M2 6l4-4 4 4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>`
    : `<svg width="12" height="12" viewBox="0 0 12 12" fill="none"><path d="M6 2v8M2 6l4 4 4-4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
  return `<span class="card__delta card__delta--${dir}">${icon} ${Math.abs(delta).toLocaleString('uk-UA')}</span>`;
}

function buildList(title, items, type) {
  if (!items.length) return '';
  const icon = type === 'achievement' ? '✓' : '!';
  return `
    <p class="card__section-title">${title}</p>
    <ul class="card__list">
      ${items.map(item => `
        <li class="card__list-item card__list-item--${type}">
          <span class="card__list-icon">${icon}</span>
          <span>${esc(item)}</span>
        </li>`).join('')}
    </ul>`;
}

function resolveStatusClass(status) {
  const s = (status || '').toLowerCase();
  if (s.includes('актив') || s === 'active')     return 'active';
  if (s.includes('неактив') || s === 'inactive') return 'inactive';
  if (s.includes('пілот') || s === 'pilot')      return 'pilot';
  return 'other';
}

function range(row, prefix, count) {
  const items = [];
  for (let i = 1; i <= count; i++) {
    const val = str(row[`${prefix} ${i}`]);
    if (val) items.push(val);
  }
  return items;
}

function str(v)  { return String(v ?? '').trim(); }
function num(v)  { const n = parseFloat(v); return isNaN(n) ? 0 : n; }
function esc(s)  { return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }
function formatNumber(n) { return n === 0 ? '0' : n.toLocaleString('uk-UA'); }
