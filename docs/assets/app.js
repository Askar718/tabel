/* Поведение страницы: выбор файла, экраны, отрисовка результата. */

const $ = (id) => document.getElementById(id);
const screens = ['screen-start', 'screen-busy', 'screen-result', 'screen-error'];

let result = null;
let filter = null;

function show(id) {
  for (const s of screens) $(s).hidden = (s !== id);
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function spaced(n) {
  return Math.round(n).toLocaleString('ru-RU').replace(/ /g, ' ');
}

// ------------------------------------------------------------- обработка

async function handle(file) {
  if (!file) return;
  $('busy-name').textContent = file.name;
  show('screen-busy');

  // даём браузеру отрисовать экран ожидания перед тяжёлой работой
  await new Promise((r) => setTimeout(r, 60));

  try {
    result = await window.Tabel.processFile(file);
    filter = null;
    renderResult();
    show('screen-result');
  } catch (e) {
    console.error(e);
    $('err-text').textContent = e && e.message
      ? e.message
      : 'Файл не удалось разобрать. Возможно, это не табель.';
    show('screen-error');
  }
}

// ------------------------------------------------------------- результат

function renderResult() {
  const r = result;
  const high = r.problems.filter((p) => p[0] === 1).length;
  const dev = r.hours - r.normTotal;
  const month = window.Tabel.MONTH_NAME[r.month];

  $('period').textContent =
    month.charAt(0) + month.slice(1).toLowerCase() + ' ' + r.year;
  $('src-name').textContent = '· ' + r.source;
  $('out-name').textContent = r.fileName;

  const tiles = [
    ['Сотрудников', String(r.employees), 'строк с ФИО в файле', ''],
    ['Отработано', spaced(r.hours) + ' ч', spaced(r.days) + ' человеко-дней', ''],
    ['К норме месяца', (dev > 0 ? '+' : '') + spaced(dev) + ' ч',
      'норма ' + spaced(r.normTotal) + ' ч', dev > 0 ? 'good' : dev < 0 ? 'bad' : ''],
    ['Замечаний', String(r.problems.length),
      high ? 'важных — ' + high : 'важных нет', high ? 'bad' : 'good'],
  ];
  $('tiles').innerHTML = tiles.map(([t, v, n, cls]) => `
    <div class="tile">
      <div class="t">${esc(t)}</div>
      <div class="v ${cls}">${esc(v)}</div>
      <div class="n">${esc(n)}</div>
    </div>`).join('');

  const counts = { 1: 0, 2: 0, 3: 0 };
  for (const p of r.problems) counts[p[0]]++;
  const segs = [['Все', null, r.problems.length], ['Важные', 1, counts[1]],
                ['Средние', 2, counts[2]], ['Мелочи', 3, counts[3]]];
  $('seg').innerHTML = segs.map(([label, lvl, count]) => `
    <button role="tab" data-level="${lvl === null ? '' : lvl}"
            aria-selected="${filter === lvl}">${label} ${count}</button>`).join('');

  for (const btn of $('seg').children) {
    btn.addEventListener('click', () => {
      filter = btn.dataset.level === '' ? null : Number(btn.dataset.level);
      renderResult();
    });
  }

  renderList();
}

function renderList() {
  const items = result.problems.filter((p) => filter === null || p[0] === filter);
  if (!items.length) {
    $('list').innerHTML = '<p class="empty">' +
      (filter ? 'Здесь пусто' : 'Замечаний нет — файл пришёл чистым') + '</p>';
    return;
  }
  const titles = { 1: 'Важное', 2: 'Среднее', 3: 'Мелочь' };
  $('list').innerHTML = items.map(([lvl, who, where, what]) => `
    <div class="item lvl${lvl}">
      <div class="stripe"></div>
      <div class="body">
        <div class="line">
          <span class="chip">${titles[lvl]}</span>
          <span class="who">${esc(who)}</span>
          <span class="where">· ${esc(where)}</span>
        </div>
        <p class="what">${esc(what)}</p>
      </div>
    </div>`).join('');
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function download() {
  const url = URL.createObjectURL(result.blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = result.fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

// ------------------------------------------------------------- события

$('pick').addEventListener('click', () => $('file').click());
$('again').addEventListener('click', () => { $('file').value = ''; show('screen-start'); });
$('retry').addEventListener('click', () => { $('file').value = ''; show('screen-start'); });
$('download').addEventListener('click', download);
$('file').addEventListener('change', (e) => handle(e.target.files[0]));

const drop = $('drop');
['dragenter', 'dragover'].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', (e) => {
  if (e.dataTransfer.files.length) handle(e.dataTransfer.files[0]);
});

// Прогон без диалога выбора файла — для проверки при разработке.
window.__test = async (url) => {
  const res = await fetch(url);
  const blob = await res.blob();
  const name = decodeURIComponent(url.split('/').pop());
  await handle(new File([blob], name));
  return result ? {
    employees: result.employees, hours: result.hours, days: result.days,
    problems: result.problems.length, file: result.fileName,
    size: result.blob.size,
  } : 'ошибка';
};
