/* Поведение страницы: выбор файла, экраны, календарная лента, список замечаний. */

const $ = (id) => document.getElementById(id);
const SCREENS = ['screen-start', 'screen-busy', 'screen-result', 'screen-error'];

let result = null;
let filter = null;

function show(id) {
  for (const s of SCREENS) $(s).hidden = (s !== id);
  window.scrollTo({ top: 0, behavior: 'auto' });
}

const spaced = (n) => Math.round(n).toLocaleString('ru-RU').replace(/ /g, ' ');

function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

const ranges = (nums) => window.Tabel.compactDays(nums);

function plural(n, one, few, many) {
  const a = Math.abs(n) % 100, b = a % 10;
  if (a > 10 && a < 20) return many;
  if (b > 1 && b < 5) return few;
  return b === 1 ? one : many;
}

// ------------------------------------------------------------- лента

/** Клетка дня. progress: null — календарь без данных, число 0..1 — заполненность. */
function dayCell(d, progress, title, today) {
  const cls = ['day', d.kind];
  if (progress === 0) cls.push('empty');
  if (today) cls.push('today');
  const fill = progress === null ? '' :
    `<span class="fill" style="height:${Math.round(progress * 100)}%;` +
    `animation-delay:${Math.min(d.day * 12, 400)}ms"></span>`;
  return `<div class="${cls.join(' ')}"${title ? ` title="${esc(title)}"` : ''}>
      <div class="bar">${fill}</div>
      <div class="num" data-short="${d.day % 5 === 0 || d.day === 1 ? d.day : ''}">${d.day}</div>
    </div>`;
}

function drawCalendar() {
  const now = new Date();
  const y = now.getFullYear(), m = now.getMonth() + 1;
  const cal = window.Tabel.monthCalendar(y, m);
  const work = cal.filter((d) => d.kind === 'work').length;
  const holidays = cal.filter((d) => d.kind === 'holiday');

  $('cal-title').textContent = window.Tabel.MONTH_NAME[m] + ' ' + y;
  $('cal-note').textContent = work + ' ' + plural(work, 'рабочий день', 'рабочих дня', 'рабочих дней') +
    ' · ' + work * window.Tabel.HOURS_PER_DAY + ' ч норма';

  $('cal-ribbon').className = 'ribbon ribbon-lg calendar';
  $('cal-ribbon').innerHTML = cal.map((d) => dayCell(
    d, null,
    d.day + ' ' + window.Tabel.MONTH_GEN[m] + ', ' + d.weekday.toLowerCase() +
      (d.kind === 'holiday' ? ' — праздник' : ''),
    d.day === now.getDate())).join('');

  if (holidays.length) {
    const list = holidays.map((h) => h.day).join(', ');
    $('cal-note').textContent += ' · праздник ' + list + '-го';
  }
}

function drawCoverage() {
  const r = result;
  const total = r.employees;
  const gaps = r.coverage.filter((d) => d.filled < total);
  const empty = r.coverage.filter((d) => d.filled === 0);

  $('cover-note').textContent = 'высота столбика — сколько человек отмечено из ' + total;
  $('cover-ribbon').className = 'ribbon ribbon-lg';
  $('cover-ribbon').innerHTML = r.coverage.map((d) => dayCell(
    d, total ? d.filled / total : 0,
    d.day + ' ' + window.Tabel.MONTH_GEN[r.month] + ', ' + d.weekday.toLowerCase() +
      ': отмечено ' + d.filled + ' из ' + total +
      (d.kind === 'holiday' ? ' · праздник' : ''), false)).join('');

  const foot = $('cover-foot');
  if (!gaps.length) {
    foot.textContent = 'Все дни месяца отмечены у всех сотрудников.';
  } else if (empty.length) {
    foot.innerHTML = 'Дни <b>' + esc(ranges(empty.map((d) => d.day))) +
      '</b> не отмечены ни у кого. Ещё в ' + (gaps.length - empty.length) +
      ' ' + plural(gaps.length - empty.length, 'дне', 'днях', 'днях') +
      ' отмечены не все.';
  } else {
    foot.innerHTML = 'Отмечены не все в дни <b>' +
      esc(ranges(gaps.map((d) => d.day))) + '</b>.';
  }
}

// ------------------------------------------------------------- обработка

async function handle(file) {
  if (!file) return;
  $('busy-name').textContent = file.name;
  $('busy-ribbon').innerHTML = Array.from({ length: 31 }, (_, i) =>
    dayCell({ day: i + 1, kind: 'work' }, null, '', false)).join('');
  show('screen-busy');

  await new Promise((r) => requestAnimationFrame(() => setTimeout(r, 40)));

  try {
    result = await window.Tabel.processFile(file);
    filter = null;
    renderResult();
    show('screen-result');
  } catch (e) {
    console.error(e);
    $('err-text').textContent = (e && e.message)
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

  $('period').textContent = month.charAt(0) + month.slice(1).toLowerCase() + ' ' + r.year;
  $('src-name').textContent = 'из файла «' + r.source + '»';
  $('out-name').textContent = r.fileName;

  const stats = [
    ['Сотрудников', String(r.employees), 'строк с ФИО в файле', ''],
    ['Отработано', spaced(r.hours) + ' ч', spaced(r.days) + ' человеко-дней', ''],
    ['К норме месяца', (dev > 0 ? '+' : '') + spaced(dev) + ' ч',
      'норма ' + spaced(r.normTotal) + ' ч', dev > 0 ? 'up' : dev < 0 ? 'down' : ''],
    ['Замечаний', String(r.problems.length),
      high ? high + ' ' + plural(high, 'важное', 'важных', 'важных') : 'важных нет',
      high ? 'down' : 'up'],
  ];
  $('stats').innerHTML = stats.map(([k, v, n, cls]) => `
    <div class="stat">
      <div class="k">${esc(k)}</div>
      <div class="v ${cls}">${esc(v)}</div>
      <div class="n">${esc(n)}</div>
    </div>`).join('');

  drawCoverage();

  const counts = { 1: 0, 2: 0, 3: 0 };
  for (const p of r.problems) counts[p[0]]++;
  const segs = [['Все', null, r.problems.length], ['Важные', 1, counts[1]],
                ['Средние', 2, counts[2]], ['Мелочи', 3, counts[3]]];
  $('seg').innerHTML = segs.map(([label, lvl, count]) => `
    <button type="button" role="tab" data-level="${lvl === null ? '' : lvl}"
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
    $('list').innerHTML = '<p class="blank">' +
      (filter ? 'В этой группе замечаний нет' : 'Замечаний нет — файл пришёл чистым') + '</p>';
    return;
  }
  const tags = { 1: 'Важное', 2: 'Среднее', 3: 'Мелочь' };
  $('list').innerHTML = items.map(([lvl, who, where, what]) => `
    <article class="issue lvl${lvl}">
      <div class="tag">${tags[lvl]}</div>
      <div>
        <div class="who">${esc(who)}</div>
        <div class="where">${esc(where)}</div>
        <p class="what">${esc(what)}</p>
      </div>
    </article>`).join('');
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
$('download').addEventListener('click', download);
$('file').addEventListener('change', (e) => handle(e.target.files[0]));
for (const id of ['again', 'retry']) {
  $(id).addEventListener('click', () => { $('file').value = ''; show('screen-start'); });
}

const drop = $('drop');
['dragenter', 'dragover'].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', (e) => {
  if (e.dataTransfer.files.length) handle(e.dataTransfer.files[0]);
});

drawCalendar();

// Прогон без диалога выбора файла — для проверки при разработке.
window.__test = async (url) => {
  const res = await fetch(url);
  const blob = await res.blob();
  await handle(new File([blob], decodeURIComponent(url.split('/').pop())));
  return result ? {
    employees: result.employees, hours: result.hours, days: result.days,
    problems: result.problems.length, file: result.fileName, size: result.blob.size,
  } : 'ошибка';
};
