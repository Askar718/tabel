/*
 * Разбор присланного табеля, проверки и сборка книги Excel.
 * Порт логики из tabel_convert.py — правки нужно вносить в оба файла.
 * Всё считается в браузере: файл никуда не отправляется.
 */

const MONTHS = {
  'январь': 1, 'января': 1, 'февраль': 2, 'февраля': 2, 'март': 3, 'марта': 3,
  'апрель': 4, 'апреля': 4, 'май': 5, 'мая': 5, 'июнь': 6, 'июня': 6,
  'июль': 7, 'июля': 7, 'август': 8, 'августа': 8, 'сентябрь': 9, 'сентября': 9,
  'октябрь': 10, 'октября': 10, 'ноябрь': 11, 'ноября': 11, 'декабрь': 12, 'декабря': 12,
};
const MONTH_NAME = ['', 'ЯНВАРЬ', 'ФЕВРАЛЬ', 'МАРТ', 'АПРЕЛЬ', 'МАЙ', 'ИЮНЬ',
  'ИЮЛЬ', 'АВГУСТ', 'СЕНТЯБРЬ', 'ОКТЯБРЬ', 'НОЯБРЬ', 'ДЕКАБРЬ'];
const MONTH_GEN = ['', 'января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
  'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
const WD = ['ПН', 'ВТ', 'СР', 'ЧТ', 'ПТ', 'СБ', 'ВС'];
const WD_SET = new Set([...WD, 'ПОН', 'СУБ', 'ВОС']);

// Праздничные дни РК. Сверяйте раз в год: Курбан айт плавает,
// переносы выходных объявляются отдельно.
const HOLIDAYS = {
  2025: ['1-1', '1-2', '1-7', '3-8', '3-21', '3-22', '3-23', '5-1', '5-7', '5-9',
         '6-6', '7-6', '8-30', '10-25', '12-16'],
  2026: ['1-1', '1-2', '1-7', '3-8', '3-21', '3-22', '3-23', '5-1', '5-7', '5-9',
         '5-27', '7-6', '8-30', '10-25', '12-16'],
  2027: ['1-1', '1-2', '1-7', '3-8', '3-21', '3-22', '3-23', '5-1', '5-7', '5-9',
         '5-16', '7-6', '8-30', '10-25', '12-16'],
};

const HOURS_PER_DAY = 8;

const CODES = {
  'В':  ['Выходной', 'FFD9D9D9'],
  'О':  ['Отпуск', 'FFC6EFCE'],
  'Б':  ['Больничный', 'FFFCE4D6'],
  'Бс': ['Отпуск без содержания', 'FFFFF2CC'],
  'Н':  ['Неявка (прогул)', 'FFFFC7CE'],
  'Ув': ['Уволен', 'FFBFBFBF'],
  'К':  ['Командировка', 'FFDDEBF7'],
};
const CODE_ALIASES = {
  'В': 'В', 'B': 'В', 'ВЫХ': 'В', 'ВЫХОДНОЙ': 'В',
  'О': 'О', 'ОТП': 'О', 'ОТПУСК': 'О',
  'Б': 'Б', 'БОЛ': 'Б', 'БОЛЬНИЧНЫЙ': 'Б',
  'БС': 'Бс', 'Б/С': 'Бс', 'БЕЗ СОДЕРЖАНИЯ': 'Бс',
  'Н': 'Н', 'ПР': 'Н', 'ПРОГУЛ': 'Н',
  'УВ': 'Ув', 'УВОЛЕН': 'Ув',
  'К': 'К', 'КОМ': 'К', 'КОМАНДИРОВКА': 'К',
};
const ABSENCE_CODES = ['О', 'Б', 'Бс', 'Н', 'К'];

// Границу слова здесь нельзя писать через \b: в JavaScript она определяется
// по латинице, и после кириллической буквы не срабатывает.
const POSITION_FIXES = [
  [/контак[- ]?центра?/g, 'контакт-центра'],
  [/менедже[ор](?=\s|$)/g, 'менеджер'],
  [/(^|\s)ркц(?=\s|$)/g, '$1РКЦ'],
];
const DEPARTMENTS = [
  [/контакт-центр|ркц/, 'Контакт-центр'],
  [/коммерц/, 'Коммерция'],
  [/сопровожд/, 'Сопровождение'],
  [/механик|слесар|техни/, 'Техническая служба'],
  [/бухгалт|финанс/, 'Бухгалтерия'],
  [/логист|склад/, 'Логистика'],
];

// ---------------------------------------------------------------- оформление

const C_HEAD = 'FF1F3864';
const C_DEPT = 'FFD6DCE4';
const C_TOTAL = 'FFFFF2CC';
const C_WKND = 'FFEDEDED';
const C_HOLI = 'FFFBE5D6';
const C_BAD = 'FFFFC7CE';

const thin = { style: 'thin', color: { argb: 'FFA6A6A6' } };
const med = { style: 'medium', color: { argb: 'FF1F3864' } };
const BOX = { top: thin, left: thin, bottom: thin, right: thin };

const A_C = { horizontal: 'center', vertical: 'middle', wrapText: true };
const A_L = { horizontal: 'left', vertical: 'middle' };

const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });

// ------------------------------------------------------------------ разбор

function cellValue(cell) {
  if (!cell) return null;
  // ExcelJS отдаёт значение объединённой ячейки во всех её клетках; нам нужна
  // только первая, иначе шапка «Ф.И.О» размножится на строки под ней
  if (cell.isMerged && cell.master && cell.master.address !== cell.address) return null;

  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map((t) => t.text).join('');
    if (v.formula !== undefined) return v.result === undefined ? null : v.result;
    if (v.text !== undefined) return v.text;
    if (v instanceof Date) return null;
    return null;
  }
  return v;
}

function normText(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\s+/g, ' ').trim();
}

function parseDayCell(v) {
  if (v === null || v === undefined) return ['empty', null];
  if (typeof v === 'number') {
    if (v > 0 && v <= 24) return ['work', v];
    if (v === 0) return ['empty', null];
    return ['bad', v];
  }
  const s = normText(v);
  if (!s) return ['empty', null];
  if (/^\d+([.,]\d+)?$/.test(s)) {
    const h = parseFloat(s.replace(',', '.'));
    return (h > 0 && h <= 24) ? ['work', h] : ['bad', s];
  }
  const key = s.toUpperCase().replace(/Ё/g, 'Е');
  if (CODE_ALIASES[key]) return ['code', CODE_ALIASES[key]];
  return ['bad', s];
}

function fixPosition(p) {
  let s = normText(p);
  if (!s) return '';
  let low = s.toLowerCase();
  for (const [re, rep] of POSITION_FIXES) low = low.replace(re, rep);
  low = low.replace(/\s+/g, ' ').trim();
  return low.charAt(0).toUpperCase() + low.slice(1);
}

function departmentOf(position) {
  const low = (position || '').toLowerCase();
  for (const [re, name] of DEPARTMENTS) if (re.test(low)) return name;
  return low ? position : 'Отдел не указан';
}

function findDayHeader(ws) {
  const maxRow = Math.min(ws.rowCount, 40);
  const maxCol = Math.min(ws.columnCount, 30);
  for (let row = 1; row <= maxRow; row++) {
    for (let col = 1; col <= maxCol; col++) {
      let ok = true;
      for (let k = 0; k < 5; k++) {
        if (cellValue(ws.getCell(row, col + k)) !== k + 1) { ok = false; break; }
      }
      if (!ok) continue;
      let n = 0;
      while (n < 31 && cellValue(ws.getCell(row, col + n)) === n + 1) n++;
      if (n >= 28) return { dayRow: row, dayCol: col, ndays: n };
    }
  }
  throw new Error('Не нашёл в файле строку с номерами дней месяца (1, 2, 3 …). ' +
                  'Похоже, это не табель или структура сильно другая.');
}

function findPeriod(ws, limitRow) {
  for (let row = 1; row <= limitRow; row++) {
    for (let col = 1; col <= Math.min(ws.columnCount, 50); col++) {
      const s = normText(cellValue(ws.getCell(row, col))).toLowerCase();
      if (!s) continue;
      for (const name in MONTHS) {
        if (s.includes(name)) {
          const y = s.match(/(20\d{2})/);
          if (y) return { month: MONTHS[name], year: parseInt(y[1], 10) };
        }
      }
    }
  }
  return null;
}

function findMetaColumns(ws, dayRow, dayCol) {
  const cols = { num: null, tab: null, name: null, pos: null };
  for (let col = 1; col < dayCol; col++) {
    for (let row = Math.max(1, dayRow - 2); row <= dayRow + 2; row++) {
      const s = normText(cellValue(ws.getCell(row, col))).toLowerCase();
      if (!s) continue;
      if (s.startsWith('№') && cols.num === null) cols.num = col;
      else if (s.includes('табельн') && cols.tab === null) cols.tab = col;
      else if ((s.includes('ф.и.о') || s.includes('фио') || s.includes('сотрудник'))
               && cols.name === null) cols.name = col;
      else if (s.includes('должност') && cols.pos === null) cols.pos = col;
    }
  }
  if (cols.name === null) cols.name = Math.max(1, dayCol - 2);
  return cols;
}

function findTitle(ws, dayRow) {
  for (let row = 1; row < dayRow; row++) {
    const s = normText(cellValue(ws.getCell(row, 1)));
    if (s.toLowerCase().includes('табель')) {
      return s.replace(/^\s*ТАБЕЛЬ\s+РАБОЧЕГО\s+ВРЕМЕНИ\s*/i, '').trim();
    }
  }
  return '';
}

async function readSource(arrayBuffer, fileName) {
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(arrayBuffer);
  } catch (e) {
    throw new Error('Файл не открывается как книга Excel. Нужен формат .xlsx: ' +
      'старый .xls и таблицы из других программ не подойдут. Откройте файл в Excel ' +
      'и сохраните через «Сохранить как» → «Книга Excel (*.xlsx)».');
  }
  const ws = wb.worksheets[0];
  if (!ws) throw new Error('В файле нет ни одного листа.');

  const { dayRow, dayCol, ndays } = findDayHeader(ws);
  const period = findPeriod(ws, dayRow);
  if (!period) {
    throw new Error('Не нашёл в заголовке месяц и год (например «ИЮЛЬ 2026г.»). ' +
                    'Допишите их в файл и попробуйте снова.');
  }
  const meta = findMetaColumns(ws, dayRow, dayCol);
  const subtitle = findTitle(ws, dayRow);

  const employees = [];
  const problems = [];
  let row = dayRow + 1;
  let blank = 0;
  let n = 0;

  while (row <= ws.rowCount && blank < 8) {
    let first = '';
    for (let c = 1; c < dayCol; c++) first += ' ' + normText(cellValue(ws.getCell(row, c)));
    if (first.toLowerCase().includes('итог')) break;

    const name = normText(cellValue(ws.getCell(row, meta.name)));
    const rawDays = {};
    for (let d = 1; d <= ndays; d++) {
      const v = cellValue(ws.getCell(row, dayCol + d - 1));
      if (v !== null && normText(v) !== '') rawDays[d] = v;
    }
    const rawKeys = Object.keys(rawDays);

    // строка-подзаголовок исходника (ПН, ВТ, СР …) — это не сотрудник
    if (rawKeys.length && !name) {
      const wdLike = rawKeys.filter((d) =>
        WD_SET.has(normText(rawDays[d]).toUpperCase().replace(/Ё/g, 'Е').slice(0, 3))).length;
      if (wdLike >= rawKeys.length * 0.6) { row++; continue; }
    }

    if (!name) {
      if (rawKeys.length) {
        problems.push([1, 'Строка без ФИО', 'строка ' + row + ' исходника',
          'В строке есть отметки по дням, но не указано ФИО — сотрудник пропущен.']);
      }
      blank++; row++; continue;
    }

    blank = 0; n++;
    const position = meta.pos ? fixPosition(cellValue(ws.getCell(row, meta.pos))) : '';
    const tabNo = meta.tab ? normText(cellValue(ws.getCell(row, meta.tab))) : '';
    const emp = {
      num: n, tabNo, name, position,
      department: departmentOf(position), days: {}, srcRow: row,
    };

    for (const d of rawKeys) {
      const [kind, val] = parseDayCell(rawDays[d]);
      if (kind === 'work' || kind === 'code') emp.days[d] = val;
      else if (kind === 'bad') {
        problems.push([1, name, 'день ' + d,
          'Непонятная отметка «' + val + '» — не число часов и не код из легенды. ' +
          'В новый табель не перенесена.']);
      }
    }
    employees.push(emp);
    row++;
  }

  return { employees, problems, month: period.month, year: period.year,
           ndays, subtitle, source: fileName };
}

// ------------------------------------------------------------------ проверки

/** [1,2,3,5,29,30,31] -> "1–3, 5, 29–31" — иначе перечень занимает полстроки. */
function compactDays(nums) {
  if (!nums.length) return '';
  const out = [];
  let start = nums[0], prev = nums[0];
  for (const n of nums.slice(1).concat([null])) {
    if (n === prev + 1) { prev = n; continue; }
    out.push(start === prev ? String(start)
      : prev === start + 1 ? start + ', ' + prev : start + '–' + prev);
    start = prev = n;
  }
  return out.join(', ');
}

function dayKind(year, month, d) {
  if ((HOLIDAYS[year] || []).includes(month + '-' + d)) return 'holiday';
  const wd = new Date(year, month - 1, d).getDay();
  return (wd === 0 || wd === 6) ? 'weekend' : 'work';
}

function normHours(year, month, ndays) {
  let h = 0;
  for (let d = 1; d <= ndays; d++) if (dayKind(year, month, d) === 'work') h += HOURS_PER_DAY;
  return h;
}

function workedHours(emp) {
  let h = 0;
  for (const d in emp.days) if (typeof emp.days[d] === 'number') h += emp.days[d];
  return h;
}

function audit(data) {
  const p = data.problems.slice();
  const { year, month, ndays, employees } = data;
  const norm = normHours(year, month, ndays);
  const seen = {};
  const noTab = [];
  const noPos = [];
  const holidayWork = {};

  for (const e of employees) {
    const filled = Object.keys(e.days).length;
    const hours = workedHours(e);

    if (filled === 0) {
      p.push([1, e.name, 'весь месяц', 'Ни одной отметки за месяц.']);
    } else if (filled < ndays) {
      const miss = [];
      for (let d = 1; d <= ndays; d++) if (!(d in e.days)) miss.push(d);
      p.push([1, e.name, 'не заполнено ' + (ndays - filled) + ' дн.',
        'Пустые дни: ' + compactDays(miss) +
        '. Непонятно, работал человек, отдыхал или ещё не был принят.']);
    }

    let streak = 0, best = 0;
    for (let d = 1; d <= ndays; d++) {
      if (typeof e.days[d] === 'number') { streak++; best = Math.max(best, streak); }
      else streak = 0;
    }
    if (best >= 14) {
      p.push([1, e.name, best + ' дн. подряд',
        'Работа без единого выходного подряд. Скорее всего, забыли проставить «В».']);
    }
    if (hours > norm * 1.25) {
      p.push([1, e.name, hours + ' ч при норме ' + norm,
        'Переработка более 25% от нормы. Требует оформления сверхурочных.']);
    }

    const key = e.name.toLowerCase().replace(/ё/g, 'е');
    if (seen[key]) {
      p.push([1, e.name, 'дубль',
        'ФИО встречается дважды (строки ' + seen[key] + ' и ' + e.srcRow + ' исходника).']);
    }
    seen[key] = e.srcRow;

    if (e.name.trim().split(/\s+/).length < 2) {
      p.push([2, e.name, 'ФИО',
        'Указано только имя без фамилии — сотрудника нельзя однозначно опознать.']);
    }
    for (const d in e.days) {
      if (typeof e.days[d] === 'number' && dayKind(year, month, +d) === 'holiday') {
        (holidayWork[d] = holidayWork[d] || []).push(e.name);
      }
    }
    if (!e.position) noPos.push(e.name);
    if (!e.tabNo) noTab.push(e.name);
  }

  // работа в праздник: если вышел почти весь отдел, это одно событие, а не N замечаний
  for (const d of Object.keys(holidayWork).sort((a, b) => a - b)) {
    const names = holidayWork[d];
    const where = d + ' ' + MONTH_GEN[month];
    if (names.length >= 3) {
      p.push([2, names.length + ' чел.', where,
        'Работали в праздничный день — оплата в двойном размере. ' +
        'Кто: ' + names.join(', ') + '.']);
    } else {
      for (const nm of names) {
        p.push([2, nm, where, 'Работа в праздничный день — оплата ' +
          'в двойном размере, проверьте оформление.']);
      }
    }
  }

  const mass = [
    [noPos, 'должность',
      'Должность не указана — сотрудник попал в раздел «Отдел не указан».',
      'Должность не указана — эти сотрудники попали в раздел «Отдел не указан».'],
    [noTab, 'таб. номер',
      'Табельный номер не заполнен.',
      'Табельные номера не заполнены. Заведите их один раз — и сотрудников можно ' +
      'будет сверять между месяцами не по написанию имени.'],
  ];
  for (const [names, where, single, many] of mass) {
    if (!names.length) continue;
    if (names.length >= Math.max(3, employees.length * 0.5)) {
      p.push([3, names.length + ' чел. из ' + employees.length, where,
        many + ' Кто: ' + names.join(', ') + '.']);
    } else {
      for (const nm of names) p.push([3, nm, where, single]);
    }
  }

  p.sort((a, b) => a[0] - b[0] || String(a[1]).localeCompare(String(b[1]), 'ru'));
  return p;
}

// ------------------------------------------------------------------ сборка

function colLetter(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
  return s;
}

function build(data) {
  const { year, month, ndays } = data;
  const emps = data.employees;
  const norm = normHours(year, month, ndays);

  const order = [];
  const groups = {};
  for (const e of emps) {
    if (!groups[e.department]) { groups[e.department] = []; order.push(e.department); }
    groups[e.department].push(e);
  }
  const idx = order.indexOf('Отдел не указан');
  if (idx >= 0) order.push(order.splice(idx, 1)[0]);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Табель';
  wb.created = new Date();
  const ws = wb.addWorksheet('Табель');

  const C_NUM = 1, C_TAB = 2, C_NAME = 3, C_POS = 4;
  const D0 = 5;
  const T0 = D0 + ndays;
  const totCols = ['Дней', 'Часов', 'Вых.', 'О', 'Б', 'Бс', 'Н', 'К',
                   'Норма, ч', 'Откл., ч', 'Не запол.'];
  const LAST = T0 + totCols.length - 1;

  // шапка документа
  const put = (r, c, v) => { const cell = ws.getCell(r, c); cell.value = v; return cell; };

  put(1, 1, 'ТАБЕЛЬ УЧЁТА РАБОЧЕГО ВРЕМЕНИ').font =
    { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF1F3864' } };
  ws.mergeCells(1, 1, 1, LAST - 8);
  ws.getCell(1, 1).alignment = A_L;

  let sub = MONTH_NAME[month] + ' ' + year;
  if (data.subtitle) sub += ' · ' + data.subtitle;
  put(2, 1, sub).font = { name: 'Calibri', size: 12, bold: true };
  ws.mergeCells(2, 1, 2, LAST - 8);
  ws.getCell(2, 1).alignment = A_L;

  put(3, 1, 'Норма месяца при графике 5/2 — ' + (norm / HOURS_PER_DAY) + ' дн. / ' +
    norm + ' ч.   Сотрудников — ' + emps.length + '.   Источник: ' + data.source)
    .font = { name: 'Calibri', size: 10, color: { argb: 'FF595959' } };
  ws.mergeCells(3, 1, 3, LAST - 8);
  ws.getCell(3, 1).alignment = A_L;

  const approve = [['«УТВЕРЖДАЮ»', true],
                   ['_______________________ / ______________', false],
                   ['«____» ________________ ' + year + ' г.', false]];
  approve.forEach(([text, bold], i) => {
    const c = put(i + 1, LAST - 6, text);
    c.font = { name: 'Calibri', size: 10, bold };
    ws.mergeCells(i + 1, LAST - 6, i + 1, LAST);
    c.alignment = A_L;
  });

  // шапка таблицы
  const HR1 = 5, HR2 = 6;
  [[C_NUM, '№'], [C_TAB, 'Таб. №'], [C_NAME, 'Ф.И.О.'], [C_POS, 'Должность']]
    .forEach(([col, title]) => {
      ws.mergeCells(HR1, col, HR2, col);
      const c = put(HR1, col, title);
      c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = fill(C_HEAD); c.alignment = A_C; c.border = BOX;
    });

  for (let d = 1; d <= ndays; d++) {
    const col = D0 + d - 1;
    const kind = dayKind(year, month, d);
    const bg = kind === 'holiday' ? 'FFC55A11' : kind === 'weekend' ? 'FF2E5C8A' : C_HEAD;
    [put(HR1, col, d), put(HR2, col, WD[(new Date(year, month - 1, d).getDay() + 6) % 7])]
      .forEach((c) => {
        c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
        c.fill = fill(bg); c.alignment = A_C; c.border = BOX;
      });
  }

  totCols.forEach((t, i) => {
    const col = T0 + i;
    ws.mergeCells(HR1, col, HR2, col);
    const c = put(HR1, col, t);
    c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = fill('FF2F5597'); c.alignment = A_C; c.border = BOX;
  });

  // строки сотрудников
  let row = HR2 + 1;
  let n = 0;
  const empRows = [];
  const deptRows = [];

  for (const dept of order) {
    put(row, 1, dept.toUpperCase());
    ws.mergeCells(row, 1, row, LAST);
    const head = ws.getCell(row, 1);
    head.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1F3864' } };
    head.fill = fill(C_DEPT);
    head.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
    for (let c = 1; c <= LAST; c++) ws.getCell(row, c).border = BOX;
    deptRows.push(row);
    const firstEmp = row + 1;
    row++;

    const list = groups[dept].slice().sort((a, b) =>
      a.name.toLowerCase().localeCompare(b.name.toLowerCase(), 'ru'));

    for (const e of list) {
      n++;
      put(row, C_NUM, n);
      put(row, C_TAB, e.tabNo || null);
      put(row, C_NAME, e.name);
      put(row, C_POS, e.position || null);
      for (let d = 1; d <= ndays; d++) {
        const v = e.days[d];
        put(row, D0 + d - 1, v === undefined ? null : v);
      }

      const a = colLetter(D0), b = colLetter(D0 + ndays - 1);
      const rng = a + row + ':' + b + row;
      const formulas = [
        'COUNT(' + rng + ')', 'SUM(' + rng + ')', 'COUNTIF(' + rng + ',"В")',
        ...ABSENCE_CODES.map((c) => 'COUNTIF(' + rng + ',"' + c + '")'),
      ];
      formulas.forEach((f, i) => { ws.getCell(row, T0 + i).value = { formula: f }; });
      ws.getCell(row, T0 + 8).value = norm;
      ws.getCell(row, T0 + 9).value =
        { formula: 'SUM(' + rng + ')-' + colLetter(T0 + 8) + row };
      ws.getCell(row, T0 + 10).value =
        { formula: ndays + '-COUNTA(' + rng + ')' };

      for (let c = 1; c <= LAST; c++) {
        const cell = ws.getCell(row, c);
        cell.border = BOX;
        cell.font = { name: 'Calibri', size: 10 };
        cell.alignment = (c === C_NAME || c === C_POS) ? A_L : A_C;
      }
      empRows.push(row);
      row++;
    }

    if (row > firstEmp) {
      put(row, C_NUM, 'Итого по отделу «' + dept + '» — ' + (row - firstEmp) + ' чел.');
      ws.mergeCells(row, C_NUM, row, C_POS);
      for (let i = 0; i < totCols.length; i++) {
        const L = colLetter(T0 + i);
        ws.getCell(row, T0 + i).value =
          { formula: 'SUM(' + L + firstEmp + ':' + L + (row - 1) + ')' };
      }
      for (let c = 1; c <= LAST; c++) {
        const cell = ws.getCell(row, c);
        cell.border = BOX;
        cell.font = { name: 'Calibri', size: 10, bold: true };
        cell.fill = fill('FFEAEFF7');
        if (c > C_POS) cell.alignment = A_C;
      }
      ws.getCell(row, C_NUM).alignment =
        { horizontal: 'right', vertical: 'middle', indent: 1 };
      row++;
    }
  }

  // общий итог
  const totalRow = row;
  put(totalRow, C_NUM, 'ИТОГО ПО ОРГАНИЗАЦИИ — ' + emps.length + ' чел.');
  ws.mergeCells(totalRow, C_NUM, totalRow, C_POS);
  for (let i = 0; i < totCols.length; i++) {
    const L = colLetter(T0 + i);
    const parts = empRows.map((r) => L + r).join('+') || '0';
    ws.getCell(totalRow, T0 + i).value = { formula: parts };
  }
  for (let c = 1; c <= LAST; c++) {
    const cell = ws.getCell(totalRow, c);
    cell.border = { left: thin, right: thin, top: med, bottom: med };
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F3864' } };
    cell.fill = fill(C_TOTAL);
    if (c > C_POS) cell.alignment = A_C;
  }
  ws.getCell(totalRow, C_NUM).alignment =
    { horizontal: 'right', vertical: 'middle', indent: 1 };

  // условное форматирование
  const dayRange = colLetter(D0) + (HR2 + 1) + ':' + colLetter(D0 + ndays - 1) + (totalRow - 1);
  ws.addConditionalFormatting({
    ref: dayRange,
    rules: Object.keys(CODES).map((code) => ({
      type: 'cellIs', operator: 'equal', formulae: ['"' + code + '"'], priority: 1,
      style: { fill: fill(CODES[code][1]) },
    })),
  });
  const devRef = colLetter(T0 + 9) + (HR2 + 1) + ':' + colLetter(T0 + 9) + totalRow;
  ws.addConditionalFormatting({
    ref: devRef,
    rules: [
      { type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
        style: { font: { color: { argb: 'FF9C0006' }, bold: true } } },
      { type: 'cellIs', operator: 'greaterThan', formulae: ['0'], priority: 2,
        style: { font: { color: { argb: 'FF1F5C1F' }, bold: true } } },
    ],
  });
  const nfRef = colLetter(T0 + 10) + (HR2 + 1) + ':' + colLetter(T0 + 10) + totalRow;
  ws.addConditionalFormatting({
    ref: nfRef,
    rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: ['0'], priority: 1,
      style: { fill: fill(C_BAD), font: { color: { argb: 'FF9C0006' }, bold: true } } }],
  });

  // заливка колонок выходных
  for (let d = 1; d <= ndays; d++) {
    const kind = dayKind(year, month, d);
    if (kind === 'work') continue;
    const bg = kind === 'holiday' ? C_HOLI : C_WKND;
    for (let r = HR2 + 1; r <= totalRow; r++) {
      const cell = ws.getCell(r, D0 + d - 1);
      if (!cell.fill) cell.fill = fill(bg);
    }
  }

  // легенда и подписи
  let lr = totalRow + 2;
  put(lr, 1, 'Условные обозначения').font = { name: 'Calibri', size: 10, bold: true };
  Object.keys(CODES).forEach((code, i) => {
    const r = lr + 1 + i;
    const c = put(r, 1, code);
    c.fill = fill(CODES[code][1]);
    c.alignment = A_C; c.border = BOX;
    c.font = { name: 'Calibri', size: 10, bold: true };
    put(r, 2, CODES[code][0]).font = { name: 'Calibri', size: 10 };
    ws.mergeCells(r, 2, r, 6);
  });
  let r = lr + 1 + Object.keys(CODES).length;
  const numCell = put(r, 1, '8');
  numCell.alignment = A_C; numCell.border = BOX;
  put(r, 2, 'Число — отработанные часы за день').font = { name: 'Calibri', size: 10 };
  ws.mergeCells(r, 2, r, 6);
  put(r + 1, 1, 'Пустая ячейка — день не заполнен, требует уточнения')
    .font = { name: 'Calibri', size: 10, color: { argb: 'FF595959' } };
  ws.mergeCells(r + 1, 1, r + 1, 8);

  const sr = r + 3;
  put(sr, 1, 'Табель составил: ______________________ / ____________________')
    .font = { name: 'Calibri', size: 10 };
  ws.mergeCells(sr, 1, sr, 10);
  put(sr + 2, 1, 'Руководитель подразделения: ______________________ / ____________________')
    .font = { name: 'Calibri', size: 10 };
  ws.mergeCells(sr + 2, 1, sr + 2, 10);

  // геометрия и печать
  ws.getColumn(1).width = 4.5;
  ws.getColumn(2).width = 8;
  ws.getColumn(3).width = 26;
  ws.getColumn(4).width = 24;
  for (let d = 0; d < ndays; d++) ws.getColumn(D0 + d).width = 3.6;
  totCols.forEach((t, i) => { ws.getColumn(T0 + i).width = t.length > 5 ? 9 : 5.5; });
  ws.getRow(1).height = 22;
  ws.getRow(HR1).height = 18;
  ws.getRow(HR2).height = 16;
  for (const dr of deptRows) ws.getRow(dr).height = 18;

  ws.views = [{ state: 'frozen', xSplit: C_POS, ySplit: HR2 }];
  ws.autoFilter = { from: { row: HR1, column: 1 },
                    to: { row: totalRow - 1, column: LAST } };
  ws.pageSetup = {
    orientation: 'landscape', paperSize: 9, fitToPage: true,
    fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
    printTitlesRow: HR1 + ':' + HR2,
    margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
  };

  buildSummary(wb, data, order, groups, T0, HR2);
  buildProblems(wb, audit(data));
  return wb;
}

function buildSummary(wb, data, order, groups, T0, HR2) {
  const ws = wb.addWorksheet('Сводка');
  const { year, month } = data;

  ws.getCell(1, 1).value = 'СВОДКА ЗА ' + MONTH_NAME[month] + ' ' + year;
  ws.getCell(1, 1).font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF1F3864' } };
  ws.getCell(2, 1).value = 'Считается из листа «Табель» — правьте табель, сводка обновится сама.';
  ws.getCell(2, 1).font = { name: 'Calibri', size: 10, color: { argb: 'FF595959' } };

  const heads = ['№', 'Ф.И.О.', 'Отдел', 'Должность', 'Отраб. дней', 'Отраб. часов',
    'Норма, ч', 'Откл., ч', 'Отпуск', 'Больн.', 'Б/с', 'Прогул', 'Команд.',
    'Выходных', 'Не заполнено'];
  heads.forEach((h, i) => {
    const c = ws.getCell(4, i + 1);
    c.value = h;
    c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = fill(C_HEAD); c.alignment = A_C; c.border = BOX;
  });

  // колонка сводки -> смещение в блоке итогов табеля
  const src = { 5: 0, 6: 1, 7: 8, 8: 9, 9: 3, 10: 4, 11: 5, 12: 6, 13: 7, 14: 2, 15: 10 };

  let row = 5, n = 0, tabRow = HR2 + 1;
  for (const dept of order) {
    tabRow++;                                   // строка заголовка отдела
    const list = groups[dept].slice().sort((a, b) =>
      a.name.toLowerCase().localeCompare(b.name.toLowerCase(), 'ru'));
    for (const e of list) {
      n++;
      ws.getCell(row, 1).value = n;
      ws.getCell(row, 2).value = e.name;
      ws.getCell(row, 3).value = dept;
      ws.getCell(row, 4).value = e.position || '—';
      for (const col in src) {
        ws.getCell(row, +col).value =
          { formula: "'Табель'!" + colLetter(T0 + src[col]) + tabRow };
      }
      for (let c = 1; c <= heads.length; c++) {
        const cell = ws.getCell(row, c);
        cell.border = BOX;
        cell.font = { name: 'Calibri', size: 10 };
        cell.alignment = (c === 2 || c === 3 || c === 4) ? A_L : A_C;
      }
      tabRow++; row++;
    }
    tabRow++;                                   // строка подытога отдела
  }

  ws.getCell(row, 2).value = 'ИТОГО';
  for (const col in src) {
    const L = colLetter(+col);
    ws.getCell(row, +col).value = { formula: 'SUM(' + L + '5:' + L + (row - 1) + ')' };
  }
  for (let c = 1; c <= heads.length; c++) {
    const cell = ws.getCell(row, c);
    cell.border = { left: thin, right: thin, top: med, bottom: med };
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1F3864' } };
    cell.fill = fill(C_TOTAL);
    cell.alignment = (c === 2 || c === 3 || c === 4) ? A_L : A_C;
  }

  ws.addConditionalFormatting({
    ref: 'H5:H' + row,
    rules: [
      { type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
        style: { font: { color: { argb: 'FF9C0006' }, bold: true } } },
      { type: 'cellIs', operator: 'greaterThan', formulae: ['0'], priority: 2,
        style: { font: { color: { argb: 'FF1F5C1F' }, bold: true } } },
    ],
  });
  ws.addConditionalFormatting({
    ref: 'O5:O' + row,
    rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: ['0'], priority: 1,
      style: { fill: fill(C_BAD), font: { color: { argb: 'FF9C0006' }, bold: true } } }],
  });

  [4.5, 26, 20, 24, 11, 12, 9, 9, 8, 8, 7, 8, 9, 10, 13]
    .forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.views = [{ state: 'frozen', xSplit: 4, ySplit: 4 }];
  ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: row - 1, column: 15 } };
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

const LEVEL_TITLES = { 1: ['Высокая', 'FFFFC7CE', 'FF9C0006'],
                       2: ['Средняя', 'FFFFEB9C', 'FF9C6500'],
                       3: ['Низкая', 'FFDDEBF7', 'FF2F5597'] };

function buildProblems(wb, problems) {
  const ws = wb.addWorksheet('Проверки');
  const counts = { 1: 0, 2: 0, 3: 0 };
  for (const p of problems) counts[p[0]]++;

  ws.getCell(1, 1).value = 'ЧТО ПРОВЕРИТЬ В ИСХОДНОМ ФАЙЛЕ';
  ws.getCell(1, 1).font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF1F3864' } };
  ws.getCell(2, 1).value = 'Замечаний: ' + problems.length + ' — высокой важности ' +
    counts[1] + ', средней ' + counts[2] + ', низкой ' + counts[3] +
    '. Это не ошибки нового табеля: так пришло от составителя, и это стоит уточнить.';
  ws.getCell(2, 1).font = { name: 'Calibri', size: 10, color: { argb: 'FF595959' } };

  ['№', 'Важность', 'Сотрудник', 'Где', 'Что не так'].forEach((h, i) => {
    const c = ws.getCell(4, i + 1);
    c.value = h;
    c.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = fill(C_HEAD); c.alignment = A_C; c.border = BOX;
  });

  let row = 5;
  problems.forEach(([lvl, who, where, what], i) => {
    const [title, bg, fg] = LEVEL_TITLES[lvl];
    ws.getCell(row, 1).value = i + 1;
    const lc = ws.getCell(row, 2);
    lc.value = title;
    lc.fill = fill(bg);
    lc.font = { name: 'Calibri', size: 10, bold: true, color: { argb: fg } };
    ws.getCell(row, 3).value = who;
    ws.getCell(row, 4).value = where;
    ws.getCell(row, 5).value = what;
    for (let c = 1; c <= 5; c++) {
      const cell = ws.getCell(row, c);
      cell.border = BOX;
      if (c !== 2) cell.font = { name: 'Calibri', size: 10 };
      cell.alignment = (c === 1 || c === 2 || c === 4)
        ? A_C : { horizontal: 'left', vertical: 'top', wrapText: true };
    }
    row++;
  });

  if (!problems.length) {
    ws.getCell(5, 3).value = 'Замечаний нет — файл пришёл корректным.';
  }

  [5, 11, 24, 22, 92].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.views = [{ state: 'frozen', ySplit: 4 }];
  ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: Math.max(row - 1, 5), column: 5 } };
  ws.pageSetup = { fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

// ------------------------------------------------------------------ вход

async function processFile(file) {
  const buffer = await file.arrayBuffer();
  const data = await readSource(buffer, file.name);
  const problems = audit(data);
  const wb = build(data);
  const out = await wb.xlsx.writeBuffer();

  let hours = 0, days = 0;
  for (const e of data.employees) {
    for (const d in e.days) {
      if (typeof e.days[d] === 'number') { hours += e.days[d]; days++; }
    }
  }

  // сколько человек отмечено в каждый день — по этому строится календарная лента
  const coverage = [];
  for (let d = 1; d <= data.ndays; d++) {
    let filled = 0, worked = 0;
    for (const e of data.employees) {
      const v = e.days[d];
      if (v === undefined) continue;
      filled++;
      if (typeof v === 'number') worked++;
    }
    coverage.push({ day: d, filled, worked, kind: dayKind(data.year, data.month, d),
                    weekday: WD[(new Date(data.year, data.month - 1, d).getDay() + 6) % 7] });
  }

  return {
    blob: new Blob([out], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
    fileName: 'Табель ' + MONTH_NAME[data.month].charAt(0) +
      MONTH_NAME[data.month].slice(1).toLowerCase() + ' ' + data.year +
      ' — единый формат.xlsx',
    source: file.name,
    month: data.month,
    year: data.year,
    employees: data.employees.length,
    hours, days, coverage,
    ndays: data.ndays,
    normTotal: normHours(data.year, data.month, data.ndays) * data.employees.length,
    problems,
  };
}

/** Календарь месяца для заставки: чем занят каждый день по производственному календарю. */
function monthCalendar(year, month) {
  const ndays = new Date(year, month, 0).getDate();
  const out = [];
  for (let d = 1; d <= ndays; d++) {
    out.push({ day: d, kind: dayKind(year, month, d),
               weekday: WD[(new Date(year, month - 1, d).getDay() + 6) % 7] });
  }
  return out;
}

window.Tabel = { processFile, monthCalendar, compactDays,
                 MONTH_NAME, MONTH_GEN, HOURS_PER_DAY };
