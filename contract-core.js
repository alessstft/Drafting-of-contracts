/*
 * contract-core.js — ядро автозаполнения договора для физического лица.
 * Полностью работает в браузере: файлы читаются через JSZip и SheetJS,
 * ни один байт не отправляется на сервер.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./vendor/jszip.min.js'), require('./vendor/xlsx.full.min.js'));
  } else {
    root.ContractCore = factory(root.JSZip, root.XLSX);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (JSZip, XLSX) {
  'use strict';

  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';
  const MONTHS_GENITIVE = [
    'января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
    'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'
  ];
  const KNOWN_LABELS = [
    'Заказчик:', 'Серия и номер:', 'Кем выдан:', 'Дата выдачи:',
    'Код подразделения', 'СНИЛС', 'Дата рождения:'
  ];

  class ContractFillError extends Error {
    constructor(message) {
      super(message);
      this.name = 'ContractFillError';
    }
  }

  // -----------------------------------------------------------------------
  // Русский язык: склонение ФИО
  // -----------------------------------------------------------------------

  const FEMALE_NAME_EXCEPTIONS = {
    'любовь': 'любови',
    'нинель': 'нинели',
    'рахиль': 'рахили',
    'ассоль': 'ассоли'
  };
  const MALE_NAME_EXCEPTIONS = {
    'павел': 'павла',
    'пётр': 'петра',
    'петр': 'петра',
    'лев': 'льва'
  };
  const MALE_A_NAMES = new Set(['никита', 'илья', 'кузьма', 'фома', 'данила', 'савва', 'лука']);

  function capitalizeIfNeeded(source, result) {
    return source && source[0] === source[0].toUpperCase() && source[0] !== source[0].toLowerCase()
      ? result.charAt(0).toUpperCase() + result.slice(1)
      : result;
  }

  function detectGender(surname, name, patronymic) {
    const p = (patronymic || '').toLowerCase();
    if (p.endsWith('вна') || p.endsWith('ична') || p.endsWith('инична')) return 'female';
    if (p.endsWith('вич') || p.endsWith('ич')) return 'male';
    const sl = surname.toLowerCase();
    if (/(ова|ева|ёва|ина|ына|ая|яя)$/.test(sl)) return 'female';
    if (/(ов|ев|ёв|ин|ын|ий|ый|ой)$/.test(sl)) return 'male';
    if (MALE_NAME_EXCEPTIONS[name.toLowerCase()]) return 'male';
    if (FEMALE_NAME_EXCEPTIONS[name.toLowerCase()]) return 'female';
    const nl = name.toLowerCase();
    if (nl.endsWith('а') || nl.endsWith('я')) {
      return MALE_A_NAMES.has(nl) ? 'male' : 'female';
    }
    return 'male';
  }

  function declineName(name, gender) {
    if (!name) return '';
    const low = name.toLowerCase();
    if (gender === 'female') {
      if (FEMALE_NAME_EXCEPTIONS[low]) return capitalizeIfNeeded(name, FEMALE_NAME_EXCEPTIONS[low]);
      if (low.endsWith('ия')) return name.slice(0, -1) + 'и';
      if (low.endsWith('я')) return name.slice(0, -1) + 'и';
      if (low.endsWith('а')) {
        const base = name.slice(0, -1);
        const last = base ? base.slice(-1).toLowerCase() : '';
        return base + ('гкхжчшщ'.includes(last) ? 'и' : 'ы');
      }
      if (low.endsWith('ь')) return name.slice(0, -1) + 'и';
      return name + 'и';
    }
    if (MALE_NAME_EXCEPTIONS[low]) return capitalizeIfNeeded(name, MALE_NAME_EXCEPTIONS[low]);
    if (low.endsWith('й')) return name.slice(0, -1) + 'я';
    if (low.endsWith('ь')) return name.slice(0, -1) + 'я';
    if (low.endsWith('а')) {
      const base = name.slice(0, -1);
      const last = base ? base.slice(-1).toLowerCase() : '';
      return base + ('гкхжчшщ'.includes(last) ? 'и' : 'ы');
    }
    if (low.endsWith('я')) return name.slice(0, -1) + 'и';
    return name + 'а';
  }

  function declineSurname(surname, gender) {
    if (!surname) return '';
    const low = surname.toLowerCase();
    if (gender === 'female') {
      if (/(ова|ева|ёва|ина|ына)$/.test(low)) return surname.slice(0, -1) + 'ой';
      if (low.endsWith('ая')) return surname.slice(0, -2) + 'ой';
      if (low.endsWith('яя')) return surname.slice(0, -2) + 'ей';
      if (low.endsWith('а')) {
        const base = surname.slice(0, -1);
        const last = base ? base.slice(-1).toLowerCase() : '';
        return base + ('гкхжчшщ'.includes(last) ? 'и' : 'ы');
      }
      if (low.endsWith('я')) return surname.slice(0, -1) + 'и';
      return surname;
    }
    if (/(ых|их)$/.test(low)) return surname;
    if (/(ий|ый|ой)$/.test(low)) return surname.slice(0, -2) + 'ого';
    if (low.endsWith('й')) return surname.slice(0, -1) + 'я';
    if (low.endsWith('а') || low.endsWith('я')) {
      const base = surname.slice(0, -1);
      if (low.endsWith('я')) return base + 'и';
      const last = base ? base.slice(-1).toLowerCase() : '';
      return base + ('гкхжчшщ'.includes(last) ? 'и' : 'ы');
    }
    if (low.endsWith('ь')) return surname.slice(0, -1) + 'я';
    if (/[а-яё]$/.test(low) && !'аеёиоуыэюя'.includes(low.slice(-1))) return surname + 'а';
    if (/[a-z]$/i.test(low)) return surname + 'а';
    return surname;
  }

  function declinePatronymic(patronymic, gender) {
    if (!patronymic) return '';
    const low = patronymic.toLowerCase();
    if (gender === 'female') {
      if (low.endsWith('на') || low.endsWith('а')) return patronymic.slice(0, -1) + 'ы';
      return patronymic;
    }
    if (low.endsWith('ич')) return patronymic + 'а';
    if (low.endsWith('а')) return patronymic.slice(0, -1) + 'ы';
    return /[а-яё]$/.test(low) && !'аеёиоуыэюя'.includes(low.slice(-1)) ? patronymic + 'а' : patronymic;
  }

  function splitFio(fullName) {
    const parts = String(fullName || '').trim().split(/\s+/).filter(Boolean);
    if (!parts.length) throw new ContractFillError('Пустая ФИО слушателя');
    return {
      surname: parts[0],
      name: parts[1] || '',
      patronymic: parts.slice(2).join(' ')
    };
  }

  function fioGenitive(fullName) {
    const { surname, name, patronymic } = splitFio(fullName);
    const gender = detectGender(surname, name, patronymic);
    const result = [declineSurname(surname, gender)];
    if (name) result.push(declineName(name, gender));
    if (patronymic) result.push(declinePatronymic(patronymic, gender));
    return result.join(' ');
  }

  function initials(fullName) {
    const { name, patronymic } = splitFio(fullName);
    let result = '';
    if (name) result += name[0].toUpperCase() + '.';
    if (patronymic) result += patronymic[0].toUpperCase() + '.';
    return result;
  }

  function signatureName(fullName) {
    const { surname } = splitFio(fullName);
    const ini = initials(fullName);
    return (ini + ' ' + surname).trim();
  }

  // -----------------------------------------------------------------------
  // Сумма прописью
  // -----------------------------------------------------------------------

  const UNITS_M = ['', 'один', 'два', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять'];
  const UNITS_F = ['', 'одна', 'две', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять'];
  const TEENS = [
    'десять', 'одиннадцать', 'двенадцать', 'тринадцать', 'четырнадцать',
    'пятнадцать', 'шестнадцать', 'семнадцать', 'восемнадцать', 'девятнадцать'
  ];
  const TENS = [
    '', '', 'двадцать', 'тридцать', 'сорок', 'пятьдесят',
    'шестьдесят', 'семьдесят', 'восемьдесят', 'девяносто'
  ];
  const HUNDREDS = [
    '', 'сто', 'двести', 'триста', 'четыреста',
    'пятьсот', 'шестьсот', 'семьсот', 'восемьсот', 'девятьсот'
  ];

  function plural(n, forms) {
    let m = Math.abs(n) % 100;
    if (m >= 11 && m <= 19) return forms[2];
    const last = m % 10;
    if (last === 1) return forms[0];
    if (last >= 2 && last <= 4) return forms[1];
    return forms[2];
  }

  function triadToWords(n, feminineUnits) {
    const words = [];
    const h = Math.floor(n / 100);
    const t = Math.floor(n / 10) % 10;
    const u = n % 10;
    if (h) words.push(HUNDREDS[h]);
    if (t === 1) {
      words.push(TEENS[u]);
      return words;
    }
    if (t > 1) words.push(TENS[t]);
    if (u) words.push((feminineUnits ? UNITS_F : UNITS_M)[u]);
    return words;
  }

  function intToRussianWords(n) {
    if (n === 0) return 'ноль';
    if (n < 0) return 'минус ' + intToRussianWords(-n);
    const scales = [
      [1000000000, ['миллиард', 'миллиарда', 'миллиардов'], false],
      [1000000, ['миллион', 'миллиона', 'миллионов'], false],
      [1000, ['тысяча', 'тысячи', 'тысяч'], true]
    ];
    const words = [];
    let remainder = n;
    for (const [value, forms, feminine] of scales) {
      const count = Math.floor(remainder / value);
      if (count) {
        words.push(...triadToWords(count, feminine));
        words.push(plural(count, forms));
        remainder %= value;
      }
    }
    if (remainder) words.push(...triadToWords(remainder, false));
    return words.filter(Boolean).join(' ');
  }

  function capitalizeFirst(text) {
    return text ? text.charAt(0).toUpperCase() + text.slice(1) : text;
  }

  function toKopecksNumber(amount) {
    return Math.round((Number(amount) + Number.EPSILON) * 100);
  }

  function amountToWords(amount) {
    const totalKopecks = toKopecksNumber(amount);
    const rubles = Math.floor(totalKopecks / 100);
    const kopecks = totalKopecks % 100;
    const rubWords = capitalizeFirst(intToRussianWords(rubles));
    const kopWord = plural(kopecks, ['копейка', 'копейки', 'копеек']);
    return {
      rubles: String(rubles),
      rubWords,
      kopecks: String(kopecks).padStart(2, '0'),
      kopWord
    };
  }

  function amountPhrase(amount) {
    const data = amountToWords(amount);
    const rubWord = plural(parseInt(data.rubles, 10), ['рубль', 'рубля', 'рублей']);
    return `${data.rubles} (${data.rubWords}) ${rubWord} ${data.kopecks} ${data.kopWord}`;
  }

  function formatMoneyPlain(amount) {
    const number = Number(amount);
    if (Number.isInteger(number)) return String(number);
    return number.toFixed(2).replace('.', ',');
  }

  // -----------------------------------------------------------------------
  // Названия программ
  // -----------------------------------------------------------------------

  function normalizeProgramName(value) {
    return String(value || '')
      .replace(/ё/g, 'е').replace(/Ё/g, 'Е')
      .toLowerCase()
      .replace(/^\s*\d+\.\s*/, '')
      .replace(/[«»"]/g, '')
      .replace(/[–—−]/g, '-')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/^[.,;\s]+|[.,;\s]+$/g, '');
  }

  function similarity(a, b) {
    // Коэффициент сходства (упрощённый аналог difflib.SequenceMatcher).
    if (a === b) return 1;
    if (!a.length || !b.length) return 0;
    const m = a.length;
    const n = b.length;
    const dp = new Array(n + 1);
    for (let j = 0; j <= n; j++) dp[j] = j;
    for (let i = 1; i <= m; i++) {
      let prev = dp[0];
      dp[0] = i;
      for (let j = 1; j <= n; j++) {
        const tmp = dp[j];
        dp[j] = Math.min(
          dp[j] + 1,
          dp[j - 1] + 1,
          prev + (a[i - 1] === b[j - 1] ? 0 : 1)
        );
        prev = tmp;
      }
    }
    return 1 - dp[n] / Math.max(m, n);
  }

  function matchProgramResult(programs, query) {
    const q = normalizeProgramName(query);
    if (!q) {
      return { program: null, candidates: [], ambiguous: false, message: 'Не выбрана программа' };
    }
    const norm = normalizeProgramName;

    const exact = programs.filter(p => norm(p.fullName) === q || norm(p.shortName) === q);
    if (exact.length === 1) return { program: exact[0], candidates: exact, ambiguous: false, message: '' };

    const starts = programs.filter(p => norm(p.fullName).startsWith(q));
    if (starts.length === 1) return { program: starts[0], candidates: starts, ambiguous: false, message: '' };

    const contains = programs.filter(p => {
      const full = norm(p.fullName);
      return full.includes(q) || q.includes(full);
    });
    if (contains.length === 1) return { program: contains[0], candidates: contains, ambiguous: false, message: '' };

    const scored = programs
      .map(p => ({ score: similarity(q, norm(p.fullName)), program: p }))
      .sort((a, b) => b.score - a.score);
    if (scored.length && scored[0].score >= 0.86) {
      if (scored.length === 1 || scored[0].score - scored[1].score >= 0.03) {
        return { program: scored[0].program, candidates: [scored[0].program], ambiguous: false, message: '' };
      }
    }

    let candidates = starts.length ? starts : contains;
    if (!candidates.length) candidates = scored.filter(x => x.score >= 0.6).slice(0, 8).map(x => x.program);
    if (!candidates.length) candidates = scored.slice(0, 5).map(x => x.program);
    const unique = [];
    const seen = new Set();
    for (const p of candidates) {
      if (!seen.has(p.number + '|' + p.fullName)) {
        seen.add(p.number + '|' + p.fullName);
        unique.push(p);
      }
    }
    return {
      program: null,
      candidates: unique,
      ambiguous: unique.length > 0,
      message: unique.length
        ? 'Выберите точную программу из КП'
        : 'Программа не найдена в КП'
    };
  }

  function matchProgram(programs, query) {
    const result = matchProgramResult(programs, query);
    if (!result.program) {
      const lines = result.candidates.map(p => {
        const hasPrice = p.price !== null && p.price !== '' && p.price !== undefined && Number.isFinite(Number(p.price));
        const priceText = hasPrice ? `${formatMoneyPlain(p.price)} руб.` : 'стоимость не указана';
        return `  • ${p.fullName} — ${priceText}`;
      }).join('\n');
      if (lines) {
        throw new ContractFillError(
          `Программа «${query}» не найдена однозначно в КП. Подходящие варианты:\n${lines}\n` +
          'Укажите в заявке полное название программы из КП.'
        );
      }
      throw new ContractFillError(`Программа «${query}» не найдена в КП`);
    }
    return result.program;
  }

  function resolveApplicationPrograms(programs, names) {
    const result = [];
    const seen = new Set();
    const add = p => {
      if (!p) return;
      const key = p.number + '|' + normalizeProgramName(p.fullName);
      if (seen.has(key)) return;
      seen.add(key);
      result.push(p);
    };
    for (const rawName of names || []) {
      const match = matchProgramResult(programs, rawName);
      if (match.program) {
        add(match.program);
      } else {
        for (const candidate of match.candidates || []) add(candidate);
      }
    }
    return result;
  }

  // -----------------------------------------------------------------------
  // XML/DOCX helpers
  // -----------------------------------------------------------------------

  function parseXml(text) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(text, 'application/xml');
    const error = doc.getElementsByTagName('parsererror');
    if (error && error.length) {
      throw new ContractFillError('Не удалось разобрать XML внутри документа DOCX');
    }
    return doc;
  }

  function serializeXml(doc) {
    return new XMLSerializer().serializeToString(doc);
  }

  function byTag(node, localName) {
    return Array.from(node.getElementsByTagNameNS(W_NS, localName));
  }

  function childrenByTag(node, localName) {
    const result = [];
    for (let el = node.firstChild; el; el = el.nextSibling) {
      if (el.nodeType === 1 && el.localName === localName &&
          (el.namespaceURI === W_NS || el.namespaceURI == null)) {
        result.push(el);
      }
    }
    return result;
  }

  function getRunText(run) {
    let out = '';
    for (let el = run.firstChild; el; el = el.nextSibling) {
      if (el.nodeType !== 1) continue;
      if (el.namespaceURI !== W_NS) continue;
      if (el.localName === 't') out += el.textContent || '';
      else if (el.localName === 'tab') out += '\t';
      else if (el.localName === 'br' || el.localName === 'cr') out += '\n';
    }
    return out;
  }

  function setRunText(run, newText) {
    // Оставляем w:rPr (форматирование), остальное содержимое run пересобираем.
    const rPr = childrenByTag(run, 'rPr')[0] || null;
    for (const child of Array.from(run.childNodes)) {
      if (rPr && child === rPr) continue;
      run.removeChild(child);
    }
    const doc = run.ownerDocument;
    const t = doc.createElementNS(W_NS, 'w:t');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.textContent = newText;
    run.appendChild(t);
  }

  function getRuns(paragraph) {
    // В целевых местах шаблона run'ы — прямые потомки абзаца.
    const descendants = byTag(paragraph, 'r');
    return descendants;
  }

  function getParagraphText(paragraph) {
    return getRuns(paragraph).map(getRunText).join('');
  }

  function runOffsets(paragraph) {
    const runs = getRuns(paragraph);
    let text = '';
    const spans = [];
    for (const run of runs) {
      const start = text.length;
      text += getRunText(run);
      spans.push({ start, end: text.length });
    }
    return { text, runs, spans };
  }

  function replaceRange(paragraph, start, end, newText) {
    const { text, runs, spans } = runOffsets(paragraph);
    if (start < 0 || end > text.length || start > end) {
      throw new ContractFillError(`Некорректный диапазон замены ${start}:${end} в абзаце «${text}»`);
    }
    if (start === end) {
      let target = -1;
      for (let i = 0; i < spans.length; i++) {
        if (spans[i].start <= start && start <= spans[i].end) { target = i; break; }
      }
      if (target === -1) {
        if (!runs.length) throw new ContractFillError('Не найден run для вставки');
        target = runs.length - 1;
      }
      const run = runs[target];
      const local = start - spans[target].start;
      const oldText = getRunText(run);
      setRunText(run, oldText.slice(0, local) + newText + oldText.slice(local));
      return;
    }

    let firstIdx = -1;
    let lastIdx = -1;
    for (let i = 0; i < spans.length; i++) {
      const s = spans[i].start;
      const e = spans[i].end;
      if (e > start && s < end) {
        if (firstIdx === -1) firstIdx = i;
        lastIdx = i;
      }
    }
    if (firstIdx === -1 || lastIdx === -1) {
      throw new ContractFillError(`Не удалось найти run'ы для диапазона ${start}:${end} в абзаце «${text}»`);
    }

    const firstRun = runs[firstIdx];
    const firstStart = spans[firstIdx].start;
    const localStart = Math.max(start, firstStart) - firstStart;
    const firstOld = getRunText(firstRun);
    const prefix = firstOld.slice(0, localStart);

    if (firstIdx === lastIdx) {
      const suffix = firstOld.slice(Math.max(end, firstStart) - firstStart);
      setRunText(firstRun, prefix + newText + suffix);
      return;
    }

    setRunText(firstRun, prefix + newText);
    for (let i = firstIdx + 1; i < lastIdx; i++) setRunText(runs[i], '');
    const lastRun = runs[lastIdx];
    const lastStart = spans[lastIdx].start;
    const lastEnd = spans[lastIdx].end;
    const localEnd = Math.min(end, lastEnd) - lastStart;
    setRunText(lastRun, getRunText(lastRun).slice(localEnd));
  }

  function setParagraphText(paragraph, newText) {
    const { text, runs } = runOffsets(paragraph);
    if (!runs.length) throw new ContractFillError('В абзаце нет run для замены текста');
    replaceRange(paragraph, 0, text.length, newText);
  }

  function setValueAfterLabel(paragraph, label, remainder) {
    const text = getParagraphText(paragraph);
    if (!text.startsWith(label)) {
      throw new ContractFillError(`Абзац не начинается с метки «${label}»: «${text}»`);
    }
    replaceRange(paragraph, label.length, text.length, remainder);
  }

  function cellText(cell) {
    const paragraphs = byTag(cell, 'p');
    return paragraphs.map(getParagraphText).join('\n');
  }

  function tableRows(table) {
    return childrenByTag(table, 'tr').map(tr => childrenByTag(tr, 'tc'));
  }

  function findParagraph(doc, predicate, description) {
    const paragraphs = byTag(doc, 'p');
    for (const p of paragraphs) {
      if (predicate(getParagraphText(p))) return p;
    }
    throw new ContractFillError(`В шаблоне не найден абзац: ${description}`);
  }

  function extractTemplateNumberFromDoc(doc) {
    const p = findParagraph(doc, t => t.trim().startsWith('ДОГОВОР №'), 'заголовок с номером договора');
    const m = getParagraphText(p).match(/ДОГОВОР\s*№\s*(\S+)/);
    if (!m) throw new ContractFillError('Не удалось определить номер договора из шаблона');
    return m[1];
  }

  function extractTemplateDateFromDoc(doc) {
    const p = findParagraph(
      doc,
      t => t.includes('Санкт-Петербург') && /\d{1,2}\.\d{2}\.\d{4}/.test(t),
      'дата договора'
    );
    const m = getParagraphText(p).match(/(\d{1,2})\.(\d{2})\.(\d{4})/);
    if (!m) throw new ContractFillError('Не удалось определить дату договора из шаблона');
    return { day: Number(m[1]), month: Number(m[2]), year: Number(m[3]) };
  }

  async function readTemplateInfo(templateArrayBuffer) {
    const zip = await JSZip.loadAsync(templateArrayBuffer);
    const file = zip.file('word/document.xml');
    if (!file) throw new ContractFillError('В шаблоне не найден word/document.xml');
    const doc = parseXml(await file.async('string'));
    const issues = [];
    let number = '';
    let date = null;
    try {
      number = extractTemplateNumberFromDoc(doc);
    } catch (e) {
      issues.push({
        source: 'Шаблон',
        message: 'В шаблоне не удалось определить номер договора — укажите его вручную или он будет пропущен.'
      });
    }
    try {
      date = extractTemplateDateFromDoc(doc);
    } catch (e) {
      issues.push({
        source: 'Шаблон',
        message: 'В шаблоне не удалось определить дату договора — укажите её вручную или она будет пропущена.'
      });
    }
    return { number, date, issues };
  }

  // -----------------------------------------------------------------------
  // Чтение КП
  // -----------------------------------------------------------------------

  async function readProgramsFromDocx(arrayBuffer) {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const file = zip.file('word/document.xml');
    if (!file) throw new ContractFillError('В КП не найден word/document.xml');
    const doc = parseXml(await file.async('string'));
    const issues = [];
    const programs = [];
    const tables = byTag(doc, 'tbl');
    let table = null;
    for (const t of tables) {
      const rows = tableRows(t);
      if (!rows.length || rows[0].length < 4) continue;
      const header = rows[0].map(cellText).join(' ').toLowerCase();
      if (header.includes('наименование программы') && header.includes('стоимост')) {
        table = t;
        break;
      }
    }
    if (!table) {
      issues.push({
        source: 'КП',
        message: 'В файле КП не найдена таблица программ — список программ пуст, данные о программах и стоимости будут пропущены.'
      });
      programs.issues = issues;
      return programs;
    }

    const rows = tableRows(table);
    for (let i = 1; i < rows.length; i++) {
      const cells = rows[i];
      if (cells.length < 4) continue;
      const number = cellText(cells[0]).trim();
      const shortName = cellText(cells[1]).replace(/\s+/g, ' ').trim();
      const fullName = cellText(cells[2]).replace(/\s+/g, ' ').trim();
      let priceRaw = cellText(cells[3]).replace(/\u00a0/g, ' ').replace(/\s+/g, '').trim();
      if (!fullName && !priceRaw) continue;
      if (!fullName) {
        issues.push({
          source: 'КП',
          message: `Строка ${i + 1} таблицы КП: не указано наименование программы — строка пропущена.`
        });
        continue;
      }
      if (!/\d/.test(priceRaw)) {
        issues.push({
          source: 'КП',
          message: `Строка ${i + 1} таблицы КП («${fullName}»): не указана стоимость — программа загружена без стоимости, в договоре стоимость будет пропущена.`
        });
        programs.push({ number, shortName, fullName, price: null });
        continue;
      }
      priceRaw = priceRaw.replace(',', '.').replace(/[^\d.]/g, '');
      const price = Number(priceRaw);
      if (!Number.isFinite(price)) {
        issues.push({
          source: 'КП',
          message: `Строка ${i + 1} таблицы КП («${fullName}»): не удалось разобрать стоимость «${priceRaw}» — программа загружена без стоимости, в договоре стоимость будет пропущена.`
        });
        programs.push({ number, shortName, fullName, price: null });
        continue;
      }
      programs.push({ number, shortName, fullName, price });
    }
    if (!programs.length) {
      issues.push({
        source: 'КП',
        message: 'В файле КП не найдено ни одной программы — данные о программах и стоимости будут пропущены.'
      });
    }
    programs.issues = issues;
    return programs;
  }

  // -----------------------------------------------------------------------
  // Чтение заявки XLSX
  // -----------------------------------------------------------------------

  function pad2(value) {
    return String(value).padStart(2, '0');
  }

  function formatDateValue(cell) {
    if (!cell || cell.v == null || cell.v === '') return '';
    const v = cell.v;
    if (v instanceof Date && !Number.isNaN(v.getTime())) {
      return `${pad2(v.getDate())}.${pad2(v.getMonth() + 1)}.${v.getFullYear()}`;
    }
    if (typeof v === 'number') {
      const isDateFormat = cell.z && /[ymd]/i.test(String(cell.z));
      const isPlausibleSerial = v > 20000 && v < 80000;
      if (isDateFormat || isPlausibleSerial) {
        try {
          const parsed = XLSX.SSF.parse_date_code(v);
          if (parsed && parsed.y) return `${pad2(parsed.d)}.${pad2(parsed.m)}.${parsed.y}`;
        } catch (e) { /* fall through */ }
      }
      return String(v);
    }
    const text = String(v).trim();
    let m = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+\d{1,2}:\d{2}.*)?$/);
    if (m) return `${pad2(Number(m[1]))}.${pad2(Number(m[2]))}.${m[3]}`;
    m = text.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?$/);
    if (m) return `${m[3]}.${m[2]}.${m[1]}`;
    return text;
  }

  function formatSnilsCell(cell) {
    if (!cell || cell.v == null) return '';
    let digits;
    if (typeof cell.v === 'number') {
      digits = String(Math.trunc(cell.v));
    } else {
      const text = String(cell.v).trim();
      const d = text.replace(/\D/g, '');
      if (d.length !== 11) return text;
      digits = d;
    }
    if (digits.length === 10) digits = '0' + digits;
    if (digits.length === 11) {
      return `${digits.slice(0, 3)}-${digits.slice(3, 6)}-${digits.slice(6, 9)} ${digits.slice(9, 11)}`;
    }
    return String(cell.v).trim();
  }

  function parsePassport(raw) {
    const text = String(raw || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();

    let mSeries = text.match(/сери[яю]\s*[:№]?\s*(\d{4})/i);
    let mNumber = text.match(/№\s*(\d{6})/);
    let mPair = null;
    if (!mSeries || !mNumber) {
      mPair = text.match(/(?:^|\D)(\d{4})\s*(?:№\s*)?(\d{6})(?!\d)/);
    }
    let series = '';
    let number = '';
    if (mSeries && mNumber) {
      series = mSeries[1];
      number = mNumber[1];
    } else if (mPair) {
      series = mPair[1];
      number = mPair[2];
    } else if (mSeries) {
      series = mSeries[1];
    } else if (mNumber) {
      number = mNumber[1];
    }

    const mIssue = text.match(/(?:выдан[а]?)?\s*(\d{1,2}\.\d{1,2}\.\d{4})/i);
    const issueDate = mIssue
      ? formatDateValue({ v: mIssue[1] })
      : '';

    const mCode = text.match(/код\s+подразделени[я]\s*[:№]?\s*(\d{3}[- ]?\d{3})/i);
    let code = mCode ? mCode[1].replace(/\s+/g, '-') : '';
    if (code && !code.includes('-') && code.length === 6) code = code.slice(0, 3) + '-' + code.slice(3);

    let issuedBy = '';
    if (text && mIssue) {
      const end = mCode ? mCode.index : text.length;
      issuedBy = text
        .slice(mIssue.index + mIssue[0].length, end)
        .replace(/^[\s,;.]+|[\s,;.]+$/g, '');
    }
    if (!issuedBy && text) {
      const mIssued = text.match(/выдан[а]?\s+(.+?)(?=,?\s*код\s+подразделени|$)/i);
      if (mIssued) issuedBy = mIssued[1].replace(/^[\s,;.]+|[\s,;.]+$/g, '');
    }

    return {
      series,
      number,
      issuedBy,
      issueDate,
      departmentCode: code,
      get seriesAndNumber() {
        const parts = [];
        if (this.series) parts.push(`серия ${this.series}`);
        if (this.number) parts.push(`№ ${this.number}`);
        return parts.join(' ');
      }
    };
  }

  function parseListenersFromXlsx(arrayBuffer, sheetName) {
    const issues = [];
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array', cellNF: true, cellDates: false });
    const chosenSheetName = sheetName && wb.Sheets[sheetName] ? sheetName : wb.SheetNames[0];
    const ws = chosenSheetName ? wb.Sheets[chosenSheetName] : null;
    const result = {
      listeners: [],
      programNames: [],
      sheetNames: wb.SheetNames || [],
      sheetName: chosenSheetName || null,
      issues
    };
    if (!ws) {
      issues.push({ source: 'Заявка', message: 'В файле заявки нет листов — слушатели не загружены.' });
      return result;
    }

    const range = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const maxRow = range.e.r + 1;
    const maxCol = range.e.c + 1;

    function cellAt(row, col) {
      return ws[XLSX.utils.encode_cell({ r: row - 1, c: col - 1 })] || null;
    }
    function valueAt(row, col) {
      const cell = cellAt(row, col);
      return cell ? cell.v : null;
    }
    function stringAt(row, col) {
      const cell = cellAt(row, col);
      if (!cell || cell.v == null) return '';
      if (typeof cell.v === 'string') return cell.v.trim();
      if (typeof cell.w === 'string' && cell.w.trim()) return cell.w.trim();
      if (cell.v instanceof Date) return formatDateValue(cell);
      return String(cell.v).trim();
    }

    let headerRow = null;
    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      let hints = 0;
      let hasFio = false;
      for (let c = 1; c <= maxCol; c++) {
        const text = stringAt(r, c).toLowerCase();
        if (!text) continue;
        if (text === 'фио' || text.startsWith('фио ')) hasFio = true;
        if (text.includes('фио')) hints++;
        if (text.includes('дата рождения')) hints++;
        if (text.includes('снилс')) hints++;
        if (text.includes('паспортные данные')) hints++;
        if (text.includes('программа')) hints++;
      }
      if (hasFio || hints >= 2) {
        headerRow = r;
        break;
      }
    }
    if (!headerRow) {
      issues.push({ source: 'Заявка', message: 'В заявке не найдена строка заголовков (ФИО / Дата рождения) — слушатели не загружены.' });
      return result;
    }

    const headers = {};
    for (let c = 1; c <= maxCol; c++) {
      const title = stringAt(headerRow, c).replace(/\s+/g, ' ').toLowerCase();
      if (title) headers[title] = c;
    }
    function findColumn(...names) {
      for (const name of names) {
        for (const [title, col] of Object.entries(headers)) {
          if (title === name || title.startsWith(name)) return col;
        }
      }
      return null;
    }

    const cFio = findColumn('фио');
    const cBirth = findColumn('дата рождения');
    const cSnils = findColumn('снилс');
    const cPosition = findColumn('должность');
    const cProgram = findColumn('выберите программу', 'программа');
    const cCheck = findColumn('дата проверки знаний');
    const cPassport = findColumn('паспортные данные');
    const cEmail = findColumn('эл. почта', 'электронная почта', 'email');

    const requiredColumns = [
      { title: 'ФИО', col: cFio },
      { title: 'Дата рождения', col: cBirth },
      { title: 'СНИЛС', col: cSnils },
      { title: 'Паспортные данные', col: cPassport },
      { title: 'Программа', col: cProgram }
    ];
    for (const item of requiredColumns) {
      if (!item.col) {
        issues.push({
          source: 'Заявка',
          message: `В заявке не найдена колонка «${item.title}» — эти данные будут пропущены в договоре.`
        });
      }
    }

    let orgName = '';
    let orgInn = '';
    for (let r = 1; r < headerRow; r++) {
      const label = stringAt(r, 2).toLowerCase();
      const val = stringAt(r, 3);
      if (label.includes('наименование организации') && val) orgName = val;
      if (label.includes('инн организации') && val) orgInn = val;
    }

    const listeners = [];
    const contractFieldCols = [cFio, cBirth, cSnils, cProgram, cPassport].filter(Boolean);
    for (let r = headerRow + 1; r <= maxRow; r++) {
      const hasAnyData = contractFieldCols.some(col => {
        const v = valueAt(r, col);
        return v != null && String(v).trim() !== '';
      });
      if (!hasAnyData) continue;

      const fioRaw = cFio ? valueAt(r, cFio) : null;
      const fullName = fioRaw == null ? '' : String(fioRaw).replace(/\s+/g, ' ').trim();
      const programRaw = cProgram ? stringAt(r, cProgram) : '';
      const passportRaw = cPassport ? valueAt(r, cPassport) : null;
      const passport = parsePassport(passportRaw);
      const birthDate = cBirth ? formatDateValue(cellAt(r, cBirth)) : '';
      const snils = cSnils ? formatSnilsCell(cellAt(r, cSnils)) : '';

      const missing = [];
      if (!fullName) missing.push('ФИО');
      if (!birthDate) missing.push('дата рождения');
      if (!snils) missing.push('СНИЛС');
      if (!passport.series || !passport.number || !passport.issuedBy || !passport.issueDate || !passport.departmentCode) {
        missing.push('паспортные данные');
      }
      if (!programRaw) missing.push('программа');
      if (missing.length) {
        const who = fullName ? ` (${fullName})` : '';
        issues.push({
          source: 'Заявка',
          message: `Строка ${r} заявки${who}: не хватает данных — ${missing.join(', ')}.`
        });
      }

      listeners.push({
        rowNumber: r,
        fullName,
        birthDate,
        snils,
        position: cPosition ? stringAt(r, cPosition) : '',
        programRaw,
        knowledgeCheckDate: cCheck ? formatDateValue(cellAt(r, cCheck)) : '',
        passport,
        email: cEmail ? stringAt(r, cEmail) : '',
        organization: orgName,
        organizationInn: orgInn
      });
    }
    if (!listeners.length) {
      issues.push({ source: 'Заявка', message: 'В заявке не найдено ни одного заполненного слушателя.' });
    }

    // Собираем список программ из заявки: из выбранных значений слушателей
    // и из локальных именованных диапазонов (например, «Список» на листе программ).
    const programNames = [];
    const seenProgramNames = new Set();
    const headerLike = new Set([
      'фио', 'снилс', 'должность', 'дата рождения', 'дата проверки знаний',
      'паспортные данные', 'эл. почта', 'наименование организации', 'инн организации'
    ]);
    function addProgramName(raw) {
      if (raw == null) return;
      const name = String(raw).replace(/\s+/g, ' ').trim();
      if (!name || name.length < 4) return;
      const low = name.toLowerCase();
      if (headerLike.has(low)) return;
      if (low.startsWith('выберите программу') || low.includes('наименование программы') ||
          low.includes('сокращенное наименование') || low.startsWith('стоимость обучения')) return;
      const key = normalizeProgramName(name);
      if (!key || seenProgramNames.has(key)) return;
      seenProgramNames.add(key);
      programNames.push(name);
    }

    for (const listener of listeners) addProgramName(listener.programRaw);

    const definedNames = wb.Workbook && Array.isArray(wb.Workbook.Names) ? wb.Workbook.Names : [];
    for (const defined of definedNames) {
      const ref = defined && defined.Ref ? String(defined.Ref) : '';
      if (!ref || ref.includes('[')) continue;
      const m = ref.match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
      if (!m) continue;
      const nameSheet = (m[1] ? m[1].replace(/''/g, "'") : m[2]).trim();
      const targetSheet = wb.Sheets[nameSheet];
      if (!targetSheet) continue;
      try {
        const nameRange = XLSX.utils.decode_range(m[3].replace(/\$/g, ''));
        const rStart = Math.max(nameRange.s.r, 0);
        const rEnd = Math.min(nameRange.e.r, 5000);
        const cStart = Math.max(nameRange.s.c, 0);
        const cEnd = Math.min(nameRange.e.c, 100);
        for (let r = rStart; r <= rEnd; r++) {
          for (let c = cStart; c <= cEnd; c++) {
            const cell = targetSheet[XLSX.utils.encode_cell({ r, c })];
            if (cell && typeof cell.v === 'string' && cell.v.trim()) addProgramName(cell.v);
          }
        }
      } catch (e) { /* некорректный диапазон пропускаем */ }
    }

    result.listeners = listeners;
    result.programNames = programNames;
    return result;
  }

  // -----------------------------------------------------------------------
  // Заполнение договора
  // -----------------------------------------------------------------------

  function parseCliDate(text) {
    if (!text) return null;
    const t = String(text).trim();
    let m = t.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (m) return { day: Number(m[1]), month: Number(m[2]), year: Number(m[3]) };
    m = t.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) return { day: Number(m[3]), month: Number(m[2]), year: Number(m[1]) };
    throw new ContractFillError(`Дата должна быть в формате ДД.ММ.ГГГГ или ГГГГ-ММ-ДД: «${text}»`);
  }

  function formatDateDotted(d) {
    return `${pad2(d.day)}.${pad2(d.month)}.${d.year}`;
  }

  function formatDateLong(d) {
    return `${d.day} ${MONTHS_GENITIVE[d.month - 1]} ${d.year}`;
  }

  function incrementContractNumber(number, offset) {
    if (!number) return '';
    if (!offset) return number;
    const m = String(number).match(/(\d+)$/);
    if (!m) return `${number}-${offset + 1}`;
    const digits = m[1];
    const next = String(parseInt(digits, 10) + offset).padStart(digits.length, '0');
    return number.slice(0, m.index) + next + number.slice(m.index + digits.length);
  }

  function removeElement(el) {
    if (el && el.parentNode) el.parentNode.removeChild(el);
  }

  function removeAllHighlights(doc) {
    const nodes = byTag(doc, 'highlight');
    for (const node of nodes) removeElement(node);
  }

  async function fillContractDocx(templateArrayBuffer, listener, programsInput, options) {
    const opts = Object.assign({
      contractNumber: undefined,
      contractDate: undefined,
      keepHighlights: false,
      outputType: 'blob',
      returnReport: false
    }, options || {});

    const programs = (Array.isArray(programsInput) ? programsInput : [programsInput]).filter(Boolean);
    const listenerData = listener || {};
    const fullName = String(listenerData.fullName || '').trim();
    const hasFullName = Boolean(fullName);
    const birthDate = String(listenerData.birthDate || '').trim();
    const snils = String(listenerData.snils || '').trim();
    const passport = listenerData.passport || {};
    const rowNumber = listenerData.rowNumber || null;
    const rowRef = rowNumber ? `в заявке, строка ${rowNumber},` : 'в заявке';

    const report = { skipped: [] };
    function addSkip(clause, data, reason) {
      report.skipped.push({ clause, data, reason });
    }

    const hasPrice = program => program && program.price !== '' && program.price != null &&
      Number.isFinite(Number(program.price));

    const zip = await JSZip.loadAsync(templateArrayBuffer);
    const file = zip.file('word/document.xml');
    if (!file) throw new ContractFillError('В шаблоне не найден word/document.xml');
    const xmlText = await file.async('string');
    const doc = parseXml(xmlText);

    let templateNumber = '';
    let templateDate = null;
    try { templateNumber = extractTemplateNumberFromDoc(doc); } catch (e) { /* нет данных в шаблоне */ }
    try { templateDate = extractTemplateDateFromDoc(doc); } catch (e) { /* нет данных в шаблоне */ }

    const hasOwn = (obj, key) => Object.prototype.hasOwnProperty.call(obj, key);
    const contractNumber = hasOwn(opts, 'contractNumber')
      ? String(opts.contractNumber == null ? '' : opts.contractNumber).trim()
      : templateNumber;
    let contractDate = hasOwn(opts, 'contractDate') ? opts.contractDate : templateDate;
    if (!contractDate || !Number.isFinite(Number(contractDate.day)) ||
        !Number.isFinite(Number(contractDate.month)) || !Number.isFinite(Number(contractDate.year))) {
      contractDate = null;
    }
    const hasContractDate = Boolean(contractDate);

    let genitiveFio = '';
    let sig = '';
    if (hasFullName) {
      try { genitiveFio = fioGenitive(fullName); } catch (e) { genitiveFio = fullName; }
      try { sig = signatureName(fullName); } catch (e) { sig = fullName; }
    }

    const totalAvailable = programs.length > 0 && programs.every(hasPrice);
    const totalKopecks = totalAvailable
      ? programs.reduce((sum, p) => sum + toKopecksNumber(p.price), 0)
      : 0;
    const phrase = totalAvailable ? amountPhrase(totalKopecks / 100) : '';
    const dateDotted = hasContractDate ? formatDateDotted(contractDate) : '';
    const dateLong = hasContractDate ? formatDateLong(contractDate) : '';

    // 1. Заголовок: номер договора.
    {
      let titleReason = '';
      try {
        const p = findParagraph(doc, t => t.trim().startsWith('ДОГОВОР №'), 'заголовок договора');
        const text = getParagraphText(p);
        const m = text.match(/ДОГОВОР\s*№\s*(\S+)/d);
        if (!m) {
          titleReason = 'в шаблоне не найден номер в строке «ДОГОВОР №»';
        } else {
          replaceRange(p, m.indices[1][0], m.indices[1][1], contractNumber);
          if (!contractNumber) {
            titleReason = hasOwn(opts, 'contractNumber') ? 'номер не указан' : 'номер не найден в шаблоне';
          }
        }
      } catch (e) {
        titleReason = 'в шаблоне не найден заголовок «ДОГОВОР №»';
      }
      if (titleReason) {
        if (titleReason.startsWith('в шаблоне') && !contractNumber) {
          titleReason += hasOwn(opts, 'contractNumber')
            ? '; номер не указан'
            : '; номер не найден в шаблоне';
        }
        addSkip('Заголовок договора (номер)', 'Номер договора', titleReason);
      }
    }

    // 2. Дата договора в шапке.
    {
      let dateReason = '';
      try {
        const p = findParagraph(
          doc,
          t => t.includes('Санкт-Петербург') && /\d{1,2}\.\d{2}\.\d{4}/.test(t),
          'строка с датой договора'
        );
        const text = getParagraphText(p);
        const m = text.match(/\d{1,2}\.\d{2}\.\d{4}/d);
        if (!m) {
          dateReason = 'в шаблоне не найден шаблон даты';
        } else {
          replaceRange(p, m.indices[0][0], m.indices[0][1], dateDotted);
          if (!hasContractDate) {
            dateReason = hasOwn(opts, 'contractDate') ? 'дата не указана' : 'дата не найдена в шаблоне';
          }
        }
      } catch (e) {
        dateReason = 'в шаблоне не найдена строка «Санкт-Петербург … дата»';
        if (!hasContractDate && hasOwn(opts, 'contractDate')) dateReason += '; дата не указана';
      }
      if (dateReason) addSkip('Шапка договора (дата)', 'Дата договора', dateReason);
    }

    // 3. Преамбула: ФИО заказчика в родительном падеже.
    {
      let preambleReason = '';
      try {
        const p = findParagraph(doc, t => t.includes('заключили настоящий Договор'), 'преамбула договора');
        const text = getParagraphText(p);
        const m = text.match(/(Устава,\s*и\s+)(.+?)(\s+именуемое\s+в\s+дальнейшем)/d);
        if (!m) {
          preambleReason = 'в шаблоне не найден текст для подстановки ФИО';
        } else {
          replaceRange(p, m.indices[2][0], m.indices[2][1], genitiveFio);
          if (!hasFullName) preambleReason = `${rowRef} не заполнено ФИО`;
        }
      } catch (e) {
        preambleReason = 'в шаблоне не найден абзац преамбулы';
      }
      if (preambleReason) {
        let reason = preambleReason;
        if (!hasFullName && !reason.includes('не заполнено ФИО')) {
          reason += `; ${rowRef} не заполнено ФИО`;
        }
        addSkip('Преамбула договора (ФИО заказчика)', 'ФИО заказчика', reason);
      }
    }

    // 4. Пункт 4.1: цена договора.
    {
      let template41Reason = '';
      try {
        const p = findParagraph(
          doc,
          t => t.trim().startsWith('4.1.') && t.includes('Цена договора составляет'),
          'пункт 4.1'
        );
        const text = getParagraphText(p);
        const m = text.match(/(4\.1\.\s*Цена договора составляет\s+)(.+?)\s*$/d);
        if (!m) {
          template41Reason = 'в шаблоне не найден шаблон пункта 4.1';
        } else {
          replaceRange(p, m.indices[2][0], m.indices[2][1], phrase);
        }
      } catch (e) {
        template41Reason = 'в шаблоне не найден пункт 4.1';
      }
      if (template41Reason || !totalAvailable) {
        const parts = [];
        if (template41Reason) parts.push(template41Reason);
        if (!totalAvailable) {
          parts.push(programs.length ? 'в КП не указана стоимость одной из программ' : 'не выбрана программа для обучения');
        }
        addSkip('Пункт 4.1 «Цена договора»', 'Стоимость обучения', parts.join('; '));
      }
    }

    // 5. Приложение № 1: номер и дата договора.
    {
      let appendixHeaderTemplateMissing = false;
      try {
        const p = findParagraph(doc, t => t.includes('к Договору №') && t.includes('от'), 'шапка приложения № 1');
        const text = getParagraphText(p);
        const m = text.match(/(к\s+Договору\s*№\s*)(\S+)(\s+от\s+)(.+?)(\s+г\.?)\s*$/d);
        if (!m) {
          appendixHeaderTemplateMissing = true;
          addSkip('Шапка Приложения № 1 (номер и дата договора)', 'Номер и дата договора', 'в шаблоне не найден шаблон шапки приложения № 1');
        } else {
          // Справа налево, чтобы не сбить смещения.
          replaceRange(p, m.indices[4][0], m.indices[4][1], dateLong);
          replaceRange(p, m.indices[2][0], m.indices[2][1], contractNumber);
        }
      } catch (e) {
        appendixHeaderTemplateMissing = true;
        addSkip('Шапка Приложения № 1 (номер и дата договора)', 'Номер и дата договора', 'в шаблоне не найдена шапка приложения № 1');
      }
      if (!contractNumber) {
        addSkip(
          'Шапка Приложения № 1 (номер договора)',
          'Номер договора',
          appendixHeaderTemplateMissing && !hasOwn(opts, 'contractNumber')
            ? 'номер не найден в шаблоне'
            : 'номер не указан'
        );
      }
      if (!hasContractDate) {
        addSkip(
          'Шапка Приложения № 1 (дата договора)',
          'Дата договора',
          appendixHeaderTemplateMissing && !hasOwn(opts, 'contractDate')
            ? 'дата не найдена в шаблоне'
            : 'дата не указана'
        );
      }
    }

    // 6. Реквизиты сторон.
    const tables = byTag(doc, 'tbl');
    let reqTable = null;
    for (const t of tables) {
      const rows = tableRows(t);
      if (rows.length >= 1 && rows[0].length >= 2) {
        const left = cellText(rows[0][0]).trim();
        const right = cellText(rows[0][1]).trim();
        if (left.startsWith('Исполнитель') && right.startsWith('Заказчик')) {
          reqTable = { table: t, rows };
          break;
        }
      }
    }
    if (!reqTable) {
      addSkip('Реквизиты сторон (таблица)', 'ФИО, паспорт, СНИЛС, дата рождения', 'в шаблоне не найдена таблица «Адреса и реквизиты сторон»');
    } else {
      const customerCell = reqTable.rows[0][1];
      if (!customerCell) {
        addSkip('Реквизиты сторон (блок заказчика)', 'ФИО, паспорт, СНИЛС, дата рождения', 'в шаблоне не найден блок «Заказчик»');
      } else {
        let paras = byTag(customerCell, 'p');
        const labelIdx = paras.findIndex(p => getParagraphText(p).trim().startsWith('Заказчик:'));
        if (labelIdx === -1) {
          addSkip('Реквизиты сторон — ФИО заказчика', 'ФИО заказчика', 'в таблице реквизитов не найден блок «Заказчик:»');
        } else {
          const fioPara = paras.slice(labelIdx + 1).find(p => {
            const t = getParagraphText(p).trim();
            return t && !KNOWN_LABELS.some(lbl => t.startsWith(lbl));
          });
          if (!fioPara) {
            addSkip('Реквизиты сторон — ФИО заказчика', 'ФИО заказчика', 'в реквизитах заказчика не найден абзац с ФИО');
          } else {
            try { setParagraphText(fioPara, fullName); } catch (e) {
              addSkip('Реквизиты сторон — ФИО заказчика', 'ФИО заказчика', 'в шаблоне не удалось заменить ФИО');
            }
            if (!hasFullName) {
              addSkip('Реквизиты сторон — ФИО заказчика', 'ФИО заказчика', `${rowRef} не заполнено ФИО`);
            }
          }
        }

        const pSeries = String(passport.series || '').trim();
        const pNumber = String(passport.number || '').trim();
        const pSeriesNumber = [
          pSeries ? `серия ${pSeries}` : '',
          pNumber ? `№ ${pNumber}` : ''
        ].filter(Boolean).join(' ');
        const pIssuedBy = String(passport.issuedBy || '').trim();
        const pIssueDate = String(passport.issueDate || '').trim();
        const pCode = String(passport.departmentCode || '').trim();

        const seen = {
          series: false, issuedBy: false, issueDate: false,
          code: false, snils: false, birth: false
        };
        paras = byTag(customerCell, 'p');
        let idx = 0;
        while (idx < paras.length) {
          const p = paras[idx];
          const stripped = getParagraphText(p).trimStart();
          try {
            if (stripped.startsWith('Серия и номер:')) {
              seen.series = true;
              setValueAfterLabel(p, 'Серия и номер:', pSeriesNumber ? ' ' + pSeriesNumber : ' ');
            } else if (stripped.startsWith('Кем выдан:')) {
              seen.issuedBy = true;
              setValueAfterLabel(p, 'Кем выдан:', pIssuedBy ? ' ' + pIssuedBy : ' ');
              if (idx + 1 < paras.length) {
                const nxt = paras[idx + 1];
                const nxtText = getParagraphText(nxt).trim();
                if (nxtText && !KNOWN_LABELS.some(lbl => nxtText.startsWith(lbl))) {
                  removeElement(nxt);
                  paras.splice(idx + 1, 1);
                }
              }
            } else if (stripped.startsWith('Дата выдачи:')) {
              seen.issueDate = true;
              setValueAfterLabel(p, 'Дата выдачи:', pIssueDate ? ' ' + pIssueDate : ' ');
            } else if (stripped.startsWith('Код подразделения')) {
              seen.code = true;
              setValueAfterLabel(p, 'Код подразделения', pCode ? ' ' + pCode : ' ');
            } else if (stripped.startsWith('СНИЛС')) {
              seen.snils = true;
              setValueAfterLabel(p, 'СНИЛС', snils ? ' ' + snils : ' ');
            } else if (stripped.startsWith('Дата рождения:')) {
              seen.birth = true;
              setValueAfterLabel(p, 'Дата рождения:', birthDate ? ' ' + birthDate : ' ');
            }
          } catch (e) {
            addSkip('Реквизиты сторон', 'Данные заказчика', 'в шаблоне не удалось заменить строку реквизитов');
          }
          idx++;
        }

        const reqChecks = [
          {
            key: 'series', value: Boolean(pSeries && pNumber),
            clause: 'Реквизиты сторон — «Серия и номер»', data: 'Серия и номер паспорта',
            templateLabel: 'Серия и номер:',
            missingReason: !pSeries && !pNumber
              ? 'не заполнены серия и номер паспорта'
              : (!pSeries ? 'не указана серия паспорта' : 'не указан номер паспорта')
          },
          {
            key: 'issuedBy', value: Boolean(pIssuedBy),
            clause: 'Реквизиты сторон — «Кем выдан»', data: 'Кем выдан паспорт',
            templateLabel: 'Кем выдан:', missingReason: 'не заполнено поле «Кем выдан» паспорта'
          },
          {
            key: 'issueDate', value: Boolean(pIssueDate),
            clause: 'Реквизиты сторон — «Дата выдачи»', data: 'Дата выдачи паспорта',
            templateLabel: 'Дата выдачи:', missingReason: 'не заполнена дата выдачи паспорта'
          },
          {
            key: 'code', value: Boolean(pCode),
            clause: 'Реквизиты сторон — «Код подразделения»', data: 'Код подразделения',
            templateLabel: 'Код подразделения', missingReason: 'не указан код подразделения'
          },
          {
            key: 'snils', value: Boolean(snils),
            clause: 'Реквизиты сторон — «СНИЛС»', data: 'СНИЛС',
            templateLabel: 'СНИЛС', missingReason: 'не заполнен СНИЛС'
          },
          {
            key: 'birth', value: Boolean(birthDate),
            clause: 'Реквизиты сторон — «Дата рождения»', data: 'Дата рождения',
            templateLabel: 'Дата рождения:', missingReason: 'не заполнена дата рождения'
          }
        ];
        for (const check of reqChecks) {
          if (!seen[check.key]) {
            let reason = `в шаблоне не найдена строка «${check.templateLabel}»`;
            if (!check.value) reason += `; ${rowRef} ${check.missingReason}`;
            addSkip(check.clause, check.data, reason);
          } else if (!check.value) {
            addSkip(check.clause, check.data, `${rowRef} ${check.missingReason}`);
          }
        }

        // Подпись заказчика в таблице реквизитов.
        if (reqTable.rows.length > 1 && reqTable.rows[1].length > 1) {
          let sigFound = false;
          for (const p of byTag(reqTable.rows[1][1], 'p')) {
            const text = getParagraphText(p);
            if (text.includes('/')) {
              const m = text.match(/(\/[^/]*?)([А-ЯЁ]\.\s*[А-ЯЁ]\.\s*[А-ЯЁ][а-яёА-ЯЁ-]+)(\s*\/)/du);
              if (m) {
                try {
                  replaceRange(p, m.indices[2][0], m.indices[2][1], sig);
                  sigFound = true;
                } catch (e) {
                  addSkip('Реквизиты сторон — подпись заказчика', 'ФИО (инициалы)', 'в шаблоне не удалось заменить подпись');
                  sigFound = true;
                }
                break;
              }
            }
          }
          if (!hasFullName) {
            addSkip('Реквизиты сторон — подпись заказчика', 'ФИО (инициалы)', `${rowRef} не заполнено ФИО`);
          } else if (!sigFound) {
            addSkip('Реквизиты сторон — подпись заказчика', 'ФИО (инициалы)', 'в шаблоне не найдена подпись заказчика');
          }
        } else {
          addSkip('Реквизиты сторон — подпись заказчика', 'ФИО (инициалы)', 'в шаблоне не найден блок подписи заказчика');
        }
      }
    }

    // 7. Приложение № 1: таблица расчёта стоимости.
    let calcTable = null;
    for (const t of tables) {
      const rows = tableRows(t);
      if (rows.length >= 4 && rows[1] && rows[1].length >= 5) {
        const header = rows[1].map(cellText).join(' ').toLowerCase();
        if (header.includes('наименование программы') && header.includes('стоимость')) {
          calcTable = { table: t, rows };
          break;
        }
      }
    }
    if (!calcTable) {
      addSkip('Приложение № 1 — таблица «Расчет стоимости договора»', 'Программы и стоимость', 'в шаблоне не найдена таблица расчёта стоимости договора');
    } else {
      let dataRowIdx = -1;
      for (let ri = 2; ri < calcTable.rows.length; ri++) {
        const cells = calcTable.rows[ri];
        if (!cells || cells.length < 5) continue;
        if (cellText(cells[1]).trim() && !cellText(cells[0]).trim().startsWith('Итого')) {
          dataRowIdx = ri;
          break;
        }
      }
      if (dataRowIdx === -1) {
        addSkip('Приложение № 1, строки программ', 'Программы и стоимость', 'в таблице расчёта стоимости не найдена строка с программой');
      } else {
        const trs = childrenByTag(calcTable.table, 'tr');
        const dataTr = trs[dataRowIdx];
        let totalTr = null;
        for (const tr of trs) {
          for (const cell of childrenByTag(tr, 'tc')) {
            for (const p of byTag(cell, 'p')) {
              if (getParagraphText(p).trim().startsWith('Итого:')) { totalTr = tr; break; }
            }
            if (totalTr) break;
          }
          if (totalTr) break;
        }

        if (programs.length > 1 && totalTr) {
          for (let i = 1; i < programs.length; i++) {
            totalTr.parentNode.insertBefore(dataTr.cloneNode(true), totalTr);
          }
        }

        const rowsAfter = tableRows(calcTable.table);

        function clearRow(row) {
          if (!row || row.length < 5) return;
          for (let c = 0; c < 5; c++) {
            const paras = byTag(row[c], 'p');
            if (!paras.length) continue;
            try {
              setParagraphText(paras[0], '');
              for (let pi = 1; pi < paras.length; pi++) setParagraphText(paras[pi], '');
            } catch (e) { /* пропускаем пустую ячейку */ }
          }
        }

        if (!programs.length) {
          clearRow(rowsAfter[dataRowIdx]);
          addSkip('Приложение № 1, строка 1 (программа)', 'Программа и стоимость', 'не выбрана ни одна программа');
        } else {
          for (let i = 0; i < programs.length; i++) {
            const row = rowsAfter[dataRowIdx + i];
            if (i > 0 && !totalTr) {
              addSkip(
                `Приложение № 1, строка ${i + 1} (программа)`,
                'Программа и стоимость',
                'в шаблоне не найдена строка «Итого» для добавления строки программы'
              );
              continue;
            }
            if (!row || row.length < 5) {
              addSkip(
                `Приложение № 1, строка ${i + 1} (программа)`,
                'Программа и стоимость',
                'в шаблоне не найдена строка таблицы для программы'
              );
              continue;
            }
            const program = programs[i];
            const programName = String(program.fullName || program.shortName || '').trim();
            const priceOk = hasPrice(program);
            const costPlain = priceOk ? formatMoneyPlain(Number(program.price)) : '';
            const values = [String(i + 1), programName, costPlain, '1', costPlain];
            if (!programName) {
              addSkip(
                `Приложение № 1, строка ${i + 1} (программа)`,
                'Наименование программы',
                'в КП не указано наименование программы'
              );
            }
            if (!priceOk) {
              addSkip(
                `Приложение № 1, строка ${i + 1} (программа)`,
                `Стоимость обучения${programName ? ` («${programName}»)` : ''}`,
                'в КП не указана стоимость программы'
              );
            }
            for (let c = 0; c < 5; c++) {
              const paras = byTag(row[c], 'p');
              if (!paras.length) continue;
              try {
                setParagraphText(paras[0], values[c]);
                for (let pi = 1; pi < paras.length; pi++) setParagraphText(paras[pi], '');
              } catch (e) {
                addSkip(
                  `Приложение № 1, строка ${i + 1} (программа)`,
                  'Значение в таблице',
                  'в шаблоне не удалось заменить текст ячейки'
                );
              }
            }
          }
        }

        // Строка «Итого».
        let totalPara = null;
        for (const r of tableRows(calcTable.table)) {
          for (const cell of r) {
            for (const p of byTag(cell, 'p')) {
              if (getParagraphText(p).trim().startsWith('Итого:')) { totalPara = p; break; }
            }
            if (totalPara) break;
          }
          if (totalPara) break;
        }
        if (!totalPara) {
          addSkip(
            'Приложение № 1, строка «Итого»',
            'Итоговая стоимость',
            'в таблице расчёта стоимости не найдена строка «Итого»' +
              (!totalAvailable ? `; ${programs.length ? 'в КП не указана стоимость одной из программ' : 'не выбрана ни одна программа'}` : '')
          );
        } else {
          const totalText = getParagraphText(totalPara);
          const m = totalText.match(/(Итого:.*?составляет\s+)(.+?)(\.?)\s*$/d);
          if (!m) {
            addSkip('Приложение № 1, строка «Итого»', 'Итоговая стоимость', 'в шаблоне не найден шаблон строки «Итого»');
          } else {
            try {
              const endIdx = phrase ? m.indices[2][1] : totalText.length;
              replaceRange(totalPara, m.indices[2][0], endIdx, phrase);
            } catch (e) {
              addSkip('Приложение № 1, строка «Итого»', 'Итоговая стоимость', 'в шаблоне не удалось заменить строку «Итого»');
            }
            if (!totalAvailable) {
              addSkip(
                'Приложение № 1, строка «Итого»',
                'Итоговая стоимость',
                programs.length ? 'в КП не указана стоимость одной из программ' : 'не выбрана ни одна программа'
              );
            }
          }
        }
      }
    }

    // 8. Подпись в приложении.
    let signTable = null;
    for (const t of tables) {
      const rows = tableRows(t);
      if (rows.length >= 1 && rows[0].length >= 2 && cellText(rows[0][0]).includes('Директор')) {
        signTable = { table: t, rows };
        break;
      }
    }
    if (!signTable) {
      addSkip('Приложение № 1 — подпись заказчика', 'ФИО заказчика', 'в шаблоне не найдена таблица подписей приложения');
    } else {
      const signCell = signTable.rows[0][1];
      if (!signCell) {
        addSkip('Приложение № 1 — подпись заказчика', 'ФИО заказчика', 'в шаблоне не найден блок подписи заказчика');
      } else {
        let nameSet = false;
        let sigSet = false;
        for (const p of byTag(signCell, 'p')) {
          const text = getParagraphText(p).trim();
          if (!text) continue;
          try {
            if (text.includes('/')) {
              const m = getParagraphText(p).match(/(\/[^/]*?)([А-ЯЁ]\.\s*[А-ЯЁ]\.\s*[А-ЯЁ][а-яёА-ЯЁ-]+)(\s*\/)/du);
              if (m) {
                replaceRange(p, m.indices[2][0], m.indices[2][1], sig);
                sigSet = true;
              }
            } else if (!nameSet && !text.includes('Директор') && !text.includes('М.П.')) {
              setParagraphText(p, fullName);
              nameSet = true;
            }
          } catch (e) {
            addSkip('Приложение № 1 — подпись заказчика', 'ФИО заказчика', 'в шаблоне не удалось заменить данные подписи');
          }
        }
        if (!hasFullName) {
          addSkip('Приложение № 1 — подпись заказчика', 'ФИО заказчика', `${rowRef} не заполнено ФИО`);
        } else if (!nameSet && !sigSet) {
          addSkip('Приложение № 1 — подпись заказчика', 'ФИО заказчика', 'в шаблоне не найден блок подписи заказчика');
        }
      }
    }

    if (opts.missingProgramSlots > 0 && programs.length > 0) {
      addSkip(
        'Приложение № 1, строки программ',
        'Программа',
        `не заполнена одна из добавленных строк программы (${opts.missingProgramSlots})`
      );
    }

    if (!opts.keepHighlights) removeAllHighlights(doc);

    zip.file('word/document.xml', serializeXml(doc));
    const blob = await zip.generateAsync({
      type: opts.outputType || 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
    if (opts.returnReport) return { blob, report };
    return blob;
  }

  function buildOutputFilename(contractNumber, fullName) {
    const safeName = String(fullName || '').replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, ' ').trim();
    const safeNumber = String(contractNumber || '').replace(/[\\/:*?"<>|]+/g, '').trim();
    const numberPart = safeNumber ? ` № ${safeNumber}` : '';
    const namePart = safeName ? ` ${safeName}` : '';
    return `Договор${numberPart}${namePart}.docx`;
  }

  return {
    ContractFillError,
    // ФИО
    fioGenitive,
    initials,
    signatureName,
    splitFio,
    // Суммы
    intToRussianWords,
    amountToWords,
    amountPhrase,
    formatMoneyPlain,
    // Программы
    normalizeProgramName,
    matchProgramResult,
    matchProgram,
    resolveApplicationPrograms,
    readProgramsFromDocx,
    // Заявка
    parsePassport,
    parseListenersFromXlsx,
    formatDateValue,
    formatSnilsCell,
    // Шаблон и заполнение
    readTemplateInfo,
    fillContractDocx,
    extractTemplateNumberFromDoc,
    extractTemplateDateFromDoc,
    parseCliDate,
    formatDateDotted,
    formatDateLong,
    incrementContractNumber,
    buildOutputFilename
  };
});
