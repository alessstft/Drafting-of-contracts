(function () {
  'use strict';

  const Core = window.ContractCore;
  if (!Core) {
    alert('Не удалось загрузить модуль обработки документов. Проверьте, что файлы vendor и contract-core.js лежат рядом с index.html.');
    return;
  }

  const FILE_CONFIG = {
    template: {
      label: 'Шаблон договора',
      extensions: ['.docx']
    },
    programs: {
      label: 'Коммерческое предложение',
      extensions: ['.docx']
    },
    listeners: {
      label: 'Заявка «Приложение ОТ»',
      extensions: ['.xlsx', '.xls']
    }
  };

  const state = {
    files: { template: null, programs: null, listeners: null },
    buffers: { template: null, programs: null, listeners: null },
    readTokens: { template: 0, programs: 0, listeners: 0 },
    templateInfo: null,
    programs: null,
    applicationPrograms: [],
    programNames: [],
    listeners: null,
    sheetNames: [],
    sheetName: null,
    rows: [],
    results: [],
    busy: false
  };

  let toastTimer = null;

  // DOM элементы
  const dropzones = Array.from(document.querySelectorAll('.dropzone'));
  const uploadStatus = document.getElementById('uploadStatus');
  const configSection = document.getElementById('configSection');
  const resultSection = document.getElementById('resultSection');
  const contractNumberInput = document.getElementById('contractNumber');
  const contractDateInput = document.getElementById('contractDate');
  const dateError = document.getElementById('dateError');
  const statsRow = document.getElementById('statsRow');
  const listenersBody = document.getElementById('listenersBody');
  const selectAllCheckbox = document.getElementById('selectAll');
  const generateBtn = document.getElementById('generateBtn');
  const actionHint = document.getElementById('actionHint');
  const errorBanner = document.getElementById('errorBanner');
  const resultList = document.getElementById('resultList');
  const downloadAllBtn = document.getElementById('downloadAllBtn');
  const resetBtn = document.getElementById('resetBtn');
  const toast = document.getElementById('toast');

  function formatBytes(bytes) {
    if (bytes < 1024) return bytes + ' Б';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1).replace('.', ',') + ' КБ';
    return (bytes / (1024 * 1024)).toFixed(2).replace('.', ',') + ' МБ';
  }

  function showToast(message, isError) {
    clearTimeout(toastTimer);
    toast.textContent = message;
    toast.classList.toggle('is-error', Boolean(isError));
    toast.classList.add('is-visible');
    toastTimer = setTimeout(() => toast.classList.remove('is-visible'), 3800);
  }

  function setUploadStatus(text, type) {
    uploadStatus.textContent = text || '';
    uploadStatus.classList.remove('is-error', 'is-loading');
    if (type === 'error') uploadStatus.classList.add('is-error');
    if (type === 'loading') uploadStatus.classList.add('is-loading');
  }

  function setErrorBanner(message) {
    if (message) {
      errorBanner.textContent = message;
      errorBanner.classList.remove('is-hidden');
    } else {
      errorBanner.textContent = '';
      errorBanner.classList.add('is-hidden');
    }
  }

  function showFileInDropzone(key, file) {
    const zone = dropzones.find(z => z.dataset.key === key);
    if (!zone) return;
    const input = zone.querySelector('input[type="file"]');
    const fileBox = zone.querySelector('.dropzone__file');
    const nameEl = zone.querySelector('.file-name');
    const sizeEl = zone.querySelector('.file-size');
    if (!file) {
      zone.classList.remove('is-loaded');
      fileBox.hidden = true;
      nameEl.textContent = '';
      sizeEl.textContent = '';
      input.value = '';
      return;
    }
    zone.classList.add('is-loaded');
    fileBox.hidden = false;
    nameEl.textContent = file.name;
    nameEl.title = file.name;
    sizeEl.textContent = formatBytes(file.size);
  }

  function allFilesLoaded() {
    return FILE_CONFIG && Object.keys(FILE_CONFIG).every(key => Boolean(state.buffers[key]));
  }

  function clearResults() {
    for (const r of state.results) {
      if (r.url) URL.revokeObjectURL(r.url);
    }
    state.results = [];
    resultList.innerHTML = '';
    resultSection.classList.add('is-hidden');
  }

  function resetAll() {
    clearResults();
    for (const key of Object.keys(FILE_CONFIG)) {
      state.readTokens[key] += 1;
      state.files[key] = null;
      state.buffers[key] = null;
      showFileInDropzone(key, null);
    }
    state.templateInfo = null;
    state.programs = null;
    state.applicationPrograms = [];
    state.programNames = [];
    state.listeners = null;
    state.sheetNames = [];
    state.sheetName = null;
    state.rows = [];
    contractNumberInput.value = '';
    contractDateInput.value = '';
    contractNumberInput.classList.remove('is-invalid');
    contractDateInput.classList.remove('is-invalid');
    dateError.hidden = true;
    statsRow.innerHTML = '';
    listenersBody.innerHTML = '';
    setErrorBanner('');
    setUploadStatus('');
    configSection.classList.add('is-hidden');
    resultSection.classList.add('is-hidden');
    generateBtn.querySelector('span').textContent = 'Сформировать договоры';
    generateBtn.disabled = true;
    actionHint.textContent = '';
  }

  async function handleFile(key, file) {
    if (!file) return;
    const config = FILE_CONFIG[key];
    const lowerName = file.name.toLowerCase();
    if (!config.extensions.some(ext => lowerName.endsWith(ext))) {
      showToast(`Для поля «${config.label}» нужен файл ${config.extensions.join(' / ')}`, true);
      return;
    }

    const token = ++state.readTokens[key];
    let buffer;
    try {
      buffer = await file.arrayBuffer();
    } catch (error) {
      showToast('Не удалось прочитать файл', true);
      return;
    }

    // Если пользователь успел выбрать другой файл, пока читался этот, игнорируем устаревший результат.
    if (token !== state.readTokens[key]) return;

    clearResults();
    setErrorBanner('');
    state.files[key] = file;
    state.buffers[key] = buffer;
    showFileInDropzone(key, file);

    if (!allFilesLoaded()) {
      const remaining = Object.keys(FILE_CONFIG)
        .filter(k => !state.buffers[k])
        .map(k => `«${FILE_CONFIG[k].label}»`);
      configSection.classList.add('is-hidden');
      setUploadStatus('Осталось загрузить: ' + remaining.join(', ') + '.');
      return;
    }

    await analyzeAll();
  }

  async function analyzeAll() {
    setUploadStatus('Читаем файлы и сопоставляем программы…', 'loading');
    configSection.classList.add('is-hidden');
    try {
      const [info, programs, listenerData] = await Promise.all([
        Core.readTemplateInfo(state.buffers.template),
        Core.readProgramsFromDocx(state.buffers.programs),
        Promise.resolve().then(() => Core.parseListenersFromXlsx(state.buffers.listeners, null))
      ]);

      state.templateInfo = info;
      state.programs = programs;
      state.programNames = listenerData.programNames || [];
      state.applicationPrograms = Core.resolveApplicationPrograms(programs, state.programNames);
      state.listeners = listenerData.listeners;
      state.sheetNames = listenerData.sheetNames;
      state.sheetName = listenerData.sheetName;

      contractNumberInput.value = info.number;
      contractDateInput.value = Core.formatDateDotted(info.date);
      contractNumberInput.classList.remove('is-invalid');
      contractDateInput.classList.remove('is-invalid');
      dateError.hidden = true;

      state.rows = listenerData.listeners.map(listener => {
        const match = Core.matchProgramResult(programs, listener.programRaw);
        return {
          listener,
          entries: [{
            program: match.program,
            rawQuery: match.program ? null : listener.programRaw
          }],
          selected: true
        };
      });

      renderConfig();
      setUploadStatus(`Файлы прочитаны: программ в КП — ${programs.length}, слушателей в заявке — ${listenerData.listeners.length}.`);
      configSection.classList.remove('is-hidden');
      updateGenerateState();
    } catch (error) {
      console.error(error);
      const message = error && error.message ? error.message : String(error);
      setUploadStatus('Ошибка: ' + message, 'error');
      setErrorBanner(message);
      configSection.classList.add('is-hidden');
      showToast('Не удалось обработать файлы', true);
    }
  }

  function renderConfig() {
    // Статистика
    statsRow.innerHTML = '';
    const chips = [
      { label: 'программ в КП', value: state.programs.length },
      ...(state.applicationPrograms.length
        ? [{ label: 'программ из заявки', value: state.applicationPrograms.length }]
        : []),
      { label: 'слушателей', value: state.listeners.length },
      { label: 'лист заявки', value: state.sheetName || '—' }
    ];
    for (const chip of chips) {
      const span = document.createElement('span');
      span.className = 'stat-chip';
      const strong = document.createElement('strong');
      strong.textContent = chip.value;
      span.appendChild(strong);
      span.appendChild(document.createTextNode(' ' + chip.label));
      statsRow.appendChild(span);
    }

    renderListenersRows();
  }

  function programKey(program) {
    return program ? program.number + '|' + program.fullName : '';
  }

  function rowNeedsChoice(row) {
    return row.entries.some(entry => !entry.program);
  }

  function rowTotalPrice(row) {
    if (!row.entries.length) return null;
    let totalKopecks = 0;
    for (const entry of row.entries) {
      if (!entry.program) return null;
      totalKopecks += Math.round(Number(entry.program.price) * 100);
    }
    return totalKopecks / 100;
  }

  function appendProgramOptions(select, row, currentEntry) {
    const placeholder = document.createElement('option');
    placeholder.value = '';
    placeholder.textContent = '— выберите программу —';
    select.appendChild(placeholder);

    const usedByOthers = new Set(
      row.entries
        .filter(entry => entry !== currentEntry && entry.program)
        .map(entry => programKey(entry.program))
    );
    const applicationKeys = new Set(state.applicationPrograms.map(programKey));

    function makeOption(program) {
      const programIndex = state.programs.indexOf(program);
      if (programIndex === -1) return null;
      const option = document.createElement('option');
      option.value = String(programIndex);
      const shortPrefix = program.shortName ? program.shortName + ' · ' : '';
      option.textContent = `${shortPrefix}${program.fullName} — ${Core.formatMoneyPlain(program.price)} руб.`;
      option.disabled = usedByOthers.has(programKey(program));
      return option;
    }

    function addGroup(label, list) {
      if (!list.length) return;
      const group = document.createElement('optgroup');
      group.label = label;
      for (const program of list) {
        const option = makeOption(program);
        if (option) group.appendChild(option);
      }
      if (group.children.length) select.appendChild(group);
    }

    addGroup('Из заявки', state.applicationPrograms);
    const otherPrograms = state.programs.filter(p => !applicationKeys.has(programKey(p)));
    addGroup(state.applicationPrograms.length ? 'Остальные программы из КП' : 'Программы из КП', otherPrograms);
  }

  function renderListenersRows() {
    listenersBody.innerHTML = '';
    state.rows.forEach((row, rowIndex) => {
      const tr = document.createElement('tr');
      tr.dataset.index = String(rowIndex);
      if (!row.selected) tr.classList.add('is-unselected');
      if (rowNeedsChoice(row)) tr.classList.add('has-warning');

      // Чекбокс
      const tdCheck = document.createElement('td');
      tdCheck.className = 'col-check';
      const checkbox = document.createElement('input');
      checkbox.type = 'checkbox';
      checkbox.checked = row.selected;
      checkbox.setAttribute('aria-label', 'Выбрать ' + row.listener.fullName);
      checkbox.addEventListener('change', () => {
        row.selected = checkbox.checked;
        tr.classList.toggle('is-unselected', !row.selected);
        syncSelectAll();
        updateGenerateState();
      });
      tdCheck.appendChild(checkbox);
      tr.appendChild(tdCheck);

      // Строка Excel
      const tdRow = document.createElement('td');
      tdRow.className = 'col-row';
      tdRow.textContent = String(row.listener.rowNumber);
      tr.appendChild(tdRow);

      // ФИО
      const tdName = document.createElement('td');
      const nameDiv = document.createElement('div');
      nameDiv.className = 'name-cell';
      nameDiv.textContent = row.listener.fullName;
      if (row.listener.position) {
        const small = document.createElement('small');
        small.textContent = row.listener.position;
        nameDiv.appendChild(small);
      }
      tdName.appendChild(nameDiv);
      tr.appendChild(tdName);

      // Дата рождения
      const tdBirth = document.createElement('td');
      tdBirth.textContent = row.listener.birthDate;
      tr.appendChild(tdBirth);

      // Программы (можно добавить несколько)
      const tdProgram = document.createElement('td');
      tdProgram.className = 'col-program';
      const entriesWrap = document.createElement('div');
      entriesWrap.className = 'program-entries';

      row.entries.forEach((entry, entryIndex) => {
        const entryRow = document.createElement('div');
        entryRow.className = 'program-entry';

        const select = document.createElement('select');
        select.className = 'program-select';
        select.setAttribute('aria-label', `Программа ${entryIndex + 1} для ${row.listener.fullName}`);
        appendProgramOptions(select, row, entry);
        if (entry.program) {
          const programIndex = state.programs.indexOf(entry.program);
          select.value = programIndex >= 0 ? String(programIndex) : '';
        } else {
          select.value = '';
        }
        select.addEventListener('change', () => {
          if (select.value === '') {
            entry.program = null;
          } else {
            entry.program = state.programs[Number(select.value)];
            entry.rawQuery = null;
          }
          renderListenersRows();
          updateGenerateState();
        });
        entryRow.appendChild(select);

        if (row.entries.length > 1) {
          const removeBtn = document.createElement('button');
          removeBtn.type = 'button';
          removeBtn.className = 'program-remove';
          removeBtn.title = 'Убрать программу';
          removeBtn.setAttribute('aria-label', 'Убрать программу');
          removeBtn.textContent = '×';
          removeBtn.addEventListener('click', () => {
            row.entries.splice(entryIndex, 1);
            renderListenersRows();
            updateGenerateState();
          });
          entryRow.appendChild(removeBtn);
        }

        entriesWrap.appendChild(entryRow);
      });

      tdProgram.appendChild(entriesWrap);

      const addBtn = document.createElement('button');
      addBtn.type = 'button';
      addBtn.className = 'add-program-btn';
      addBtn.textContent = '+ Добавить программу';
      addBtn.addEventListener('click', () => {
        row.entries.push({ program: null, rawQuery: null });
        renderListenersRows();
        updateGenerateState();
        const selects = listenersBody.querySelectorAll(`tr[data-index="${rowIndex}"] .program-select`);
        const lastSelect = selects[selects.length - 1];
        if (lastSelect) lastSelect.focus();
      });
      tdProgram.appendChild(addBtn);

      const note = document.createElement('span');
      note.className = 'program-note';
      const unresolvedWithQuery = row.entries.find(entry => !entry.program && entry.rawQuery);
      if (unresolvedWithQuery) {
        note.hidden = false;
        note.textContent = `В заявке: «${unresolvedWithQuery.rawQuery}» — выберите точный вариант из КП.`;
      } else if (rowNeedsChoice(row)) {
        note.hidden = false;
        note.textContent = 'Выберите программу из списка.';
      } else {
        note.hidden = true;
      }
      tdProgram.appendChild(note);
      tr.appendChild(tdProgram);

      // Стоимость (сумма по всем программам слушателя)
      const priceCell = document.createElement('td');
      priceCell.className = 'price-cell';
      const total = rowTotalPrice(row);
      priceCell.textContent = total !== null ? Core.formatMoneyPlain(total) + ' ₽' : '—';
      if (total !== null && row.entries.length > 1) {
        priceCell.title = row.entries
          .map(entry => Core.formatMoneyPlain(entry.program.price))
          .join(' + ');
      }
      tr.appendChild(priceCell);

      listenersBody.appendChild(tr);
    });

    syncSelectAll();
  }

  function syncSelectAll() {
    if (!state.rows.length) {
      selectAllCheckbox.checked = false;
      selectAllCheckbox.indeterminate = false;
      return;
    }
    const selectedCount = state.rows.filter(r => r.selected).length;
    selectAllCheckbox.checked = selectedCount === state.rows.length;
    selectAllCheckbox.indeterminate = selectedCount > 0 && selectedCount < state.rows.length;
  }

  function getValidDate() {
    const raw = contractDateInput.value.trim();
    if (!raw) return { ok: false, date: null };
    try {
      return { ok: true, date: Core.parseCliDate(raw) };
    } catch (e) {
      return { ok: false, date: null };
    }
  }

  function updateGenerateState() {
    if (state.busy) return;
    const numberOk = contractNumberInput.value.trim().length > 0;
    const dateCheck = getValidDate();
    const selectedRows = state.rows.filter(r => r.selected);
    const noProgram = selectedRows.some(r => rowNeedsChoice(r));

    contractNumberInput.classList.toggle('is-invalid', !numberOk);
    contractDateInput.classList.toggle('is-invalid', !dateCheck.ok);
    dateError.hidden = dateCheck.ok;

    let hint = '';
    let enabled = true;
    if (!state.rows.length) {
      enabled = false;
      hint = 'В заявке нет слушателей';
    } else if (!selectedRows.length) {
      enabled = false;
      hint = 'Отметьте хотя бы одного слушателя';
    } else if (!numberOk) {
      enabled = false;
      hint = 'Укажите номер договора';
    } else if (!dateCheck.ok) {
      enabled = false;
      hint = 'Исправьте дату договора';
    } else if (noProgram) {
      enabled = false;
      hint = 'Выберите программу для отмеченных слушателей';
    } else {
      const count = selectedRows.length;
      const word = count === 1 ? 'договор' : count < 5 ? 'договора' : 'договоров';
      let totalKopecks = 0;
      for (const row of selectedRows) {
        for (const entry of row.entries) {
          totalKopecks += Math.round(Number(entry.program.price) * 100);
        }
      }
      hint = `Будет сформировано: ${count} ${word} · сумма ${Core.formatMoneyPlain(totalKopecks / 100)} ₽`;
    }

    generateBtn.disabled = !enabled;
    actionHint.textContent = hint;
  }

  async function generateContracts() {
    if (state.busy) return;
    const dateCheck = getValidDate();
    const baseNumber = contractNumberInput.value.trim();
    if (!dateCheck.ok || !baseNumber) {
      updateGenerateState();
      return;
    }
    const selectedRows = state.rows.filter(r => r.selected);
    if (!selectedRows.length || selectedRows.some(r => rowNeedsChoice(r))) {
      updateGenerateState();
      return;
    }

    state.busy = true;
    clearResults();
    setErrorBanner('');
    const btnSpan = generateBtn.querySelector('span');
    const oldLabel = btnSpan.textContent;
    btnSpan.textContent = 'Формируем…';
    generateBtn.disabled = true;
    actionHint.textContent = 'Пожалуйста, подождите…';

    try {
      const results = [];
      let offset = 0;
      for (const row of selectedRows) {
        const contractNumber = Core.incrementContractNumber(baseNumber, offset);
        offset += 1;
        const rowPrograms = row.entries.map(entry => entry.program);
        const rowTotalKopecks = row.entries.reduce(
          (sum, entry) => sum + Math.round(Number(entry.program.price) * 100),
          0
        );
        const blob = await Core.fillContractDocx(
          state.buffers.template,
          row.listener,
          rowPrograms,
          {
            contractNumber,
            contractDate: dateCheck.date,
            keepHighlights: false,
            outputType: 'blob'
          }
        );
        results.push({
          blob,
          url: URL.createObjectURL(blob),
          filename: Core.buildOutputFilename(contractNumber, row.listener.fullName),
          contractNumber,
          listener: row.listener,
          programs: rowPrograms,
          totalPrice: rowTotalKopecks / 100
        });
      }
      state.results = results;
      renderResults();
      resultSection.classList.remove('is-hidden');
      resultSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
      showToast(`Готово: ${results.length} ${results.length === 1 ? 'договор' : 'договора'}`);
    } catch (error) {
      console.error(error);
      const message = error && error.message ? error.message : String(error);
      setErrorBanner(message);
      showToast('Не удалось сформировать договор', true);
    } finally {
      state.busy = false;
      btnSpan.textContent = oldLabel;
      updateGenerateState();
    }
  }

  function renderResults() {
    resultList.innerHTML = '';
    state.results.forEach(result => {
      const item = document.createElement('div');
      item.className = 'result-item';

      const icon = document.createElement('div');
      icon.className = 'result-item__icon';
      icon.innerHTML = '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 3.5h7l4 4V20a1.5 1.5 0 0 1-1.5 1.5h-9A1.5 1.5 0 0 1 6 20V5a1.5 1.5 0 0 1 1-1.5Z"/><path d="M14 3.5V8h4"/><path d="m9.2 13.1 1.9 1.9 3.7-3.9"/></svg>';
      item.appendChild(icon);

      const info = document.createElement('div');
      info.className = 'result-item__info';
      const name = document.createElement('div');
      name.className = 'result-item__name';
      name.textContent = result.filename;
      const meta = document.createElement('div');
      meta.className = 'result-item__meta';
      const dateText = Core.formatDateDotted(getValidDate().date || state.templateInfo.date);
      const programs = result.programs || [];
      const programsSummary = programs.length === 1
        ? programs[0].fullName
        : `Программ: ${programs.length} (${programs.map(p => p.shortName || p.fullName).join(', ')})`;
      meta.textContent = `№ ${result.contractNumber} от ${dateText} · ${programsSummary} · ${Core.formatMoneyPlain(result.totalPrice)} руб. · ${formatBytes(result.blob.size)}`;
      info.appendChild(name);
      info.appendChild(meta);
      item.appendChild(info);

      const link = document.createElement('a');
      link.className = 'result-item__download';
      link.href = result.url;
      link.download = result.filename;
      link.innerHTML = '<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3v11M7.5 10 12 14.5 16.5 10"/><path d="M5 19.5h14"/></svg><span>Скачать DOCX</span>';
      item.appendChild(link);

      resultList.appendChild(item);
    });
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  async function downloadAllZip() {
    if (!state.results.length) return;
    downloadAllBtn.disabled = true;
    try {
      const zip = new JSZip();
      for (const result of state.results) {
        const buffer = await result.blob.arrayBuffer();
        zip.file(result.filename, buffer);
      }
      const zipBlob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
      const dateCheck = getValidDate();
      const dateSuffix = dateCheck.ok ? '_' + Core.formatDateDotted(dateCheck.date).replace(/\./g, '-') : '';
      triggerDownload(zipBlob, `Договоры${dateSuffix}.zip`);
      showToast('Архив с договорами скачан');
    } catch (error) {
      console.error(error);
      showToast('Не удалось собрать архив', true);
    } finally {
      downloadAllBtn.disabled = false;
    }
  }

  // ---------------------------------------------------------------------
  // Обработчики загрузки
  // ---------------------------------------------------------------------

  dropzones.forEach(zone => {
    const key = zone.dataset.key;
    const input = zone.querySelector('input[type="file"]');
    const removeBtn = zone.querySelector('.file-remove');

    zone.addEventListener('click', event => {
      if (event.target.closest('.file-remove')) return;
      if (input) input.click();
    });

    zone.addEventListener('keydown', event => {
      if (event.target.closest('.file-remove')) return;
      if (event.key === 'Enter' || event.key === ' ') {
        event.preventDefault();
        input.click();
      }
    });

    input.addEventListener('change', () => {
      const file = input.files && input.files[0];
      if (file) handleFile(key, file);
      // Сбрасываем значение, чтобы можно было повторно выбрать тот же файл.
      input.value = '';
    });

    removeBtn.addEventListener('click', event => {
      event.stopPropagation();
      clearResults();
      state.readTokens[key] += 1;
      state.files[key] = null;
      state.buffers[key] = null;
      showFileInDropzone(key, null);
      configSection.classList.add('is-hidden');
      setErrorBanner('');
      setUploadStatus(`Файл «${FILE_CONFIG[key].label}» убран. Загрузите его снова, чтобы продолжить.`);
    });

    zone.addEventListener('dragenter', event => {
      event.preventDefault();
      zone.classList.add('is-dragover');
    });
    zone.addEventListener('dragover', event => {
      event.preventDefault();
      zone.classList.add('is-dragover');
    });
    zone.addEventListener('dragleave', event => {
      if (!zone.contains(event.relatedTarget)) zone.classList.remove('is-dragover');
    });
    zone.addEventListener('drop', event => {
      event.preventDefault();
      zone.classList.remove('is-dragover');
      const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
      if (file) handleFile(key, file);
    });
  });

  selectAllCheckbox.addEventListener('change', () => {
    const checked = selectAllCheckbox.checked;
    state.rows.forEach((row, index) => {
      row.selected = checked;
      const tr = listenersBody.querySelector(`tr[data-index="${index}"]`);
      if (tr) {
        tr.classList.toggle('is-unselected', !checked);
        const cb = tr.querySelector('input[type="checkbox"]');
        if (cb) cb.checked = checked;
      }
    });
    syncSelectAll();
    updateGenerateState();
  });

  contractNumberInput.addEventListener('input', updateGenerateState);
  contractDateInput.addEventListener('input', updateGenerateState);
  generateBtn.addEventListener('click', generateContracts);
  downloadAllBtn.addEventListener('click', downloadAllZip);
  resetBtn.addEventListener('click', () => {
    resetAll();
    setUploadStatus('Загрузите шаблон договора, КП и заявку — файлы обработаются прямо в браузере.');
    showToast('Данные очищены');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  });

  // При закрытии вкладки браузер сам освободит память; на всякий случай освобождаем ссылки.
  window.addEventListener('pagehide', () => {
    for (const r of state.results) {
      if (r.url) URL.revokeObjectURL(r.url);
    }
  });

  resetAll();
  setUploadStatus('Загрузите шаблон договора, КП и заявку — файлы обработаются прямо в браузере.');
})();
