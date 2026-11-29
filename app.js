/**
 * Главный контроллер SPA «Платформа подготовки к MS Excel (ГЭК / ДИМ, русский сектор)».
 */
(function () {
  'use strict';

  const STORAGE_KEY = 'dim_excel_prep_ru_v1';
  const SIM_COLS = 6; // A..F
  const SIM_ROWS = 10; // 1..10

  const state = {
    activeTab: 'theory',
    activeTheoryId: 'interface',
    activeSimTaskId: 'task-countif',
    simActiveCell: 'C2',
    simShowFormulas: false,
    simCells: {},
    simCompleted: [],
    testFilter: 'all',
    testAnswers: {},
    testSubmitted: false,
    testBestScore: 0,
    cheatSearch: '',
    cheatCategory: 'all'
  };

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function loadProgress() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
      if (Array.isArray(saved.simCompleted)) state.simCompleted = saved.simCompleted;
      if (typeof saved.testBestScore === 'number') state.testBestScore = saved.testBestScore;
      if (saved.testAnswers && typeof saved.testAnswers === 'object') {
        state.testAnswers = saved.testAnswers;
      }
      if (typeof saved.testSubmitted === 'boolean') state.testSubmitted = saved.testSubmitted;
    } catch (_) {
      // Игнорируем недоступность localStorage
    }
  }

  function saveProgress() {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          simCompleted: state.simCompleted,
          testBestScore: state.testBestScore,
          testAnswers: state.testAnswers,
          testSubmitted: state.testSubmitted
        })
      );
    } catch (_) {
      // Игнорируем ошибку квоты
    }
  }

  function updateHeaderStats() {
    const totalGuided = window.SimulatorData.SIMULATOR_TASKS.filter((t) => !t.isSandbox).length;
    const simEl = document.getElementById('header-sim-progress');
    const testEl = document.getElementById('header-test-progress');
    if (simEl) simEl.textContent = `${state.simCompleted.length}/${totalGuided}`;
    if (testEl) {
      testEl.textContent = `${state.testBestScore}/${window.TestsData.TEST_QUESTIONS.length}`;
    }
  }

  /* =========================================================
   * НАВИГАЦИЯ ПО ВКЛАДКАМ
   * ========================================================= */
  function switchTab(tabId) {
    state.activeTab = tabId;
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabId);
    });
    document.querySelectorAll('.tab-panel').forEach((panel) => {
      const isMatch = panel.id === `tab-${tabId}`;
      panel.classList.toggle('active', isMatch);
      panel.classList.toggle('hidden', !isMatch);
    });
  }

  /* =========================================================
   * РАЗДЕЛ 1: ТЕОРИЯ
   * ========================================================= */
  function renderTheory() {
    const toc = document.getElementById('theory-toc');
    const content = document.getElementById('theory-content');
    const modules = window.TheoryData.THEORY_MODULES;

    toc.innerHTML = modules
      .map(
        (m) => `
        <button type="button" class="toc-btn ${m.id === state.activeTheoryId ? 'active' : ''}" data-theory-id="${m.id}">
          <span>${m.icon}</span>
          <span>${m.shortTitle}</span>
        </button>
      `
      )
      .join('');

    toc.querySelectorAll('.toc-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeTheoryId = btn.dataset.theoryId;
        renderTheory();
      });
    });

    const activeIdx = modules.findIndex((m) => m.id === state.activeTheoryId);
    const activeMod = modules[activeIdx] || modules[0];

    const prevMod = activeIdx > 0 ? modules[activeIdx - 1] : null;
    const nextMod = activeIdx < modules.length - 1 ? modules[activeIdx + 1] : null;

    content.innerHTML = `
      ${activeMod.html}
      <div class="flex flex-wrap items-center justify-between gap-3 pt-2">
        <div>
          ${
            prevMod
              ? `<button type="button" class="btn-secondary" id="theory-prev-btn">← ${prevMod.shortTitle}</button>`
              : ''
          }
        </div>
        <div class="flex items-center gap-2">
          ${
            nextMod
              ? `<button type="button" class="btn-primary" id="theory-next-btn">Далее: ${nextMod.shortTitle} →</button>`
              : `<button type="button" class="btn-primary" id="theory-go-sim-btn">Перейти к симулятору →</button>`
          }
        </div>
      </div>
    `;

    const prevBtn = document.getElementById('theory-prev-btn');
    if (prevBtn) {
      prevBtn.addEventListener('click', () => {
        state.activeTheoryId = prevMod.id;
        renderTheory();
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    }

    const nextBtn = document.getElementById('theory-next-btn');
    if (nextBtn) {
      nextBtn.addEventListener('click', () => {
        state.activeTheoryId = nextMod.id;
        renderTheory();
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    }

    const goSimBtn = document.getElementById('theory-go-sim-btn');
    if (goSimBtn) {
      goSimBtn.addEventListener('click', () => {
        switchTab('simulator');
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    }

    initTheoryShiftWidget();
  }

  function initTheoryShiftWidget() {
    const fromEl = document.getElementById('shift-from');
    const toEl = document.getElementById('shift-to');
    const formulaEl = document.getElementById('shift-formula');
    const outEl = document.getElementById('shift-output');
    if (!fromEl || !toEl || !formulaEl || !outEl) return;

    function updateShiftDemo() {
      const fromRef = window.ExcelEngine.parseCellRef(fromEl.value);
      const toRef = window.ExcelEngine.parseCellRef(toEl.value);
      let formula = formulaEl.value.trim();

      if (!fromRef || !toRef) {
        outEl.innerHTML =
          '<span class="text-rose-700 font-semibold">Введите корректные адреса ячеек (например: D2 и F5).</span>';
        return;
      }
      if (!formula.startsWith('=')) {
        formula = '=' + formula;
      }

      const dCol = toRef.col - fromRef.col;
      const dRow = toRef.row - fromRef.row;
      const shifted = window.ExcelEngine.shiftFormula(formula, dCol, dRow);

      const colDir =
        dCol === 0
          ? '0 столбцов'
          : dCol > 0
          ? `+${dCol} (вправо)`
          : `${dCol} (влево)`;
      const rowDir =
        dRow === 0
          ? '0 строк'
          : dRow > 0
          ? `+${dRow} (вниз)`
          : `${dRow} (вверх)`;

      outEl.innerHTML = `
        <div class="space-y-1">
          <div class="text-xs text-slate-500">Сдвиг: столбец <strong>${colDir}</strong>, строка <strong>${rowDir}</strong></div>
          <div>Итоговая формула в ячейке <code>${escapeHtml(toEl.value.toUpperCase())}</code>:
            <code class="text-base font-bold text-emerald-800 bg-emerald-50 px-2 py-0.5">${escapeHtml(shifted)}</code>
          </div>
        </div>
      `;
    }

    fromEl.addEventListener('input', updateShiftDemo);
    toEl.addEventListener('input', updateShiftDemo);
    formulaEl.addEventListener('input', updateShiftDemo);
    updateShiftDemo();
  }

  /* =========================================================
   * РАЗДЕЛ 2: ИНТЕРАКТИВНЫЙ СИМУЛЯТОР EXCEL
   * ========================================================= */
  function getActiveSimTask() {
    return (
      window.SimulatorData.SIMULATOR_TASKS.find((t) => t.id === state.activeSimTaskId) ||
      window.SimulatorData.SIMULATOR_TASKS[0]
    );
  }

  function loadSimTask(taskId) {
    state.activeSimTaskId = taskId;
    const task = getActiveSimTask();
    state.simCells = { ...task.initialCells };
    state.simActiveCell = task.initialActiveCell || 'A1';
    hideSimFeedback();
    document.getElementById('sim-task-hint-box').classList.add('hidden');
    renderSimulator();
  }

  function hideSimFeedback() {
    const fb = document.getElementById('sim-feedback');
    if (fb) {
      fb.classList.add('hidden');
      fb.className = 'hidden rounded-lg p-3 text-sm leading-relaxed';
      fb.textContent = '';
    }
  }

  function showSimFeedback(status, message) {
    const fb = document.getElementById('sim-feedback');
    if (!fb) return;
    const cls =
      status === 'success'
        ? 'feedback-success'
        : status === 'warn'
        ? 'feedback-warn'
        : 'feedback-error';
    fb.className = `rounded-lg p-3 text-sm leading-relaxed ${cls}`;
    fb.textContent = message;
  }

  function formatDisplayValue(cellRes) {
    if (!cellRes || cellRes.type === 'empty') return '';
    if (cellRes.type === 'error') return cellRes.value;
    if (cellRes.type === 'boolean') return cellRes.value ? 'TRUE' : 'FALSE';
    if (cellRes.type === 'number') {
      const n = cellRes.value;
      return Number.isInteger(n) ? String(n) : String(Number(n.toFixed(4)));
    }
    return String(cellRes.value);
  }

  function renderSimulator() {
    const tasks = window.SimulatorData.SIMULATOR_TASKS;
    const activeTask = getActiveSimTask();
    const totalGuided = tasks.filter((t) => !t.isSandbox).length;

    document.getElementById('sim-completed-badge').textContent = `${state.simCompleted.length} из ${totalGuided}`;

    // Список заданий
    const listEl = document.getElementById('sim-task-list');
    listEl.innerHTML = tasks
      .map((t) => {
        const done = state.simCompleted.includes(t.id);
        const active = t.id === activeTask.id;
        return `
          <button type="button" class="sim-task-btn ${active ? 'active' : ''}" data-task-id="${t.id}">
            <span class="truncate">${escapeHtml(t.title)}</span>
            <span class="shrink-0 text-xs">${t.isSandbox ? '🧪' : done ? '✅' : '○'}</span>
          </button>
        `;
      })
      .join('');

    listEl.querySelectorAll('.sim-task-btn').forEach((btn) => {
      btn.addEventListener('click', () => loadSimTask(btn.dataset.taskId));
    });

    // Детали задания
    document.getElementById('sim-task-category').textContent = activeTask.category;
    document.getElementById('sim-task-title').textContent = activeTask.title;
    document.getElementById('sim-task-instruction').textContent = activeTask.instruction;

    const statusBadge = document.getElementById('sim-task-status');
    if (activeTask.isSandbox) {
      statusBadge.textContent = 'Песочница';
      statusBadge.className = 'text-xs font-semibold px-2.5 py-1 rounded-full bg-blue-100 text-blue-700';
    } else if (state.simCompleted.includes(activeTask.id)) {
      statusBadge.textContent = '✓ Выполнено';
      statusBadge.className = 'text-xs font-semibold px-2.5 py-1 rounded-full bg-emerald-100 text-emerald-800';
    } else {
      statusBadge.textContent = 'Не решено';
      statusBadge.className = 'text-xs font-semibold px-2.5 py-1 rounded-full bg-slate-100 text-slate-600';
    }

    renderSimGrid();
  }

  function renderSimGrid() {
    const activeTask = getActiveSimTask();
    const evaluated = window.ExcelEngine.evaluateSheet(state.simCells, SIM_COLS, SIM_ROWS);
    const activeRef = window.ExcelEngine.parseCellRef(state.simActiveCell) || { col: 0, row: 0 };

    const gridEl = document.getElementById('sim-grid');
    let html = '<thead><tr><th class="corner-header"></th>';
    for (let c = 0; c < SIM_COLS; c++) {
      const colLetter = window.ExcelEngine.indexToCol(c);
      const isColActive = c === activeRef.col;
      html += `<th class="${isColActive ? 'active-col-hdr' : ''}">${colLetter}</th>`;
    }
    html += '</tr></thead><tbody>';

    for (let r = 0; r < SIM_ROWS; r++) {
      const isRowActive = r === activeRef.row;
      html += `<tr><th class="row-header ${isRowActive ? 'active-row-hdr' : ''}">${r + 1}</th>`;
      for (let c = 0; c < SIM_COLS; c++) {
        const addr = window.ExcelEngine.addrKey(c, r);
        const cellRes = evaluated[addr];
        const raw = state.simCells[addr] !== undefined ? String(state.simCells[addr]) : '';
        const isActive = addr === state.simActiveCell;
        const isTarget = activeTask.targetCells.includes(addr);

        let typeClass = 'is-text';
        if (cellRes.type === 'error') typeClass = 'is-error';
        else if (cellRes.type === 'number') typeClass = 'is-number';
        else if (cellRes.type === 'boolean') typeClass = 'is-bool';

        const display = state.simShowFormulas && raw ? raw : formatDisplayValue(cellRes);
        const titleHint = raw.startsWith('=')
          ? `${addr}: ${raw} = ${formatDisplayValue(cellRes)}`
          : addr;

        html += `<td class="excel-cell ${typeClass} ${isTarget ? 'is-target' : ''} ${
          isActive ? 'is-active' : ''
        }" data-addr="${addr}" title="${escapeHtml(titleHint)}">${escapeHtml(display)}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody>';
    gridEl.innerHTML = html;

    // Обновляем строку формул и строку состояния
    document.getElementById('sim-name-box').textContent = state.simActiveCell;
    const fxInput = document.getElementById('sim-formula-input');
    fxInput.value = state.simCells[state.simActiveCell] || '';

    const activeEval = evaluated[state.simActiveCell];
    const calcInfo = document.getElementById('sim-statusbar-calc');
    if (activeEval && activeEval.raw && activeEval.raw.startsWith('=')) {
      calcInfo.textContent = `Значение ${state.simActiveCell}: ${formatDisplayValue(activeEval)}`;
    } else if (activeTask.targetCells.length > 0) {
      calcInfo.textContent = `Целевые ячейки: ${activeTask.targetCells.join(', ')}`;
    } else {
      calcInfo.textContent = 'Свободный лист';
    }

    // Обработчики ячеек
    gridEl.querySelectorAll('.excel-cell').forEach((td) => {
      td.addEventListener('click', () => {
        state.simActiveCell = td.dataset.addr;
        renderSimGrid();
      });
      td.addEventListener('dblclick', () => {
        startInlineCellEdit(td, td.dataset.addr);
      });
    });

    const toggleBtn = document.getElementById('sim-toggle-formulas-btn');
    toggleBtn.classList.toggle('active', state.simShowFormulas);
  }

  function commitCellValue(addr, val) {
    const trimmed = String(val);
    if (trimmed === '') {
      delete state.simCells[addr];
    } else {
      state.simCells[addr] = trimmed;
    }
    hideSimFeedback();
    renderSimGrid();
  }

  function startInlineCellEdit(td, addr) {
    state.simActiveCell = addr;
    const raw = state.simCells[addr] || '';
    td.innerHTML = '';
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'excel-cell-inline-input';
    input.value = raw;
    td.appendChild(input);
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);

    let finished = false;
    function finish(save, moveDown) {
      if (finished) return;
      finished = true;
      if (save) {
        if (input.value === '') delete state.simCells[addr];
        else state.simCells[addr] = input.value;
        hideSimFeedback();
      }
      if (moveDown) {
        const ref = window.ExcelEngine.parseCellRef(addr);
        if (ref && ref.row + 1 < SIM_ROWS) {
          state.simActiveCell = window.ExcelEngine.addrKey(ref.col, ref.row + 1);
        }
      }
      renderSimGrid();
    }

    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        finish(true, true);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        finish(false, false);
      }
    });

    input.addEventListener('blur', () => finish(true, false));
  }

  function setupSimulatorListeners() {
    const fxInput = document.getElementById('sim-formula-input');
    const applyBtn = document.getElementById('sim-apply-formula-btn');

    function syncPendingFormulaBar() {
      const currentRaw = state.simCells[state.simActiveCell] || '';
      if (fxInput.value !== currentRaw) {
        if (fxInput.value === '') {
          delete state.simCells[state.simActiveCell];
        } else {
          state.simCells[state.simActiveCell] = fxInput.value;
        }
        renderSimGrid();
      }
    }

    function applyFromBar() {
      commitCellValue(state.simActiveCell, fxInput.value);
    }

    fxInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        applyFromBar();
        const ref = window.ExcelEngine.parseCellRef(state.simActiveCell);
        if (ref && ref.row + 1 < SIM_ROWS) {
          state.simActiveCell = window.ExcelEngine.addrKey(ref.col, ref.row + 1);
          renderSimGrid();
        }
      }
    });

    applyBtn.addEventListener('click', applyFromBar);

    document.getElementById('sim-toggle-formulas-btn').addEventListener('click', () => {
      state.simShowFormulas = !state.simShowFormulas;
      renderSimGrid();
    });

    document.getElementById('sim-clear-cell-btn').addEventListener('click', () => {
      commitCellValue(state.simActiveCell, '');
    });

    document.getElementById('sim-fill-down-btn').addEventListener('click', () => {
      syncPendingFormulaBar();
      const ref = window.ExcelEngine.parseCellRef(state.simActiveCell);
      if (!ref || ref.row + 1 >= SIM_ROWS) return;
      const srcRaw = state.simCells[state.simActiveCell] || '';
      const targetAddr = window.ExcelEngine.addrKey(ref.col, ref.row + 1);
      state.simCells[targetAddr] = srcRaw.startsWith('=')
        ? window.ExcelEngine.shiftFormula(srcRaw, 0, 1)
        : srcRaw;
      state.simActiveCell = targetAddr;
      hideSimFeedback();
      renderSimGrid();
    });

    document.getElementById('sim-fill-right-btn').addEventListener('click', () => {
      syncPendingFormulaBar();
      const ref = window.ExcelEngine.parseCellRef(state.simActiveCell);
      if (!ref || ref.col + 1 >= SIM_COLS) return;
      const srcRaw = state.simCells[state.simActiveCell] || '';
      const targetAddr = window.ExcelEngine.addrKey(ref.col + 1, ref.row);
      state.simCells[targetAddr] = srcRaw.startsWith('=')
        ? window.ExcelEngine.shiftFormula(srcRaw, 1, 0)
        : srcRaw;
      state.simActiveCell = targetAddr;
      hideSimFeedback();
      renderSimGrid();
    });

    document.getElementById('sim-hint-btn').addEventListener('click', () => {
      const task = getActiveSimTask();
      const box = document.getElementById('sim-task-hint-box');
      box.textContent = `💡 Подсказка: ${task.hint}`;
      box.classList.toggle('hidden');
    });

    document.getElementById('sim-reset-task-btn').addEventListener('click', () => {
      loadSimTask(state.activeSimTaskId);
    });

    document.getElementById('sim-check-btn').addEventListener('click', () => {
      syncPendingFormulaBar();
      const task = getActiveSimTask();
      const evaluated = window.ExcelEngine.evaluateSheet(state.simCells, SIM_COLS, SIM_ROWS);
      const res = task.validate(state.simCells, evaluated, window.ExcelEngine);
      showSimFeedback(res.status, res.message);
      if (res.ok && !task.isSandbox) {
        if (!state.simCompleted.includes(task.id)) {
          state.simCompleted.push(task.id);
          saveProgress();
          updateHeaderStats();
          renderSimulator();
          // Повторно показать успешный фидбек после перерисовки
          showSimFeedback(res.status, res.message);
        }
      }
    });

    // Быстрая вставка функций в строку формул
    document.querySelectorAll('.fn-chip').forEach((chip) => {
      chip.addEventListener('click', () => {
        const insertStr = chip.dataset.insert;
        const start = fxInput.selectionStart ?? fxInput.value.length;
        const end = fxInput.selectionEnd ?? fxInput.value.length;
        if (insertStr.startsWith('=') && fxInput.value.startsWith('=')) {
          const fnOnly = insertStr.slice(1);
          fxInput.value = fxInput.value.slice(0, start) + fnOnly + fxInput.value.slice(end);
          fxInput.focus();
          fxInput.setSelectionRange(start + fnOnly.length, start + fnOnly.length);
        } else {
          fxInput.value = fxInput.value.slice(0, start) + insertStr + fxInput.value.slice(end);
          fxInput.focus();
          fxInput.setSelectionRange(start + insertStr.length, start + insertStr.length);
        }
      });
    });

    // Навигация стрелками по сетке симулятора
    document.addEventListener('keydown', (e) => {
      if (state.activeTab !== 'simulator') return;
      const tag = document.activeElement ? document.activeElement.tagName : '';
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;

      const ref = window.ExcelEngine.parseCellRef(state.simActiveCell);
      if (!ref) return;
      let { col, row } = ref;
      let handled = false;

      if (e.key === 'ArrowUp' && row > 0) {
        row--;
        handled = true;
      } else if (e.key === 'ArrowDown' && row + 1 < SIM_ROWS) {
        row++;
        handled = true;
      } else if (e.key === 'ArrowLeft' && col > 0) {
        col--;
        handled = true;
      } else if (e.key === 'ArrowRight' && col + 1 < SIM_COLS) {
        col++;
        handled = true;
      } else if (e.key === 'Delete') {
        commitCellValue(state.simActiveCell, '');
        handled = true;
      }

      if (handled) {
        e.preventDefault();
        state.simActiveCell = window.ExcelEngine.addrKey(col, row);
        renderSimGrid();
      }
    });
  }

  /* =========================================================
   * РАЗДЕЛ 3: ТЕСТЫ В ФОРМАТЕ ГЭК / ДИМ
   * ========================================================= */
  function getFilteredQuestions() {
    const all = window.TestsData.TEST_QUESTIONS;
    if (state.testFilter === 'all') return all;
    return all.filter((q) => q.topic === state.testFilter);
  }

  function isQuestionCorrect(q) {
    const ans = state.testAnswers[q.id];
    if (ans === undefined || ans === null || String(ans).trim() === '') return false;
    if (q.type === 'mcq') {
      return ans === q.correct;
    }
    return String(ans).trim().toLowerCase() === String(q.correct).trim().toLowerCase();
  }

  function renderTests() {
    const questions = getFilteredQuestions();
    const navEl = document.getElementById('test-navigator');
    const containerEl = document.getElementById('test-questions-container');
    const summaryEl = document.getElementById('test-results-summary');

    const answeredCount = questions.filter((q) => {
      const a = state.testAnswers[q.id];
      return a !== undefined && a !== null && String(a).trim() !== '';
    }).length;

    document.getElementById('test-answered-count').textContent = `${answeredCount} из ${questions.length}`;
    const pct = questions.length > 0 ? Math.round((answeredCount / questions.length) * 100) : 0;
    document.getElementById('test-progress-bar').style.width = `${pct}%`;

    // Навигатор по номерам
    navEl.innerHTML = questions
      .map((q, idx) => {
        const hasAns =
          state.testAnswers[q.id] !== undefined && String(state.testAnswers[q.id]).trim() !== '';
        let cls = '';
        if (state.testSubmitted) {
          cls = isQuestionCorrect(q) ? 'correct' : 'wrong';
        } else if (hasAns) {
          cls = 'answered';
        }
        return `<button type="button" class="test-nav-dot ${cls}" data-scroll-q="${q.id}">${idx + 1}</button>`;
      })
      .join('');

    navEl.querySelectorAll('.test-nav-dot').forEach((dot) => {
      dot.addEventListener('click', () => {
        const target = document.getElementById(`question-card-${dot.dataset.scrollQ}`);
        if (target) target.scrollIntoView({ behavior: 'smooth', block: 'center' });
      });
    });

    // Итоги теста
    if (state.testSubmitted) {
      let correctCount = 0;
      let wrongCount = 0;
      let emptyCount = 0;
      questions.forEach((q) => {
        const a = state.testAnswers[q.id];
        if (a === undefined || String(a).trim() === '') emptyCount++;
        else if (isQuestionCorrect(q)) correctCount++;
        else wrongCount++;
      });
      const scorePct = questions.length > 0 ? Math.round((correctCount / questions.length) * 100) : 0;

      summaryEl.classList.remove('hidden');
      summaryEl.innerHTML = `
        <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-4">
          <div>
            <span class="text-xs font-bold uppercase tracking-wider text-emerald-700">Результаты проверки</span>
            <h3 class="text-2xl font-bold text-slate-900 mt-1">
              Вы набрали ${correctCount} из ${questions.length} (${scorePct}%)
            </h3>
            <p class="text-sm text-slate-600 mt-1">
              Изучите объяснения под неверными ответами, чтобы закрепить правила ГЭК.
            </p>
          </div>
          <div class="grid grid-cols-3 gap-3 text-center">
            <div class="bg-white rounded-xl px-4 py-2.5 border border-emerald-200">
              <div class="text-xl font-bold text-emerald-700">${correctCount}</div>
              <div class="text-xs text-slate-500">Правильно</div>
            </div>
            <div class="bg-white rounded-xl px-4 py-2.5 border border-rose-200">
              <div class="text-xl font-bold text-rose-600">${wrongCount}</div>
              <div class="text-xs text-slate-500">С ошибкой</div>
            </div>
            <div class="bg-white rounded-xl px-4 py-2.5 border border-slate-200">
              <div class="text-xl font-bold text-slate-600">${emptyCount}</div>
              <div class="text-xs text-slate-500">Без ответа</div>
            </div>
          </div>
        </div>
      `;
    } else {
      summaryEl.classList.add('hidden');
    }

    // Рендер карточек вопросов
    containerEl.innerHTML = questions
      .map((q, idx) => {
        const userAns = state.testAnswers[q.id] || '';
        const qCorrect = state.testSubmitted && isQuestionCorrect(q);
        const qWrong = state.testSubmitted && !qCorrect;

        let badgeHtml = `<span class="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600">${q.topicLabel}</span>`;
        if (state.testSubmitted) {
          badgeHtml = qCorrect
            ? `<span class="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800">✓ Верно</span>`
            : `<span class="text-xs font-semibold px-2.5 py-0.5 rounded-full bg-rose-100 text-rose-800">✕ Неверно (ответ: ${escapeHtml(
                q.correct
              )})</span>`;
        }

        const promptBody = q.questionHtml ? q.questionHtml : `<p class="text-slate-800">${q.question}</p>`;

        let answerControlHtml = '';
        if (q.type === 'mcq') {
          answerControlHtml = `
            <div class="grid grid-cols-1 gap-2 mt-3">
              ${q.options
                .map((opt) => {
                  const selected = userAns === opt.id;
                  let stateCls = selected ? 'selected' : '';
                  if (state.testSubmitted) {
                    if (opt.id === q.correct) stateCls = 'is-correct';
                    else if (selected && opt.id !== q.correct) stateCls = 'is-wrong';
                  }
                  return `
                    <label class="option-label ${stateCls}">
                      <input type="radio" name="q-${q.id}" value="${opt.id}" ${
                        selected ? 'checked' : ''
                      } class="mt-1 accent-emerald-700" />
                      <span><strong class="mr-1.5">${opt.id})</strong> ${opt.text}</span>
                    </label>
                  `;
                })
                .join('')}
            </div>
          `;
        } else {
          let inputBorder = '';
          if (state.testSubmitted) {
            inputBorder = qCorrect ? 'border-emerald-500 bg-emerald-50' : 'border-rose-400 bg-rose-50';
          }
          answerControlHtml = `
            <div class="mt-3 max-w-sm">
              <label class="block text-xs font-semibold text-slate-500 mb-1" for="q-input-${q.id}">Ваш ответ (число):</label>
              <input
                id="q-input-${q.id}"
                type="text"
                class="text-input w-full font-mono ${inputBorder}"
                data-q-input="${q.id}"
                value="${escapeHtml(userAns)}"
                placeholder="${escapeHtml(q.placeholder || 'Введите ответ...')}"
              />
            </div>
          `;
        }

        return `
          <article class="card p-5 space-y-3" id="question-card-${q.id}">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <span class="text-sm font-bold text-emerald-800">Вопрос ${idx + 1}</span>
              ${badgeHtml}
            </div>
            <div class="text-sm sm:text-base text-slate-800 leading-relaxed">
              ${promptBody}
            </div>
            ${answerControlHtml}
            <div class="pt-2 border-t border-slate-100">
              <button type="button" class="btn-secondary text-xs py-1.5 px-3" data-toggle-exp="${q.id}">
                Показать объяснение
              </button>
              <div id="exp-box-${q.id}" class="${
                qWrong ? '' : 'hidden'
              } mt-3 p-3.5 rounded-lg bg-emerald-50/70 border border-emerald-200 text-sm text-slate-700 leading-relaxed">
                <strong class="text-emerald-900">Разбор решения:</strong> ${q.explanation}
              </div>
            </div>
          </article>
        `;
      })
      .join('');

    // Слушатели MCQ
    containerEl.querySelectorAll('input[type="radio"]').forEach((radio) => {
      radio.addEventListener('change', (e) => {
        const qId = Number(e.target.name.replace('q-', ''));
        state.testAnswers[qId] = e.target.value;
        saveProgress();
        renderTests();
      });
    });

    // Слушатели открытого ввода
    containerEl.querySelectorAll('[data-q-input]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const qId = Number(e.target.dataset.qInput);
        state.testAnswers[qId] = e.target.value;
        saveProgress();
        // Обновляем только счётчик прогресса и точку в навигаторе без потери фокуса
        const qs = getFilteredQuestions();
        const cnt = qs.filter((item) => String(state.testAnswers[item.id] || '').trim() !== '').length;
        document.getElementById('test-answered-count').textContent = `${cnt} из ${qs.length}`;
        const p = qs.length > 0 ? Math.round((cnt / qs.length) * 100) : 0;
        document.getElementById('test-progress-bar').style.width = `${p}%`;
        const dot = document.querySelector(`[data-scroll-q="${qId}"]`);
        if (dot && !state.testSubmitted) {
          dot.classList.toggle('answered', String(e.target.value).trim() !== '');
        }
      });
    });

    // Кнопки «Показать объяснение»
    containerEl.querySelectorAll('[data-toggle-exp]').forEach((btn) => {
      const qId = btn.dataset.toggleExp;
      const box = document.getElementById(`exp-box-${qId}`);
      if (box && !box.classList.contains('hidden')) {
        btn.textContent = 'Скрыть объяснение';
      }
      btn.addEventListener('click', () => {
        const isHidden = box.classList.toggle('hidden');
        btn.textContent = isHidden ? 'Показать объяснение' : 'Скрыть объяснение';
      });
    });
  }

  function setupTestListeners() {
    document.getElementById('test-topic-filter').addEventListener('change', (e) => {
      state.testFilter = e.target.value;
      renderTests();
    });

    document.getElementById('test-submit-btn').addEventListener('click', () => {
      state.testSubmitted = true;
      const totalCorrectAll = window.TestsData.TEST_QUESTIONS.filter((q) => isQuestionCorrect(q)).length;
      if (totalCorrectAll > state.testBestScore) {
        state.testBestScore = totalCorrectAll;
      }
      saveProgress();
      updateHeaderStats();
      renderTests();
      const summary = document.getElementById('test-results-summary');
      if (summary) summary.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });

    document.getElementById('test-reset-btn').addEventListener('click', () => {
      state.testAnswers = {};
      state.testSubmitted = false;
      saveProgress();
      renderTests();
    });
  }

  /* =========================================================
   * РАЗДЕЛ 4: ШПАРГАЛКА ПО ФУНКЦИЯМ
   * ========================================================= */
  function renderCheatsheet() {
    const grid = document.getElementById('cheat-functions-grid');
    const query = state.cheatSearch.trim().toLowerCase();
    const cat = state.cheatCategory;

    const list = window.TheoryData.CHEATSHEET_FUNCTIONS.filter((fn) => {
      const matchCat = cat === 'all' || fn.category === cat;
      const matchQuery =
        !query ||
        fn.name.toLowerCase().includes(query) ||
        fn.desc.toLowerCase().includes(query) ||
        fn.syntax.toLowerCase().includes(query);
      return matchCat && matchQuery;
    });

    if (list.length === 0) {
      grid.innerHTML =
        '<div class="col-span-full card p-6 text-center text-slate-500 text-sm">По вашему запросу функции не найдены.</div>';
      return;
    }

    grid.innerHTML = list
      .map(
        (fn) => `
        <article class="card p-4 flex flex-col justify-between space-y-3">
          <div class="space-y-2">
            <div class="flex items-center justify-between gap-2">
              <h3 class="text-lg font-bold font-mono text-emerald-800">${fn.name}</h3>
              <span class="text-xs font-semibold px-2 py-0.5 rounded bg-slate-100 text-slate-600">${fn.categoryLabel}</span>
            </div>
            <div class="text-xs font-mono bg-slate-50 border border-slate-200 rounded p-2 text-slate-800">
              ${escapeHtml(fn.syntax)}
            </div>
            <p class="text-sm text-slate-700 leading-relaxed">${fn.desc}</p>
            <div class="text-xs bg-emerald-50/70 border border-emerald-200 rounded-lg p-2.5 space-y-1">
              <div><strong>Пример:</strong> <code>${escapeHtml(fn.example)}</code></div>
              <div class="text-slate-600">Данные: ${escapeHtml(fn.exampleData)}</div>
              <div><strong>Результат:</strong> <span class="font-semibold text-emerald-900">${escapeHtml(fn.result)}</span></div>
            </div>
          </div>
          <div class="pt-2 border-t border-slate-100 space-y-2">
            <p class="text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded p-2">
              <strong>⚠️ Ловушка ГЭК:</strong> ${escapeHtml(fn.trap)}
            </p>
          </div>
        </article>
      `
      )
      .join('');
  }

  function setupCheatsheetListeners() {
    document.getElementById('cheat-search-input').addEventListener('input', (e) => {
      state.cheatSearch = e.target.value;
      renderCheatsheet();
    });
    document.getElementById('cheat-category-filter').addEventListener('change', (e) => {
      state.cheatCategory = e.target.value;
      renderCheatsheet();
    });
  }

  /* =========================================================
   * ИНИЦИАЛИЗАЦИЯ
   * ========================================================= */
  function init() {
    loadProgress();

    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    document.getElementById('reset-progress-btn').addEventListener('click', () => {
      state.simCompleted = [];
      state.testAnswers = {};
      state.testSubmitted = false;
      state.testBestScore = 0;
      saveProgress();
      updateHeaderStats();
      loadSimTask(state.activeSimTaskId);
      renderTests();
    });

    setupSimulatorListeners();
    setupTestListeners();
    setupCheatsheetListeners();

    updateHeaderStats();
    renderTheory();
    loadSimTask(state.activeSimTaskId);
    renderTests();
    renderCheatsheet();
  }

  document.addEventListener('DOMContentLoaded', init);
})();
