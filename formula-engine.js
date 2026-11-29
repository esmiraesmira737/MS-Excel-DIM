/**
 * Движок вычисления формул Excel для симулятора ГЭК (ДИМ).
 * Поддерживает ссылки (A1, $A$1, $A1, A$1), диапазоны (A1:B5),
 * сдвиг формул при копировании и функции:
 * SUM, AVERAGE, COUNT, COUNTA, COUNTIF, IF, MIN, MAX, POWER, SQRT, PRODUCT.
 */
(function (global) {
  'use strict';

  const SUPPORTED_FUNCTIONS = [
    'SUM',
    'AVERAGE',
    'COUNT',
    'COUNTA',
    'COUNTIF',
    'IF',
    'MIN',
    'MAX',
    'POWER',
    'SQRT',
    'PRODUCT'
  ];

  const ERROR_CODES = ['#DIV/0!', '#NAME?', '#VALUE!', '#REF!', '#NUM!', '#N/A', '#CYCLE!'];

  class ExcelError extends Error {
    constructor(code, detail) {
      super(detail || code);
      this.code = code;
      this.detail = detail || '';
    }
  }

  function colToIndex(colStr) {
    let idx = 0;
    const upper = colStr.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
      idx = idx * 26 + (upper.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function indexToCol(index) {
    let n = index + 1;
    let res = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      res = String.fromCharCode(65 + rem) + res;
      n = Math.floor((n - 1) / 26);
    }
    return res;
  }

  function parseCellRef(refStr) {
    const match = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,5})$/.exec(refStr.trim());
    if (!match) return null;
    const absCol = match[1] === '$';
    const col = colToIndex(match[2]);
    const absRow = match[3] === '$';
    const row = parseInt(match[4], 10) - 1;
    if (col < 0 || row < 0) return null;
    return { col, row, absCol, absRow };
  }

  function formatCellRef(ref) {
    return (
      (ref.absCol ? '$' : '') +
      indexToCol(ref.col) +
      (ref.absRow ? '$' : '') +
      (ref.row + 1)
    );
  }

  function addrKey(col, row) {
    return indexToCol(col) + (row + 1);
  }

  /**
   * Сдвиг формулы при копировании из одной ячейки в другую.
   * Не затрагивает содержимое строковых литералов в кавычках.
   */
  function shiftFormula(formula, dCol, dRow) {
    if (typeof formula !== 'string' || !formula.startsWith('=')) {
      return formula;
    }

    let out = '';
    let i = 0;
    const len = formula.length;

    while (i < len) {
      const ch = formula[i];

      // Пропускаем строковые литералы
      if (ch === '"') {
        let j = i + 1;
        while (j < len) {
          if (formula[j] === '"' && formula[j + 1] === '"') {
            j += 2;
          } else if (formula[j] === '"') {
            j++;
            break;
          } else {
            j++;
          }
        }
        out += formula.slice(i, j);
        i = j;
        continue;
      }

      // Проверяем возможную ссылку на ячейку
      const rest = formula.slice(i);
      const refMatch = /^(\$?[A-Za-z]{1,3}\$?\d{1,5})(?![A-Za-z0-9_(])/.exec(rest);
      const prevChar = i > 0 ? formula[i - 1] : '';
      if (refMatch && !/[A-Za-z0-9_]/.test(prevChar)) {
        const parsed = parseCellRef(refMatch[1]);
        if (parsed) {
          const newCol = parsed.absCol ? parsed.col : parsed.col + dCol;
          const newRow = parsed.absRow ? parsed.row : parsed.row + dRow;
          if (newCol < 0 || newRow < 0) {
            out += '#REF!';
          } else {
            out += formatCellRef({
              col: newCol,
              row: newRow,
              absCol: parsed.absCol,
              absRow: parsed.absRow
            });
          }
          i += refMatch[1].length;
          continue;
        }
      }

      out += ch;
      i++;
    }

    return out;
  }

  /**
   * Токенайзер формулы Excel.
   */
  function tokenize(expr) {
    const tokens = [];
    let i = 0;
    const len = expr.length;

    while (i < len) {
      const ch = expr[i];

      if (/\s/.test(ch)) {
        i++;
        continue;
      }

      // Строковый литерал
      if (ch === '"') {
        let str = '';
        i++;
        let closed = false;
        while (i < len) {
          if (expr[i] === '"' && expr[i + 1] === '"') {
            str += '"';
            i += 2;
          } else if (expr[i] === '"') {
            closed = true;
            i++;
            break;
          } else {
            str += expr[i];
            i++;
          }
        }
        if (!closed) {
          throw new ExcelError('#VALUE!', 'Незакрытая кавычка в строке.');
        }
        tokens.push({ type: 'STRING', value: str });
        continue;
      }

      // Коды ошибок как литералы
      if (ch === '#') {
        const errMatch = /^#(DIV\/0!|NAME\?|VALUE!|REF!|NUM!|N\/A|CYCLE!)/.exec(expr.slice(i));
        if (errMatch) {
          tokens.push({ type: 'ERROR', value: errMatch[0] });
          i += errMatch[0].length;
          continue;
        }
        throw new ExcelError('#NAME?', 'Неизвестный код ошибки.');
      }

      // Операторы сравнения из двух символов
      const two = expr.slice(i, i + 2);
      if (two === '<>' || two === '<=' || two === '>=') {
        tokens.push({ type: 'OP', value: two });
        i += 2;
        continue;
      }

      // Односимвольные операторы и разделители
      if ('+-*/^&=<>'.includes(ch)) {
        tokens.push({ type: 'OP', value: ch });
        i++;
        continue;
      }

      if (ch === '(' || ch === ')' || ch === ':' || ch === ';' || ch === ',') {
        const map = {
          '(': 'LPAREN',
          ')': 'RPAREN',
          ':': 'COLON',
          ';': 'SEP',
          ',': 'SEP'
        };
        tokens.push({ type: map[ch], value: ch });
        i++;
        continue;
      }

      // Числа
      if (/\d/.test(ch) || (ch === '.' && /\d/.test(expr[i + 1] || ''))) {
        const numMatch = /^\d+(\.\d+)?/.exec(expr.slice(i));
        if (numMatch) {
          tokens.push({ type: 'NUMBER', value: parseFloat(numMatch[0]) });
          i += numMatch[0].length;
          continue;
        }
      }

      // Ссылка на ячейку ($A$1, A1)
      const refMatch = /^\$?[A-Za-z]{1,3}\$?\d{1,5}(?![A-Za-z0-9_(])/.exec(expr.slice(i));
      if (refMatch) {
        const parsed = parseCellRef(refMatch[0]);
        if (parsed) {
          tokens.push({ type: 'CELL', value: refMatch[0], ref: parsed });
          i += refMatch[0].length;
          continue;
        }
      }

      // Идентификатор: имя функции или булево значение
      const idMatch = /^[A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_.]*/.exec(expr.slice(i));
      if (idMatch) {
        const ident = idMatch[0].toUpperCase();
        if (ident === 'TRUE' || ident === 'ИСТИНА') {
          tokens.push({ type: 'BOOL', value: true });
        } else if (ident === 'FALSE' || ident === 'ЛОЖЬ') {
          tokens.push({ type: 'BOOL', value: false });
        } else {
          tokens.push({ type: 'IDENT', value: ident });
        }
        i += idMatch[0].length;
        continue;
      }

      throw new ExcelError('#VALUE!', `Недопустимый символ «${ch}» в формуле.`);
    }

    return tokens;
  }

  /**
   * Парсер в AST.
   */
  function parseTokens(tokens) {
    let pos = 0;

    function peek(offset = 0) {
      return tokens[pos + offset] || null;
    }

    function consume() {
      return tokens[pos++];
    }

    function parseComparison() {
      let left = parseConcat();
      while (peek() && peek().type === 'OP' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().value)) {
        const op = consume().value;
        const right = parseConcat();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseConcat() {
      let left = parseAddSub();
      while (peek() && peek().type === 'OP' && peek().value === '&') {
        const op = consume().value;
        const right = parseAddSub();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseAddSub() {
      let left = parseMulDiv();
      while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMulDiv();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseMulDiv() {
      let left = parsePower();
      while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = consume().value;
        const right = parsePower();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parsePower() {
      let left = parseUnary();
      while (peek() && peek().type === 'OP' && peek().value === '^') {
        const op = consume().value;
        const right = parseUnary();
        left = { type: 'BINOP', op, left, right };
      }
      return left;
    }

    function parseUnary() {
      if (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const arg = parseUnary();
        return { type: 'UNARY', op, arg };
      }
      return parsePrimary();
    }

    function parsePrimary() {
      const tok = peek();
      if (!tok) {
        throw new ExcelError('#VALUE!', 'Неожиданный конец формулы.');
      }

      if (tok.type === 'NUMBER' || tok.type === 'STRING' || tok.type === 'BOOL') {
        consume();
        return { type: 'LITERAL', value: tok.value };
      }

      if (tok.type === 'ERROR') {
        consume();
        throw new ExcelError(tok.value);
      }

      if (tok.type === 'CELL') {
        consume();
        if (peek() && peek().type === 'COLON') {
          consume();
          const endTok = peek();
          if (!endTok || endTok.type !== 'CELL') {
            throw new ExcelError('#REF!', 'Некорректная правая граница диапазона.');
          }
          consume();
          return { type: 'RANGE', start: tok.ref, end: endTok.ref };
        }
        return { type: 'CELL', ref: tok.ref };
      }

      if (tok.type === 'IDENT') {
        consume();
        if (peek() && peek().type === 'LPAREN') {
          consume(); // '('
          const args = [];
          if (peek() && peek().type !== 'RPAREN') {
            args.push(parseComparison());
            while (peek() && peek().type === 'SEP') {
              consume();
              args.push(parseComparison());
            }
          }
          if (!peek() || peek().type !== 'RPAREN') {
            throw new ExcelError('#VALUE!', 'Отсутствует закрывающая скобка ).');
          }
          consume(); // ')'
          return { type: 'CALL', name: tok.value, args };
        }
        throw new ExcelError('#NAME?', `Неизвестное имя «${tok.value}».`);
      }

      if (tok.type === 'LPAREN') {
        consume();
        const inner = parseComparison();
        if (!peek() || peek().type !== 'RPAREN') {
          throw new ExcelError('#VALUE!', 'Отсутствует закрывающая скобка ).');
        }
        consume();
        return inner;
      }

      throw new ExcelError('#VALUE!', 'Синтаксическая ошибка в формуле.');
    }

    const ast = parseComparison();
    if (pos < tokens.length) {
      throw new ExcelError('#VALUE!', 'Лишние символы в конце формулы.');
    }
    return ast;
  }

  function isEmpty(val) {
    return val === null || val === undefined || val === '';
  }

  function toNumberStrict(val) {
    if (typeof val === 'number') return val;
    if (typeof val === 'boolean') return val ? 1 : 0;
    if (isEmpty(val)) return 0;
    if (typeof val === 'string') {
      const trimmed = val.trim();
      if (trimmed === '') return 0;
      const n = Number(trimmed);
      if (!Number.isNaN(n)) return n;
    }
    throw new ExcelError('#VALUE!', 'Ожидалось число, но получен текст.');
  }

  function toBool(val) {
    if (typeof val === 'boolean') return val;
    if (typeof val === 'number') return val !== 0;
    if (typeof val === 'string') {
      const up = val.trim().toUpperCase();
      if (up === 'TRUE' || up === 'ИСТИНА') return true;
      if (up === 'FALSE' || up === 'ЛОЖЬ') return false;
    }
    throw new ExcelError('#VALUE!', 'Условие должно возвращать логическое значение.');
  }

  function compareValues(a, b) {
    if (typeof a === 'number' && typeof b === 'number') {
      return a - b;
    }
    if (typeof a === 'boolean' && typeof b === 'boolean') {
      return (a ? 1 : 0) - (b ? 1 : 0);
    }
    // В Excel: числа < текст < логические
    const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (rank(a) !== rank(b)) {
      return rank(a) - rank(b);
    }
    const sa = String(a).toLowerCase();
    const sb = String(b).toLowerCase();
    if (sa < sb) return -1;
    if (sa > sb) return 1;
    return 0;
  }

  function matchesCriteria(cellVal, criteriaRaw) {
    if (typeof criteriaRaw === 'number') {
      return typeof cellVal === 'number' && cellVal === criteriaRaw;
    }
    if (typeof criteriaRaw === 'boolean') {
      return typeof cellVal === 'boolean' && cellVal === criteriaRaw;
    }
    const crit = String(criteriaRaw === null || criteriaRaw === undefined ? '' : criteriaRaw).trim();
    const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(crit);
    if (opMatch) {
      const op = opMatch[1];
      const rhsRaw = opMatch[2].trim();
      const rhsNum = rhsRaw !== '' && !Number.isNaN(Number(rhsRaw)) ? Number(rhsRaw) : null;

      if (rhsNum !== null) {
        if (typeof cellVal !== 'number') {
          if (op === '<>') return true;
          return false;
        }
        if (op === '>') return cellVal > rhsNum;
        if (op === '<') return cellVal < rhsNum;
        if (op === '>=') return cellVal >= rhsNum;
        if (op === '<=') return cellVal <= rhsNum;
        if (op === '=') return cellVal === rhsNum;
        if (op === '<>') return cellVal !== rhsNum;
      } else {
        const cStr = isEmpty(cellVal) ? '' : String(cellVal).toLowerCase();
        const rStr = rhsRaw.toLowerCase();
        if (op === '=') return cStr === rStr;
        if (op === '<>') return cStr !== rStr;
        if (op === '>') return cStr > rStr;
        if (op === '<') return cStr < rStr;
        if (op === '>=') return cStr >= rStr;
        if (op === '<=') return cStr <= rStr;
      }
    }

    // Точное или масочное совпадение
    if (crit !== '' && !Number.isNaN(Number(crit)) && typeof cellVal === 'number') {
      return cellVal === Number(crit);
    }
    const pattern = crit
      .replace(/[.+^${}()|[\]\\]/g, '\\$&')
      .replace(/\*/g, '.*')
      .replace(/\?/g, '.');
    const regex = new RegExp('^' + pattern + '$', 'i');
    return regex.test(isEmpty(cellVal) ? '' : String(cellVal));
  }

  /**
   * Полный пересчёт листа.
   * rawCells: объект { "A1": "=SUM(B2:B6)", "B2": "10", ... }
   */
  function evaluateSheet(rawCells, maxCols = 6, maxRows = 10) {
    const cache = {};
    const visiting = new Set();

    function parseScalar(raw) {
      if (raw === null || raw === undefined || raw === '') {
        return { value: '', type: 'empty' };
      }
      const str = String(raw);
      const trimmed = str.trim();
      if (trimmed === '') {
        return { value: '', type: 'empty' };
      }
      if (ERROR_CODES.includes(trimmed)) {
        return { value: trimmed, type: 'error', error: trimmed };
      }
      const up = trimmed.toUpperCase();
      if (up === 'TRUE' || up === 'ИСТИНА') {
        return { value: true, type: 'boolean' };
      }
      if (up === 'FALSE' || up === 'ЛОЖЬ') {
        return { value: false, type: 'boolean' };
      }
      // Поддержка десятичной точки и запятой в обычных числовых ячейках
      const normalizedNum = trimmed.replace(',', '.');
      if (/^[+-]?(\d+(\.\d+)?|\.\d+)$/.test(normalizedNum)) {
        return { value: parseFloat(normalizedNum), type: 'number' };
      }
      return { value: str, type: 'text' };
    }

    function evalCell(key) {
      if (cache[key]) return cache[key];
      if (visiting.has(key)) {
        return { raw: rawCells[key] || '', value: '#CYCLE!', type: 'error', error: '#CYCLE!' };
      }

      const raw = rawCells[key] !== undefined ? String(rawCells[key]) : '';
      if (!raw.startsWith('=')) {
        const res = { raw, ...parseScalar(raw) };
        cache[key] = res;
        return res;
      }

      visiting.add(key);
      try {
        const tokens = tokenize(raw.slice(1));
        const ast = parseTokens(tokens);
        const val = evalAst(ast);
        const type =
          typeof val === 'number'
            ? 'number'
            : typeof val === 'boolean'
            ? 'boolean'
            : isEmpty(val)
            ? 'empty'
            : 'text';
        const res = { raw, value: val, type };
        cache[key] = res;
        visiting.delete(key);
        return res;
      } catch (err) {
        visiting.delete(key);
        const code = err instanceof ExcelError ? err.code : '#VALUE!';
        const res = { raw, value: code, type: 'error', error: code, errorDetail: err.detail || '' };
        cache[key] = res;
        return res;
      }
    }

    function expandRange(node) {
      const c1 = Math.min(node.start.col, node.end.col);
      const c2 = Math.max(node.start.col, node.end.col);
      const r1 = Math.min(node.start.row, node.end.row);
      const r2 = Math.max(node.start.row, node.end.row);
      const list = [];
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          if (c >= maxCols || r >= maxRows) {
            throw new ExcelError('#REF!', 'Диапазон выходит за пределы таблицы.');
          }
          const k = addrKey(c, r);
          const cellRes = evalCell(k);
          if (cellRes.type === 'error') {
            throw new ExcelError(cellRes.error);
          }
          list.push(cellRes);
        }
      }
      return list;
    }

    function collectNumbers(args) {
      const nums = [];
      for (const arg of args) {
        if (arg.type === 'RANGE') {
          const items = expandRange(arg);
          for (const item of items) {
            if (item.type === 'number') nums.push(item.value);
          }
        } else if (arg.type === 'CELL') {
          const k = addrKey(arg.ref.col, arg.ref.row);
          const item = evalCell(k);
          if (item.type === 'error') throw new ExcelError(item.error);
          if (item.type === 'number') nums.push(item.value);
        } else {
          const v = evalAst(arg);
          if (!isEmpty(v)) {
            nums.push(toNumberStrict(v));
          }
        }
      }
      return nums;
    }

    function evalAst(node) {
      switch (node.type) {
        case 'LITERAL':
          return node.value;

        case 'CELL': {
          if (node.ref.col >= maxCols || node.ref.row >= maxRows) {
            throw new ExcelError('#REF!', 'Ссылка выходит за границы листа.');
          }
          const k = addrKey(node.ref.col, node.ref.row);
          const cellRes = evalCell(k);
          if (cellRes.type === 'error') {
            throw new ExcelError(cellRes.error);
          }
          return cellRes.type === 'empty' ? 0 : cellRes.value;
        }

        case 'RANGE':
          throw new ExcelError('#VALUE!', 'Диапазон можно использовать только внутри функций.');

        case 'UNARY': {
          const v = toNumberStrict(evalAst(node.arg));
          return node.op === '-' ? -v : v;
        }

        case 'BINOP': {
          const lv = evalAst(node.left);
          const rv = evalAst(node.right);
          if (node.op === '&') {
            return (isEmpty(lv) ? '' : String(lv)) + (isEmpty(rv) ? '' : String(rv));
          }
          if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) {
            const cmp = compareValues(lv, rv);
            if (node.op === '=') return cmp === 0;
            if (node.op === '<>') return cmp !== 0;
            if (node.op === '<') return cmp < 0;
            if (node.op === '>') return cmp > 0;
            if (node.op === '<=') return cmp <= 0;
            if (node.op === '>=') return cmp >= 0;
          }
          const a = toNumberStrict(lv);
          const b = toNumberStrict(rv);
          if (node.op === '+') return a + b;
          if (node.op === '-') return a - b;
          if (node.op === '*') return a * b;
          if (node.op === '/') {
            if (b === 0) throw new ExcelError('#DIV/0!', 'Деление на ноль или пустую ячейку.');
            return a / b;
          }
          if (node.op === '^') return Math.pow(a, b);
          throw new ExcelError('#VALUE!');
        }

        case 'CALL': {
          const name = node.name;
          const args = node.args;
          if (!SUPPORTED_FUNCTIONS.includes(name)) {
            throw new ExcelError('#NAME?', `Неизвестная функция «${name}».`);
          }

          if (name === 'SUM') {
            if (args.length < 1) throw new ExcelError('#VALUE!', 'SUM требует хотя бы 1 аргумент.');
            const nums = collectNumbers(args);
            return nums.reduce((acc, x) => acc + x, 0);
          }

          if (name === 'AVERAGE') {
            if (args.length < 1) throw new ExcelError('#VALUE!', 'AVERAGE требует хотя бы 1 аргумент.');
            const nums = collectNumbers(args);
            if (nums.length === 0) throw new ExcelError('#DIV/0!', 'В диапазоне нет чисел для среднего.');
            return nums.reduce((acc, x) => acc + x, 0) / nums.length;
          }

          if (name === 'MIN') {
            if (args.length < 1) throw new ExcelError('#VALUE!');
            const nums = collectNumbers(args);
            return nums.length === 0 ? 0 : Math.min(...nums);
          }

          if (name === 'MAX') {
            if (args.length < 1) throw new ExcelError('#VALUE!');
            const nums = collectNumbers(args);
            return nums.length === 0 ? 0 : Math.max(...nums);
          }

          if (name === 'PRODUCT') {
            if (args.length < 1) throw new ExcelError('#VALUE!');
            const nums = collectNumbers(args);
            if (nums.length === 0) return 0;
            return nums.reduce((acc, x) => acc * x, 1);
          }

          if (name === 'COUNT') {
            if (args.length < 1) throw new ExcelError('#VALUE!');
            let cnt = 0;
            for (const arg of args) {
              if (arg.type === 'RANGE') {
                for (const item of expandRange(arg)) {
                  if (item.type === 'number') cnt++;
                }
              } else if (arg.type === 'CELL') {
                const item = evalCell(addrKey(arg.ref.col, arg.ref.row));
                if (item.type === 'error') throw new ExcelError(item.error);
                if (item.type === 'number') cnt++;
              } else {
                const v = evalAst(arg);
                if (typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !Number.isNaN(Number(v)))) {
                  cnt++;
                }
              }
            }
            return cnt;
          }

          if (name === 'COUNTA') {
            if (args.length < 1) throw new ExcelError('#VALUE!');
            let cnt = 0;
            for (const arg of args) {
              if (arg.type === 'RANGE') {
                for (const item of expandRange(arg)) {
                  if (item.type !== 'empty' && item.value !== '') cnt++;
                }
              } else if (arg.type === 'CELL') {
                const item = evalCell(addrKey(arg.ref.col, arg.ref.row));
                if (item.type === 'error') throw new ExcelError(item.error);
                if (item.type !== 'empty' && item.value !== '') cnt++;
              } else {
                const v = evalAst(arg);
                if (!isEmpty(v)) cnt++;
              }
            }
            return cnt;
          }

          if (name === 'COUNTIF') {
            if (args.length !== 2) {
              throw new ExcelError('#VALUE!', 'COUNTIF принимает ровно 2 аргумента: (диапазон; условие).');
            }
            if (args[0].type !== 'RANGE' && args[0].type !== 'CELL') {
              throw new ExcelError('#VALUE!', 'Первый аргумент COUNTIF должен быть диапазоном.');
            }
            const items =
              args[0].type === 'RANGE'
                ? expandRange(args[0])
                : [evalCell(addrKey(args[0].ref.col, args[0].ref.row))];
            const criteriaVal = evalAst(args[1]);
            let cnt = 0;
            for (const item of items) {
              if (matchesCriteria(item.type === 'empty' ? '' : item.value, criteriaVal)) {
                cnt++;
              }
            }
            return cnt;
          }

          if (name === 'IF') {
            if (args.length < 2 || args.length > 3) {
              throw new ExcelError('#VALUE!', 'IF принимает 2 или 3 аргумента: (условие; если_истина; если_ложь).');
            }
            const cond = toBool(evalAst(args[0]));
            if (cond) return evalAst(args[1]);
            return args.length === 3 ? evalAst(args[2]) : false;
          }

          if (name === 'POWER') {
            if (args.length !== 2) {
              throw new ExcelError('#VALUE!', 'POWER принимает 2 аргумента: (число; степень).');
            }
            const base = toNumberStrict(evalAst(args[0]));
            const exp = toNumberStrict(evalAst(args[1]));
            const res = Math.pow(base, exp);
            if (Number.isNaN(res) || !Number.isFinite(res)) {
              throw new ExcelError('#NUM!', 'Недопустимая операция возведения в степень.');
            }
            return res;
          }

          if (name === 'SQRT') {
            if (args.length !== 1) {
              throw new ExcelError('#VALUE!', 'SQRT принимает ровно 1 аргумент.');
            }
            const num = toNumberStrict(evalAst(args[0]));
            if (num < 0) {
              throw new ExcelError('#NUM!', 'Нельзя извлечь квадратный корень из отрицательного числа.');
            }
            return Math.sqrt(num);
          }

          throw new ExcelError('#NAME?');
        }
      }
      throw new ExcelError('#VALUE!');
    }

    const result = {};
    for (let r = 0; r < maxRows; r++) {
      for (let c = 0; c < maxCols; c++) {
        const k = addrKey(c, r);
        result[k] = evalCell(k);
      }
    }
    return result;
  }

  /**
   * Извлекает имена функций и диапазоны из формулы для диагностики ошибок.
   */
  function inspectFormula(raw) {
    const str = String(raw || '').trim();
    const startsWithEquals = str.startsWith('=');
    const upper = str.toUpperCase();
    const usedFunctions = [];
    const fnMatches = upper.match(/[A-ZА-ЯЁ_]+\s*\(/g) || [];
    for (const m of fnMatches) {
      usedFunctions.push(m.replace(/\s*\($/, ''));
    }
    const ranges = upper.match(/\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+/g) || [];
    const refs = upper.match(/\$?[A-Z]{1,3}\$?\d+/g) || [];
    return {
      raw: str,
      startsWithEquals,
      usedFunctions,
      ranges,
      refs
    };
  }

  global.ExcelEngine = {
    SUPPORTED_FUNCTIONS,
    colToIndex,
    indexToCol,
    parseCellRef,
    formatCellRef,
    addrKey,
    shiftFormula,
    evaluateSheet,
    inspectFormula
  };
})(window);
