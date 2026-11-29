/**
 * Банк практических заданий для интерактивного симулятора Excel (Русский сектор).
 */
(function (global) {
  'use strict';

  function checkCommonFormulaMistakes(raw, expectedCfg, evalCell) {
    const str = String(raw || '').trim();
    if (!str) {
      return `Ячейка ${expectedCfg.cell} пуста. Введите формулу.`;
    }
    if (!str.startsWith('=')) {
      if (expectedCfg.functions && expectedCfg.functions.some((fn) => str.toUpperCase().includes(fn))) {
        return `Ошибка в ячейке ${expectedCfg.cell}: формула должна начинаться со знака равенства (=). Сейчас Excel воспринимает ввод «${str}» как обычный текст.`;
      }
      return `В ячейку ${expectedCfg.cell} нужно ввести формулу (начинающуюся с =), а не просто число или текст.`;
    }
    if (evalCell && evalCell.type === 'error') {
      if (evalCell.error === '#NAME?') {
        return `В ячейке ${expectedCfg.cell} ошибка #NAME?: проверьте правильность английского названия функции (${(expectedCfg.functions || []).join(', ')}) и наличие кавычек у текстовых условий.`;
      }
      return `Формула в ячейке ${expectedCfg.cell} вернула ошибку ${evalCell.error}: ${evalCell.errorDetail || 'проверьте синтаксис и ссылки'}.`;
    }

    const info = global.ExcelEngine.inspectFormula(str);

    // Проверка на кириллические названия функций
    const cyrillicFn = info.usedFunctions.find((fn) => /[А-ЯЁ]/.test(fn));
    if (cyrillicFn) {
      return `Функция «${cyrillicFn}» написана на кириллице. В тестах ГЭК и данном симуляторе используйте английские названия: ${(expectedCfg.functions || []).join(', ')}.`;
    }

    // Проверка имени функции
    if (expectedCfg.functions && expectedCfg.functions.length > 0) {
      const hasAny = expectedCfg.functions.some((fn) => info.usedFunctions.includes(fn));
      if (!hasAny) {
        return `В ячейке ${expectedCfg.cell} ожидается использование функции ${expectedCfg.functions.join(' или ')}.`;
      }
    }

    // Проверка диапазона
    if (expectedCfg.range) {
      const cleanRanges = info.ranges.map((r) => r.replace(/\$/g, ''));
      if (!cleanRanges.includes(expectedCfg.range)) {
        if (cleanRanges.length === 0) {
          return `В формуле ячейки ${expectedCfg.cell} не указан диапазон ${expectedCfg.range}.`;
        }
        return `Проверьте границы диапазона в ячейке ${expectedCfg.cell}: указано ${cleanRanges.join(', ')}, а требуется ${expectedCfg.range}.`;
      }
    }

    return null;
  }

  const SIMULATOR_TASKS = [
    {
      id: 'task-countif',
      category: 'Статистические функции',
      title: '1. Подсчёт чисел по условию (COUNTIF)',
      instruction:
        'Введите в ячейку C2 формулу, которая подсчитает количество чисел больше 50 в диапазоне B2:B6.',
      hint:
        'Используйте функцию COUNTIF(диапазон; условие). Условие ">50" обязательно должно быть в двойных кавычках: =COUNTIF(B2:B6; ">50").',
      targetCells: ['C2'],
      initialActiveCell: 'C2',
      initialCells: {
        A1: 'Ученик',
        B1: 'Баллы',
        C1: 'Выше 50',
        A2: 'Али',
        B2: '45',
        A3: 'Лейла',
        B3: '78',
        A4: 'Мурад',
        B4: '50',
        A5: 'Нигяр',
        B5: '92',
        A6: 'Тимур',
        B6: '64'
      },
      validate(rawCells, evalCells) {
        const raw = rawCells.C2 || '';
        const err = checkCommonFormulaMistakes(
          raw,
          { cell: 'C2', functions: ['COUNTIF'], range: 'B2:B6' },
          evalCells.C2
        );
        if (err) {
          // Дополнительная подсказка про кавычки в COUNTIF
          if (raw.includes('>') && !raw.includes('"')) {
            return {
              ok: false,
              status: 'error',
              message:
                'Условие >50 в функции COUNTIF нужно заключить в двойные кавычки: ">50".'
            };
          }
          return { ok: false, status: 'error', message: err };
        }
        if (evalCells.C2.value !== 3) {
          return {
            ok: false,
            status: 'warn',
            message: `Функция и диапазон указаны, но результат равен ${evalCells.C2.value} вместо 3. Обратите внимание: строго «больше 50» (">50"), то есть число 50 в B4 не должно учитываться.`
          };
        }
        return {
          ok: true,
          status: 'success',
          message: 'Отлично! Формула =COUNTIF(B2:B6; ">50") верно подсчитала 3 числа (78, 92, 64).'
        };
      }
    },
    {
      id: 'task-copy-abs',
      category: 'Ссылки и копирование',
      title: '2. Определение результата копирования (=$A$1+B2)',
      instruction:
        'В ячейке D2 записана формула =$A$1+B2. Определите результат её копирования из ячейки D2 в ячейку D4: введите полученную формулу в ячейку D4 (можно использовать кнопку «Копировать вниз»).',
      hint:
        'Ссылка $A$1 — абсолютная, при копировании на 2 строки вниз она останется $A$1. Относительная ссылка B2 сместится на 2 строки вниз и станет B4.',
      targetCells: ['D4'],
      initialActiveCell: 'D2',
      initialCells: {
        A1: '100',
        B1: 'Надбавка',
        D1: 'Итого',
        B2: '15',
        D2: '=$A$1+B2',
        B3: '25',
        B4: '40'
      },
      validate(rawCells, evalCells) {
        const raw = String(rawCells.D4 || '').trim();
        if (!raw) {
          return {
            ok: false,
            status: 'error',
            message: 'Ячейка D4 пуста. Введите в D4 формулу, которая получится после копирования из D2.'
          };
        }
        if (!raw.startsWith('=')) {
          return {
            ok: false,
            status: 'error',
            message: 'В ячейке D4 должна быть формула, начинающаяся со знака =, а не просто число 140.'
          };
        }
        if (evalCells.D4.type === 'error') {
          return {
            ok: false,
            status: 'error',
            message: `Ошибка в формуле D4: ${evalCells.D4.error}.`
          };
        }
        const compact = raw.toUpperCase().replace(/\s+/g, '');
        if (compact === '=A1+B4' || compact === '=B4+A1') {
          return {
            ok: false,
            status: 'warn',
            message:
              'Результат 140 вычислен, но отсутствует абсолютная фиксация ($)! В исходной формуле стоит $A$1, поэтому после копирования в D4 ссылка должна сохраниться как $A$1.'
          };
        }
        if (
          (compact.includes('$A$1') && compact.includes('B4') && evalCells.D4.value === 140) ||
          compact === '=$A$1+B4'
        ) {
          return {
            ok: true,
            status: 'success',
            message: 'Верно! При копировании из D2 в D4 на 2 строки вниз $A$1 не меняется, а B2 становится B4 → =$A$1+B4 = 140.'
          };
        }
        return {
          ok: false,
          status: 'error',
          message: `Формула в D4 сейчас «${raw}» (значение ${evalCells.D4.value}). Ожидается формула =$A$1+B4 с результатом 140.`
        };
      }
    },
    {
      id: 'task-sum',
      category: 'Математические функции',
      title: '3. Сумма диапазона (SUM)',
      instruction:
        'В ячейке B7 вычислите общую сумму расходов за 5 дней (диапазон B2:B6) с помощью функции SUM.',
      hint: 'Активируйте ячейку B7 и введите =SUM(B2:B6).',
      targetCells: ['B7'],
      initialActiveCell: 'B7',
      initialCells: {
        A1: 'День',
        B1: 'Расход (AZN)',
        A2: 'Понедельник',
        B2: '12',
        A3: 'Вторник',
        B3: '18',
        A4: 'Среда',
        B4: '25',
        A5: 'Четверг',
        B5: '15',
        A6: 'Пятница',
        B6: '30',
        A7: 'Итого:'
      },
      validate(rawCells, evalCells) {
        const err = checkCommonFormulaMistakes(
          rawCells.B7,
          { cell: 'B7', functions: ['SUM'], range: 'B2:B6' },
          evalCells.B7
        );
        if (err) return { ok: false, status: 'error', message: err };
        if (evalCells.B7.value !== 100) {
          return {
            ok: false,
            status: 'warn',
            message: `Получено значение ${evalCells.B7.value}, а сумма B2:B6 должна быть равна 100.`
          };
        }
        return {
          ok: true,
          status: 'success',
          message: 'Отлично! =SUM(B2:B6) правильно вычисляет сумму 100.'
        };
      }
    },
    {
      id: 'task-abs-discount',
      category: 'Абсолютные ссылки',
      title: '4. Закрепление коэффициента ($E$1)',
      instruction:
        'В ячейке E1 указана ставка скидки 0.2 (20%). Введите в C2 формулу расчёта суммы скидки (цена B2 умножить на $E$1) и скопируйте её в C3 и C4 так, чтобы ссылка на E1 не сбилась.',
      hint:
        'В ячейку C2 введите =B2*$E$1, затем выберите C2 и дважды нажмите «⬇ Копировать вниз».',
      targetCells: ['C2', 'C3', 'C4'],
      initialActiveCell: 'C2',
      initialCells: {
        A1: 'Товар',
        B1: 'Цена',
        C1: 'Скидка',
        D1: 'Ставка:',
        E1: '0.2',
        A2: 'Тетрадь',
        B2: '10',
        A3: 'Книга',
        B3: '50',
        A4: 'Рюкзак',
        B4: '120'
      },
      validate(rawCells, evalCells) {
        const checks = [
          { cell: 'C2', expectedVal: 2, rowRef: 'B2' },
          { cell: 'C3', expectedVal: 10, rowRef: 'B3' },
          { cell: 'C4', expectedVal: 24, rowRef: 'B4' }
        ];
        for (const item of checks) {
          const raw = String(rawCells[item.cell] || '').trim();
          const err = checkCommonFormulaMistakes(raw, { cell: item.cell }, evalCells[item.cell]);
          if (err) return { ok: false, status: 'error', message: err };
          const up = raw.toUpperCase();
          if (!up.includes('$E$1')) {
            if (up.includes('E1') || up.includes('E2') || up.includes('E3')) {
              return {
                ok: false,
                status: 'warn',
                message: `В ячейке ${item.cell} отсутствует абсолютная ссылка $E$1! Без знака $ при копировании вниз ссылка E1 превращается в E2, E3.`
              };
            }
            return {
              ok: false,
              status: 'error',
              message: `В ячейке ${item.cell} должна использоваться абсолютная ссылка $E$1.`
            };
          }
          if (Math.abs(Number(evalCells[item.cell].value) - item.expectedVal) > 0.001) {
            return {
              ok: false,
              status: 'error',
              message: `В ${item.cell} ожидается результат ${item.expectedVal} (${item.rowRef}*$E$1), сейчас: ${evalCells[item.cell].value}.`
            };
          }
        }
        return {
          ok: true,
          status: 'success',
          message: 'Блестяще! Все три формулы используют $E$1 и дают верные значения (2, 10, 24).'
        };
      }
    },
    {
      id: 'task-mixed-ref',
      category: 'Смешанные ссылки',
      title: '5. Таблица умножения со смешанными ссылками',
      instruction:
        'В ячейке B2 составьте одну универсальную формулу для умножения числа из столбца A на число из строки 1 (используйте смешанные ссылки $A2 и B$1), затем скопируйте её на весь диапазон B2:D4.',
      hint:
        'В B2 введите =$A2*B$1. Затем скопируйте вниз до B4 и вправо до D4 (кнопками «Копировать вниз» и «Копировать вправо»).',
      targetCells: ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'],
      initialActiveCell: 'B2',
      initialCells: {
        A1: '×',
        B1: '2',
        C1: '3',
        D1: '4',
        A2: '10',
        A3: '20',
        A4: '30'
      },
      validate(rawCells, evalCells) {
        const b2 = String(rawCells.B2 || '').toUpperCase().replace(/\s+/g, '');
        if (!b2.startsWith('=')) {
          return {
            ok: false,
            status: 'error',
            message: 'Начните с ввода формулы в ячейку B2 (например, =$A2*B$1).'
          };
        }
        if (!b2.includes('$A2') || !b2.includes('B$1')) {
          return {
            ok: false,
            status: 'warn',
            message:
              'В ячейке B2 должны использоваться именно смешанные ссылки: $A2 (фиксация столбца A) и B$1 (фиксация строки 1).'
          };
        }
        const expected = {
          B2: 20, C2: 30, D2: 40,
          B3: 40, C3: 60, D3: 80,
          B4: 60, C4: 90, D4: 120
        };
        for (const [cell, val] of Object.entries(expected)) {
          if (!String(rawCells[cell] || '').startsWith('=')) {
            return {
              ok: false,
              status: 'warn',
              message: `Ячейка ${cell} пока не заполнена формулой. Скопируйте формулу из B2 на весь блок B2:D4.`
            };
          }
          if (evalCells[cell].value !== val) {
            return {
              ok: false,
              status: 'error',
              message: `В ячейке ${cell} получено ${evalCells[cell].value} вместо ${val}. Проверьте знаки $ в смешанных ссылках.`
            };
          }
        }
        return {
          ok: true,
          status: 'success',
          message: 'Прекрасно! Смешанные ссылки $A2 и B$1 корректно заполнили всю таблицу B2:D4.'
        };
      }
    },
    {
      id: 'task-count-counta',
      category: 'COUNT против COUNTA',
      title: '6. Разница между COUNT и COUNTA',
      instruction:
        'В диапазоне A2:A7 есть числа, текст и пустая ячейка. В ячейку C2 введите формулу подсчёта только ЧИСЕЛ (COUNT), а в ячейку C3 — подсчёта всех НЕПУСТЫХ ячеек (COUNTA).',
      hint: 'В C2: =COUNT(A2:A7), в C3: =COUNTA(A2:A7).',
      targetCells: ['C2', 'C3'],
      initialActiveCell: 'C2',
      initialCells: {
        A1: 'Данные',
        B2: 'Только числа (C2):',
        B3: 'Все непустые (C3):',
        A2: '15',
        A3: 'Привет',
        A4: '0',
        A5: '',
        A6: '42',
        A7: 'ГЭК'
      },
      validate(rawCells, evalCells) {
        const err1 = checkCommonFormulaMistakes(
          rawCells.C2,
          { cell: 'C2', functions: ['COUNT'], range: 'A2:A7' },
          evalCells.C2
        );
        if (err1) return { ok: false, status: 'error', message: err1 };

        const err2 = checkCommonFormulaMistakes(
          rawCells.C3,
          { cell: 'C3', functions: ['COUNTA'], range: 'A2:A7' },
          evalCells.C3
        );
        if (err2) return { ok: false, status: 'error', message: err2 };

        if (evalCells.C2.value !== 3 || evalCells.C3.value !== 5) {
          return {
            ok: false,
            status: 'warn',
            message: `Проверьте диапазон A2:A7: ожидается C2 = 3 (числа 15, 0, 42) и C3 = 5 (все непустые, кроме A5).`
          };
        }
        return {
          ok: true,
          status: 'success',
          message: 'Верно! COUNT вернул 3 (только числа), а COUNTA вернул 5 (числа + текст, без пустой A5).'
        };
      }
    },
    {
      id: 'task-if',
      category: 'Логические функции',
      title: '7. Условная проверка (IF)',
      instruction:
        'В ячейку C2 введите формулу с функцией IF: если балл в B2 больше или равен 60, вывести "Сдал", иначе — "Не сдал". Скопируйте формулу в C3 и C4.',
      hint: 'В C2 введите =IF(B2>=60; "Сдал"; "Не сдал") и скопируйте вниз в C3 и C4.',
      targetCells: ['C2', 'C3', 'C4'],
      initialActiveCell: 'C2',
      initialCells: {
        A1: 'Абитуриент',
        B1: 'Балл',
        C1: 'Статус',
        A2: 'Эльдар',
        B2: '85',
        A3: 'Сабина',
        B3: '55',
        A4: 'Камал',
        B4: '60'
      },
      validate(rawCells, evalCells) {
        const expected = { C2: 'Сдал', C3: 'Не сдал', C4: 'Сдал' };
        for (const [cell, exp] of Object.entries(expected)) {
          const err = checkCommonFormulaMistakes(
            rawCells[cell],
            { cell, functions: ['IF'] },
            evalCells[cell]
          );
          if (err) return { ok: false, status: 'error', message: err };
          if (String(evalCells[cell].value) !== exp) {
            return {
              ok: false,
              status: 'warn',
              message: `В ячейке ${cell} получено «${evalCells[cell].value}» вместо «${exp}». Проверьте знак сравнения (>=60, чтобы 60 тоже засчитывалось как «Сдал»).`
            };
          }
        }
        return {
          ok: true,
          status: 'success',
          message: 'Отлично! Логическая функция IF отработала верно для всех трёх абитуриентов.'
        };
      }
    },
    {
      id: 'task-stats',
      category: 'AVERAGE, MIN, MAX',
      title: '8. Среднее, минимум и максимум',
      instruction:
        'Для значений в диапазоне B2:B6 вычислите: в D2 — среднее арифметическое (AVERAGE), в D3 — максимум (MAX), в D4 — минимум (MIN).',
      hint: 'D2: =AVERAGE(B2:B6), D3: =MAX(B2:B6), D4: =MIN(B2:B6).',
      targetCells: ['D2', 'D3', 'D4'],
      initialActiveCell: 'D2',
      initialCells: {
        A1: 'Предмет',
        B1: 'Баллы',
        C2: 'Среднее:',
        C3: 'Максимум:',
        C4: 'Минимум:',
        A2: 'Математика',
        B2: '80',
        A3: 'Физика',
        B3: '60',
        A4: 'Информатика',
        B4: '100',
        A5: 'Русский яз.',
        B5: '70',
        A6: 'Англ. яз.',
        B6: '90'
      },
      validate(rawCells, evalCells) {
        const spec = [
          { cell: 'D2', fn: 'AVERAGE', val: 80 },
          { cell: 'D3', fn: 'MAX', val: 100 },
          { cell: 'D4', fn: 'MIN', val: 60 }
        ];
        for (const s of spec) {
          const err = checkCommonFormulaMistakes(
            rawCells[s.cell],
            { cell: s.cell, functions: [s.fn], range: 'B2:B6' },
            evalCells[s.cell]
          );
          if (err) return { ok: false, status: 'error', message: err };
          if (evalCells[s.cell].value !== s.val) {
            return {
              ok: false,
              status: 'warn',
              message: `В ${s.cell} ожидается ${s.val}, сейчас: ${evalCells[s.cell].value}.`
            };
          }
        }
        return {
          ok: true,
          status: 'success',
          message: 'Верно! Средний балл — 80, максимум — 100, минимум — 60.'
        };
      }
    },
    {
      id: 'task-math-funcs',
      category: 'POWER, SQRT, PRODUCT',
      title: '9. Степень, корень и произведение',
      instruction:
        'В ячейке C2 возведите число из A2 в 3-ю степень (POWER), в C3 извлеките квадратный корень из B2 (SQRT), а в C4 найдите произведение чисел диапазона A2:A4 (PRODUCT).',
      hint: 'C2: =POWER(A2; 3), C3: =SQRT(B2), C4: =PRODUCT(A2:A4).',
      targetCells: ['C2', 'C3', 'C4'],
      initialActiveCell: 'C2',
      initialCells: {
        A1: 'Числа',
        B1: 'Квадрат',
        C1: 'Результат',
        A2: '2',
        B2: '81',
        A3: '3',
        A4: '5',
        B4: '← произведение A2:A4 в C4'
      },
      validate(rawCells, evalCells) {
        const e1 = checkCommonFormulaMistakes(
          rawCells.C2,
          { cell: 'C2', functions: ['POWER'] },
          evalCells.C2
        );
        if (e1) return { ok: false, status: 'error', message: e1 };
        const e2 = checkCommonFormulaMistakes(
          rawCells.C3,
          { cell: 'C3', functions: ['SQRT'] },
          evalCells.C3
        );
        if (e2) return { ok: false, status: 'error', message: e2 };
        const e3 = checkCommonFormulaMistakes(
          rawCells.C4,
          { cell: 'C4', functions: ['PRODUCT'], range: 'A2:A4' },
          evalCells.C4
        );
        if (e3) return { ok: false, status: 'error', message: e3 };

        if (evalCells.C2.value !== 8 || evalCells.C3.value !== 9 || evalCells.C4.value !== 30) {
          return {
            ok: false,
            status: 'warn',
            message: `Проверьте аргументы: C2 (POWER(A2;3)) должно быть 8, C3 (SQRT(B2)) — 9, C4 (PRODUCT(A2:A4)) — 30.`
          };
        }
        return {
          ok: true,
          status: 'success',
          message: 'Все три математические функции (POWER=8, SQRT=9, PRODUCT=30) выполнены безупречно!'
        };
      }
    },
    {
      id: 'task-sandbox',
      category: 'Свободный режим',
      title: '10. Свободная песочница (эксперименты)',
      instruction:
        'Это свободный рабочий лист A1:F10. Вводите любые числа, текст и формулы, тестируйте копирование с $ и без $, переключайте режим отображения формул.',
      hint: 'Попробуйте например ввести в A1 число 10, в B1 формулу =$A$1*2 и скопировать её вниз!',
      targetCells: [],
      isSandbox: true,
      initialActiveCell: 'A1',
      initialCells: {
        A1: '10',
        A2: '20',
        A3: '30',
        B1: '=SUM(A1:A3)'
      },
      validate() {
        return {
          ok: true,
          status: 'success',
          message: 'Свободный лист активен! Все формулы пересчитываются автоматически в реальном времени.'
        };
      }
    }
  ];

  global.SimulatorData = {
    SIMULATOR_TASKS
  };
})(window);
