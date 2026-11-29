/**
 * Теоретические материалы по программе ГЭК / ДИМ (Русский сектор, 11 класс)
 * и данные для раздела «Шпаргалка по функциям».
 */
(function (global) {
  'use strict';

  const THEORY_MODULES = [
    {
      id: 'interface',
      icon: '🖥️',
      title: '1. Интерфейс, книга, лист и диапазон',
      shortTitle: 'Интерфейс и диапазоны',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 1 • Основы MS Excel</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Интерфейс и структура электронной таблицы</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base leading-relaxed">
              Электронная таблица <strong>MS Excel</strong> предназначена для хранения, обработки и визуализации данных в табличном виде. В заданиях ГЭК (ДИМ) проверяется точное знание иерархии объектов и адресации ячеек.
            </p>
          </div>

          <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div class="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
              <h3 class="font-bold text-slate-900">Основные понятия</h3>
              <ul class="text-sm text-slate-700 space-y-1.5 list-disc pl-5">
                <li><strong>Рабочая книга (Workbook)</strong> — файл Excel (расширение <code>.xlsx</code>), состоящий из одного или нескольких рабочих листов.</li>
                <li><strong>Рабочий лист (Worksheet)</strong> — основная таблица, образованная столбцами и строками (по умолчанию <code>Лист1</code>).</li>
                <li><strong>Столбец</strong> — вертикальный ряд, обозначается латинскими буквами: <code>A, B, ..., Z, AA, AB, ..., XFD</code> (всего 16 384 столбца).</li>
                <li><strong>Строка</strong> — горизонтальный ряд, нумеруется числами от <code>1</code> до <code>1 048 576</code>.</li>
                <li><strong>Ячейка (Cell)</strong> — минимальный элемент таблицы на пересечении столбца и строки. Адрес состоит из имени столбца и номера строки, например <code>C4</code>.</li>
              </ul>
            </div>

            <div class="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
              <h3 class="font-bold text-slate-900">Рабочая область и строка формул</h3>
              <ul class="text-sm text-slate-700 space-y-1.5 list-disc pl-5">
                <li><strong>Активная ячейка</strong> — выделенная рамкой ячейка, в которую в данный момент вводятся данные.</li>
                <li><strong>Поле имени (Name Box)</strong> — слева от строки формул, показывает адрес активной ячейки (например, <code>B2</code>).</li>
                <li><strong>Строка формул (<code>fx</code>)</strong> — отображает реальное содержимое активной ячейки (формулу, даже если в самой ячейке показан вычисленный результат).</li>
                <li><strong>Диапазон (Range)</strong> — прямоугольная группа смежных ячеек, задаётся адресами левой верхней и правой нижней ячеек через двоеточие: <code>A1:C5</code>.</li>
              </ul>
            </div>
          </div>

          <div class="theory-callout">
            <h4 class="font-bold text-emerald-900 mb-1">🎯 Формула ГЭК: как найти количество ячеек в диапазоне?</h4>
            <p class="text-slate-700">
              Для диапазона <code>C1R1:C2R2</code> количество ячеек вычисляется по формуле:
              <strong>Количество = (Число столбцов) × (Число строк)</strong>, где
              <code>Число столбцов = индекс(C2) - индекс(C1) + 1</code>, а <code>Число строк = R2 - R1 + 1</code>.
            </p>
            <p class="text-slate-700 mt-1.5">
              <strong>Пример:</strong> Сколько ячеек в диапазоне <code>B3:E7</code>?<br/>
              Столбцы: <code>B, C, D, E</code> → <code>4</code> столбца. Строки: <code>7 - 3 + 1 = 5</code> строк. Итого: <code>4 × 5 = 20</code> ячеек.
            </p>
          </div>
        </div>
      `
    },
    {
      id: 'datatypes',
      icon: '🔢',
      title: '2. Типы данных и форматирование',
      shortTitle: 'Типы данных и формат',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 2 • Данные</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Типы данных и форматирование ячеек</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base">
              В ячейке Excel могут храниться три основных типа данных: <strong>текст</strong>, <strong>число</strong> и <strong>формула</strong> (а также логические значения). По выравниванию в ячейке на экзамене можно сразу определить тип данных!
            </p>
          </div>

          <div class="overflow-x-auto">
            <table class="mini-table">
              <thead>
                <tr>
                  <th>Тип данных</th>
                  <th>Выравнивание по умолчанию</th>
                  <th>Примеры</th>
                  <th>Особенности на экзамене ГЭК</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td><strong>Текст</strong></td>
                  <td>По <strong>левому</strong> краю</td>
                  <td><code>Информатика</code>, <code>'2026</code>, <code>12А</code></td>
                  <td>Игнорируется функциями <code>SUM</code>, <code>AVERAGE</code>, <code>COUNT</code>, но учитывается в <code>COUNTA</code>.</td>
                </tr>
                <tr>
                  <td><strong>Число</strong></td>
                  <td>По <strong>правому</strong> краю</td>
                  <td><code>45</code>, <code>-12.5</code>, <code>15%</code>, <code>01.09.2026</code></td>
                  <td>Даты и время в Excel внутренне хранятся как числа. Знак <code>%</code> делит число на 100 (<code>50% = 0.5</code>).</td>
                </tr>
                <tr>
                  <td><strong>Формула</strong></td>
                  <td>По типу результата (число — вправо, текст — влево)</td>
                  <td><code>=A1+B1</code>, <code>=SUM(A1:A5)</code></td>
                  <td>Всегда начинается со знака <code>=</code>. Если забыть <code>=</code>, Excel примет запись за обычный текст!</td>
                </tr>
                <tr>
                  <td><strong>Логический</strong></td>
                  <td>По <strong>центру</strong></td>
                  <td><code>TRUE</code> (ИСТИНА), <code>FALSE</code> (ЛОЖЬ)</td>
                  <td>Возникает как результат сравнений (напр. <code>=A1>10</code>) или логических функций.</td>
                </tr>
              </tbody>
            </table>
          </div>

          <div class="theory-warning">
            <strong>⚠️ Ловушка ГЭК по форматированию:</strong> Изменение числового формата (например, уменьшение числа знаков после запятой с <code>3.46</code> до <code>3.5</code>) меняет только <em>внешний вид</em> на экране, но в расчётах Excel продолжает использовать точное хранимое значение <code>3.46</code>!
          </div>
        </div>
      `
    },
    {
      id: 'references',
      icon: '📌',
      title: '3. Относительные, абсолютные и смешанные ссылки',
      shortTitle: 'Ссылки ($A$1, A1)',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 3 • Ключевая тема ГЭК</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Ссылки на ячейки и копирование формул</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base">
              Более трети экзаменационных задач по Excel в ГЭК / ДИМ проверяют умение определять, как изменится формула при копировании или автозаполнении в другую ячейку.
            </p>
          </div>

          <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-2">
              <div class="flex items-center justify-between">
                <h3 class="font-bold text-slate-900">Относительная ссылка</h3>
                <code>A1</code>
              </div>
              <p class="text-sm text-slate-600">
                При копировании формулы меняются <strong>и буква столбца, и номер строки</strong> на величину смещения.
              </p>
            </div>

            <div class="p-4 rounded-xl border border-emerald-200 bg-emerald-50/40 space-y-2">
              <div class="flex items-center justify-between">
                <h3 class="font-bold text-slate-900">Абсолютная ссылка</h3>
                <code>$A$1</code>
              </div>
              <p class="text-sm text-slate-600">
                Символ <code>$</code> стоит и перед столбцом, и перед строкой. При копировании ссылка <strong>полностью неизменна</strong>.
              </p>
            </div>

            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-2">
              <div class="flex items-center justify-between">
                <h3 class="font-bold text-slate-900">Смешанная (закреплён столбец)</h3>
                <code>$A1</code>
              </div>
              <p class="text-sm text-slate-600">
                Столбец <code>A</code> зафиксирован знаком <code>$</code> и не меняется при сдвиге влево/вправо; строка <code>1</code> меняется при сдвиге вверх/вниз.
              </p>
            </div>

            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-2">
              <div class="flex items-center justify-between">
                <h3 class="font-bold text-slate-900">Смешанная (закреплена строка)</h3>
                <code>A$1</code>
              </div>
              <p class="text-sm text-slate-600">
                Строка <code>1</code> зафиксирована и не меняется при сдвиге вверх/вниз; столбец <code>A</code> меняется при копировании влево/вправо.
              </p>
            </div>
          </div>

          <div class="theory-callout space-y-2">
            <h4 class="font-bold text-emerald-900">📐 Точное правило пересчёта (алгоритм для экзамена)</h4>
            <ol class="text-sm text-slate-700 list-decimal pl-5 space-y-1">
              <li>Вычислите сдвиг столбца: <code>ΔСтолбец = Номер(новый_столбец) - Номер(старый_столбец)</code> (вправо +, влево −).</li>
              <li>Вычислите сдвиг строки: <code>ΔСтрока = новая_строка - старая_строка</code> (вниз +, вверх −).</li>
              <li>Для каждой ссылки в формуле: если перед буквой нет <code>$</code> — прибавьте <code>ΔСтолбец</code>; если перед номером нет <code>$</code> — прибавьте <code>ΔСтрока</code>.</li>
              <li>Если перед частью ссылки стоит <code>$</code> — оставьте её без изменений!</li>
            </ol>
            <p class="text-xs text-slate-600 pt-1">Клавиша <code>F4</code> при редактировании ссылки в Excel циклически переключает: <code>A1 → $A$1 → A$1 → $A1 → A1</code>.</p>
          </div>

          <!-- Интерактивный калькулятор сдвига формулы -->
          <div class="p-4 sm:p-5 rounded-xl bg-slate-50 border border-slate-200 space-y-3" id="theory-shift-widget">
            <h3 class="font-bold text-slate-900 text-base">🧪 Интерактивный тренажёр копирования формул</h3>
            <p class="text-xs text-slate-600">Введите формулу, исходную и целевую ячейки, чтобы увидеть пошаговое смещение ссылок:</p>
            <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1" for="shift-from">Исходная ячейка</label>
                <input id="shift-from" type="text" value="D2" class="text-input w-full font-mono" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1" for="shift-to">Куда копируем</label>
                <input id="shift-to" type="text" value="F5" class="text-input w-full font-mono" />
              </div>
              <div>
                <label class="block text-xs font-semibold text-slate-600 mb-1" for="shift-formula">Формула</label>
                <input id="shift-formula" type="text" value="=$A$1+B$2+$C3" class="text-input w-full font-mono" />
              </div>
            </div>
            <div id="shift-output" class="p-3 rounded-lg bg-white border border-emerald-200 text-sm"></div>
          </div>
        </div>
      `
    },
    {
      id: 'functions',
      icon: '∑',
      title: '4. Основные функции и приоритет операций',
      shortTitle: 'Функции и операции',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 4 • Вычисления</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Функции Excel и порядок вычислений</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base">
              На экзамене ГЭК используются стандартные английские названия функций в верхнем регистре, а аргументы перечисляются через точку с запятой <code>;</code> (в английском интерфейсе — через запятую <code>,</code>).
            </p>
          </div>

          <div class="p-4 rounded-xl bg-slate-50 border border-slate-200">
            <h3 class="font-bold text-slate-900 mb-2">Приоритет операторов в формулах</h3>
            <ol class="text-sm text-slate-700 list-decimal pl-5 space-y-1">
              <li>Выражения в круглых скобках <code>( ... )</code> и аргументы функций</li>
              <li>Возведение в степень <code>^</code> (например, <code>=2^3</code> даст <code>8</code>)</li>
              <li>Умножение <code>*</code> и деление <code>/</code> (слева направо)</li>
              <li>Сложение <code>+</code> и вычитание <code>-</code> (слева направо)</li>
              <li>Объединение строк <code>&amp;</code> (например, <code>="А"&amp;"Б"</code> → <code>"АБ"</code>)</li>
              <li>Операторы сравнения: <code>=</code>, <code>&lt;&gt;</code> (не равно), <code>&lt;</code>, <code>&gt;</code>, <code>&lt;=</code>, <code>&gt;=</code></li>
            </ol>
          </div>

          <div class="overflow-x-auto">
            <table class="mini-table">
              <thead>
                <tr>
                  <th>Функция</th>
                  <th>Назначение</th>
                  <th>Пример</th>
                  <th>Тонкости ГЭК / ДИМ</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td><code>SUM</code></td>
                  <td>Сумма чисел</td>
                  <td><code>=SUM(A1:A5)</code></td>
                  <td>Игнорирует текст и пустые ячейки внутри диапазона.</td>
                </tr>
                <tr>
                  <td><code>AVERAGE</code></td>
                  <td>Среднее арифметическое</td>
                  <td><code>=AVERAGE(A1:A4)</code></td>
                  <td>Делит только на количество <strong>числовых</strong> ячеек! Пустые и текстовые ячейки не учитываются.</td>
                </tr>
                <tr>
                  <td><code>COUNT</code></td>
                  <td>Количество числовых ячеек</td>
                  <td><code>=COUNT(A1:A6)</code></td>
                  <td>Считает <strong>только числа</strong> (и даты). Текст и пустые пропускает.</td>
                </tr>
                <tr>
                  <td><code>COUNTA</code></td>
                  <td>Количество непустых ячеек</td>
                  <td><code>=COUNTA(A1:A6)</code></td>
                  <td>Считает любые заполненные ячейки: числа, текст, логические значения, ошибки.</td>
                </tr>
                <tr>
                  <td><code>COUNTIF</code></td>
                  <td>Количество ячеек по условию</td>
                  <td><code>=COUNTIF(B2:B6; "&gt;50")</code></td>
                  <td>Условие со знаком сравнения обязательно пишется в двойных кавычках!</td>
                </tr>
                <tr>
                  <td><code>IF</code></td>
                  <td>Условная проверка</td>
                  <td><code>=IF(A1&gt;=50; "Да"; "Нет")</code></td>
                  <td>3 аргумента: <code>(условие; если_истина; если_ложь)</code>. Можно вкладывать <code>IF</code> друг в друга.</td>
                </tr>
                <tr>
                  <td><code>MIN</code> / <code>MAX</code></td>
                  <td>Минимум / максимум</td>
                  <td><code>=MAX(B1:B10)</code></td>
                  <td>Находят наименьшее / наибольшее число в диапазоне (текст игнорируется).</td>
                </tr>
                <tr>
                  <td><code>POWER</code></td>
                  <td>Возведение в степень</td>
                  <td><code>=POWER(3; 4)</code> → 81</td>
                  <td>Эквивалентно <code>3^4</code>.</td>
                </tr>
                <tr>
                  <td><code>SQRT</code></td>
                  <td>Квадратный корень</td>
                  <td><code>=SQRT(25)</code> → 5</td>
                  <td>При отрицательном аргументе выдаёт ошибку <code>#NUM!</code>.</td>
                </tr>
                <tr>
                  <td><code>PRODUCT</code></td>
                  <td>Произведение чисел</td>
                  <td><code>=PRODUCT(A1:A3)</code></td>
                  <td>Перемножает все числа в указанных ячейках/диапазоне.</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      `
    },
    {
      id: 'charts',
      icon: '📊',
      title: '5. Диаграммы и их соответствие таблице',
      shortTitle: 'Диаграммы и графики',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 5 • Визуализация</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Типы диаграмм в MS Excel</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base">
              В тестах ГЭК встречаются два вида задач: выбор подходящего типа диаграммы для данных и определение значений таблицы по готовой круговой диаграмме или гистограмме.
            </p>
          </div>

          <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-3">
              <div class="flex items-center justify-center h-28 bg-slate-50 rounded-lg">
                <svg viewBox="0 0 100 100" width="90" height="90">
                  <circle cx="50" cy="50" r="40" fill="#d1fae5"/>
                  <path d="M50,50 L50,10 A40,40 0 0,1 90,50 Z" fill="#217346"/>
                  <path d="M50,50 L90,50 A40,40 0 0,1 50,90 Z" fill="#34d399"/>
                  <path d="M50,50 L50,90 A40,40 0 0,1 10,50 Z" fill="#059669"/>
                </svg>
              </div>
              <h3 class="font-bold text-slate-900">Круговая диаграмма</h3>
              <p class="text-xs text-slate-600 leading-relaxed">
                Показывает <strong>доли частей в целом</strong> (в процентах или пропорциях от 100%). Отображает только <strong>один</strong> ряд данных с неотрицательными числами.
              </p>
            </div>

            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-3">
              <div class="flex items-center justify-center h-28 bg-slate-50 rounded-lg">
                <svg viewBox="0 0 120 90" width="110" height="84">
                  <line x1="15" y1="75" x2="110" y2="75" stroke="#64748b" stroke-width="2"/>
                  <line x1="15" y1="10" x2="15" y2="75" stroke="#64748b" stroke-width="2"/>
                  <rect x="24" y="40" width="16" height="35" fill="#217346" rx="2"/>
                  <rect x="48" y="20" width="16" height="55" fill="#10b981" rx="2"/>
                  <rect x="72" y="50" width="16" height="25" fill="#217346" rx="2"/>
                  <rect x="96" y="30" width="14" height="45" fill="#34d399" rx="2"/>
                </svg>
              </div>
              <h3 class="font-bold text-slate-900">Гистограмма (столбчатая)</h3>
              <p class="text-xs text-slate-600 leading-relaxed">
                Используется для <strong>сравнения величин</strong> разных категорий или сравнения нескольких рядов данных между собой.
              </p>
            </div>

            <div class="p-4 rounded-xl border border-slate-200 bg-white space-y-3">
              <div class="flex items-center justify-center h-28 bg-slate-50 rounded-lg">
                <svg viewBox="0 0 120 90" width="110" height="84">
                  <line x1="15" y1="75" x2="110" y2="75" stroke="#64748b" stroke-width="2"/>
                  <line x1="15" y1="10" x2="15" y2="75" stroke="#64748b" stroke-width="2"/>
                  <polyline points="22,60 45,40 70,52 98,20" fill="none" stroke="#217346" stroke-width="3"/>
                  <circle cx="22" cy="60" r="3.5" fill="#185c37"/>
                  <circle cx="45" cy="40" r="3.5" fill="#185c37"/>
                  <circle cx="70" cy="52" r="3.5" fill="#185c37"/>
                  <circle cx="98" cy="20" r="3.5" fill="#185c37"/>
                </svg>
              </div>
              <h3 class="font-bold text-slate-900">График</h3>
              <p class="text-xs text-slate-600 leading-relaxed">
                Оптимален для отображения <strong>динамики (изменения) показателя во времени</strong> (по месяцам, годам, часам).
              </p>
            </div>
          </div>

          <div class="theory-callout">
            <h4 class="font-bold text-emerald-900 mb-1">💡 Как решать задачи ГЭК с круговой диаграммой?</h4>
            <p class="text-sm text-slate-700">
              1. Вычислите значения всех ячеек диапазона, по которому построена диаграмма.<br/>
              2. Определите пропорцию секторов: например, если диаграмма разделена пополам (50%) и на два равных малых сектора (по 25%), то числа в диапазоне относятся как <code>2 : 1 : 1</code> (например, <code>8, 4, 4</code>).<br/>
              3. Проверьте также порядок секторов по часовой стрелке от «12 часов»!
            </p>
          </div>
        </div>
      `
    },
    {
      id: 'errors',
      icon: '⚠️',
      title: '6. Коды ошибок в MS Excel',
      shortTitle: 'Коды ошибок',
      html: `
        <div class="card p-5 sm:p-6 space-y-5">
          <div>
            <span class="inline-block text-xs font-bold uppercase tracking-wider text-emerald-700 bg-emerald-100 px-2.5 py-1 rounded-full mb-2">Модуль 6 • Диагностика</span>
            <h2 class="text-xl sm:text-2xl font-bold text-slate-900">Коды ошибок и причины их появления</h2>
            <p class="text-slate-600 mt-2 text-sm sm:text-base">
              Понимание причин появления ошибок — обязательное требование программы ГЭК / ДИМ. На экзамене часто спрашивают, какая ошибка появится при выполнении конкретной формулы.
            </p>
          </div>

          <div class="overflow-x-auto">
            <table class="mini-table">
              <thead>
                <tr>
                  <th>Код ошибки</th>
                  <th>Главная причина</th>
                  <th>Типичный пример в тесте</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td><span class="err-badge">#DIV/0!</span></td>
                  <td>Деление на ноль или на пустую ячейку.</td>
                  <td><code>=A1/B1</code>, когда <code>B1 = 0</code> или <code>B1</code> пуста; также <code>AVERAGE</code> по диапазону без чисел.</td>
                </tr>
                <tr>
                  <td><span class="err-badge">#NAME?</span></td>
                  <td>Excel не распознаёт текст в формуле: опечатка в названии функции, кириллическое имя функции вместо английского, либо текстовая строка/критерий без кавычек.</td>
                  <td><code>=SUMM(A1:A5)</code>, <code>=СУММ(A1:A5)</code> (в англ. версии), <code>=IF(A1=Да; 1; 0)</code>.</td>
                </tr>
                <tr>
                  <td><span class="err-badge">#VALUE!</span></td>
                  <td>Неверный тип аргумента или операнда (математическая операция со строкой текста).</td>
                  <td><code>=A1+B1</code>, если в <code>A1</code> число <code>5</code>, а в <code>B1</code> слово <code>"текст"</code> (внимание: <code>SUM(A1:B1)</code> текст проигнорирует!).</td>
                </tr>
                <tr>
                  <td><span class="err-badge">#REF!</span></td>
                  <td>Недопустимая ссылка на ячейку (строка/столбец удалены или при копировании формула сдвинулась за пределы листа).</td>
                  <td>Копирование формулы <code>=A2</code> из ячейки <code>B2</code> в ячейку <code>A1</code> (столбец <code>A</code> не может сдвинуться влево, а строка <code>1</code> — выше!).</td>
                </tr>
                <tr>
                  <td><span class="err-badge">###</span></td>
                  <td>Недостаточная ширина столбца для вывода числа или даты (либо отрицательная дата/время).</td>
                  <td>В узком столбце введено большое число <code>1234567890</code>. Достаточно расширить столбец!</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      `
    }
  ];

  const CHEATSHEET_FUNCTIONS = [
    {
      name: 'SUM',
      category: 'math',
      categoryLabel: 'Математическая',
      syntax: '=SUM(число1; [число2]; ...)',
      desc: 'Складывает все числа в указанных ячейках и диапазонах.',
      example: '=SUM(B2:B5)',
      exampleData: 'B2:B5 = {10, 20, "текст", 30}',
      result: '60',
      trap: 'Ячейки с текстом и пустые ячейки внутри диапазона игнорируются без ошибки.'
    },
    {
      name: 'AVERAGE',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=AVERAGE(число1; [число2]; ...)',
      desc: 'Вычисляет среднее арифметическое числовых значений в диапазоне.',
      example: '=AVERAGE(A1:A4)',
      exampleData: 'A1=10, A2=20, A3="", A4=30',
      result: '20 (т.к. 60 / 3, а не / 4!)',
      trap: 'Пустые ячейки и текст НЕ входят в знаменатель! А вот число 0 — входит.'
    },
    {
      name: 'COUNT',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=COUNT(диапазон)',
      desc: 'Подсчитывает количество ячеек, содержащих ЧИСЛА (включая даты).',
      example: '=COUNT(A1:A5)',
      exampleData: 'A1:A5 = {5, "Да", 0, "", 12}',
      result: '3',
      trap: 'Не считает текст ("Да") и пустые ячейки, но считает 0.'
    },
    {
      name: 'COUNTA',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=COUNTA(диапазон)',
      desc: 'Подсчитывает количество всех НЕПУСТЫХ ячеек (числа, текст, логические, ошибки).',
      example: '=COUNTA(A1:A5)',
      exampleData: 'A1:A5 = {5, "Да", 0, "", 12}',
      result: '4',
      trap: 'Часто путают с COUNT: COUNTA (Count All) учитывает и текстовые ячейки.'
    },
    {
      name: 'COUNTIF',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=COUNTIF(диапазон; условие)',
      desc: 'Подсчитывает количество ячеек в диапазоне, удовлетворяющих заданному условию.',
      example: '=COUNTIF(B2:B6; ">50")',
      exampleData: 'B2:B6 = {40, 50, 65, 80, 30}',
      result: '2 (числа 65 и 80)',
      trap: 'Условие со знаком сравнения (">50", "<>0") обязательно заключайте в кавычки.'
    },
    {
      name: 'IF',
      category: 'logic',
      categoryLabel: 'Логическая',
      syntax: '=IF(условие; значение_истина; [значение_ложь])',
      desc: 'Проверяет условие и возвращает одно значение, если оно истинно, и другое — если ложно.',
      example: '=IF(B2>=60; "Сдал"; "Не сдал")',
      exampleData: 'B2 = 75',
      result: '"Сдал"',
      trap: 'Текстовые результаты ("Сдал") пишутся в двойных кавычках; числа — без кавычек.'
    },
    {
      name: 'MIN',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=MIN(число1; [число2]; ...)',
      desc: 'Возвращает наименьшее числовое значение из диапазона или списка аргументов.',
      example: '=MIN(A1:A4)',
      exampleData: 'A1:A4 = {14, 3, -5, 9}',
      result: '-5',
      trap: 'Текстовые значения и пустые ячейки в диапазоне пропускаются.'
    },
    {
      name: 'MAX',
      category: 'stat',
      categoryLabel: 'Статистическая',
      syntax: '=MAX(число1; [число2]; ...)',
      desc: 'Возвращает наибольшее числовое значение из диапазона или списка аргументов.',
      example: '=MAX(A1:A4)',
      exampleData: 'A1:A4 = {14, 3, -5, 9}',
      result: '14',
      trap: 'Удобно комбинировать в формулах: =MAX(A1:A4)-MIN(A1:A4) — размах выборки.'
    },
    {
      name: 'POWER',
      category: 'math',
      categoryLabel: 'Математическая',
      syntax: '=POWER(число; степень)',
      desc: 'Возводит число в указанную степень.',
      example: '=POWER(2; 5)',
      exampleData: 'число = 2, степень = 5',
      result: '32',
      trap: 'Дробная степень (например, 0.5) извлекает корень: POWER(9; 0.5) = 3.'
    },
    {
      name: 'SQRT',
      category: 'math',
      categoryLabel: 'Математическая',
      syntax: '=SQRT(число)',
      desc: 'Вычисляет квадратный арифметический корень из неотрицательного числа.',
      example: '=SQRT(81)',
      exampleData: 'число = 81',
      result: '9',
      trap: 'Если аргумент отрицательный (например, SQRT(-4)), возникает ошибка #NUM!.'
    },
    {
      name: 'PRODUCT',
      category: 'math',
      categoryLabel: 'Математическая',
      syntax: '=PRODUCT(число1; [число2]; ...)',
      desc: 'Перемножает все числа, заданные аргументами или диапазоном.',
      example: '=PRODUCT(A1:A3)',
      exampleData: 'A1=2, A2=5, A3=4',
      result: '40',
      trap: 'Если в диапазоне есть 0, произведение равно 0; пустые ячейки игнорируются.'
    }
  ];

  global.TheoryData = {
    THEORY_MODULES,
    CHEATSHEET_FUNCTIONS
  };
})(window);
