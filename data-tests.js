/**
 * Банк из 20 тестовых заданий в формате ГЭК / ДИМ (Русский сектор, 11 класс).
 */
(function (global) {
  'use strict';

  const TEST_QUESTIONS = [
    {
      id: 1,
      topic: 'references',
      topicLabel: 'Ссылки и диапазоны',
      type: 'mcq',
      question: 'Сколько ячеек содержит диапазон электронной таблицы <code>B2:E6</code>?',
      options: [
        { id: 'A', text: '12' },
        { id: 'B', text: '16' },
        { id: 'C', text: '20' },
        { id: 'D', text: '24' },
        { id: 'E', text: '9' }
      ],
      correct: 'C',
      explanation:
        'Посчитаем столбцы от B до E: B, C, D, E — всего 4 столбца. Посчитаем строки с 2-й по 6-ю: 6 − 2 + 1 = 5 строк. Общее число ячеек: 4 × 5 = 20.'
    },
    {
      id: 2,
      topic: 'references',
      topicLabel: 'Копирование формул',
      type: 'mcq',
      question:
        'В ячейке <code>D2</code> записана формула <code>=$A$1+B2</code>. Какой вид примет эта формула после копирования из ячейки <code>D2</code> в ячейку <code>D4</code>?',
      options: [
        { id: 'A', text: '<code>=$A$3+B4</code>' },
        { id: 'B', text: '<code>=$A$1+B4</code>' },
        { id: 'C', text: '<code>=A1+B4</code>' },
        { id: 'D', text: '<code>=$A$1+D4</code>' },
        { id: 'E', text: '<code>=$C$1+B4</code>' }
      ],
      correct: 'B',
      explanation:
        'При копировании из D2 в D4 сдвиг составляет 0 столбцов и +2 строки вниз. Абсолютная ссылка <code>$A$1</code> не изменяется. Относительная ссылка <code>B2</code> смещается на 2 строки вниз и становится <code>B4</code>. Итог: <code>=$A$1+B4</code>.'
    },
    {
      id: 3,
      topic: 'references',
      topicLabel: 'Смешанные ссылки',
      type: 'mcq',
      question:
        'Формулу <code>=$B2+C$1</code> скопировали из ячейки <code>D3</code> в ячейку <code>F5</code>. Какая формула будет записана в ячейке <code>F5</code>?',
      options: [
        { id: 'A', text: '<code>=$B4+E$1</code>' },
        { id: 'B', text: '<code>=$D4+E$3</code>' },
        { id: 'C', text: '<code>=$B4+C$1</code>' },
        { id: 'D', text: '<code>=$D2+E$1</code>' },
        { id: 'E', text: '<code>=$B5+F$1</code>' }
      ],
      correct: 'A',
      explanation:
        'Сдвиг из D3 в F5: на 2 столбца вправо (D → F) и на 2 строки вниз (3 → 5). В ссылке <code>$B2</code> столбец B закреплён знаком <code>$</code>, а строка увеличивается на 2: получаем <code>$B4</code>. В ссылке <code>C$1</code> столбец C сдвигается на 2 вправо (C → E), а строка 1 закреплена: получаем <code>E$1</code>. Ответ: <code>=$B4+E$1</code>.'
    },
    {
      id: 4,
      topic: 'references',
      topicLabel: 'Копирование по таблице',
      type: 'input',
      placeholder: 'Введите число (например: 8)',
      questionHtml: `
        <p class="mb-3">Дан фрагмент электронной таблицы. В ячейке <code>D1</code> записана формула <code>=$A1+B$1</code>. Формулу скопировали из <code>D1</code> в ячейку <code>E2</code>. Какое числовое значение будет вычислено в ячейке <code>E2</code>?</p>
        <div class="overflow-x-auto max-w-md">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>A</th><th>B</th><th>C</th><th>D</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>2</td><td>10</td><td>3</td><td><code>=$A1+B$1</code></td></tr>
              <tr><td class="row-hdr">2</td><td>5</td><td>20</td><td>4</td><td></td></tr>
            </tbody>
          </table>
        </div>
      `,
      correct: '8',
      explanation:
        'При копировании из D1 в E2 происходит сдвиг на +1 столбец вправо и +1 строку вниз. Ссылка <code>$A1</code> превращается в <code>$A2</code> (значение 5), а ссылка <code>B$1</code> — в <code>C$1</code> (значение 3). В итоге формула в E2: <code>=$A2+C$1</code> = 5 + 3 = <strong>8</strong>.'
    },
    {
      id: 5,
      topic: 'functions',
      topicLabel: 'Функция AVERAGE',
      type: 'mcq',
      questionHtml: `
        <p class="mb-3">В электронной таблице значения ячеек <code>A1:A5</code> заданы следующим образом. Какое значение вернёт формула <code>=AVERAGE(A1:A5)</code>?</p>
        <div class="overflow-x-auto max-w-xs">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>A</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>10</td></tr>
              <tr><td class="row-hdr">2</td><td>20</td></tr>
              <tr><td class="row-hdr">3</td><td>да</td></tr>
              <tr><td class="row-hdr">4</td><td><em>(пусто)</em></td></tr>
              <tr><td class="row-hdr">5</td><td>0</td></tr>
            </tbody>
          </table>
        </div>
      `,
      options: [
        { id: 'A', text: '6' },
        { id: 'B', text: '7.5' },
        { id: 'C', text: '10' },
        { id: 'D', text: '15' },
        { id: 'E', text: '#VALUE!' }
      ],
      correct: 'C',
      explanation:
        'Функция <code>AVERAGE</code> вычисляет среднее арифметическое только по числовым ячейкам, игнорируя текст (<code>"да"</code>) и пустые ячейки (<code>A4</code>), но обязательно учитывая ноль (<code>A5 = 0</code>). Чисел всего 3: 10, 20 и 0. Среднее: (10 + 20 + 0) / 3 = 30 / 3 = <strong>10</strong>.'
    },
    {
      id: 6,
      topic: 'functions',
      topicLabel: 'COUNT и COUNTA',
      type: 'mcq',
      questionHtml: `
        <p class="mb-3">Дан столбец значений (ячейка <code>A4</code> пуста). Чему равно значение выражения <code>=COUNTA(A1:A5)-COUNT(A1:A5)</code>?</p>
        <div class="overflow-x-auto max-w-xs">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>A</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>12</td></tr>
              <tr><td class="row-hdr">2</td><td>Баку</td></tr>
              <tr><td class="row-hdr">3</td><td>0</td></tr>
              <tr><td class="row-hdr">4</td><td><em>(пусто)</em></td></tr>
              <tr><td class="row-hdr">5</td><td>ГЭК</td></tr>
            </tbody>
          </table>
        </div>
      `,
      options: [
        { id: 'A', text: '1' },
        { id: 'B', text: '2' },
        { id: 'C', text: '3' },
        { id: 'D', text: '4' },
        { id: 'E', text: '0' }
      ],
      correct: 'B',
      explanation:
        '<code>COUNTA(A1:A5)</code> подсчитывает все непустые ячейки: A1, A2, A3, A5 — итого 4. <code>COUNT(A1:A5)</code> подсчитывает только числовые ячейки: A1 (12) и A3 (0) — итого 2. Разность: 4 − 2 = <strong>2</strong>.'
    },
    {
      id: 7,
      topic: 'functions',
      topicLabel: 'Функция COUNTIF',
      type: 'input',
      placeholder: 'Введите целое число',
      questionHtml: `
        <p class="mb-3">Определите значение формулы <code>=COUNTIF(B1:B5; "&gt;=50")</code> для следующей таблицы:</p>
        <div class="overflow-x-auto max-w-xs">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>B</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>35</td></tr>
              <tr><td class="row-hdr">2</td><td>50</td></tr>
              <tr><td class="row-hdr">3</td><td>65</td></tr>
              <tr><td class="row-hdr">4</td><td>80</td></tr>
              <tr><td class="row-hdr">5</td><td>49</td></tr>
            </tbody>
          </table>
        </div>
      `,
      correct: '3',
      explanation:
        'Условие <code>"&gt;=50"</code> означает «больше или равно 50». Этому условию удовлетворяют ячейки B2 (50), B3 (65) и B4 (80). Всего <strong>3</strong> ячейки.'
    },
    {
      id: 8,
      topic: 'functions',
      topicLabel: 'Логическая функция IF',
      type: 'mcq',
      question:
        'Даны значения <code>A1 = 12</code> и <code>B1 = 8</code>. В ячейке <code>C1</code> записана формула <code>=IF(A1&gt;B1; A1-B1; A1+B1)</code>, а в ячейке <code>D1</code> — формула <code>=IF(C1&gt;5; POWER(C1; 2); PRODUCT(A1; B1))</code>. Какое значение отобразится в ячейке <code>D1</code>?',
      options: [
        { id: 'A', text: '16' },
        { id: 'B', text: '20' },
        { id: 'C', text: '64' },
        { id: 'D', text: '96' },
        { id: 'E', text: '400' }
      ],
      correct: 'D',
      explanation:
        '1) В <code>C1</code> проверяется <code>12 &gt; 8</code> (истина), поэтому выполняется первая ветвь: <code>12 − 8 = 4</code>.<br/>2) В <code>D1</code> проверяется <code>4 &gt; 5</code> (ложь), поэтому выполняется вторая ветвь: <code>PRODUCT(12; 8) = 12 × 8 = 96</code>.'
    },
    {
      id: 9,
      topic: 'functions',
      topicLabel: 'POWER и SQRT',
      type: 'mcq',
      question:
        'Чему равно значение формулы <code>=SQRT(POWER(3; 2) + POWER(4; 2)) + 2^3</code>?',
      options: [
        { id: 'A', text: '11' },
        { id: 'B', text: '13' },
        { id: 'C', text: '15' },
        { id: 'D', text: '33' },
        { id: 'E', text: '17' }
      ],
      correct: 'B',
      explanation:
        'Вычисляем по действиям: <code>POWER(3; 2) = 9</code>, <code>POWER(4; 2) = 16</code>. Сумма под корнем: <code>9 + 16 = 25</code>. <code>SQRT(25) = 5</code>. Далее <code>2^3 = 8</code>. Итого: <code>5 + 8 = 13</code>.'
    },
    {
      id: 10,
      topic: 'functions',
      topicLabel: 'MIN, MAX и SUM',
      type: 'input',
      placeholder: 'Введите число',
      questionHtml: `
        <p class="mb-3">Дан фрагмент таблицы. Вычислите результат формулы <code>=MAX(A1:B2)-MIN(A2:B3)+SUM(A1:A3)</code>.</p>
        <div class="overflow-x-auto max-w-xs">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>A</th><th>B</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>2</td><td>10</td></tr>
              <tr><td class="row-hdr">2</td><td>4</td><td>20</td></tr>
              <tr><td class="row-hdr">3</td><td>6</td><td>30</td></tr>
            </tbody>
          </table>
        </div>
      `,
      correct: '28',
      explanation:
        '<code>MAX(A1:B2)</code> среди {2, 10, 4, 20} равен 20.<br/><code>MIN(A2:B3)</code> среди {4, 20, 6, 30} равен 4.<br/><code>SUM(A1:A3)</code> = 2 + 4 + 6 = 12.<br/>Итог: 20 − 4 + 12 = <strong>28</strong>.'
    },
    {
      id: 11,
      topic: 'charts',
      topicLabel: 'Круговая диаграмма',
      type: 'mcq',
      questionHtml: `
        <p class="mb-3">По диапазону <code>A2:D2</code> построена круговая диаграмма, показанная на рисунке (один сектор занимает ровно половину круга, а три остальных равны между собой). В ячейках записано: <code>A2 = 6</code>, <code>B2 = 2</code>, <code>C2 = 2</code>, <code>D2 = =A1*2</code>. Чему должно быть равно число в ячейке <code>A1</code>?</p>
        <div class="flex flex-col sm:flex-row items-center gap-4 my-3 p-3 bg-slate-50 rounded-lg border border-slate-200">
          <svg viewBox="0 0 120 120" width="110" height="110" aria-label="Круговая диаграмма">
            <circle cx="60" cy="60" r="50" fill="#e2e8f0" stroke="#ffffff" stroke-width="2"/>
            <!-- Левая половина 50% -->
            <path d="M60,60 L60,10 A50,50 0 0,0 60,110 Z" fill="#217346" stroke="#ffffff" stroke-width="2"/>
            <!-- Три равных сектора справа по 60 градусов -->
            <path d="M60,60 L60,10 A50,50 0 0,1 103.3,35 Z" fill="#34d399" stroke="#ffffff" stroke-width="2"/>
            <path d="M60,60 L103.3,35 A50,50 0 0,1 103.3,85 Z" fill="#10b981" stroke="#ffffff" stroke-width="2"/>
            <path d="M60,60 L103.3,85 A50,50 0 0,1 60,110 Z" fill="#059669" stroke="#ffffff" stroke-width="2"/>
          </svg>
          <div class="text-xs text-slate-600 space-y-1">
            <div><span class="inline-block w-3 h-3 rounded-sm align-middle mr-1" style="background:#217346"></span> A2 = 6 (50%)</div>
            <div><span class="inline-block w-3 h-3 rounded-sm align-middle mr-1" style="background:#34d399"></span> B2 = 2</div>
            <div><span class="inline-block w-3 h-3 rounded-sm align-middle mr-1" style="background:#10b981"></span> C2 = 2</div>
            <div><span class="inline-block w-3 h-3 rounded-sm align-middle mr-1" style="background:#059669"></span> D2 = <code>=A1*2</code></div>
          </div>
        </div>
      `,
      options: [
        { id: 'A', text: '1' },
        { id: 'B', text: '2' },
        { id: 'C', text: '3' },
        { id: 'D', text: '4' },
        { id: 'E', text: '6' }
      ],
      correct: 'A',
      explanation:
        'Так как сектор A2 = 6 составляет 50% круга, сумма всех четырёх ячеек равна 12, а сумма трёх оставшихся секторов равна 6. По диаграмме три сектора равны, значит каждый равен 6 / 3 = 2. Отсюда <code>D2 = 2</code>. Из уравнения <code>A1 × 2 = 2</code> находим <code>A1 = 1</code>.'
    },
    {
      id: 12,
      topic: 'charts',
      topicLabel: 'Выбор типа диаграммы',
      type: 'mcq',
      question:
        'Учитель хочет наглядно продемонстрировать изменение среднего балла учеников 11-х классов по месяцам в течение учебного года (с сентября по май). Какой тип диаграммы лучше всего использовать?',
      options: [
        { id: 'A', text: 'Круговая диаграмма' },
        { id: 'B', text: 'График' },
        { id: 'C', text: 'Кольцевая диаграмма' },
        { id: 'D', text: 'Точечная таблица без осей' },
        { id: 'E', text: 'Пирамидальная круговая' }
      ],
      correct: 'B',
      explanation:
        'Для отображения динамики изменения показателей во времени (по месяцам, дням, годам) стандартом является <strong>График</strong>. Круговая диаграмма показывает доли целого в один момент времени.'
    },
    {
      id: 13,
      topic: 'charts',
      topicLabel: 'Чтение гистограммы',
      type: 'mcq',
      questionHtml: `
        <p class="mb-3">На рисунке показана гистограмма, построенная по диапазону <code>A2:D2</code>. Известно, что в первой строке таблицы записаны числа: <code>A1 = 10</code>, <code>B1 = 20</code>, <code>C1 = 30</code>, <code>D1 = 40</code>. Какой набор формул в ячейках <code>A2:D2</code> соответствует этой гистограмме?</p>
        <div class="my-3 p-3 bg-slate-50 rounded-lg border border-slate-200 inline-block">
          <svg viewBox="0 0 220 115" width="220" height="115" aria-label="Гистограмма">
            <line x1="25" y1="95" x2="210" y2="95" stroke="#64748b" stroke-width="1.5"/>
            <line x1="25" y1="10" x2="25" y2="95" stroke="#64748b" stroke-width="1.5"/>
            <!-- Высоты: 20, 40, 10, 30 -->
            <rect x="40" y="55" width="26" height="40" fill="#217346"/>
            <text x="53" y="50" text-anchor="middle" font-size="10" fill="#334155">20</text>
            <text x="53" y="108" text-anchor="middle" font-size="10" fill="#334155">A2</text>

            <rect x="82" y="15" width="26" height="80" fill="#10b981"/>
            <text x="95" y="12" text-anchor="middle" font-size="10" fill="#334155">40</text>
            <text x="95" y="108" text-anchor="middle" font-size="10" fill="#334155">B2</text>

            <rect x="124" y="75" width="26" height="20" fill="#217346"/>
            <text x="137" y="70" text-anchor="middle" font-size="10" fill="#334155">10</text>
            <text x="137" y="108" text-anchor="middle" font-size="10" fill="#334155">C2</text>

            <rect x="166" y="35" width="26" height="60" fill="#34d399"/>
            <text x="179" y="30" text-anchor="middle" font-size="10" fill="#334155">30</text>
            <text x="179" y="108" text-anchor="middle" font-size="10" fill="#334155">D2</text>
          </svg>
        </div>
      `,
      options: [
        { id: 'A', text: '<code>=A1*2</code>, <code>=D1</code>, <code>=B1-A1</code>, <code>=C1</code>' },
        { id: 'B', text: '<code>=A1</code>, <code>=B1*2</code>, <code>=C1</code>, <code>=D1-10</code>' },
        { id: 'C', text: '<code>=B1</code>, <code>=C1</code>, <code>=A1</code>, <code>=D1</code>' },
        { id: 'D', text: '<code>=A1+10</code>, <code>=B1+10</code>, <code>=C1-20</code>, <code>=D1</code>' },
        { id: 'E', text: '<code>=D1/2</code>, <code>=B1</code>, <code>=A1</code>, <code>=C1+10</code>' }
      ],
      correct: 'A',
      explanation:
        'На гистограмме значения равны: A2=20, B2=40, C2=10, D2=30. Проверим вариант A при A1=10, B1=20, C1=30, D1=40: <code>A1*2 = 20</code>, <code>D1 = 40</code>, <code>B1-A1 = 10</code>, <code>C1 = 30</code>. Полное совпадение!'
    },
    {
      id: 14,
      topic: 'errors',
      topicLabel: 'Предупреждение ###',
      type: 'mcq',
      question:
        'После ввода большого числа в ячейку на экране отобразились символы <code>#####</code>. Что это означает?',
      options: [
        { id: 'A', text: 'В формуле произошло деление на ноль' },
        { id: 'B', text: 'Ширина столбца недостаточна для отображения числа или даты' },
        { id: 'C', text: 'Неверно написано имя функции' },
        { id: 'D', text: 'Удалена ячейка, на которую ссылалась формула' },
        { id: 'E', text: 'Ячейка защищена паролем' }
      ],
      correct: 'B',
      explanation:
        'Символы <code>#####</code> не являются ошибкой вычисления: они сигнализируют о том, что столбец слишком узок для показа числа/даты (или получено отрицательное время). Достаточно расширить столбец.'
    },
    {
      id: 15,
      topic: 'errors',
      topicLabel: 'Ошибка #NAME?',
      type: 'mcq',
      question:
        'Какой код ошибки выведет MS Excel при попытке вычислить формулу <code>=SUMM(A1:A5)</code>?',
      options: [
        { id: 'A', text: '<code>#VALUE!</code>' },
        { id: 'B', text: '<code>#REF!</code>' },
        { id: 'C', text: '<code>#DIV/0!</code>' },
        { id: 'D', text: '<code>#NAME?</code>' },
        { id: 'E', text: '<code>#N/A</code>' }
      ],
      correct: 'D',
      explanation:
        'Опечатка в названии функции (<code>SUMM</code> вместо <code>SUM</code>) приводит к тому, что Excel не распознаёт имя и возвращает ошибку <code>#NAME?</code>.'
    },
    {
      id: 16,
      topic: 'errors',
      topicLabel: 'Ошибка #VALUE!',
      type: 'mcq',
      question:
        'В ячейке <code>A1</code> находится число <code>10</code>, а в ячейке <code>B1</code> — текст <code>"Баку"</code>. Что отобразится в ячейке <code>C1</code>, если ввести формулу <code>=A1+B1</code>?',
      options: [
        { id: 'A', text: '10' },
        { id: 'B', text: '10Баку' },
        { id: 'C', text: '<code>#VALUE!</code>' },
        { id: 'D', text: '<code>#NAME?</code>' },
        { id: 'E', text: '<code>#DIV/0!</code>' }
      ],
      correct: 'C',
      explanation:
        'Оператор сложения <code>+</code> требует числовых операндов. Попытка сложить число с нечисловым текстом вызывает ошибку типа значения <code>#VALUE!</code> (в отличие от функции <code>SUM(A1:B1)</code>, которая текст пропускает).'
    },
    {
      id: 17,
      topic: 'errors',
      topicLabel: 'Ошибка #REF!',
      type: 'mcq',
      question:
        'В ячейке <code>B2</code> записана формула <code>=A1+5</code>. Эту формулу скопировали в ячейку <code>A2</code>. Что отобразится в ячейке <code>A2</code>?',
      options: [
        { id: 'A', text: '<code>=A1+5</code>' },
        { id: 'B', text: '<code>#DIV/0!</code>' },
        { id: 'C', text: '<code>#NAME?</code>' },
        { id: 'D', text: '<code>#REF!</code>' },
        { id: 'E', text: '5' }
      ],
      correct: 'D',
      explanation:
        'При копировании из B2 в A2 (на 1 столбец влево) относительная ссылка <code>A1</code> должна сместиться левее столбца A, что невозможно, так как A — первый столбец листа. Возникает ошибка недопустимой ссылки <code>#REF!</code>.'
    },
    {
      id: 18,
      topic: 'errors',
      topicLabel: 'Типы данных и выравнивание',
      type: 'mcq',
      question:
        'В ячейки листа (со стандартным общим форматом без ручного выравнивания) введены значения: <code>A1 = 2026</code>, <code>B1 = \'2026</code>, <code>C1 = 50%</code>, <code>D1 = Информатика</code>. Какие из этих ячеек будут выровнены по правому краю?',
      options: [
        { id: 'A', text: 'Только A1' },
        { id: 'B', text: 'A1 и B1' },
        { id: 'C', text: 'A1 и C1' },
        { id: 'D', text: 'B1 и D1' },
        { id: 'E', text: 'Все ячейки' }
      ],
      correct: 'C',
      explanation:
        'По правому краю выравниваются числа: <code>2026</code> (A1) и процентное число <code>50%</code> (C1 = 0.5). Апостроф перед <code>\'2026</code> (B1) превращает число в текст, и вместе со словом <code>Информатика</code> (D1) они выравниваются по левому краю.'
    },
    {
      id: 19,
      topic: 'functions',
      topicLabel: 'Комбинированные функции',
      type: 'mcq',
      questionHtml: `
        <p class="mb-3">Дан диапазон <code>A1:C3</code>. Чему равно значение формулы <code>=IF(COUNTIF(A1:C3; "&gt;50")&gt;=4; SUM(A1:C1); SUM(A3:C3))</code>?</p>
        <div class="overflow-x-auto max-w-xs">
          <table class="mini-table excel-preview">
            <thead><tr><th></th><th>A</th><th>B</th><th>C</th></tr></thead>
            <tbody>
              <tr><td class="row-hdr">1</td><td>10</td><td>20</td><td>30</td></tr>
              <tr><td class="row-hdr">2</td><td>40</td><td>50</td><td>60</td></tr>
              <tr><td class="row-hdr">3</td><td>70</td><td>80</td><td>90</td></tr>
            </tbody>
          </table>
        </div>
      `,
      options: [
        { id: 'A', text: '60' },
        { id: 'B', text: '150' },
        { id: 'C', text: '240' },
        { id: 'D', text: '450' },
        { id: 'E', text: '4' }
      ],
      correct: 'A',
      explanation:
        'В диапазоне A1:C3 строго больше 50 ровно 4 числа: 60, 70, 80, 90 (число 50 не считается). Поэтому условие <code>4 &gt;= 4</code> истинно, и функция <code>IF</code> вычисляет первую ветвь: <code>SUM(A1:C1) = 10 + 20 + 30 = 60</code>.'
    },
    {
      id: 20,
      topic: 'references',
      topicLabel: 'Ссылки с диапазоном',
      type: 'mcq',
      question:
        'В ячейке <code>E2</code> записана формула <code>=SUM($A2:B2)+C$1</code>. Какая формула получится при её копировании в ячейку <code>F4</code>?',
      options: [
        { id: 'A', text: '<code>=SUM($A4:C4)+D$1</code>' },
        { id: 'B', text: '<code>=SUM($B4:C4)+D$1</code>' },
        { id: 'C', text: '<code>=SUM($A4:B4)+D$3</code>' },
        { id: 'D', text: '<code>=SUM($A2:C4)+C$1</code>' },
        { id: 'E', text: '<code>=SUM($A4:C2)+D$1</code>' }
      ],
      correct: 'A',
      explanation:
        'Сдвиг из E2 в F4: +1 столбец вправо (E → F) и +2 строки вниз (2 → 4). Ссылка <code>$A2</code> становится <code>$A4</code>, <code>B2</code> становится <code>C4</code>, а <code>C$1</code> становится <code>D$1</code>. Получаем <code>=SUM($A4:C4)+D$1</code>.'
    }
  ];

  global.TestsData = {
    TEST_QUESTIONS
  };
})(window);
