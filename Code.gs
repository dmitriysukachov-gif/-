/**
 * Создаёт новую Google-таблицу «График строительства бассейнов».
 *
 * Как использовать:
 * 1. Откройте https://script.google.com и создайте новый проект.
 * 2. Вставьте содержимое этого файла в редактор.
 * 3. Запустите createPoolConstructionSchedule().
 * 4. Разрешите доступ и откройте URL из журнала выполнения.
 */
function createPoolConstructionSchedule() {
  const spreadsheet = SpreadsheetApp.create('График строительства бассейнов');
  spreadsheet.setSpreadsheetLocale('ru_RU');
  spreadsheet.setSpreadsheetTimeZone('Etc/UTC');

  const defaultSheet = spreadsheet.getSheets()[0];
  defaultSheet.setName('Объекты');
  const worksSheet = spreadsheet.insertSheet('Работы');
  const resourcesSheet = spreadsheet.insertSheet('Ресурсы');
  const dashboardSheet = spreadsheet.insertSheet('Дашборд');
  const ganttSheet = spreadsheet.insertSheet('Гант');
  const referencesSheet = spreadsheet.insertSheet('Справочники');

  fillReferences_(spreadsheet, referencesSheet);
  fillObjects_(spreadsheet, defaultSheet);
  fillWorks_(spreadsheet, worksSheet);
  fillResources_(spreadsheet, resourcesSheet);
  fillDashboard_(dashboardSheet);
  fillGantt_(ganttSheet);
  referencesSheet.hideSheet();

  spreadsheet.setActiveSheet(dashboardSheet);
  SpreadsheetApp.flush();
  Logger.log('Таблица создана: ' + spreadsheet.getUrl());
  return spreadsheet.getUrl();
}

const COLORS = {
  navy: '#1f4e78',
  blue: '#d9eaf7',
  lightBlue: '#eef6fc',
  green: '#e2f0d9',
  yellow: '#fff2cc',
  red: '#f4cccc',
  gray: '#e7e6e6',
  darkGray: '#595959',
  white: '#ffffff',
  formula: '#f2f2f2'
};

const WORK_ROW_LIMIT = 1000;
const RESOURCE_ROW_LIMIT = 1000;

function fillReferences_(spreadsheet, sheet) {
  const stages = [
    ['Проектирование', 'Создание дизайна бассейна, выбор формы, оборудования и особенностей.', '1–4 недели'],
    ['Получение разрешений', 'Подача и получение разрешений в местных органах власти.', '2–6 недель (до 8 недель)'],
    ['Разметка площадки', 'Разметка по чертежам и подготовка к земляным работам.', '1–3 дня'],
    ['Земляные работы', 'Расчистка и выемка грунта под чашу бассейна; подготовка основания.', '2–7 дней'],
    ['Арматура / каркас', 'Укладка арматурного каркаса и закладных элементов.', '1–2 недели'],
    ['Монтаж труб и кабелей', 'Установка трубопроводов и электрокоммуникаций.', '1–2 недели'],
    ['Нанесение gunite / бетона', 'Создание бетонной чаши и выдержка бетона.', '1–2 недели'],
    ['Плиточные и отделочные работы', 'Укладка плитки, установка окантовки и внутреннего покрытия.', '1–4 недели'],
    ['Деккинг и ландшафт', 'Террасы, дорожки, ландшафтные работы, перила и лестницы.', '1–2 недели'],
    ['Установка оборудования', 'Монтаж насосов, фильтров, нагревателей, освещения и автоматизации.', '1–2 недели'],
    ['Пусконаладка и финальная подготовка', 'Заполнение водой, балансировка химии и проверка систем.', '1 неделя']
  ];
  const teams = ['Проектная', 'ЮрОтдел', 'Разметка', 'Экскаватор', 'Арматурщики', 'Сантехники / электрики', 'Бетонщики', 'Отделочники', 'Благоустройство', 'Инженеры оборудования', 'Пусконаладка'];
  const taskStatuses = ['Не начато', 'В процессе', 'Завершено', 'Просрочено'];
  const resourceStatuses = ['Ожидает', 'Заказано', 'Получено', 'Использовано'];
  const contractors = ['СтройГрупп', 'АкваСтрой', 'БассейнПроект'];
  const suppliers = ['ТехникаPro', 'АкваСнаб', 'СтройМатериалы', 'ЭлектроКомплект', 'Склад объекта'];
  const priorities = ['Низкий', 'Средний', 'Высокий', 'Критический'];

  sheet.getRange('A1:C1').setValues([['Этап / вид работ', 'Описание / ключевые действия', 'Типичная продолжительность']]);
  sheet.getRange(2, 1, stages.length, 3).setValues(stages);
  writeList_(sheet, 'E1', 'Бригады', teams);
  writeList_(sheet, 'G1', 'Статусы работ', taskStatuses);
  writeList_(sheet, 'I1', 'Статусы ресурсов', resourceStatuses);
  writeList_(sheet, 'K1', 'Заказчики / подрядчики', contractors);
  writeList_(sheet, 'M1', 'Поставщики / склады', suppliers);
  writeList_(sheet, 'O1', 'Приоритеты', priorities);

  styleHeader_(sheet.getRange('A1:C1'));
  ['E1', 'G1', 'I1', 'K1', 'M1', 'O1'].forEach(address => styleHeader_(sheet.getRange(address)));
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 15);
  sheet.setColumnWidth(2, 520);

  setNamedRange_(spreadsheet, 'Stages', sheet.getRange(2, 1, stages.length, 1));
  setNamedRange_(spreadsheet, 'Teams', sheet.getRange(2, 5, teams.length, 1));
  setNamedRange_(spreadsheet, 'TaskStatuses', sheet.getRange(2, 7, taskStatuses.length, 1));
  setNamedRange_(spreadsheet, 'ResourceStatuses', sheet.getRange(2, 9, resourceStatuses.length, 1));
  setNamedRange_(spreadsheet, 'Contractors', sheet.getRange(2, 11, contractors.length, 1));
  setNamedRange_(spreadsheet, 'Suppliers', sheet.getRange(2, 13, suppliers.length, 1));
  setNamedRange_(spreadsheet, 'Priorities', sheet.getRange(2, 15, priorities.length, 1));
}

function fillObjects_(spreadsheet, sheet) {
  const headers = ['ID объекта', 'Название / адрес', 'Заказчик / подрядчик', 'Дата начала', 'Плановая дата сдачи', 'Примечания'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, 1, headers.length).setValues([[
    'OBJ-001', 'ул. Центральная, д. 5', 'СтройГрупп', new Date('2026-07-01'), new Date('2026-10-30'), 'Демонстрационный объект: замените данные на фактические.'
  ]]);
  formatTable_(sheet, headers.length, 1000);
  sheet.getRange('C2:C1000').setDataValidation(validationForNamedRange_(spreadsheet, 'Contractors'));
  sheet.getRange('D2:E1000').setNumberFormat('dd.mm.yyyy').setBackground(COLORS.blue);
  sheet.setColumnWidths(1, 1, 110);
  sheet.setColumnWidth(2, 260);
  sheet.setColumnWidth(3, 180);
  sheet.setColumnWidths(4, 2, 130);
  sheet.setColumnWidth(6, 420);
  setNamedRange_(spreadsheet, 'ObjectIds', sheet.getRange('A2:A1000'));
}

function fillWorks_(spreadsheet, sheet) {
  const headers = [
    'ID работы', 'ID объекта', 'Этап / вид работ', 'Описание задачи', 'Дата начала', 'Дедлайн',
    'Фактическое завершение', 'Статус', 'Ответственная бригада', 'Контактное лицо',
    'Необходимые ресурсы', 'Ответственный за ресурс', 'Комментарии', 'Дней до дедлайна', 'Просрочка',
    'Приоритет', 'Зависит от ID работы', 'Стоимость план', 'Ссылка / документ'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const tasks = [
    ['OBJ-001', 'Проектирование', 'Разработка чертежей и спецификации оборудования', '2026-07-01', '2026-07-29', '', 'Не начато', 'Проектная', 'Архитектор', 'Чертежи, расчёты', 'Архитектор', '', 'Высокий', ''],
    ['OBJ-001', 'Получение разрешений', 'Подготовка пакета и получение разрешения', '2026-07-01', '2026-08-12', '', 'Не начато', 'ЮрОтдел', 'Юрист', 'Документы для разрешения', 'Юрист', '', 'Критический', 'WRK-0001'],
    ['OBJ-001', 'Разметка площадки', 'Разметка чаши бассейна на участке', '2026-08-03', '2026-08-04', '', 'Не начато', 'Разметка', 'Геодезист', 'Чертежи, колышки, измерительное оборудование', 'Прораб', '', 'Средний', 'WRK-0001'],
    ['OBJ-001', 'Земляные работы', 'Выемка грунта и подготовка основания', '2026-08-05', '2026-08-10', '', 'Не начато', 'Экскаватор', 'Механик', 'Экскаватор, ограждение', 'Снабжение', '', 'Высокий', 'WRK-0003'],
    ['OBJ-001', 'Арматура / каркас', 'Монтаж арматурного каркаса', '2026-08-11', '2026-08-20', '', 'Не начато', 'Арматурщики', 'Бригадир арматурщиков', 'Арматура, вязальная проволока', 'Снабжение', '', 'Высокий', 'WRK-0004'],
    ['OBJ-001', 'Монтаж труб и кабелей', 'Монтаж трубопроводов и закладка кабелей', '2026-08-13', '2026-08-24', '', 'Не начато', 'Сантехники / электрики', 'Инженер сетей', 'Трубы ПВХ, кабель, фитинги', 'Снабжение', '', 'Высокий', 'WRK-0004'],
    ['OBJ-001', 'Нанесение gunite / бетона', 'Нанесение бетонной смеси и выдержка чаши', '2026-08-25', '2026-09-07', '', 'Не начато', 'Бетонщики', 'Прораб бетонщиков', 'Бетон gunite, оборудование для нанесения', 'Снабжение', '', 'Критический', 'WRK-0005'],
    ['OBJ-001', 'Плиточные и отделочные работы', 'Окантовка, плитка и внутреннее покрытие', '2026-09-08', '2026-10-05', '', 'Не начато', 'Отделочники', 'Бригадир отделочников', 'Плитка, клей, затирка, покрытие', 'Снабжение', '', 'Средний', 'WRK-0007'],
    ['OBJ-001', 'Деккинг и ландшафт', 'Устройство террасы, дорожек и благоустройство', '2026-10-06', '2026-10-19', '', 'Не начато', 'Благоустройство', 'Ландшафтный прораб', 'Доска, камень, растения, перила', 'Снабжение', '', 'Средний', 'WRK-0008'],
    ['OBJ-001', 'Установка оборудования', 'Монтаж насосов, фильтров, освещения и автоматики', '2026-10-06', '2026-10-19', '', 'Не начато', 'Инженеры оборудования', 'Инженер оборудования', 'Насосы, фильтры, освещение, автоматика', 'Снабжение', '', 'Высокий', 'WRK-0008'],
    ['OBJ-001', 'Пусконаладка и финальная подготовка', 'Заполнение водой, химия и проверка систем', '2026-10-20', '2026-10-27', '', 'Не начато', 'Пусконаладка', 'Инженер ПНР', 'Вода, реагенты, тест-наборы', 'Эксплуатация', '', 'Высокий', 'WRK-0010']
  ];
  const rows = tasks.map(task => [
    '', task[0], task[1], task[2], new Date(task[3]), new Date(task[4]), task[5], task[6], task[7], task[8], task[9], task[10], task[11], '', '', task[12], task[13], '', ''
  ]);
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  sheet.getRange(2, 1, WORK_ROW_LIMIT - 1, 1).setFormulasR1C1(Array.from({ length: WORK_ROW_LIMIT - 1 }, (_, index) => [
    '=IF(R[0]C[1]="","","WRK-"&TEXT(ROW()-1,"0000"))'
  ]));
  sheet.getRange(2, 14, WORK_ROW_LIMIT - 1, 1).setFormulasR1C1(Array.from({ length: WORK_ROW_LIMIT - 1 }, () => [
    '=IF(R[0]C[-8]="","",R[0]C[-8]-TODAY())'
  ]));
  sheet.getRange(2, 15, WORK_ROW_LIMIT - 1, 1).setFormulasR1C1(Array.from({ length: WORK_ROW_LIMIT - 1 }, () => [
    '=IF(AND(R[0]C[-9]<>"",R[0]C[-7]<>"Завершено",R[0]C[-9]<TODAY()),"Да","Нет")'
  ]));

  formatTable_(sheet, headers.length, WORK_ROW_LIMIT);
  sheet.getRange('B2:B1000').setDataValidation(validationForNamedRange_(spreadsheet, 'ObjectIds'));
  sheet.getRange('C2:C1000').setDataValidation(validationForNamedRange_(spreadsheet, 'Stages'));
  sheet.getRange('H2:H1000').setDataValidation(validationForNamedRange_(spreadsheet, 'TaskStatuses'));
  sheet.getRange('I2:I1000').setDataValidation(validationForNamedRange_(spreadsheet, 'Teams'));
  sheet.getRange('P2:P1000').setDataValidation(validationForNamedRange_(spreadsheet, 'Priorities'));
  sheet.getRange('E2:G1000').setNumberFormat('dd.mm.yyyy').setBackground(COLORS.blue);
  sheet.getRange('N2:O1000').setBackground(COLORS.formula).setFontColor('#000000');
  sheet.getRange('A2:A1000').setBackground(COLORS.formula).setFontColor('#000000');
  sheet.getRange('R2:R1000').setNumberFormat('#,##0.00');
  setNamedRange_(spreadsheet, 'WorkIds', sheet.getRange('A2:A1000'));

  const fullRows = sheet.getRange(2, 1, WORK_ROW_LIMIT - 1, headers.length);
  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$O2="Да"').setBackground(COLORS.red).setRanges([fullRows]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($N2<3,$N2>=0,$O2<>"Да",$F2<>"",$H2<>"Завершено")').setBackground(COLORS.yellow).setRanges([fullRows]).build()
  ]);

  const widths = [105, 105, 230, 360, 110, 110, 145, 120, 190, 180, 320, 190, 270, 125, 95, 110, 155, 120, 220];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function fillResources_(spreadsheet, sheet) {
  const headers = ['ID ресурса', 'ID работы', 'Название ресурса', 'Количество', 'Ед. изм.', 'Поставщик / склад', 'Ответственный за закупку', 'Дата требуемая', 'Статус', 'Комментарии'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const resources = [
    ['WRK-0002', 'Разрешение на строительство', 1, 'комплект', 'Склад объекта', 'Юрист', '2026-07-30', 'Ожидает', 'Контролировать срок выдачи разрешения.'],
    ['WRK-0004', 'Экскаватор', 1, 'шт.', 'ТехникаPro', 'Снабженец Иванов', '2026-08-04', 'Ожидает', 'Подтвердить бронирование техники.'],
    ['WRK-0005', 'Арматура', 3.5, 'т', 'СтройМатериалы', 'Снабжение', '2026-08-10', 'Ожидает', 'Проверить сертификаты.'],
    ['WRK-0006', 'Трубы ПВХ и фитинги', 180, 'пог. м', 'АкваСнаб', 'Снабжение', '2026-08-12', 'Ожидает', 'Сверить диаметры со спецификацией.'],
    ['WRK-0007', 'Бетон gunite', 45, 'м³', 'СтройМатериалы', 'Снабжение', '2026-08-24', 'Ожидает', 'Согласовать график подачи смеси.'],
    ['WRK-0008', 'Плитка', 95, 'м²', 'АкваСнаб', 'Снабжение', '2026-09-05', 'Ожидает', 'Учесть запас на подрезку.'],
    ['WRK-0010', 'Комплект насосов и фильтров', 1, 'комплект', 'АкваСнаб', 'Снабжение', '2026-10-02', 'Ожидает', 'Проверить комплектацию и гарантию.']
  ];
  const rows = resources.map(resource => ['', resource[0], resource[1], resource[2], resource[3], resource[4], resource[5], new Date(resource[6]), resource[7], resource[8]]);
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.getRange(2, 1, RESOURCE_ROW_LIMIT - 1, 1).setFormulasR1C1(Array.from({ length: RESOURCE_ROW_LIMIT - 1 }, () => [
    '=IF(R[0]C[1]="","","RES-"&TEXT(ROW()-1,"000"))'
  ]));

  formatTable_(sheet, headers.length, RESOURCE_ROW_LIMIT);
  sheet.getRange('B2:B1000').setDataValidation(validationForNamedRange_(spreadsheet, 'WorkIds'));
  sheet.getRange('F2:F1000').setDataValidation(validationForNamedRange_(spreadsheet, 'Suppliers'));
  sheet.getRange('I2:I1000').setDataValidation(validationForNamedRange_(spreadsheet, 'ResourceStatuses'));
  sheet.getRange('H2:H1000').setNumberFormat('dd.mm.yyyy').setBackground(COLORS.blue);
  sheet.getRange('D2:D1000').setNumberFormat('#,##0.00');
  sheet.getRange('A2:A1000').setBackground(COLORS.formula).setFontColor('#000000');
  const widths = [105, 105, 245, 105, 95, 180, 200, 125, 115, 340];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function fillDashboard_(sheet) {
  sheet.getRange('A1:F1').merge().setValue('График строительства бассейнов — сводный дашборд');
  sheet.getRange('A1:F1').setFontSize(16).setFontWeight('bold').setFontColor(COLORS.white).setBackground(COLORS.navy).setHorizontalAlignment('center');
  sheet.getRange('A3:B3').setValues([['Показатель', 'Значение']]);
  sheet.getRange('A4:A8').setValues([['Количество объектов'], ['Всего задач'], ['Завершено'], ['В процессе'], ['Просрочено']]);
  sheet.getRange('B4:B8').setFormulas([
    ['=COUNTA(Объекты!A2:A1000)'],
    ['=COUNTA(Работы!A2:A1000)'],
    ['=COUNTIF(Работы!H2:H1000,"Завершено")'],
    ['=COUNTIF(Работы!H2:H1000,"В процессе")'],
    ['=COUNTIF(Работы!O2:O1000,"Да")']
  ]);
  styleHeader_(sheet.getRange('A3:B3'));
  sheet.getRange('A4:B8').setBorder(true, true, true, true, true, true);
  sheet.getRange('B4:B8').setBackground(COLORS.formula).setFontWeight('bold').setHorizontalAlignment('center');

  sheet.getRange('A10:G10').setValues([['Ближайшие незавершённые дедлайны', '', '', '', '', '', '']]).merge();
  sheet.getRange('A11:G11').setValues([['ID работы', 'ID объекта', 'Этап / вид работ', 'Описание задачи', 'Дедлайн', 'Бригада', 'Дней осталось']]);
  sheet.getRange('A12').setFormula('=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({Работы!A2:A1000,Работы!B2:B1000,Работы!C2:C1000,Работы!D2:D1000,Работы!F2:F1000,Работы!I2:I1000,Работы!N2:N1000},Работы!F2:F1000>=TODAY(),Работы!H2:H1000<>"Завершено"),5,TRUE),30,7),{"Нет ближайших дедлайнов","","","","","",""})');
  styleSection_(sheet.getRange('A10:G10'));
  styleHeader_(sheet.getRange('A11:G11'));
  sheet.getRange('E12:E100').setNumberFormat('dd.mm.yyyy');

  sheet.getRange('A45:G45').setValues([['Просроченные задачи', '', '', '', '', '', '']]).merge();
  sheet.getRange('A46:G46').setValues([['ID работы', 'ID объекта', 'Этап / вид работ', 'Описание задачи', 'Дедлайн', 'Бригада', 'Дней до дедлайна']]);
  sheet.getRange('A47').setFormula('=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({Работы!A2:A1000,Работы!B2:B1000,Работы!C2:C1000,Работы!D2:D1000,Работы!F2:F1000,Работы!I2:I1000,Работы!N2:N1000},Работы!O2:O1000="Да"),5,TRUE),30,7),{"Нет просроченных задач","","","","","",""})');
  styleSection_(sheet.getRange('A45:G45'));
  styleHeader_(sheet.getRange('A46:G46'));
  sheet.getRange('E47:E100').setNumberFormat('dd.mm.yyyy');

  sheet.getRange('I3:J3').setValues([['Статус', 'Количество']]);
  sheet.getRange('I4:I7').setValues([['Не начато'], ['В процессе'], ['Завершено'], ['Просрочено']]);
  sheet.getRange('J4:J7').setFormulas([
    ['=COUNTIF(Работы!H2:H1000,I4)'], ['=COUNTIF(Работы!H2:H1000,I5)'], ['=COUNTIF(Работы!H2:H1000,I6)'], ['=COUNTIF(Работы!O2:O1000,"Да")']
  ]);
  styleHeader_(sheet.getRange('I3:J3'));

  const teams = ['Проектная', 'ЮрОтдел', 'Разметка', 'Экскаватор', 'Арматурщики', 'Сантехники / электрики', 'Бетонщики', 'Отделочники', 'Благоустройство', 'Инженеры оборудования', 'Пусконаладка'];
  sheet.getRange('I10:J10').setValues([['Ответственная бригада', 'Количество задач']]);
  sheet.getRange(11, 9, teams.length, 1).setValues(teams.map(team => [team]));
  sheet.getRange(11, 10, teams.length, 1).setFormulas(teams.map((_, index) => [`=COUNTIF(Работы!I2:I1000,I${index + 11})`]));
  styleHeader_(sheet.getRange('I10:J10'));

  const statusChart = sheet.newChart().asPieChart().addRange(sheet.getRange('I3:J7')).setPosition(3, 12, 0, 0)
    .setOption('title', 'Распределение задач по статусам').setOption('pieHole', 0.35).build();
  sheet.insertChart(statusChart);
  const teamChart = sheet.newChart().asBarChart().addRange(sheet.getRange(`I10:J${10 + teams.length}`)).setPosition(20, 12, 0, 0)
    .setOption('title', 'Загрузка бригад').setOption('legend', { position: 'none' }).build();
  sheet.insertChart(teamChart);

  sheet.setFrozenRows(3);
  const widths = [115, 110, 235, 380, 115, 190, 115, 24, 205, 120];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function fillGantt_(sheet) {
  const headers = ['ID работы', 'ID объекта', 'Этап / вид работ', 'Бригада', 'Дата начала', 'Дедлайн'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sheet.getRange('A1:F1'));
  sheet.getRange('G1').setFormula('=IFERROR(MIN(FILTER(Работы!E2:E1000,Работы!E2:E1000<>"")),TODAY())');
  sheet.getRange('H1').setFormula('=G1+1');
  sheet.getRange('H1:GH1').fillRight();
  sheet.getRange('G1:GH1').setNumberFormat('dd.mm').setTextRotation(90).setFontWeight('bold').setBackground(COLORS.gray);

  const rowCount = 300;
  const formulas = [];
  for (let row = 2; row <= rowCount + 1; row++) {
    formulas.push([
      `=IF(Работы!A${row}="","",Работы!A${row})`,
      `=IF(Работы!B${row}="","",Работы!B${row})`,
      `=IF(Работы!C${row}="","",Работы!C${row})`,
      `=IF(Работы!I${row}="","",Работы!I${row})`,
      `=IF(Работы!E${row}="","",Работы!E${row})`,
      `=IF(Работы!F${row}="","",Работы!F${row})`
    ]);
  }
  sheet.getRange(2, 1, rowCount, 6).setFormulas(formulas);
  sheet.getRange(2, 5, rowCount, 2).setNumberFormat('dd.mm.yyyy');
  const timeline = sheet.getRange(2, 7, rowCount, 184);
  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(G$1>=$E2,G$1<=$F2,$A2<>"")').setBackground('#9dc3e6').setRanges([timeline]).build()
  ]);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(6);
  sheet.setColumnWidth(1, 105);
  sheet.setColumnWidth(2, 105);
  sheet.setColumnWidth(3, 235);
  sheet.setColumnWidth(4, 190);
  sheet.setColumnWidths(5, 2, 105);
  sheet.setColumnWidths(7, 184, 24);
}

function formatTable_(sheet, columnCount, rowLimit) {
  styleHeader_(sheet.getRange(1, 1, 1, columnCount));
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, rowLimit, columnCount).createFilter();
  sheet.getRange(2, 1, rowLimit - 1, columnCount).setVerticalAlignment('top').setWrap(true);
}

function styleHeader_(range) {
  range.setBackground(COLORS.navy).setFontColor(COLORS.white).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
}

function styleSection_(range) {
  range.setBackground(COLORS.lightBlue).setFontWeight('bold').setFontSize(12);
}

function writeList_(sheet, headerAddress, header, values) {
  const range = sheet.getRange(headerAddress);
  range.setValue(header);
  sheet.getRange(range.getRow() + 1, range.getColumn(), values.length, 1).setValues(values.map(value => [value]));
}

function setNamedRange_(spreadsheet, name, range) {
  spreadsheet.setNamedRange(name, range);
}

function validationForNamedRange_(spreadsheet, name) {
  return SpreadsheetApp.newDataValidation().requireValueInRange(spreadsheet.getRangeByName(name), true).setAllowInvalid(false).build();
}
