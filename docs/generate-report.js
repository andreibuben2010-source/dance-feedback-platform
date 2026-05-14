import { mkdir, readFile, rm, writeFile } from "node:fs/promises";

const docsDir = new URL(".", import.meta.url);
const assetsDir = new URL("./assets/", docsDir);
const outputPath = new URL("./Отчет_по_преддипломной_практике.docx", docsDir);

const images = [];

function escapeXml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function paragraph(text = "", style = "Normal", options = {}) {
  const styleXml = style ? `<w:pStyle w:val="${style}"/>` : "";
  const alignXml = options.align ? `<w:jc w:val="${options.align}"/>` : "";
  const pageBreakXml = options.pageBreakBefore ? "<w:pageBreakBefore/>" : "";
  const spacingXml = options.tight ? '<w:spacing w:after="80" w:line="300" w:lineRule="auto"/>' : "";
  return `<w:p><w:pPr>${styleXml}${alignXml}${pageBreakXml}${spacingXml}</w:pPr><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function bullet(text) {
  return `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function pageBreak() {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

function table(rows, widths = []) {
  const rowsXml = rows.map((row, rowIndex) => {
    const cells = row.map((cell, cellIndex) => {
      const width = widths[cellIndex] || Math.floor(9000 / row.length);
      const shade = rowIndex === 0 ? '<w:shd w:fill="D9EAD3"/>' : "";
      const text = Array.isArray(cell) ? cell.join("\n") : cell;
      return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${shade}</w:tcPr>${paragraph(text, rowIndex === 0 ? "TableHeader" : "TableText", { tight: true })}</w:tc>`;
    }).join("");
    return `<w:tr>${cells}</w:tr>`;
  }).join("");

  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="777777"/><w:left w:val="single" w:sz="4" w:space="0" w:color="777777"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="777777"/><w:right w:val="single" w:sz="4" w:space="0" w:color="777777"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="777777"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="777777"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl>`;
}

function codeBlock(title, lines) {
  const body = lines.map(line => paragraph(line, "Code", { tight: true })).join("");
  return `${paragraph(title, "Caption")}${body}`;
}

function pngSize(buffer) {
  if (buffer.slice(1, 4).toString("ascii") !== "PNG") {
    return { width: 1200, height: 800 };
  }
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
}

function imageFigure(fileName, caption) {
  const index = images.length + 1;
  const relId = `rIdImage${index}`;
  images.push({ fileName, relId, target: `media/image${index}.png` });
  const maxWidthEmu = 5_900_000;
  return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${maxWidthEmu}" cy="3318750"/><wp:docPr id="${index}" name="${escapeXml(caption)}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${index}" name="${escapeXml(fileName)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${maxWidthEmu}" cy="3318750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>${paragraph(caption, "Caption", { align: "center" })}`;
}

const titlePage = [
  paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ", "TitleSmall", { align: "center" }),
  paragraph("ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ БЮДЖЕТНОЕ", "TitleSmall", { align: "center" }),
  paragraph("ОБРАЗОВАТЕЛЬНОЕ УЧРЕЖДЕНИЕ ВЫСШЕГО ОБРАЗОВАНИЯ", "TitleSmall", { align: "center" }),
  paragraph("«ДОНСКОЙ ГОСУДАРСТВЕННЫЙ ТЕХНИЧЕСКИЙ УНИВЕРСИТЕТ»", "TitleSmall", { align: "center" }),
  paragraph("(ДГТУ)", "TitleSmall", { align: "center" }),
  paragraph("Институт опережающих технологий «Школа Икс»", "TitleSmall", { align: "center" }),
  paragraph(""),
  paragraph("Директор ИОТ «Школа Икс» ____________ А.Ф. Лысенко", "Normal", { align: "right" }),
  paragraph("«16» мая 2026 г.", "Normal", { align: "right" }),
  paragraph(""),
  paragraph("ОТЧЕТ", "Title", { align: "center" }),
  paragraph("по преддипломной практике", "Subtitle", { align: "center" }),
  paragraph("в ФГАНУ НИИ \"Спецвузавтоматика\"", "Normal", { align: "center" }),
  paragraph(""),
  paragraph("Обучающийся ____________ 16.05.2026 Бубенщиков Андрей Владимирович", "Normal"),
  paragraph("Обозначение отчета ___________________________    Группа ХИ41", "Normal"),
  paragraph("Направление 09.03.02 «Информационные системы и технологии»", "Normal"),
  paragraph("Профиль «Системная аналитика»", "Normal"),
  paragraph(""),
  paragraph("Руководитель практики:", "Normal"),
  paragraph("от предприятия _____________________ ________________ К. Ю. Гуфан", "Normal"),
  paragraph("от ИОТ «Школа Икс» ст. преподаватель ________________ В.А. Смирнов", "Normal"),
  paragraph("Оценка __________________ _______________ _________________________________________", "Normal"),
  paragraph(""),
  paragraph("г. Ростов-на-Дону", "Normal", { align: "center" }),
  paragraph("2026 г.", "Normal", { align: "center" }),
  pageBreak()
];

const assignment = [
  paragraph("ЗАДАНИЕ", "Title", { align: "center" }),
  paragraph("по преддипломной практике", "Subtitle", { align: "center" }),
  paragraph("в ФГАНУ НИИ \"Спецвузавтоматика\"", "Normal", { align: "center" }),
  paragraph("в период с «06» апреля 2026 г. по «16» мая 2026 г.", "Normal"),
  paragraph("Обучающийся Бубенщиков Андрей Владимирович     Группа ХИ41", "Normal"),
  paragraph("Срок представления отчета на кафедру «16» мая 2026 г.", "Normal"),
  paragraph("Содержание индивидуального задания", "Heading1"),
  table([
    ["№", "Содержание задания"],
    ["1", "Проанализировать предметную область цифровой обратной связи на танцевальных соревнованиях и определить ключевые проблемы участников, судей и организаторов."],
    ["2", "Сформировать функциональные и нефункциональные требования к MVP платформы обратной связи."],
    ["3", "Разработать архитектуру локально запускаемого веб-приложения на React + Node.js."],
    ["4", "Реализовать рабочие сценарии трех ролей: участника, судьи и администратора."],
    ["5", "Подготовить демонстрацию проекта, тестовые данные и отчет по итогам преддипломной практики."]
  ], [700, 8300]),
  paragraph("Руководитель практики от ИОТ «Школа Икс» __________________ В.А. Смирнов", "Normal"),
  paragraph("Задание принял к исполнению ____________ 06.04.2026 Бубенщиков А.В.", "Normal"),
  pageBreak()
];

const schedule = [
  paragraph("Рабочий график (план) проведения практики", "Title", { align: "center" }),
  table([
    ["№", "Мероприятие", "Срок выполнения"],
    ["1", "Анализ предметной области, материалов ВКР и формирование требований к MVP.", "06.04.2026-09.04.2026"],
    ["2", "Проектирование структуры данных, ролей пользователей и сценариев взаимодействия.", "10.04.2026-15.04.2026"],
    ["3", "Разработка React-интерфейса участника, судьи и администратора, реализация Node.js API.", "16.04.2026-04.05.2026"],
    ["4", "Тестирование пользовательских сценариев, подготовка скриншотов и отчета по практике.", "05.05.2026-16.05.2026"]
  ], [600, 6200, 2200]),
  paragraph("Руководитель практики от предприятия нач. Упр. развития инф. технологий ___________ К. Ю. Гуфан", "Normal"),
  paragraph("Руководитель практики от ИОТ «Школа Икс» ст. преподаватель ___________ В.А. Смирнов", "Normal"),
  pageBreak()
];

const diary = [
  paragraph("ДНЕВНИК ПРОХОЖДЕНИЯ ПРАКТИКИ", "Title", { align: "center" }),
  paragraph("В данном разделе кратко фиксируются выполненные работы по этапам практики.", "Normal"),
  table([
    ["Дата", "Место работы", "Выполняемые работы", "Оценка руководителя"],
    ["06.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Изучение материалов ВКР, анализ проблемы обратной связи после танцевальных соревнований.", ""],
    ["07.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Выделение целевых ролей платформы: участник, судья, организатор и администратор.", ""],
    ["10.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Формализация функциональных требований и границ MVP.", ""],
    ["13.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Проектирование структуры данных: пользователи, соревнования, выступления, заявки, критерии оценки.", ""],
    ["16.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Разработка Node.js-сервера и API для получения данных, создания заявок и изменения статусов.", ""],
    ["20.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Разработка React-интерфейса участника с просмотром выступления и созданием заявки.", ""],
    ["25.04.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Разработка кабинета судьи и формы структурированной обратной связи.", ""],
    ["05.05.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Разработка административного режима контроля пользователей, заявок и платежных статусов.", ""],
    ["14.05.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Проверка сценариев, подготовка скриншотов интерфейса и smoke-теста.", ""],
    ["16.05.2026", "ФГАНУ НИИ \"Спецвузавтоматика\"", "Составление отчета о проделанной работе.", ""]
  ], [1200, 2500, 4400, 900]),
  pageBreak()
];

const reference = [
  paragraph("ОТЗЫВ-ХАРАКТЕРИСТИКА", "Title", { align: "center" }),
  paragraph("Обучающийся Бубенщиков Андрей Владимирович четвертого курса группы ХИ41 Института опережающих технологий «Школа Икс» проходил преддипломную практику в ФГАНУ НИИ «Спецвузавтоматика».", "Normal"),
  paragraph("За время прохождения практики студент выполнил задания программы практики. В ходе работы он провел анализ предметной области танцевальных соревнований, сформировал требования к MVP платформы, разработал локально запускаемое веб-приложение на React + Node.js и подготовил отчетные материалы.", "Normal"),
  paragraph("Качество проделанной работы свидетельствует о владении современными инструментами разработки, навыками системного анализа и готовности к дальнейшему развитию темы выпускной квалификационной работы.", "Normal"),
  paragraph("Заслуживает оценки: отлично.", "Normal"),
  paragraph("Руководитель практики от предприятия __ К. Ю. Гуфан __ «16» мая 2026 г.", "Normal"),
  pageBreak()
];

const content = [
  paragraph("Содержание", "Title", { align: "center" }),
  paragraph("Введение ........................................................................................................ 7"),
  paragraph("1 Анализ предметной области и рынка ....................................................... 8"),
  paragraph("2 Границы проектирования и функциональный объем MVP .................... 11"),
  paragraph("3 Технические требования к системе ......................................................... 14"),
  paragraph("4 Выбор технологического стека ................................................................. 19"),
  paragraph("5 Программная реализация .......................................................................... 22"),
  paragraph("6 Тестирование и результаты ...................................................................... 29"),
  paragraph("Заключение .................................................................................................. 31"),
  pageBreak()
];

const body = [
  paragraph("Введение", "Heading1"),
  paragraph("Тема преддипломной практики связана с выпускной квалификационной работой и посвящена разработке MVP веб-платформы для получения структурированной обратной связи от судей по танцевальным выступлениям. Актуальность проекта обусловлена тем, что в традиционной модели соревнований участник получает итоговое место, но редко получает развернутый и связанный с видео комментарий эксперта."),
  paragraph("Основная проблема заключается в разрыве между оценкой судьи и дальнейшим развитием спортсмена. Комментарии передаются устно, в мессенджерах или в виде разрозненных заметок. Они не привязаны к выступлению, не имеют единой структуры и не позволяют отслеживать прогресс. Для организаторов это также означает упущенную возможность повысить ценность мероприятия без существенного увеличения операционной нагрузки."),
  paragraph("Целью практики является проектирование и программная реализация MVP платформы Dance Feedback Platform, обеспечивающей создание заявки на обратную связь, работу судьи с видеоматериалом и контроль процесса администратором."),
  paragraph("Для достижения цели были поставлены задачи:"),
  bullet("изучить проблемную область и определить ключевые роли пользователей;"),
  bullet("сформировать границы MVP и требования к системе;"),
  bullet("обосновать технологический стек React + Node.js для локального демонстрационного продукта;"),
  bullet("реализовать клиентскую и серверную части приложения;"),
  bullet("проверить основные сценарии и подготовить отчетную документацию."),

  paragraph("1 Анализ предметной области и рынка", "Heading1"),
  paragraph("Танцевальные соревнования представляют собой массовую и эмоционально насыщенную среду, где для участника важен не только итоговый результат, но и понимание причин полученной оценки. После тура спортсмен обычно получает место в протоколе или короткий комментарий, которого недостаточно для системной работы над ошибками."),
  paragraph("В рамках анализа материалов ВКР была выделена ключевая продуктовая гипотеза: если предоставить участнику удобный цифровой канал для заказа экспертного разбора выступления, а судье дать стандартизированный инструмент подготовки комментария, то обратная связь станет более полезной, повторяемой и монетизируемой."),
  paragraph("Рынок можно рассматривать через несколько уровней. Потенциально услуга востребована не только в танцах, но и в смежных дисциплинах: фитнесе, гимнастике, акробатике, сценических конкурсах. На первом этапе целесообразно сосредоточиться на независимых танцевальных мероприятиях, батлах, фестивалях и коммерческих турнирах, где организаторы быстрее внедряют новые цифровые сервисы."),
  paragraph("Анализ альтернатив показывает, что личные консультации, мессенджеры и универсальные видеосервисы не закрывают задачу полностью. Они не обеспечивают единого статуса заявки, не связывают комментарий с критериями оценки, не дают организатору прозрачного контроля и не формируют историю развития участника."),
  table([
    ["Способ решения", "Преимущество", "Ограничение"],
    ["Личная консультация", "Высокое качество индивидуального объяснения", "Нет масштабируемости, сложно контролировать оплату и сроки"],
    ["Мессенджер", "Привычный канал коммуникации", "Нет структуры, статусов, связи с видео и историей заявок"],
    ["Видеохостинг", "Удобное хранение и просмотр видео", "Нет предметной модели судейской обратной связи"],
    ["Специализированная платформа", "Связывает видео, заявку, критерии, оплату и результат", "Требует разработки и внедрения у организаторов"]
  ], [2300, 3300, 3400]),

  paragraph("2 Границы проектирования и функциональный объем MVP", "Heading1"),
  paragraph("Для преддипломной практики был выбран формат MVP, достаточный для демонстрации основного бизнес-процесса. В текущий объем включены сценарии участника, судьи и администратора. Реальная интеграция платежного провайдера, хранение крупных видеофайлов и промышленная авторизация вынесены за рамки первого этапа."),
  paragraph("Основной процесс начинается с просмотра участником карточки выступления. Участник выбирает судью, формулирует вопрос и создает заявку. Система переводит платежный статус в состояние удержания. Судья открывает заявку, знакомится с видео-ссылкой и заполняет структурированный комментарий по критериям. После отправки ответа заявка получает статус завершения, а оплата считается перечисленной судье."),
  table([
    ["Роль", "Функции в MVP", "Ценность"],
    ["Участник", "Просмотр выступления, выбор судьи, создание заявки, просмотр ответа", "Получает понятный разбор и рекомендации к развитию"],
    ["Судья", "Просмотр входящих заявок, работа с видео-ссылкой, заполнение комментариев", "Получает единый формат работы и возможность монетизации экспертизы"],
    ["Администратор", "Контроль пользователей, заявок и статусов", "Управляет процессом и снижает организационную неопределенность"]
  ], [1800, 4300, 2900]),
  paragraph("За границами текущего MVP остаются личные кабинеты с полноценной регистрацией, загрузка тяжелых видеофайлов, реальные платежи, уведомления, модерация спорных ситуаций и аналитика долгосрочного прогресса участника. Эти ограничения зафиксированы осознанно, чтобы сфокусировать практику на ключевом пользовательском сценарии."),
  imageFigure("participant-screen.png", "Рисунок 1 - Интерфейс участника для просмотра выступления и создания заявки"),

  paragraph("3 Технические требования к системе", "Heading1"),
  paragraph("Для фиксации критериев успешности MVP были сформулированы функциональные и нефункциональные требования. Они позволяют связать программную реализацию с бизнес-процессом, описанным в ВКР, и проверить, что демонстрационный продукт покрывает минимально необходимый сценарий."),
  paragraph("Таблица 1 - Функциональные требования (FR)", "Caption"),
  table([
    ["Номер", "Требование"],
    ["FR-1", "Система должна отображать участнику карточку выступления, результат, статус видео и срок хранения материала."],
    ["FR-2", "Участник должен иметь возможность выбрать судью и создать заявку на обратную связь."],
    ["FR-3", "При создании заявки система должна фиксировать статус обработки и платежный статус удержания средств."],
    ["FR-4", "Судья должен видеть входящие заявки, сведения об участнике, вопрос и ссылку на видеоматериал."],
    ["FR-5", "Судья должен иметь возможность заполнить комментарии по заранее заданным критериям оценки."],
    ["FR-6", "После отправки обратной связи заявка должна переходить в статус завершенной, а платежный статус - в оплаченный."],
    ["FR-7", "Администратор должен видеть пользователей и заявки, а также менять статусы обработки и оплаты."],
    ["FR-8", "Система должна сохранять данные между перезапусками приложения в локальном файловом хранилище."]
  ], [1200, 7800]),
  paragraph("Таблица 2 - Нефункциональные требования (NFR)", "Caption"),
  table([
    ["Номер", "Требование"],
    ["NFR-1", "Приложение должно запускаться локально одной командой без установки внешних npm-зависимостей."],
    ["NFR-2", "Интерфейс должен быть адаптивным и корректно отображаться на ноутбуке и планшете."],
    ["NFR-3", "Код должен быть разделен на серверную часть, клиентскую часть, стили и данные."],
    ["NFR-4", "Данные MVP должны быть понятны для проверки и редактирования вручную."],
    ["NFR-5", "Ограничения учебного прототипа должны быть явно описаны в отчете."],
    ["NFR-6", "Проверка основных сценариев должна выполняться автоматизированным smoke-тестом."]
  ], [1200, 7800]),

  paragraph("4 Выбор технологического стека", "Heading1"),
  paragraph("Для реализации MVP выбран стек React + Node.js. Выбор обусловлен необходимостью быстро создать локально запускаемое веб-приложение, демонстрирующее несколько ролей и обмен данными через API. Node.js позволяет реализовать HTTP-сервер и файловое хранилище без дополнительной инфраструктуры, а React подходит для компонентного построения интерфейса."),
  paragraph("В рабочей среде отсутствовал npm, поэтому React подключен локально через UMD-файлы в каталоге public/vendor. Такое решение сохраняет соответствие выбранному стеку, но избавляет проект от зависимости от пакетного менеджера и внешней сети при запуске. Серверная часть использует только встроенные модули Node.js: http, fs, path и url."),
  table([
    ["Компонент стека", "Назначение", "Причина выбора"],
    ["React", "Построение интерфейса ролей и форм", "Компонентный подход, быстрый отклик, простое разделение экранов"],
    ["Node.js", "Локальный HTTP-сервер и API", "Не требует отдельного backend-фреймворка для MVP"],
    ["JSON-хранилище", "Пользователи, выступления, заявки, критерии", "Прозрачность данных и простая демонстрация"],
    ["CSS", "Адаптивная визуальная система", "Контроль внешнего вида без зависимости от UI-библиотек"]
  ], [2200, 3300, 3500]),
  paragraph("С архитектурной точки зрения приложение построено как простой клиент-серверный продукт. Клиент запрашивает стартовый набор данных через endpoint /api/bootstrap, создает заявки через POST /api/feedback-requests и изменяет статусы через PATCH /api/feedback-requests/:id. Сервер валидирует базовые условия и сохраняет изменения в data/db.json."),

  paragraph("5 Программная реализация", "Heading1"),
  paragraph("Проект размещен в рабочей папке D:\\Документы\\New project. Основная прикладная логика разделена на четыре части: сервер, публичные файлы клиента, данные и генератор отчета. Такая организация упрощает проверку, демонстрацию и дальнейшее развитие MVP."),
  paragraph("Таблица 3 - Структура проекта", "Caption"),
  table([
    ["Путь", "Назначение"],
    ["server/server.js", "HTTP-сервер, статическая раздача, API, валидация и запись данных."],
    ["server/smoke-test.js", "Проверка API, HTML-оболочки, создания заявки и завершения обратной связи."],
    ["public/app.js", "React-компоненты участника, судьи и администратора."],
    ["public/styles.css", "Адаптивное оформление интерфейса."],
    ["data/db.json", "Тестовые данные пользователей, соревнования, выступления, критерии и заявки."],
    ["docs/generate-report.js", "Генерация DOCX-отчета по преддипломной практике."]
  ], [2500, 6500]),
  paragraph("На сервере реализованы три ключевых маршрута. Маршрут GET /api/bootstrap возвращает данные с производными связями: заявки дополняются участником, судьей, выступлением и соревнованием. Маршрут POST /api/feedback-requests создает новую заявку и устанавливает сроки обработки. Маршрут PATCH /api/feedback-requests/:id используется для завершения заявки судьей или изменения статусов администратором."),
  codeBlock("Рисунок 2 - Фрагмент серверной логики создания заявки", [
    "const newRequest = {",
    "  id: `r-${Date.now()}`,",
    "  participantId: payload.participantId, judgeId: payload.judgeId,",
    "  status: \"new\", paymentStatus: \"held\",",
    "  dueAt: dueAt.toISOString(), feedback: {}",
    "};"
  ]),
  paragraph("Клиентская часть построена на React-компонентах без сборщика. Компонент App хранит активную роль, данные и сервисные сообщения. Компоненты ParticipantView, JudgeView и AdminView отвечают за отдельные пользовательские сценарии. Общие элементы интерфейса вынесены в SectionHeading, Details, Metrics и FeedbackCard."),
  imageFigure("judge-screen.png", "Рисунок 3 - Кабинет судьи и форма структурированной обратной связи"),
  imageFigure("admin-screen.png", "Рисунок 4 - Панель администратора для контроля пользователей и заявок"),
  codeBlock("Рисунок 5 - Фрагмент React-логики отправки обратной связи", [
    "const updated = await api(`/api/feedback-requests/${requestId}`, {",
    "  method: \"PATCH\",",
    "  headers: { \"Content-Type\": \"application/json\" },",
    "  body: JSON.stringify({ action: \"complete\", feedback })",
    "});"
  ]),
  paragraph("Особенность реализации состоит в честной имитации внешних интеграций. Видео представлено ссылкой на материал, а платежная логика отражена статусами held, paid и refunded. Это позволяет показать бизнес-логику без подключения платежного провайдера и файлового хранилища, которые на учебном этапе только усложнили бы запуск."),

  paragraph("6 Тестирование и результаты", "Heading1"),
  paragraph("Проверка проекта выполнялась двумя способами: ручным прохождением интерфейсов и автоматизированным smoke-тестом. Ручная проверка подтвердила, что экраны участника, судьи и администратора открываются и отображают корректные данные. Автоматизированный тест поднимает сервер, проверяет API, создает тестовую заявку, завершает ее и восстанавливает исходные данные."),
  paragraph("Исходный код проекта опубликован в репозитории GitHub: https://github.com/andreibuben2010-source/dance-feedback-platform. Для проверки работоспособности проекта необходимо клонировать репозиторий, перейти в папку проекта и выполнить команду npm start или node server/server.js, после чего открыть адрес http://localhost:3000."),
  table([
    ["Сценарий", "Ожидаемый результат", "Статус"],
    ["Участник создает заявку", "Появляется новая заявка со статусом new и оплатой held", "Выполнено"],
    ["Судья отправляет ответ", "Заявка получает статус completed, оплата - paid", "Выполнено"],
    ["Администратор меняет статус", "Статус заявки обновляется и сохраняется", "Выполнено"],
    ["Smoke-тест", "API, HTML-оболочка и бизнес-сценарий проходят проверку", "Выполнено"]
  ], [2700, 5000, 1300]),
  paragraph("В результате преддипломной практики создан работающий MVP Dance Feedback Platform. Продукт демонстрирует основную ценность проектной гипотезы: обратная связь судьи перестает быть разрозненной устной коммуникацией и становится структурированной цифровой услугой, связанной с выступлением, заявкой, критериями оценки и статусом обработки."),
  paragraph("Дальнейшее развитие проекта предполагает подключение авторизации, реального видео-хранилища, платежного провайдера, уведомлений и аналитики прогресса участника. В рамках ВКР эти направления могут быть использованы как основа для расширения технической части и экономического обоснования продукта."),

  paragraph("Заключение", "Heading1"),
  paragraph("В ходе преддипломной практики были выполнены все поставленные задачи по проектированию и разработке MVP платформы для получения обратной связи по танцевальным выступлениям. Были изучены материалы предметной области, определены роли пользователей, сформированы требования, реализованы серверная и клиентская части приложения, подготовлены тестовые данные и отчетная документация."),
  paragraph("Разработанный MVP подтверждает реализуемость продуктовой гипотезы и демонстрирует базовый цифровой контур взаимодействия между участником, судьей и администратором. Полученный результат может быть использован как практическая часть выпускной квалификационной работы и как основа для дальнейшего развития платформы.")
];

const bodyParts = [
  ...titlePage,
  ...assignment,
  ...schedule,
  ...diary,
  ...reference,
  ...content,
  ...body
];

function buildDocumentXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyParts.join("\n")}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;
}

function buildStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/></w:rPr><w:pPr><w:spacing w:after="160" w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:pPr><w:jc w:val="center"/><w:spacing w:after="260"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="TitleSmall"><w:name w:val="TitleSmall"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:pPr><w:jc w:val="center"/><w:spacing w:after="80"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:sz w:val="28"/></w:rPr><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="30"/></w:rPr><w:pPr><w:spacing w:before="240" w:after="160"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="Caption"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:sz w:val="24"/></w:rPr><w:pPr><w:jc w:val="center"/><w:spacing w:after="120"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="TableHeader"><w:name w:val="TableHeader"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:pPr><w:spacing w:after="60" w:line="260" w:lineRule="auto"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="TableText"><w:name w:val="TableText"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr><w:pPr><w:spacing w:after="60" w:line="260" w:lineRule="auto"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="20"/></w:rPr><w:pPr><w:spacing w:after="40" w:line="240" w:lineRule="auto"/><w:ind w:left="360"/></w:pPr></w:style>
</w:styles>`;
}

function buildNumberingXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
}

function crc32(buffer) {
  const table = crc32.table || (crc32.table = new Uint32Array(256).map((_, n) => {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  }));
  let crc = 0xffffffff;
  for (const byte of buffer) crc = table[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function uint16(value) {
  const buffer = Buffer.alloc(2);
  buffer.writeUInt16LE(value);
  return buffer;
}

function uint32(value) {
  const buffer = Buffer.alloc(4);
  buffer.writeUInt32LE(value >>> 0);
  return buffer;
}

function zipStore(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const [name, content] of Object.entries(entries)) {
    const nameBuffer = Buffer.from(name, "utf8");
    const data = Buffer.isBuffer(content) ? content : Buffer.from(content, "utf8");
    const crc = crc32(data);
    const localHeader = Buffer.concat([uint32(0x04034b50), uint16(20), uint16(0x0800), uint16(0), uint16(0), uint16(0), uint32(crc), uint32(data.length), uint32(data.length), uint16(nameBuffer.length), uint16(0), nameBuffer]);
    localParts.push(localHeader, data);
    centralParts.push(Buffer.concat([uint32(0x02014b50), uint16(20), uint16(20), uint16(0x0800), uint16(0), uint16(0), uint16(0), uint32(crc), uint32(data.length), uint32(data.length), uint16(nameBuffer.length), uint16(0), uint16(0), uint16(0), uint16(0), uint32(0), uint32(offset), nameBuffer]));
    offset += localHeader.length + data.length;
  }

  const centralDirectory = Buffer.concat(centralParts);
  const end = Buffer.concat([uint32(0x06054b50), uint16(0), uint16(0), uint16(centralParts.length), uint16(centralParts.length), uint32(centralDirectory.length), uint32(offset), uint16(0)]);
  return Buffer.concat([...localParts, centralDirectory, end]);
}

const files = {
  "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`,
  "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`,
  "word/document.xml": buildDocumentXml(),
  "word/styles.xml": buildStylesXml(),
  "word/numbering.xml": buildNumberingXml(),
  "docProps/core.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Отчет по преддипломной практике</dc:title><dc:subject>Dance Feedback Platform MVP</dc:subject><dc:creator>Бубенщиков Андрей Владимирович</dc:creator><cp:lastModifiedBy>Codex</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-05-14T00:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-05-14T00:00:00Z</dcterms:modified></cp:coreProperties>`,
  "docProps/app.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Codex</Application></Properties>`
};

const rels = [
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
];

for (const image of images) {
  const buffer = await readFile(new URL(image.fileName, assetsDir));
  const { width, height } = pngSize(buffer);
  void width;
  void height;
  files[`word/${image.target}`] = buffer;
  rels.push(`<Relationship Id="${image.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${image.target}"/>`);
}

files["word/_rels/document.xml.rels"] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`;

await mkdir(docsDir, { recursive: true });
await rm(outputPath, { force: true });
await writeFile(outputPath, zipStore(files));

console.log(`Report generated: ${decodeURIComponent(outputPath.pathname)}`);
