import fs from "node:fs/promises";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const OUT = "/Users/stupichev/Patent_builder/Patent_Builder_solution_updated.pptx";
const RENDER_DIR = "/Users/stupichev/Patent_builder/.codex-pptx/rendered";
const W = 1280, H = 720;
const C = { bg: "#F6F8FC", ink: "#111827", muted: "#4B5563", violet: "#6D28D9", teal: "#0F766E", line: "#D7DCEA", white: "#FFFFFF" };

const deck = Presentation.create({ slideSize: { width: W, height: H } });

function shape(slide, geometry, position, fill, line = fill) {
  return slide.shapes.add({ geometry, position, fill, line: { style: "solid", fill: line, width: 1 } });
}
function text(slide, x, y, w, h, value, size = 20, color = C.ink, bold = false) {
  const t = slide.shapes.add({ geometry: "textbox", position: { left: x, top: y, width: w, height: h }, fill: "none", line: { fill: "none", width: 0 } });
  t.text = value;
  t.text.style = { fontFamily: "Arial", fontSize: `${size}pt`, color, bold };
  return t;
}
function base(title, subtitle = "") {
  const slide = deck.slides.add();
  slide.background.fill = C.bg;
  shape(slide, "rect", { left: 0, top: 0, width: 14, height: H }, C.violet);
  text(slide, 58, 35, 1140, 54, title, 28, C.ink, true);
  if (subtitle) text(slide, 60, 92, 1120, 42, subtitle, 15, C.muted);
  return slide;
}
function box(slide, x, y, w, h, title, body, accent = C.violet) {
  shape(slide, "roundRect", { left: x, top: y, width: w, height: h }, C.white, C.line);
  shape(slide, "rect", { left: x, top: y, width: 8, height: h }, accent);
  text(slide, x + 22, y + 18, w - 40, 38, title, 18, C.ink, true);
  text(slide, x + 22, y + 62, w - 40, h - 78, body, 14, C.muted);
}

// 1. Cover
{
  const s = deck.slides.add(); s.background.fill = "#0B1020";
  shape(s, "rect", { left: 0, top: 0, width: 16, height: H }, "#7C3AED");
  shape(s, "ellipse", { left: 930, top: -110, width: 460, height: 460 }, "#3B2A79");
  shape(s, "ellipse", { left: 1020, top: 390, width: 310, height: 310 }, "#0F766E");
  text(s, 82, 120, 760, 100, "Patent Builder", 46, C.white, true);
  text(s, 84, 265, 760, 155, "AI-инструмент для подготовки проекта патентной заявки на биологически активные соединения", 24, "#D9E2FF");
  text(s, 84, 565, 780, 55, "Решение, проверка и дальнейшее развитие", 17, "#8FE3D5");
}

// 2. Idea and approach
{
  const s = base("Идея проекта и подход к решению", "Проект заявки собирается из разнородных лабораторных материалов");
  box(s, 60, 165, 350, 410, "Входные материалы", "DOCX с записками биолога и химика\n\nXLSX или CSV с активностями\n\nSDF или SMILES со структурами\n\nPDF патента-аналога", C.violet);
  box(s, 465, 165, 350, 410, "Основная обработка", "Извлечение фактов без потери источника\n\nСопоставление соединений\n\nЕдиная нумерация 1…N\n\nВарианты химического охвата", C.teal);
  box(s, 870, 165, 350, 410, "Результат DOCX", "SUMMARY\n\nDETAILED DESCRIPTION\n\nEXAMPLES\n\nCLAIMS\n\nДополнительно: TECHNICAL FIELD и BACKGROUND", "#2563EB");
  text(s, 60, 620, 1160, 42, "LLM пишет текст, но факты и связи подтверждает детерминированный слой данных.", 16, "#7C2D12", true);
}

// 3
{
  const s = base("Архитектура Patent Builder", "Конвейер сохраняет происхождение каждого факта и отделяет генерацию текста от проверки");
  const labels = [[70,"Файлы",C.violet],[285,"Парсеры","#2563EB"],[500,"Единая модель",C.teal],[745,"LLM-генератор","#C2410C"],[990,"DOCX и отчёт","#166534"]];
  labels.forEach(([x,t,c]) => { shape(s,"roundRect",{left:x,top:255,width:180,height:125},C.white,c); text(s,x+18,295,145,40,t,17,C.ink,true); });
  for (let i=0;i<4;i++) shape(s,"chevron",{left:252+i*235,top:300,width:30,height:42},"#A78BFA");
  text(s,80,440,1080,95,"DOCX/PDF — абзацы и таблицы     XLSX/CSV — показатели     SDF/SMILES — структуры\nВсе элементы получают source_id, исходное обозначение и уровень уверенности.",16,C.muted);
  text(s,80,590,1080,48,"Проверки до экспорта: полнота, непротиворечивость и отсутствие выдуманных значений.",17,"#7C2D12",true);
}

// 4
{
  const s = base("Единая модель данных", "Внутренний JSON связывает структуру, синтез, аналитику и биологический результат");
  shape(s,"roundRect",{left:55,top:145,width:520,height:425},"#111827","#374151");
  text(s,78,170,470,360,"CompoundRecord\n\npatent_id: 1\nsource_ids: [INS-001, 1]\nstructure: SMILES / molblock\nsynthesis_steps: […]\ncharacterization: {LCMS, NMR}\nassays: [{name, value, unit}]\nprovenance: [{file, page, cell}]\nconfidence: 0…1",16,"#E5E7EB");
  box(s,650,155,540,150,"Один источник данных","Объект используется для текста, таблиц и формулы изобретения. Нумерация меняется в одном месте.",C.violet);
  box(s,650,335,540,150,"Контроль качества","Каждое число и процедура имеют ссылку на файл. Неуверенные сопоставления попадают в отчёт.",C.teal);
  text(s,650,535,540,70,"JSON можно валидировать, сравнивать между запусками и передавать другим системам.",16,C.muted,true);
}

// 5
{
  const s = base("Сопоставление соединений", "Система сначала использует точные признаки, затем подключает LLM для неоднозначного текста");
  const steps=["1. Явный номер или код проекта","2. Структурный идентификатор: SMILES / InChIKey","3. Название и аналитика: LC-MS, молекулярная масса","4. LLM-оценка контекста с объяснением"];
  steps.forEach((t,i)=>{const y=155+i*110;shape(s,"roundRect",{left:100,top:y,width:770,height:78},i<2?"#EEF2FF":"#F0FDFA",i<2?"#A78BFA":"#5EEAD4");text(s,125,y+22,720,35,t,16,C.ink,i===0);});
  shape(s,"roundRect",{left:930,top:205,width:250,height:250},"#FFF7ED","#FDBA74");
  text(s,965,250,185,45,"Порог уверенности",18,"#9A3412",true);
  text(s,965,322,185,125,"Высокий: принять\nСредний: отметить\nНизкий: не связывать",13,"#7C2D12");
  text(s,100,625,1050,35,"Результат: таблица соответствий и последовательная нумерация 1…N.",17,C.teal,true);
}

// 6
{
  const s=base("Химический охват и формула Маркуша","MVP предлагает варианты охвата, а окончательное решение принимает патентный специалист");
  box(s,65,165,350,355,"Консервативный","Общий каркас только для подтверждённой серии. Заместители выводятся из наблюдаемых примеров. Максимальная поддержка раскрытием.",C.teal);
  box(s,465,165,350,355,"Сбалансированный","Расширение по близким группам с явной маркировкой допущений. Для каждого R-положения показаны примеры.",C.violet);
  box(s,865,165,350,355,"Исследовательский","Более широкий перечень заместителей для обсуждения. Не включается автоматически без подтверждения.","#C2410C");
  text(s,70,575,1120,70,"RDKit ищет общий каркас и позиции варьирования. LLM формулирует определения только из структурированного результата.",17,"#7C2D12",true);
}

// 7
{
  const s=base("Сборка патентного документа","Каждый раздел генерируется отдельно и проходит проверку по единому набору фактов");
  const rows=[["TECHNICAL FIELD","Краткая область техники","#EDE9FE"],["BACKGROUND","Контекст из источников и аналога","#EEF2FF"],["SUMMARY","Семейство соединений и применение","#ECFDF5"],["DETAILED DESCRIPTION","Определения, варианты, категории активности","#F0FDFA"],["EXAMPLES","Синтез, характеризация, протоколы и таблицы","#FFF7ED"],["CLAIMS","Независимые и зависимые пункты","#FEF2F2"]];
  rows.forEach((r,i)=>{const y=150+i*76;shape(s,"roundRect",{left:90,top:y,width:1080,height:58},r[2],"#D1D5DB");text(s,115,y+15,260,30,r[0],15,C.ink,true);text(s,400,y+15,720,30,r[1],15,C.muted);});
  text(s,90,630,1070,35,"Экспорт: редактируемый DOCX и JSON-отчёт с предупреждениями и происхождением фактов.",16,C.teal,true);
}

// 8
{
  const s=base("CLI и бесплатный LLM API","Один скрипт принимает пути к файлам и создаёт DOCX в выбранной папке");
  shape(s,"roundRect",{left:60,top:160,width:720,height:220},"#111827","#374151");
  text(s,88,190,660,155,"python patent_builder.py \\\n  --input Записка_Биолога.docx \\\n  --input activities.xlsx \\\n  --input structures.sdf \\\n  --output output/patent_draft.docx",16,"#E5E7EB");
  box(s,830,145,360,165,"Основной провайдер","Groq API с OpenAI-совместимым endpoint. Бесплатный уровень имеет лимиты запросов и токенов.",C.violet);
  box(s,830,330,360,165,"Резервный провайдер","Gemini Developer API с бесплатным уровнем для доступных моделей. Переключение через CLI.",C.teal);
  text(s,70,535,1110,82,"Ключи передаются через GROQ_API_KEY или GEMINI_API_KEY. При отсутствии ключа работает режим --no-llm.",17,"#7C2D12",true);
  text(s,70,650,1110,26,"Источники: официальные Groq Rate Limits и Gemini Developer API Pricing, проверено 30.11.2026.",11,C.muted);
}

// 9
{
  const s=base("Контроль качества и границы MVP","Прототип выдаёт проверяемый черновик, а не юридически готовую заявку");
  box(s,65,160,360,360,"Автопроверки","Нумерация 1…N без пропусков\n\nЕдиницы и диапазоны активности\n\nУпоминания соединений во всех разделах\n\nЧисла подтверждены источниками\n\nПустые данные помечены",C.teal);
  box(s,460,160,360,360,"Отчёт для пользователя","Неоднозначные соответствия\n\nНеполные синтетические примеры\n\nСтруктуры без активности\n\nАктивности без структуры\n\nДопущения при построении Маркуша",C.violet);
  box(s,855,160,360,360,"Ручная проверка","Патентный специалист утверждает объём притязаний. Химик проверяет структуры и синтез. Биолог подтверждает протоколы и результаты.","#C2410C");
  text(s,65,585,1150,55,"Критерий готовности: каждое существенное утверждение прослеживается до источника.",17,"#7C2D12",true);
}

// 10
{
  const s=base("План реализации прототипа","Локальный CLI без сервера и базы данных");
  const items=[["1","Парсеры","DOCX, PDF, XLSX/CSV, SDF"],["2","Нормализация","CompoundRecord и нумерация"],["3","Генерация","Секции заявки через LLM"],["4","Валидация","Проверки фактов и ссылок"],["5","Экспорт","DOCX и JSON-отчёт"]];
  items.forEach((it,i)=>{const x=55+i*242;shape(s,"ellipse",{left:x+70,top:175,width:76,height:76},i%2?C.teal:C.violet);text(s,x+94,194,30,35,it[0],20,C.white,true);text(s,x+15,285,190,35,it[1],17,C.ink,true);text(s,x+5,330,215,90,it[2],14,C.muted);if(i<4)shape(s,"chevron",{left:x+205,top:198,width:28,height:34},"#C4B5FD");});
  text(s,70,505,1120,65,"Одна команда создаёт редактируемый черновик патента и список мест, которые требуют экспертного решения.",19,C.ink,true);
  text(s,70,610,1120,35,"Следующий этап: интерфейс загрузки, совместное редактирование и патентный поиск.",15,C.muted);
}

// 11. Developed solution
{
  const s=base("Решение: что удалось разработать","Работающий локальный прототип превращает набор файлов в редактируемый патентный черновик");
  box(s,65,155,350,380,"Вход и нормализация","Приём путей через CLI\n\nDOCX, PDF, XLSX/CSV, SDF\n\nЕдиная нумерация 15 соединений\n\nСохранение источника каждого факта",C.violet);
  box(s,465,155,350,380,"Химический слой","Импорт формулы Маркуша из build_docx\n\n15 изображений структур\n\nСвязь структуры с двумя биологическими endpoint\n\nЯвная маркировка пропусков",C.teal);
  box(s,865,155,350,380,"Выход","Англоязычный DOCX в стиле PCT\n\nНумерованные абзацы и claims\n\nТаблица provenance\n\nJSON-отчёт с предупреждениями","#2563EB");
  text(s,65,585,1150,55,"LLM опционален: без API работает воспроизводимый детерминированный режим, с Groq или Gemini — редактура разделов.",16,"#7C2D12",true);
}

// 12. Validation
{
  const s=base("Результаты проверки гипотезы","Гипотеза: автоматическая сборка сохранит больше исходных данных и даст проверяемый черновик");
  const metrics=[["5","основных входных файлов"],["15","структур соединений"],["15","строк activity + provenance"],["14","страниц итогового DOCX"]];
  metrics.forEach((m,i)=>{const x=60+i*300;shape(s,"roundRect",{left:x,top:155,width:260,height:145},C.white,i%2?C.teal:C.violet);text(s,x+25,178,210,55,m[0],32,i%2?C.teal:C.violet,true);text(s,x+25,242,210,38,m[1],14,C.muted);});
  box(s,65,340,535,235,"Что проверили","Сквозной запуск без сетевых запросов\n\nВизуальный просмотр всех 14 страниц\n\nАнглийский язык основного текста\n\nНаличие структур, активностей и источников",C.teal);
  box(s,650,340,535,235,"Что получилось","DOCX открывается и редактируется\n\nНет обрезанных таблиц и изображений\n\nСоединения 13–15 помечены Not reported\n\nПредупреждения вынесены в JSON-отчёт",C.violet);
  text(s,65,610,1120,40,"Вывод: гипотеза подтверждена для прототипа; юридическая и химическая экспертиза остаётся обязательной.",16,"#7C2D12",true);
}

// 13. Future plans
{
  const s=base("Дальнейшие планы","Как развивать и применять решение после прототипа");
  const items=[["1","Качество извлечения","Очистка OCR химических схем, разбор таблиц PDF, точные ссылки на страницы."],["2","Химическая валидация","RDKit-проверки валентности, MCS/Markush, контроль соответствия примеров claims."],["3","Экспертный workflow","Интерфейс загрузки, подтверждение сопоставлений, комментарии химика и поверенного."],["4","Патентный поиск","Поиск аналогов, novelty map и сравнение объёма притязаний."],["5","Масштабирование","Шаблоны для разных юрисдикций, версии документов, аудит изменений."]];
  items.forEach((it,i)=>{const y=145+i*92;shape(s,"roundRect",{left:65,top:y,width:1150,height:70},C.white,C.line);shape(s,"ellipse",{left:85,top:y+12,width:46,height:46},i%2?C.teal:C.violet);text(s,101,y+21,18,24,it[0],14,C.white,true);text(s,155,y+12,250,28,it[1],15,C.ink,true);text(s,410,y+12,770,42,it[2],13,C.muted);});
}

// 14. Team placeholder
{
  const s=base("Команда проекта и распределение ролей","Заполните имена и при необходимости измените зоны ответственности");
  const roles=[["Руководитель проекта","Имя Фамилия","Цели, приоритеты, демонстрация"],["ML / Backend","Имя Фамилия","Парсеры, LLM-интеграция, CLI"],["Химия / Cheminformatics","Имя Фамилия","Структуры, Markush, валидация"],["Биология / Patent","Имя Фамилия","Ассеи, claims, экспертная проверка"]];
  roles.forEach((r,i)=>{const x=i%2?650:65;const y=i<2?165:385;box(s,x,y,535,165,r[0],`${r[1]}\n\n${r[2]}`,i%2?C.teal:C.violet);});
  text(s,65,610,1120,35,"Контакты / организация / вклад участников: ________________________________________________",15,C.muted);
}

await fs.mkdir(RENDER_DIR, { recursive: true });
for (const [i, slide] of deck.slides.items.entries()) {
  const png = await deck.export({ slide, format: "png", scale: 1 });
  await fs.writeFile(`${RENDER_DIR}/slide-${String(i + 1).padStart(2,"0")}.png`, new Uint8Array(await png.arrayBuffer()));
}
const pptx = await PresentationFile.exportPptx(deck);
await pptx.save(OUT);
console.log(JSON.stringify({ output: OUT, slides: deck.slides.items.length, renders: RENDER_DIR }));
