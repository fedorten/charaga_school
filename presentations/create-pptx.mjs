import pptxgen from 'pptxgenjs';
import { imageSize } from 'image-size';

const OUT = new URL('./', import.meta.url).pathname;
const asset = (name) => new URL(`./assets/${name}.jpg`, import.meta.url).pathname;

const theme = {
  paper: 'F2F0EB',
  white: 'FFFEFA',
  ink: '11110F',
  muted: '5D5B55',
  line: 'A6A49E',
  red: 'F04B2F',
  blue: '2446C8',
  acid: 'DFFF34',
  dark: '11110F',
  creamText: 'C4C1B9'
};
const SHAPE = new pptxgen().ShapeType;
const DISPLAY_FONT = 'Arial Narrow';
const BODY_FONT = 'Arial';

function addCoverImage(slide, path, x, y, w, h, altText = '') {
  const size = imageSize(path);
  slide.addImage({
    path,
    x, y, w, h,
    sizing: { type: 'cover', w: size.width, h: size.height },
    altText
  });
}

function makeDeck({ title, subject, darkFirst = false, slides }) {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'Шарага';
  pptx.company = 'Шарага';
  pptx.subject = subject;
  pptx.title = title;
  pptx.lang = 'ru-RU';
  pptx.theme = {
    headFontFace: DISPLAY_FONT,
    bodyFontFace: BODY_FONT,
    lang: 'ru-RU'
  };
  pptx.defineLayout({ name: 'LAYOUT_WIDE', width: 13.333, height: 7.5 });

  slides.forEach((data, index) => {
    const slide = pptx.addSlide();
    const dark = data.dark ?? (index === 0 && darkFirst);
    const accent = data.accent ?? false;
    slide.background = { color: dark ? theme.dark : accent ? theme.acid : theme.paper };
    addGrid(slide, dark);
    addFooter(slide, index, dark, data.footer);

    if (data.type === 'hero') addHero(slide, data, dark);
    if (data.type === 'cards') addCards(slide, data, dark);
    if (data.type === 'bullets') addBullets(slide, data, dark);
    if (data.type === 'steps') addSteps(slide, data, dark);
    if (data.type === 'code') addCode(slide, data, dark);
    if (data.type === 'teacher') addTeacher(slide, data, dark);
    if (data.type === 'close') addClose(slide, data, dark);
  });

  return pptx;
}

function addGrid(slide, dark) {
  const color = dark ? '4A4945' : theme.ink;
  slide.addShape(SHAPE.line, { x: 0, y: 0.34, w: 13.333, h: 0, line: { color, transparency: dark ? 15 : 0, width: 0.75 } });
  slide.addShape(SHAPE.line, { x: 0, y: 6.92, w: 13.333, h: 0, line: { color, transparency: dark ? 15 : 0, width: 0.75 } });
  slide.addShape(SHAPE.ellipse, { x: 0.62, y: 0.135, w: 0.13, h: 0.13, fill: { color: theme.red }, line: { color: theme.red, transparency: 100 } });
}

function addFooter(slide, index, dark) {
  const color = dark ? theme.creamText : theme.muted;
  slide.addText(index === 0 ? 'Шарага' : String(index).padStart(2, '0'), {
    x: 0.65, y: 7.06, w: 2, h: 0.2, fontFace: BODY_FONT, fontSize: 8.5, bold: true, color
  });
  slide.addText('после нашей шараги поступают в лучшие вузы страны', {
    x: 5.55, y: 7.06, w: 7.1, h: 0.2, fontFace: BODY_FONT, fontSize: 8.5, bold: true, color, align: 'right'
  });
}

function addKicker(slide, text, dark = false) {
  slide.addText(text.toUpperCase(), {
    x: 0.65, y: 0.52, w: 6.4, h: 0.25, fontFace: BODY_FONT, fontSize: 9, bold: true,
    charSpace: 1.1, color: dark ? theme.red : theme.blue
  });
}

function addTitle(slide, title, dark, y = 0.9, size = 35, w = 8.8) {
  slide.addText(title.toUpperCase(), {
    x: 0.65, y, w, h: 1.8, fontFace: DISPLAY_FONT, fontSize: size, bold: true,
    charSpace: -0.35,
    breakLine: false, fit: 'shrink', margin: 0, color: dark ? theme.white : theme.ink
  });
}

function addParagraph(slide, text, dark, x = 0.65, y = 2.75, w = 7.6, h = 1.0) {
  slide.addText(text, {
    x, y, w, h, fontFace: BODY_FONT, fontSize: 15, color: dark ? theme.creamText : theme.ink,
    breakLine: false, fit: 'shrink', valign: 'mid', margin: 0.02
  });
}

function addHero(slide, data, dark) {
  if (data.photo) {
    addCoverImage(slide, data.photo, 8.15, 0.55, 4.55, 5.95, data.title);
    slide.addShape(SHAPE.rect, { x: 8.15, y: 0.55, w: 4.55, h: 5.95, fill: { color: '000000', transparency: 100 }, line: { color: dark ? theme.creamText : theme.ink, width: 1.1 } });
  }
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 1.0, 38, data.photo ? 7.1 : 8.3);
  addParagraph(slide, data.text, dark, 0.65, 3.45, data.photo ? 6.75 : 7.4, 1.05);
  const badges = data.badges || [];
  badges.forEach((badge, i) => {
    slide.addShape(SHAPE.rect, {
      x: data.photo ? 0.65 + i * 2.2 : 9.0, y: data.photo ? 5.35 : 1.5 + i * 0.85, w: data.photo ? 1.9 : 2.8, h: 0.58,
      fill: { color: i === 0 ? theme.white : i === 1 ? theme.acid : theme.red },
      line: { color: theme.ink, width: 1.2 },
      rotate: i === 1 ? 2 : i === 2 ? -2 : 0,
      shadow: { type: 'outer', color: theme.ink, opacity: 0.22, blur: 0, angle: 45, distance: 2 }
    });
    slide.addText(badge, {
      x: data.photo ? 0.78 + i * 2.2 : 9.18, y: data.photo ? 5.51 : 1.65 + i * 0.85, w: data.photo ? 1.62 : 2.45, h: 0.26, fontFace: BODY_FONT,
      fontSize: data.photo ? 12.5 : 17, bold: true, color: i === 2 ? theme.white : theme.ink, align: 'center', margin: 0, fit: 'shrink'
    });
  });
}

function addCards(slide, data, dark) {
  if (data.photo) {
    addCoverImage(slide, data.photo, 8.55, 1.05, 3.85, 4.8, data.title);
    slide.addShape(SHAPE.rect, { x: 8.55, y: 1.05, w: 3.85, h: 4.8, fill: { color: '000000', transparency: 100 }, line: { color: dark ? theme.creamText : theme.ink, width: 1 } });
  }
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 30, data.photo ? 7.35 : 10.6);
  if (data.text) addParagraph(slide, data.text, dark, 0.65, 2.3, data.photo ? 6.8 : 8.7, 0.55);
  const cols = data.cards.length === 4 ? 4 : data.cards.length === 2 ? 2 : 3;
  const cardW = data.photo ? 2.35 : cols === 4 ? 2.85 : cols === 2 ? 5.75 : 3.75;
  const startY = data.text ? 3.0 : 2.7;
  data.cards.forEach((card, i) => {
    const effectiveCols = data.photo ? Math.min(cols, 3) : cols;
    const x = 0.65 + (i % effectiveCols) * (cardW + 0.22);
    const y = startY + Math.floor(i / effectiveCols) * 1.6;
    addCard(slide, x, y, cardW, 1.3, card[0], card[1]);
  });
  if (data.script) addScript(slide, data.script);
}

function addCard(slide, x, y, w, h, title, text) {
  slide.addShape(SHAPE.rect, {
    x, y, w, h, fill: { color: theme.white }, line: { color: theme.line, width: 0.8 }
  });
  slide.addText(title.toUpperCase(), {
    x: x + 0.17, y: y + 0.16, w: w - 0.34, h: 0.32, fontFace: DISPLAY_FONT,
    fontSize: 18, bold: true, color: theme.ink, margin: 0, fit: 'shrink'
  });
  slide.addText(text, {
    x: x + 0.17, y: y + 0.58, w: w - 0.34, h: h - 0.72, fontFace: BODY_FONT,
    fontSize: 11.5, color: theme.ink, margin: 0.02, fit: 'shrink', breakLine: false
  });
}

function addBullets(slide, data, dark) {
  if (data.photo) {
    addCoverImage(slide, data.photo, 8.25, 1.2, 4.15, 4.85, data.title);
    slide.addShape(SHAPE.rect, { x: 8.25, y: 1.2, w: 4.15, h: 4.85, fill: { color: '000000', transparency: 100 }, line: { color: dark ? theme.creamText : theme.ink, width: 1 } });
  }
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 31, data.photo ? 7.2 : 10.5);
  const bulletText = data.items.map((item) => ({ text: item, options: { bullet: { type: 'ul' }, hanging: 3 } }));
  slide.addText(bulletText, {
    x: 0.85, y: 2.5, w: data.photo ? 6.65 : 9.8, h: 2.6, fontFace: BODY_FONT, fontSize: 17,
    color: dark ? theme.creamText : theme.muted, breakLine: false, fit: 'shrink',
    paraSpaceAfterPt: 8
  });
  if (data.formula) {
    slide.addShape(SHAPE.rect, {
      x: 0.65, y: 5.45, w: 4.3, h: 0.55, fill: { color: theme.acid }, line: { color: theme.ink, width: 1.2 }
    });
    slide.addText(data.formula, {
      x: 0.85, y: 5.58, w: 3.9, h: 0.2, fontFace: DISPLAY_FONT, fontSize: 18, bold: true,
      color: theme.ink, margin: 0
    });
  }
}

function addSteps(slide, data, dark) {
  if (data.photo) {
    addCoverImage(slide, data.photo, 8.55, 1.05, 3.85, 4.8, data.title);
    slide.addShape(SHAPE.rect, { x: 8.55, y: 1.05, w: 3.85, h: 4.8, fill: { color: '000000', transparency: 100 }, line: { color: theme.ink, width: 1 } });
  }
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 31, data.photo ? 7.2 : 10);
  addParagraph(slide, data.text, dark, 0.65, 2.25, data.photo ? 6.8 : 8.5, 0.55);
  data.steps.forEach((step, i) => {
    const x = 0.65 + i * (data.photo ? 1.9 : 3.05);
    const w = data.photo ? 1.55 : 2.55;
    slide.addShape(SHAPE.rect, { x, y: 3.25, w, h: 1.5, fill: { color: theme.white }, line: { color: theme.ink, width: 1.2 } });
    slide.addText(String(i + 1), { x, y: 3.45, w, h: 0.48, fontFace: DISPLAY_FONT, fontSize: 32, bold: true, align: 'center', color: theme.red, margin: 0 });
    slide.addText(step.toUpperCase(), { x: x + 0.12, y: 4.1, w: w - 0.24, h: 0.3, fontFace: BODY_FONT, fontSize: 10.5, bold: true, align: 'center', color: theme.ink, margin: 0, fit: 'shrink' });
  });
  if (data.script) addScript(slide, data.script);
}

function addCode(slide, data, dark) {
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 31, 9.8);
  addParagraph(slide, data.text, dark, 0.65, 2.25, 8.8, 0.55);
  slide.addShape(SHAPE.rect, {
    x: 0.65, y: 3.05, w: 7.2, h: 2.05, fill: { color: '151411' }, line: { color: '444038', width: 0.8 }
  });
  slide.addText(data.code, {
    x: 0.9, y: 3.25, w: 6.7, h: 1.65, fontFace: 'Consolas', fontSize: 15,
    color: 'E7F5DB', margin: 0, breakLine: false, fit: 'shrink'
  });
  if (data.script) addScript(slide, data.script);
}

function addTeacher(slide, data, dark) {
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 33, 8.6);
  addParagraph(slide, data.text, dark, 0.65, 2.55, 7.8, 1.0);
  data.cards.forEach((card, i) => addCard(slide, 0.65 + i * 3.95, 4.1, 3.55, 1.25, card[0], card[1]));
}

function addClose(slide, data, dark) {
  addKicker(slide, data.kicker, dark);
  addTitle(slide, data.title, dark, 0.95, 33, 10);
  const bulletText = data.items.map((item) => ({ text: item, options: { bullet: { type: 'ul' }, hanging: 3 } }));
  slide.addText(bulletText, {
    x: 0.85, y: 2.5, w: 9.9, h: 2.35, fontFace: BODY_FONT, fontSize: 17,
    color: theme.ink, paraSpaceAfterPt: 8, fit: 'shrink'
  });
  slide.addShape(SHAPE.rect, {
    x: 0.65, y: 5.35, w: 3.45, h: 0.6, fill: { color: theme.blue }, line: { color: theme.ink, width: 1.2 }
  });
  slide.addText('Записаться на диагностику', {
    x: 0.82, y: 5.52, w: 3.1, h: 0.2, fontFace: BODY_FONT, fontSize: 14,
    bold: true, color: theme.white, align: 'center', margin: 0
  });
}

function addScript(slide, text) {
  return;
  slide.addShape(SHAPE.rect, {
    x: 0.65, y: 5.65, w: 10.8, h: 0.65, fill: { color: theme.white, transparency: 0 }, line: { color: theme.red, width: 1.2 }
  });
  slide.addText(text, {
    x: 0.9, y: 5.8, w: 10.25, h: 0.28, fontFace: BODY_FONT, fontSize: 10.5,
    bold: true, color: theme.ink, margin: 0, fit: 'shrink'
  });
}

const mathSlides = [
  {
    type: 'hero',
    kicker: 'вводный урок',
    title: 'Математика ОГЭ без тумана и паники',
    text: 'Сегодня покажем, как в Шараге готовятся на высокий балл: живо, понятно, с системой и без превращения уроков в скучную повинность.',
    badges: ['Диагностика', 'Живые задачи', 'План до ОГЭ'],
    photo: asset('math')
  },
  {
    type: 'cards',
    dark: true,
    kicker: 'знакомство',
    title: 'Кто мы',
    cards: [
      ['Свежая школа', 'Быстро внедряем современные форматы, а не ждем, пока они станут привычными.'],
      ['Живое обучение', 'Дебаты, соревнования, игровые механики и групповая работа.'],
      ['Высокий балл', 'Форма веселая, но контроль строгий: пробники, домашки и разбор ошибок.']
    ],
    photo: asset('class'),
    script: 'Сказать: “Мы не хотим быть школой, где ученик молча смотрит в экран. Нам важно, чтобы он думал, спорил, объяснял и видел свой рост”.',
    footer: 'позиционирование школы'
  },
  {
    type: 'bullets',
    kicker: 'главная боль',
    title: 'Почему математика часто не идет',
    items: [
      'Ученик решает случайные номера, но не видит карту экзамена.',
      'Ошибки называют “невнимательностью”, хотя причина обычно конкретная.',
      'Формулы учатся отдельно от задач, поэтому быстро забываются.',
      'Пробники пугают, но не превращаются в план действий.'
    ],
    photo: asset('board'),
    formula: 'ошибка -> причина -> тренировка -> пробник',
    footer: 'снимаем тревогу и показываем систему'
  },
  {
    type: 'steps',
    kicker: 'мини-урок',
    title: 'Как мы разбираем задачу',
    text: 'Не “вот формула, запомни”, а короткий маршрут мышления.',
    steps: ['понять условие', 'выбрать инструмент', 'решить аккуратно', 'проверить ответ'],
    photo: asset('mathboard'),
    script: 'Интерактив: дать ученику простую практическую задачу и попросить не решать сразу, а назвать, что известно и что ищем.',
    footer: 'показываем качество преподавания'
  },
  {
    type: 'cards',
    accent: true,
    kicker: 'программа',
    title: 'Что входит в подготовку по математике',
    cards: [
      ['Алгебра', 'Вычисления, уравнения, неравенства, графики, функции.'],
      ['Геометрия', 'Рисунок, признаки, свойства фигур, доказательность.'],
      ['Практика ОГЭ', 'Текстовые задачи, вероятность, пробники и стратегия времени.']
    ],
    footer: 'структура курса'
  },
  {
    type: 'cards',
    kicker: 'формат',
    title: 'Как проходит обычный цикл',
    cards: [
      ['Живой урок', 'Объяснение, вопросы, мини-дебаты и сравнение решений.'],
      ['Практика', 'Задачи по уровню, короткие соревнования, работа в парах.'],
      ['Домашнее задание', 'Закрепление темы и понятная обратная связь.'],
      ['Пробник', 'Проверяем не только балл, но и причину потерь.']
    ],
    photo: asset('group'),
    footer: 'продаем процесс, а не абстрактное обещание'
  },
  {
    type: 'bullets',
    dark: true,
    kicker: 'почему Шарага',
    title: 'У нас не “посмотрите запись и решите сами”',
    items: [
      'Ученик включен в урок: отвечает, спорит, объясняет.',
      'Преподаватель видит ход мысли, а не только итоговый ответ.',
      'Группа дает здоровую конкуренцию и ощущение движения.',
      'Технологии помогают учиться быстрее, но не заменяют преподавателя.'
    ],
    footer: 'отстройка от типичных онлайн-курсов'
  },
  {
    type: 'teacher',
    kicker: 'преподаватель',
    title: 'Занятия ведет Ковригин Фёдор Андреевич',
    text: 'Профессиональный программист, преподаватель и основатель школы. Подход: мыслить системно, проверять себя и уметь объяснить решение другому человеку.',
    cards: [
      ['IT', 'инженерная логика'],
      ['ОГЭ', 'экзаменационная стратегия'],
      ['Live', 'живое взаимодействие']
    ],
    footer: 'доверие к преподавателю'
  },
  {
    type: 'close',
    accent: true,
    kicker: 'следующий шаг',
    title: 'Что предлагаем после вводного',
    items: [
      'Короткая диагностика уровня.',
      'Понятный список сильных и слабых тем.',
      'Рекомендация по группе и темпу подготовки.',
      'План, как двигаться к высокому баллу на ОГЭ.'
    ],
    footer: 'закрывающий слайд'
  }
];

const informaticsSlides = [
  {
    type: 'hero',
    dark: true,
    kicker: 'вводный урок',
    title: 'Информатика ОГЭ: код, логика и высокий балл',
    text: 'Покажем, как готовиться без хаоса: понимать задания, писать аккуратный Python, проверять решения и держать темп на экзамене.',
    badges: ['Python', 'Алгоритмы', 'Пробники'],
    photo: asset('group')
  },
  {
    type: 'cards',
    kicker: 'кто мы',
    title: 'Шарага — школа для тех, кому нужен не сонный курс, а движение',
    cards: [
      ['Технократично', 'Используем современные инструменты, симуляторы и интерактив.'],
      ['Интересно', 'Дебаты, игровые форматы, мини-хакатоны и командные задачи.'],
      ['Серьезно', 'Готовим к ОГЭ на высокий балл, а не просто “проходим темы”.']
    ],
    photo: asset('class'),
    script: 'Сказать: “Информатика особенно хорошо показывает наш подход: здесь нельзя выучить картинку решения, нужно научиться думать алгоритмами”.',
    footer: 'позиционирование школы'
  },
  {
    type: 'code',
    dark: true,
    kicker: 'мини-урок',
    title: 'Как выглядит мышление программиста',
    text: 'Мы учим не бояться кода: задача разбивается на маленькие проверяемые шаги.',
    code: 'numbers = [4, 9, 12, 15]\nanswer = 0\n\nfor n in numbers:\n    if n % 3 == 0:\n        answer += n\n\nprint(answer)',
    script: 'Интерактив: спросить ученика, какие числа попадут в сумму и почему. Это сразу показывает логику условия, цикла и проверки.',
    footer: 'демонстрация понятного объяснения'
  },
  {
    type: 'bullets',
    kicker: 'боль ученика',
    title: 'Почему информатика кажется сложной',
    items: [
      'Задания выглядят разными, хотя внутри повторяются одни и те же идеи.',
      'Python пугает синтаксисом, если нет привычки запускать и проверять код.',
      'Ученик учит разборы, но не умеет действовать при новой формулировке.',
      'На пробнике теряется время из-за неуверенности.'
    ],
    photo: asset('hero'),
    footer: 'показываем, что понимаем запрос'
  },
  {
    type: 'cards',
    accent: true,
    kicker: 'программа',
    title: 'Что входит в подготовку по информатике',
    cards: [
      ['Алгоритмы', 'Исполнители, логика действий, трассировка и закономерности.'],
      ['Python', 'Циклы, условия, списки, файлы, обработка данных.'],
      ['ОГЭ-стратегия', 'Все типы заданий, пробники, скорость и работа с ошибками.']
    ],
    footer: 'структура курса'
  },
  {
    type: 'steps',
    kicker: 'как учимся',
    title: 'Формат, в котором ученик не исчезает за экраном',
    text: 'Объяснение сразу превращается в действие: ученик пишет, проверяет, спорит о решении и видит, как думают другие.',
    steps: ['живые занятия', 'работа в группе', 'практика на уроке', 'контроль балла'],
    photo: asset('group'),
    footer: 'продаем вовлеченность'
  },
  {
    type: 'bullets',
    dark: true,
    kicker: 'преимущество',
    title: 'Почему свежая школа может быть сильнее классического подхода',
    items: [
      'Быстрее внедряем новые инструменты и форматы.',
      'Не держимся за “так всегда преподавали”.',
      'Соединяем экзаменационную подготовку и настоящее инженерное мышление.',
      'Создаем среду, где умным быть интересно, а не неловко.'
    ],
    footer: 'отстройка и образ бренда'
  },
  {
    type: 'teacher',
    kicker: 'преподаватель',
    title: 'Ковригин Фёдор Андреевич',
    text: 'Профессиональный программист, преподаватель и основатель Шараги. На занятиях показывает, как думать системно: разложить задачу, проверить гипотезу, отладить решение и не потерять баллы.',
    cards: [
      ['Практика', 'Код не остается теорией: его запускают, ломают и чинят.'],
      ['Ясность', 'Сложная задача превращается в последовательность понятных шагов.'],
      ['Результат', 'Каждая тема привязана к типам заданий ОГЭ и баллам.']
    ],
    footer: 'доверие к преподавателю'
  },
  {
    type: 'close',
    accent: true,
    kicker: 'следующий шаг',
    title: 'После вводного — диагностика и маршрут',
    items: [
      'Определим текущий уровень по информатике.',
      'Поймем, где теряются баллы: логика, код, таблицы или темп.',
      'Подберем группу и план подготовки.',
      'Покажем, как двигаться к высокому баллу на ОГЭ.'
    ],
    footer: 'закрывающий слайд'
  }
];

await makeDeck({
  title: 'Шарага — вводный урок по математике ОГЭ',
  subject: 'Математика ОГЭ',
  slides: mathSlides
}).writeFile({ fileName: `${OUT}math-intro.pptx` });

await makeDeck({
  title: 'Шарага — вводный урок по информатике ОГЭ',
  subject: 'Информатика ОГЭ',
  slides: informaticsSlides
}).writeFile({ fileName: `${OUT}informatics-intro.pptx` });
