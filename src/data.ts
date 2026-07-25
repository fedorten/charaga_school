export const site = {
  name: 'Шарага',
  slogan: 'После нашей шараги поступают в лучшие вузы страны',
  description: 'Онлайн-занятия по математике и информатике для 7–9 классов: улучшаем школьную успеваемость и готовим к ОГЭ на высокий балл.',
  phone: '+7 999 000-00-00',
  email: 'hello@sharaga.school',
  telegram: 'https://t.me/sharaga_school',
  url: 'https://sharaga.school'
};

export const nav = [
  { href: '/podderzhka-7-8-klass/', label: '7–8 класс' },
  { href: '/napravleniya/informatika-oge/', label: 'Информатика' },
  { href: '/napravleniya/matematika-oge/', label: 'Математика' },
  { href: '/metodika/', label: 'Как учим' },
  { href: '/prepodavatel/', label: 'Преподаватель' },
  { href: '/blog/', label: 'Блог' }
];

// Заполняются только подтверждёнными данными. Пустые секции не попадают на сайт.
export const schoolResults: { value: string; label: string; note: string }[] = [];
export const reviews: { text: string; name: string; meta: string }[] = [];
export const video = { url: '', poster: '/assets/photos/hero-school.jpg' };

export const courses = [
  {
    title: '7–8 класс', href: '/podderzhka-7-8-klass/', accent: '#526400', background: '#dfff34',
    summary: 'Помогаем разобраться со школьной программой, закрыть пробелы и увереннее чувствовать себя на уроках и контрольных.',
    points: ['Алгебра и геометрия', 'Школьная информатика', 'Домашние задания и контрольные']
  },
  {
    title: 'Инфор­матика ОГЭ', href: '/napravleniya/informatika-oge/', accent: '#2446c8', background: '#d8e0ff',
    summary: 'От логики и файлов до Python. Учимся видеть алгоритм, писать аккуратное решение и уверенно проходить экзамен.',
    points: ['Все типы заданий ОГЭ', 'Python и обработка данных', 'Скорость, проверка и пробники']
  },
  {
    title: 'Матема­тика ОГЭ', href: '/napravleniya/matematika-oge/', accent: '#b72e19', background: '#f7a78f',
    summary: 'Восстанавливаем базу, собираем алгебру и геометрию в систему, учимся не угадывать, а понимать ход решения.',
    points: ['Алгебра и практические задачи', 'Геометрия без страха', 'Экзаменационная стратегия']
  }
];

export const methodCards = [
  ['Дебаты', 'Защищаем решения и учимся точно объяснять ход мысли.'],
  ['Практика', 'На каждом занятии ученик решает сам, а не смотрит, как это делает преподаватель.'],
  ['Соревнования', 'Короткие челленджи добавляют темп и азарт там, где нужна тренировка.'],
  ['Пробники', 'Проверяем знания в формате экзамена и превращаем ошибки в следующий план.']
];
