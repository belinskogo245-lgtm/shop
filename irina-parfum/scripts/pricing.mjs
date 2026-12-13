// Цены Ирины считаются от актуальной цены и курса GSM плюс фиксированная наценка по категории.
export const ceil10 = value => Math.ceil((Number(value) - 1e-8) / 10) * 10;
const norm = value => String(value ?? '').toLocaleLowerCase('ru').replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
export function parseMl(value) {
  const match = String(value ?? '').replace(',', '.').match(/(\d+(?:\.\d+)?)\s*(?:ml|мл)/i);
  return match ? Number(match[1]) : 0;
}

// Категории из GSM и их фиксированные наценки Ирины.
const categoryMarkup = new Map([
  ['главная', 1000],
  ['автомобильные ароматизаторы', 100],
  ['narcotique rose 100 мл — акция', 400],
  ['narcotique rose 50 мл −50%', 250],
  ['narcotique rose 25 мл', 200],
  ['ад', 1000],
  ['оригинальный парфюм ад', 1000],
  ['оригинальный парфюм ad', 1000],
  ['евро', 1000],
  ['тестеры люкс коллекция', 400],
  ['акция тестеры −50%', 400],
  ['селектив / наборы', 1000],
  ['арабская парфюмерия', 1000],
  ['селектив и ниша', 1000],
  ['тестеры 35 мл', 300],
  ['тестеры 25 мл', 200],
  ['тестер 100 мл турция', 400],
  ['тестеры 22 мл', 200],
  ['селектив премиум', 1000],
  ['тестеры 58 мл', 300],
  ['акция 62 мл', 300],
  ['диффузоры', 200],
  ['тестеры 40 мл', 300],
  ['арабские духи 30 мл', 300],
  ['тестеры 15,5 / 12 / 10 мл', 150],
  ['дезодоранты', 200],
  ["лосьоны victoria's secret", 200],
]);

export function surcharge({ category = '', volume = 0, name = '' }) {
  const cat = norm(category);
  // Пустая или основная категория использует указанную наценку «Главная» +1000 ₽.
  if (!cat || cat === 'главная') return 1000;
  // Обе подписи встречались/используются для одной категории тестеров люкс-коллекции.
  if (categoryMarkup.has(cat)) return categoryMarkup.get(cat);
  const compact = cat.replace(/[‐‑‒–—]/g, '-');
  for (const [key, value] of categoryMarkup) {
    if (key.replace(/[‐‑‒–—]/g, '-') === compact) return value;
  }
  // Поддерживаем новые варианты написания категорий по их основному названию.
  if (/narcotique rose/.test(cat)) {
    const ml = Number(volume) || parseMl(volume) || parseMl(name);
    if (ml === 100) return 400;
    if (ml === 50) return 250;
    if (ml === 25) return 200;
  }
  return 0;
}

export function priceRub({ usd, rate, category = '', volume = '', name = '' }) {
  const base = Number(usd) * Number(rate);
  if (!(base > 0)) throw new Error('Неверная исходная цена GSM или курс');
  return ceil10(base + surcharge({ category, volume, name }));
}
