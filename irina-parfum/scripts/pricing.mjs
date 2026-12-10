// Ирине передаём те же товарные категории, что в основном мини-аппе GSM.
// Базовая цена: GSM в USD × актуальный курс; применяется одна точная наценка.
export const ceil10 = value => Math.ceil((Number(value) - 1e-8) / 10) * 10;
const norm = value => String(value ?? '').toLocaleLowerCase('ru').replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
export function parseMl(value) {
  const match = String(value ?? '').replace(',', '.').match(/(\d+(?:\.\d+)?)\s*(?:ml|мл)/i);
  return match ? Number(match[1]) : 0;
}
function isSet(name) {
  return /(?:набор|\bset\b|\bkit\b)/i.test(String(name ?? ''));
}
export function surcharge({ category = '', volume = 0, name = '' }) {
  const cat = norm(category), title = norm(name), text = cat + ' ' + title;
  const ml = Number(volume) || parseMl(volume) || parseMl(name);

  if (/narcotique rose/.test(text)) {
    if (ml === 100 || ml === 50) return 250;
    if (ml === 25) return 200;
  }
  if (/автомобиль/.test(text)) return 50;
  if (/диффузор|деффузор|diffuser/.test(text)) return 200;
  if (/дезодорант/.test(text)) return 200;
  if (/лосьон/.test(text)) return 250;
  if (isSet(name)) return 1000;
  if (/селектив|ниша/.test(cat)) return 1000;
  if (/арабские духи 30 мл/.test(cat)) return ml === 30 ? 400 : 0;
  if (/арабская парфюмерия/.test(cat) && ml === 100) return 1000;

  if (/акция 62 мл|тестеры 62 мл/.test(cat) && ml === 62) return 200;
  const tester = /тестер/.test(cat) || /акция тестеры/.test(cat);
  if (tester) {
    if (ml === 67) return 400;
    if (ml === 62) return 200;
    if (ml === 58) return 300;
    if (ml === 50) return 100;
    if (ml === 40) return 200;
    if (ml === 35) return 300;
    if (ml === 25) return 200;
    if (ml === 22) return 200;
    if (/15,5 \/ 12 \/ 10/.test(cat) && [15.5,12,10].includes(ml)) return 100;
    if (/тестер 100 мл турция/.test(cat) && ml === 100) return 350;
  }
  if (ml === 30 && !/араб/.test(cat)) return 200;
  if (ml === 75) return /тестер/.test(title) || tester ? 0 : 1000; // Обычные духи 75 мл: +1000 ₽; позиции с пометкой «тестер» не попадают в это правило.
  return 0;
}
export function priceRub({ usd, rate, category = '', volume = '', name = '' }) {
  const base = Number(usd) * Number(rate);
  if (!(base > 0)) throw new Error('Неверная исходная цена GSM или курс');
  return ceil10(base + surcharge({ category, volume: parseMl(volume), name }));
}
