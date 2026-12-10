// Irina Parfum: базовая цена GSM в рублях + надбавка по одному самому точному правилу.
// После пересчёта цена округляется вверх до 10 ₽, как в текущей витрине.
export const ceil10 = value => Math.ceil((Number(value) - 1e-8) / 10) * 10;
const norm = value => String(value ?? '').toLocaleLowerCase('ru').replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
export function parseMl(value) {
  const match = String(value ?? '').replace(',', '.').match(/(\d+(?:\.\d+)?)\s*(?:ml|мл)/i);
  return match ? Number(match[1]) : 0;
}
function isSet(name) {
  return /(?:набор|миниатюр|\bset\b|\bkit\b)/i.test(String(name ?? ''));
}
export function surcharge({ category = '', volume = 0, name = '' }) {
  const cat = norm(category), title = norm(name);
  const text = cat + ' ' + title;
  const ml = Number(volume) || parseMl(volume) || parseMl(name);

  // Узкие правила идут раньше общих, чтобы для товара применялась одна прибавка.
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
  if (/тестер 100 мл турция/.test(cat)) return 350;
  if (/акция 62 мл|тестеры 62 мл/.test(cat)) return 200;
  if (/тестеры 67 мл/.test(cat) || (/акция тестеры/.test(cat) && ml === 67)) return 400;
  if (/тестеры 50 мл/.test(cat) || (/акция тестеры/.test(cat) && ml === 50)) return 100;
  if (/тестеры 58 мл/.test(cat)) return 300;
  if (/тестеры 40 мл/.test(cat)) return 200;
  if (/тестеры 35 мл/.test(cat)) return 300;
  if (/тестеры 25 мл/.test(cat)) return 200;
  if (/тестеры 22 мл/.test(cat)) return 200;
  if (/тестеры 15,5 \/ 12 \/ 10 мл/.test(cat)) return 100;
  if (ml === 30 && !/араб/.test(cat)) return 200;
  if (ml === 75) return 0; // базовая цена GSM без прибавки, пока сумма не задана
  return 0;
}
export function priceRub({ usd, rate, category = '', volume = '', name = '' }) {
  const base = Number(usd) * Number(rate);
  if (!(base > 0)) throw new Error('Неверная исходная цена GSM или курс');
  const extra = surcharge({ category, volume: parseMl(volume), name });
    return ceil10(base + extra);
}
