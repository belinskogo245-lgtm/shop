// Builds Irina's isolated catalog from the live GSM catalog; does not edit the GSM source.
import { writeFile } from 'node:fs/promises';
import { priceRub, parseMl } from './pricing.mjs';

const API = 'https://script.google.com/macros/s/AKfycbysDIVdkJbYzcfpMO5a8AwE7MOqRdKMN803f0lgjVwKPvRE-rcHGzESyYckJ2-pvYXnhg/exec?action=catalog';
const DESC = 'https://belinskogo245-lgtm.github.io/shop/desc.json';
const CAT_NAME = {
  'Акция 62 мл': 'Тестеры 62 мл',
  'Акция тестеры −50%': 'Тестеры 40–67 мл',
  'Narcotique Rose 50 мл −50%': 'Narcotique Rose 50 мл',
  'Narcotique Rose 100 мл — акция': 'Narcotique Rose 100 мл',
  'Тестеры 15,5 / 12 / 10 мл': 'Миниатюры 10–15,5 мл',
  'Тестер 100 мл Турция': 'Тестеры 100 мл',
  'АД': 'Парфюм AD',
  'Евро': 'Парфюм 100 мл',
};
const inStock = value => {
  const text = String(value ?? '').trim().toLowerCase();
  return !!text && !['нет', '0', 'false', 'no', '-', 'нет в наличии'].includes(text);
};
async function getJson(url) {
  const response = await fetch(url, { redirect: 'follow' });
  if (!response.ok) throw new Error(url + ' → ' + response.status);
  return response.json();
}

const source = await getJson(API);
if (!source.ok || !Array.isArray(source.items) || !(Number(source.rate) > 0)) {
  throw new Error('GSM-каталог недоступен или курс не задан');
}
let descriptions = {};
try { descriptions = await getJson(DESC); } catch {}
const items = [];
for (const row of source.items) {
  const [id, category, name, volume, usd, stock, photo, description] = row;
  if (!name || !(Number(usd) > 0)) continue;
  const volumeMl = parseMl(volume) || parseMl(name);
  const price = priceRub({ usd, rate: source.rate, category, volume, name });
  const images = String(photo || '').split(/[,\s]+/).filter(url => /^https:\/\//.test(url));
  items.push({
    id: String(id),
    c: CAT_NAME[category] || category,
    n: String(name).replace(/\((НОВИНКА|крафт)\)/gi, '').replace(/\s{2,}/g, ' ').trim(),
    v: String(volume || '').replace(/\s+/g, ' ').trim() || (volumeMl ? volumeMl + ' мл' : ''),
    p: price,
    s: inStock(stock) ? 1 : 0,
    i: images.slice(0, 4),
    d: String(description || descriptions[id] || '').trim().slice(0, 600),
    new: /новинка/i.test(String(name)) ? 1 : 0,
  });
}
if (items.length < 100) throw new Error('Слишком мало товаров из GSM: ' + items.length);
const output = { updated: new Date().toISOString(), count: items.length, items };
await writeFile(new URL('../catalog.json', import.meta.url), JSON.stringify(output));
console.log('Irina catalog:', items.length, 'products;', items.filter(item => item.s).length, 'in stock');
