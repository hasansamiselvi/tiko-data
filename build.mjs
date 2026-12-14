// Tiko ülke ilaç listeleri: resmî kaynaklardan (TİTCK, FDA NDC) sıkı JSON üretir.
// Çıktı: dist/<ülke>.json = { v:1, country, source, date, count, ing: [etken madde…], rows: { "<gtin14>": [ad, güç?, biçim?, kutudaki adet?, etken madde no?, grup?] } }
// Etken madde metni "ing" dizisinde bir kez durur (dosya küçük kalsın); grup ATC kodundan türetilir (ABD: TİTCK'ten etken madde → ATC eşlemesi).
// Kullanım: node build.mjs tr kaynak/titck.xlsx   |   node build.mjs us kaynak/ndc
import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';

const [, , country, src] = process.argv;
fs.mkdirSync('dist', { recursive: true });

const checkDigit = (body) => {
  let sum = 0;
  for (let i = 0; i < body.length; i++) sum += Number(body[body.length - 1 - i]) * (i % 2 === 0 ? 3 : 1);
  return String((10 - (sum % 10)) % 10);
};
const gtin14 = (code) => code.padStart(14, '0');

// Marka adları çoğunlukla Latin harfli: I → i (MAXIMUS → Maximus), İ → i
const trLower = (s) => s.replace(/[İI]/g, 'i').toLocaleLowerCase('tr');
const titleTr = (s) => trLower(s).replace(/(^|[\s\-/(])(\p{L})/gu, (_, a, b) => a + b.toLocaleUpperCase('tr'));
const titleEn = (s) => s.toLowerCase().replace(/(^|[\s\-/(])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());

/** Biçim anahtar kelimeleri (TR + EN) */
const FORM_WORDS = [
  ['capsule', /KAPS[ÜU]L|CAPSULE/],
  ['tablet', /TABLET|DRAJE|PASTİL|PASTIL|LOZENGE|TROCHE|CAPLET/],
  ['injection', /ENJEKSİYON|ENJEKSIYON|AMPUL|FLAKON|İNFÜZYON|INFUZYON|\bKALEM\b|INJECTION|INJECTABLE|\bPEN\b/],
  ['inhaler', /İNHALER|INHALER|İNHALASYON|INHALASYON|INHALATION|AEROSOL, METERED|DİSKUS|DISKUS|TURBUHALER/],
  ['drops', /DAMLA|DROP/],
  ['spray', /SPREY|SPRAY/],
  ['patch', /FLASTER|BANT|PATCH|TRANSDERMAL/],
  ['cream', /KREM|POMAD|\bJEL\b|MERHEM|LOSYON|CREAM|OINTMENT|\bGEL\b|LOTION/],
  ['syrup', /ŞURUP|SURUP|SÜSPANSİYON|SUSPANSIYON|SOLÜSYON|ÇÖZELTİ|SYRUP|SUSPENSION|ELIXIR|SOLUTION|LIQUID/],
];
const formOf = (s) => FORM_WORDS.find(([, re]) => re.test(s))?.[0];

/** Sade ilaç grupları (uygulamadaki dolap bölümleri) — ATC koduna göre */
const groupOfAtc = (atc) => {
  const a = String(atc || '').trim().toUpperCase();
  if (!a) return '';
  if (/^(N02|M01|M02)/.test(a)) return 'pain';
  if (/^C10/.test(a)) return 'chol';
  if (/^(C|B01)/.test(a)) return 'heart';
  if (/^A10/.test(a)) return 'diab';
  if (/^(A11|A12|B03)/.test(a)) return 'vit';
  if (/^A/.test(a)) return 'stom';
  if (/^(J|P)/.test(a)) return 'inf';
  if (/^R/.test(a)) return 'resp';
  if (/^N/.test(a)) return 'nerv';
  if (/^(H|G03)/.test(a)) return 'horm';
  if (/^D/.test(a)) return 'skin';
  if (/^S/.test(a)) return 'eye';
  if (/^(L|M04|M05|G04|M03)/.test(a)) return 'other';
  return 'other';
};
/** Etken madde metnini sadeleştir: küçük harf, yüzde/miktar yok, ayraç ", " */
const ALIAS = { acetaminophen: 'paracetamol', parasetamol: 'paracetamol', 'acetylsalicylic acid': 'aspirin', 'asetilsalisilik asit': 'aspirin' };
const cleanIng = (x) => (country === 'tr' ? trLower(String(x || '')) : String(x || '').toLowerCase()).replace(/%\s?[\d.,]+|[\d.,]+\s?%|\([^)]*\)/g, ' ')
  .split(/\s*(?:,|;|\+|\bve\b|\band\b|\/)\s*/).map((p) => p.replace(/\s+/g, ' ').trim()).filter((p) => p.length > 2)
  .map((p) => ALIAS[p] ?? p).filter((p, i, a) => a.indexOf(p) === i).sort().join(', ');
const ingIndex = new Map();
const ingOf = (x) => {
  const c = cleanIng(x);
  if (!c) return '';
  if (!ingIndex.has(c)) ingIndex.set(c, ingIndex.size);
  return ingIndex.get(c);
};

const STRENGTH = /(\d+(?:[.,]\d+)?(?:\s?\/\s?\d+(?:[.,]\d+)?)*\s?(?:MG|MCG|µG|G|ML|IU|İU|Ü|ÜNİTE|%)(?:\s?\/\s?\d*(?:[.,]\d+)?\s?(?:ML|MG|G|DOZ|DOSE))?)/i;

// Güvenlik: kaynak biçimi değişip liste bozuk çıkarsa yayınlama (iş başarısız olur, e-posta gelir; eski liste yayında kalır)
const MIN = { tr: 15000, us: 100000 };
function writeOut(rows, source, date) {
  const n = Object.keys(rows).length;
  if (n < (MIN[country] ?? 1)) { console.error(`HATA: ${country} listesi şüpheli derecede küçük (${n}). Yayınlanmadı.`); process.exit(1); }
  const idxFile = path.join('dist', 'index.json');
  const idx = fs.existsSync(idxFile) ? JSON.parse(fs.readFileSync(idxFile, 'utf8')) : {};
  const out = { v: 1, country, source, date, count: Object.keys(rows).length, ing: [...ingIndex.keys()], rows };
  const file = path.join('dist', `${country}.json`);
  fs.writeFileSync(file, JSON.stringify(out));
  idx[country] = { date, count: out.count, source };
  fs.writeFileSync(idxFile, JSON.stringify(idx, null, 1));
  console.log(`${file}: ${out.count} ürün, ${(fs.statSync(file).size / 1e6).toFixed(1)} MB`);
}

if (country === 'tr') {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(src);
  const ws = wb.worksheets[0];
  const rows = {};
  const atcMap = {};
  ws.eachRow((row, i) => {
    if (i < 3) return;
    const v = row.values;
    const code = String(v[2] ?? '').trim();
    const full = String(v[3] ?? '').trim();
    if (!/^\d{8,14}$/.test(code) || !full) return;
    // "ONADRON 0.75 MG TABLET, 100 TABLET" → ad, güç, biçim, adet
    const [left, ...rest] = full.split(',');
    const pack = rest.join(',');
    const sm = left.match(STRENGTH);
    let name = (sm ? left.slice(0, sm.index) : left).replace(/^%\s?[\d,.]+\s*/, '').trim();
    if (!sm) name = name.replace(/\s+(FİLM KAPLI |EFERVESAN |ÇİĞNEME |AĞIZDA DAĞILAN )?(TABLET|KAPSÜL|ŞURUP|DAMLA|KREM|POMAD|JEL|SPREY).*$/, '').trim();
    if (!name) name = left;
    const pm = pack.match(/(\d+(?:[.,]\d+)?)\s*(TABLET|KAPSÜL|DRAJE|ML|ADET|DOZ|FLASTER|AMPUL|FLAKON|KALEM|TB|KAP)\b/i);
    const form = formOf(full) ?? (pm ? formOf(pm[2].toUpperCase().replace(/^TB$/, 'TABLET').replace(/^KAP$/, 'KAPSÜL')) : undefined);
    const count = pm ? Number(pm[1].replace(',', '.')) : undefined;
    const ing = cleanIng(v[4]);
    if (ing && v[5]) for (const one of ing.split(', ')) for (const k of [one, one.split(' ')[0]]) if (!atcMap[k]) atcMap[k] = String(v[5]).trim();
    if (ing && v[5] && !atcMap[ing]) atcMap[ing] = String(v[5]).trim();
    const r = [titleTr(name), sm ? sm[1].replace(/\s+/g, ' ').toLowerCase().replace('ünite', 'IU') : '', form ?? '', count ?? '', ingOf(v[4]), groupOfAtc(v[5])];
    while (r.length > 1 && r[r.length - 1] === '') r.pop();
    rows[gtin14(code)] = r;
  });
  fs.writeFileSync(path.join('dist', 'atc-map.json'), JSON.stringify(atcMap));
  const df = path.join(path.dirname(src), 'titck.date');
  writeOut(rows, 'TİTCK Ruhsatlı Beşeri Tıbbi Ürünler Listesi', fs.existsSync(df) ? fs.readFileSync(df, 'utf8').trim() : new Date().toISOString().slice(0, 10));
} else if (country === 'us') {
  const read = (f) => fs.readFileSync(path.join(src, f), 'latin1').split(/\r?\n/).filter(Boolean).map((l) => l.split('\t'));
  const [ph, ...prods] = read('product.txt');
  const P = Object.fromEntries(ph.map((h, i) => [h, i]));
  const atcFile = path.join('dist', 'atc-map.json');
  const atcMap = fs.existsSync(atcFile) ? JSON.parse(fs.readFileSync(atcFile, 'utf8')) : {};
  const groupOfClass = (c = '') =>
    /Analgesic|Anti-inflammatory|Opioid/i.test(c) ? 'pain' : /HMG-CoA/i.test(c) ? 'chol'
    : /Adrenergic beta|Angiotensin|Calcium Channel|Diuretic|Anticoagulant|Platelet/i.test(c) ? 'heart'
    : /Biguanide|Sulfonylurea|Insulin|Dipeptidyl|GLP-1|Sodium-Glucose/i.test(c) ? 'diab'
    : /Vitamin|Iron/i.test(c) ? 'vit' : /Proton Pump|Histamine-2|Laxative|Antiemetic/i.test(c) ? 'stom'
    : /Antibacterial|Antiviral|Antifungal|Antimalarial/i.test(c) ? 'inf' : /Histamine-1|Bronchodilator|Leukotriene/i.test(c) ? 'resp'
    : /Serotonin|Benzodiazepine|Anticonvulsant|Antipsychotic|Antidepressant/i.test(c) ? 'nerv' : '';
  const byId = new Map();
  for (const p of prods) {
    if (!/HUMAN (PRESCRIPTION|OTC) DRUG/.test(p[P.PRODUCTTYPENAME])) continue;
    const name = [p[P.PROPRIETARYNAME], p[P.PROPRIETARYNAMESUFFIX]].filter(Boolean).join(' ').trim();
    if (!name) continue;
    const nums = (p[P.ACTIVE_NUMERATOR_STRENGTH] || '').split(';').map((x) => x.trim());
    const units = (p[P.ACTIVE_INGRED_UNIT] || '').split(';').map((x) => x.trim());
    const strength = nums.length <= 2 && nums[0] && !units.some((u) => u.includes('[')) ? nums.map((n, i) => `${n} ${(units[i] ?? '').replace(/\/1$/, '')}`.trim().toLowerCase()).join(' / ') : '';
    const ing = cleanIng(p[P.SUBSTANCENAME]);
    const first = ing.split(', ')[0];
    const atc = atcMap[ing] ?? atcMap[first] ?? atcMap[first.split(' ')[0]];
    byId.set(p[P.PRODUCTID], [titleEn(name), strength, formOf(p[P.DOSAGEFORMNAME].toUpperCase()) ?? '', '', ingOf(p[P.SUBSTANCENAME]), atc ? groupOfAtc(atc) : groupOfClass(p[P.PHARM_CLASSES])]);
  }
  const [kh, ...packs] = read('package.txt');
  const K = Object.fromEntries(kh.map((h, i) => [h, i]));
  const rows = {};
  for (const k of packs) {
    const base = byId.get(k[K.PRODUCTID]);
    if (!base) continue;
    const ndc10 = k[K.NDCPACKAGECODE].replace(/-/g, '');
    if (!/^\d{10}$/.test(ndc10)) continue;
    // Barkod (UPC-A): "3" + 10 haneli NDC + kontrol hanesi
    const upc = '3' + ndc10;
    const pm = (k[K.PACKAGEDESCRIPTION] || '').match(/^(\d+(?:\.\d+)?)\s+(TABLET|CAPSULE|mL|PATCH|LOZENGE|PEN|SYRINGE|VIAL)/i);
    const r = [...base];
    r[3] = pm ? Number(pm[1]) : '';
    while (r.length > 1 && r[r.length - 1] === '') r.pop();
    rows[gtin14(upc + checkDigit(upc))] = r;
  }
  writeOut(rows, 'FDA National Drug Code Directory', new Date().toISOString().slice(0, 10));
} else {
  console.error('ülke: tr | us');
  process.exit(1);
}
