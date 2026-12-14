// Resmî kaynaklardan en güncel listeleri indirir: kaynak/titck-<tarih>.xlsx, kaynak/ndc/*.txt
import fs from 'node:fs';
import { execSync } from 'node:child_process';
fs.mkdirSync('kaynak', { recursive: true });
const UA = { 'User-Agent': 'Mozilla/5.0 (tiko-data)' };

// TİTCK: liste sayfasındaki en yeni xlsx bağlantısı
const page = await (await fetch('https://www.titck.gov.tr/dinamikmodul/85', { headers: UA })).text();
const link = page.match(/href="(https:\/\/titck\.gov\.tr\/storage\/[^"]+RuhsatlBeeriTbbirnlerListesi[^"]+\.xlsx)"/)?.[1];
if (!link) throw new Error('TİTCK bağlantısı bulunamadı');
const m = link.match(/(\d{2})\.(\d{2})\.(\d{4})/);
const date = m ? `${m[3]}-${m[2]}-${m[1]}` : new Date().toISOString().slice(0, 10);
fs.writeFileSync('kaynak/titck.xlsx', Buffer.from(await (await fetch(link, { headers: UA })).arrayBuffer()));
fs.writeFileSync('kaynak/titck.date', date);
console.log('TİTCK', date);

// FDA NDC
fs.writeFileSync('kaynak/ndctext.zip', Buffer.from(await (await fetch('https://www.accessdata.fda.gov/cder/ndctext.zip', { headers: UA })).arrayBuffer()));
execSync('unzip -o -q kaynak/ndctext.zip -d kaynak/ndc');
console.log('FDA NDC tamam');
