# Tiko ilaç adı listeleri

Tiko uygulaması, kullanıcı izin verdiğinde kendi ülkesinin listesini buradan indirir; okutulan ilaç kutusunun adını tanımak için kullanılır.
Yalnızca herkese açık resmî veriler içerir. Her pazartesi kendiliğinden güncellenir.

| Dosya | Kaynak |
|---|---|
| `tr.json` | TİTCK, Ruhsatlı Beşeri Tıbbi Ürünler Listesi |
| `us.json` | U.S. FDA, National Drug Code Directory |
| `index.json` | Liste tarihleri |

Biçim: `{ v, country, source, date, count, rows: { "<GTIN-14>": [ad, güç, biçim, kutudaki adet] } }`
