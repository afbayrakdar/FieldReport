# FieldReport

**FieldReport**, Vergo Enerji bünyesindeki güneş enerjisi (GES) inşaat sahalarının günlük olarak takip edilmesi, raporlanması ve yönetilmesi amacıyla geliştirilmiş bir saha yönetim dashboardudur.

---

## Amaç

Birden fazla GES sahasını aynı anda yönetirken ortaya çıkan bilgi dağınıklığını ortadan kaldırmak: hangi sahada bugün ne kadar işçi çalıştı, sevkiyat durumu nedir, finans ödemeleri nerede, depo stokları ne kadar — tüm bu bilgileri tek bir ekranda, gerçek zamanlı olarak görmek.

---

## Özellikler

### Çekirdek Modüller

| Modül | Açıklama |
|---|---|
| **Görev Takibi** | Saha bazlı görev oluşturma, durum takibi (bekliyor / devam ediyor / tamamlandı), öncelik ve kategori filtreleme |
| **Sevkiyat / BOM** | BOM (Malzeme Listesi) Excel yükleme, VP kodlu çelik yapı / bağlantı elemanları ayrımı, planlanan–gelen–kalan stok karşılaştırması |
| **Finans** | Çoklu taşeron desteği, hakediş ve ödeme takibi, dolar bazlı tutarlar, ödeme geçmişi |
| **Günlük Rapor** | Hava durumu (MGM ikonları), çalışma saatleri, işçi/formen sayısı, modül bazlı özet; tek tıkla PDF çıktısı |
| **Puantaj** | Günlük işçi–formen girişi, aylık takvim görünümü, kategori bazlı toplamlar |
| **Muhasebe** | Saha bazlı gider kategorileri, tarih filtreli harcama takibi |
| **Beton** | Temel beton döküm kayıtları, günlük hacim girişi |
| **Makine** | Sahada kullanılan iş makinesi kayıtları, kategori ve kullanım takibi |
| **Depo** | Malzeme stok yönetimi, giriş/çıkış işlemleri, fiş/fatura no zorunluluğu, fotoğraf saklama, hareket geçmişi |

### Diğer Özellikler

- **Çok saha desteği** — her saha bağımsız, aynı veritabanında
- **PDF Raporu** — FieldReport markalı, Türkçe Unicode destekli, hava durumu ikonlu günlük saha raporu
- **Kullanıcı yönetimi** — admin (tam yetki) ve salt-okunur rol
- **Mobil uyumlu** — responsive layout, akıllı telefon ve tabletlerde kullanılabilir

---

## Teknik Altyapı

```
Backend   : Python 3.13 / Flask + SQLite
Frontend  : Vanilla HTML · CSS · JavaScript (framework yok)
PDF       : fpdf2 + DejaVuSans (Türkçe Unicode)
Deploy    : Railway.app (otomatik, git push yeterli)
Repo      : https://github.com/afbayrakdar/FieldReport
Canlı URL : https://fieldreport.up.railway.app
```

### Klasör Yapısı

```
FieldReport/
├── app.py              # Flask API + tüm route'lar + PDF üretimi
├── dashboard.html      # Tek sayfa uygulama (SPA)
├── fonts/              # DejaVuSans TTF (PDF için Unicode font)
├── weather_icons/      # MGM hava durumu PNG cache (PDF için)
├── requirements.txt
├── Procfile            # gunicorn başlatma komutu
└── .gitattributes      # Binary dosya koruması (TTF/PNG bozulmasın)
```

---

## Kurulum (Yerel)

```bash
git clone https://github.com/afbayrakdar/FieldReport.git
cd FieldReport
pip install -r requirements.txt
python app.py
# → http://localhost:5000
```

---

## Deploy (Railway)

```bash
git add .
git commit -m "güncelleme"
git push
# Railway otomatik algılar ve ~2 dakikada deploy eder
```

Ortam değişkeni: `DB_PATH=/data/fieldreport.db` (Railway volume'u için)

---

## Kullanıcılar

| Kullanıcı | Rol |
|---|---|
| Ahmet Fatih | Admin — tam yetki, yeni saha ve kullanıcı oluşturabilir |
| Canan | Salt okunur — veri görüntüleme |

---

## Geliştirici

**Ahmet Fatih Bayrakdar** · [@afbayrakdar](https://github.com/afbayrakdar)  
Vergo Enerji — 2026
