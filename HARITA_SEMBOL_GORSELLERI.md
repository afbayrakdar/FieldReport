# Harita — Sembol Görselleri Teslim Kılavuzu

Harita modülünde her kolon şu an **renkli bir kare** olarak çiziliyor. Sembol
görünümünde bu kareler yerine sizin hazırlayacağınız görseller kullanılacak.
Aynı görseller şu yerlerde de kullanılacak:

- haritanın kendisi (telefon ve bilgisayar, koyu zemin)
- durum filtreleri, özet kartları ve işaretleme düğmeleri (küçük ikon)
- günlük rapor (beyaz kâğıt, baskı)

Bu yüzden her görselin **hem çok küçükken hem koyu zeminde hem beyaz kâğıtta**
okunması gerekiyor. Aşağıdaki kurallar bunun için.

---

## 1. Hangi dosyalar

Her durum için bir dosya. Dosya adları **aynen** böyle olmalı (küçük harf, Türkçe
karakter yok):

| Dosya adı | Durum | Ne anlatmalı |
|---|---|---|
| `isaretlendi` | İşaretlendi | Yere çakılmış çivi + ikaz şeridi (haritacı işaretledi) |
| `delindi` | Delindi | Rok ile açılmış delik |
| `hazir` | Hazır | Deliğe yerleştirilmiş, tripodla hizalanmış kolon — **beton yok** |
| `betonlandi` | Betonlandı | Aynı kolon, **beton dökülmüş** |
| `tork_tup` | Tork tüp | Kolonun üstüne yatak + tork tüp takılmış |
| `revize` | Revize | Yeniden delinecek delik (sorunlu / iptal edilmiş delik) |
| `bekliyor` | Bekliyor | *(İsteğe bağlı)* Henüz iş yok. Gönderilmezse boş kare çizilir |

## 2. Dosya formatı

| | Zorunlu | Tercih edilen (varsa ayrıca) |
|---|---|---|
| Biçim | **PNG** | **SVG** |
| Boyut | **512 × 512 px**, kare (1:1) | `viewBox="0 0 512 512"`, `width="512" height="512"` |
| Arka plan | **Gerçekten şeffaf** (alfa kanalı) | Şeffaf |
| Renk | sRGB, 8 bit RGBA | — |
| Dosya boyutu | Her biri **200 KB'den küçük** | Her biri 30 KB'den küçük |

- **Şeffaflık:** Arka plan beyaz ya da gri dama deseni **olmamalı**. Yapay zekâ
  araçları çoğu zaman dama desenini resmin içine çiziyor. Görseli koyu bir zemine
  koyup kontrol edin.
- **SVG kullanıyorsanız:** İçine gömülü resim (PNG/JPG), yazı tipi ya da dış
  bağlantı olmamalı. Yalnızca vektör şekiller kullanın.
- **Zemin karesini siz çizmeyin.** Hücrenin arka planını uygulama kendisi çiziyor
  (haritada koyu, raporda açık). Siz yalnızca nesneyi çizin.

## 3. Yerleşim (512 × 512 tuval üzerinde)

```
 0        100            412      512
 ┌────────┬───────────────┬────────┐ 0
 │ KÖŞE   │               │ KÖŞE   │
 │ boş    │               │ boş    │
 ├────────┘               └────────┤ 100
 │                                 │
 │      ANA NESNE BU ALANDA        │
 │   (ortadaki 360 × 360 px)       │
 │                                 │
 ├────────┐               ┌────────┤ 412
 │ KÖŞE   │               │ KÖŞE   │
 │ boş    │               │ boş    │
 └────────┴───────────────┴────────┘ 512
```

- **Ana nesne ortada, yaklaşık 360 × 360 px'lik alanda** olsun. Kenarlara 40 px'ten
  fazla yaklaşmasın. Seçim çerçevesi hücrenin kenarına çiziliyor.
- **Dört köşedeki 100 × 100 px'lik kareler boş kalsın.** Uygulama bu köşelere
  işaret koyuyor:
  - sağ üst: daha önce revize görmüş kolon (kırmızı nokta)
  - sol alt: sunucuya henüz gönderilmedi (beyaz üçgen)
  - sol üst: yakınlaşınca kolon harfi (örn. "G")
- **Tork tüp istisnası:** Tüp yandan bakınca yatay durur. Tüp sol ve sağ kenara
  kadar uzanabilir, ancak orta bantta (**y = 190 ile 322 arası**) kalmalı. Böylece
  köşelere girmez.

## 4. Küçük boyutta okunabilirlik (en kritik kural)

Haritada bir kolon çoğu zaman **16–32 px** boyutunda görünür. 512 px'te güzel olan
çizim 20 px'te bir lekeye dönüşebilir.

- **Her durum silüetinden tanınmalı.** Sadece küçük bir ayrıntıyla ayrılan iki
  görsel küçükken aynı görünür. İlk denemede *Hazır* ile *Betonlandı* bu yüzden
  karışıyordu. Örneğin: *Hazır* → altta **koyu, açık delik**; *Betonlandı* → altta
  **geniş, açık gri beton tabanı**.
- **Çizgi kalınlığı 512 px'te en az 24 px** olsun. Daha ince çizgi küçükken kaybolur.
- **Önemli bir ayrıntı 512 px'te en az 60 px** büyüklüğünde olsun.
- **Renk sayısı az olsun:** görsel başına en fazla 4–5 renk. Gradyan, gölge, doku
  ve fotoğraf gerçekçiliği kullanmayın. Düz, ikon tarzı çizim en iyi sonucu verir.
- **Yazı, harf ya da rakam koymayın.**

## 5. Tutarlılık

- Hepsi **aynı bakış açısında** olsun: hepsi yandan ya da hepsi üstten.
- **Aynı ölçekte** olsun: kolon *Hazır*, *Betonlandı* ve *Tork tüp*'te aynı boyda ve
  aynı yerde dursun. Böylece durum değişince yalnızca değişen kısım fark edilir.
- **Aynı çizim stili ve çizgi kalınlığı** kullanılsın.
- Harita renkli görünümle tutarlı kalsın diye her görselde durumun rengi bir
  **vurgu olarak** yer alabilir (zorunlu değil, önerilir):

| Durum | Renk |
|---|---|
| İşaretlendi | `#A855F7` mor |
| Delindi | `#F59E0B` turuncu |
| Hazır | `#3B82F6` mavi |
| Betonlandı | `#10B981` yeşil |
| Tork tüp | `#22D3EE` camgöbeği |
| Revize | `#EF4444` kırmızı |

## 6. Koyu ve açık zemin

Aynı dosya hem koyu harita zemininde (`#132840`) hem beyaz raporda kullanılacak.

- Beyaz ve çok açık renkli parçalar (şerit, beton) beyaz kâğıtta kaybolmasın.
  Bunlara **ince koyu bir kontur** (512 px'te 8–12 px) verin.
- Çok koyu parçalar (delik) koyu zeminde kaybolmasın. Deliğin **etrafında açık
  renkli bir kenar** (toprak halkası gibi) olsun.
- Tek dosya iki zeminde de iyi görünmüyorsa, rapor için ek bir açık zemin sürümü
  gönderin. Adı `_acik` ile bitsin, örn. `betonlandi_acik.png`.

## 7. Göndermeden önce kontrol listesi

Görselleri yan yana koyup şunlara bakın:

- [ ] 7 dosya (ya da `bekliyor` hariç 6), adları tablodaki gibi
- [ ] 512 × 512 PNG, arka plan gerçekten şeffaf (dama deseni yok)
- [ ] **24 × 24 px'e küçültüldüğünde** hepsi birbirinden ayırt ediliyor
- [ ] Koyu zeminde (`#132840`) ve beyaz zeminde okunuyor
- [ ] **Siyah-beyaz yapıldığında** (gri tonlama) da ayırt ediliyor. Renk körlüğü
      ve siyah-beyaz çıktı için önemli
- [ ] Köşelerdeki 100 × 100 px alanlar boş
- [ ] Görsellerde yazı yok

## 8. Teslim

Dosyaları şu klasöre koyun:

```
C:\Users\hpp\Desktop\FieldReport\static\harita\semboller\
```

Ya da sohbete ekleyin, ben o klasöre yerleştiririm. Ardından sembol görünümünü bu
görsellerle bağlayıp önce yerelde birlikte bakarız. Beğenilmezse canlıdaki renkli
görünüm aynen devam eder.

## Ek: Yapay zekâ ile üretiyorsanız örnek istem

> Flat vector icon, **{nesne}**, side view, centered, thick clean outlines, limited
> palette of 4 colors, no text, no shadow, no background, **transparent background**,
> simple shapes readable at 24 pixels, consistent style with a set of construction
> icons, 512x512.

`{nesne}` için örnekler:

- *a steel survey nail driven into the ground with a red and white striped warning tape tied to it*
- *a drilled round hole in the ground with a ring of soil around it*
- *a square steel pile standing in an open dark hole, held by a rust-colored tripod stand*
- *the same steel pile with tripod, its base filled with light grey concrete*
- *top of a steel pile with a bronze bearing and a horizontal galvanized torque tube*
- *a drilled hole with a red circular redo arrow around it*

Hepsini **aynı oturumda, aynı stil tarifiyle** üretin. Ayrı ayrı üretilen
görsellerin stili birbirini tutmuyor.
