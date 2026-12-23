# Sunum notları (sunumu hazırlarken kullanılacak)

## GÜNCEL DURUM (23.12.2026)

**YENİ SUNUM:** `Term_Paper_Slides.pptx` (scripts/new_deck.py), kullanıcıyla slayt slayt yapılıyor.
Eski `Portfolio_Term_Paper.pptx/.pdf` ve `Speech.pdf` beğenilmedi, KULLANILMIYOR, rakamları da eski.

Slaytlar: 1 kapak, 2 şirket, 3 pasta, 4 tablo, 5 risk, 6 profiller, 7-8 beta, 9 gelişmeler, 10 seçimler, 11 oranlar,
12 ROE, 13 borç planı, 14 beklentiler, 15 teşekkür (Conclusion istenmedi). **Kalan:** 28.12 kapanışından sonra Ending Portfolio slaytı 12 ile 13 ARASINA eklenecek
(kullanıcı geçici halini istemedi). Slayt 13 şu an 14.12 rakamlarıyla; bitiş rakamlarına geçirilmeli. Kaynak slaytı İSTENMİYOR.
TESLİM DOSYASI: `python3 scripts/new_deck.py --names` -> Term_Paper_Slides_Final.pptx (kapakta isimler). Depo herkese açık:
data/students.txt ve _Final dosyası gitignore'da, commit EDİLMEZ. students.txt yoksa kullanıcının sohbette attığı listeden yeniden yazılır.

Konuşma metni PowerPoint notlarında (new_deck.py NOTES, sadece İngilizce, toplam ~6 dk). 28.12'den sonra: Ending Portfolio notu ekle,
slayt 13 notundaki 31,000 / 12,000 dolar rakamlarını kontrol et. Eski Speech.pdf kullanılmıyor. Notlarda terim TANIMI yapılmayacak (hoca biliyor), sadece bizim durumumuz.

**23.12 değişikliği:** Artan 10,768.57 TL artık ayrı "Cash" değil, USD hesabında (210.19 $).
USD hesabı 11,921.19 $ = 610,758.23 TL (%8.73). Toplam USD varlık 31,241 $ (%104.1), fazla 1,241 $,
ABD hisseleri %6.4 düşerse biter. -%10: 691 $ açık (35,384 TL); -%30: 4,555 $ açık (233,350 TL).
Hesaptan sonra gereken: 18,079 $. Aşağıdaki eski rakamlarda (11,711 $, 31,031 $, %5.3, "TL cash") bunlar geçerli.

28.12 kapanışından sonra (ABD kapanışı TR saatiyle 29.12 00:00) `portfoy_odevi` içinde:

    python3 scripts/update_end.py 2026-12-28 --final
    scripts/build_all.sh

DİKKAT: PPT elle değiştirildiyse build_all üzerine yazar; önce değişiklikleri scripts/new_deck.py içine taşı.

- 9-10. hafta slaytları geldi: beta = regresyon eğimi, piyasa = BIST 100, portföy betası = ağırlıklı ortalama. Yöntemimiz aynı.
- Beta düzeltmesi: son hafta verisi 15.12 kapanışıydı, 14.12 kapanışı yapıldı (ortalama 1.37 -> 1.38).
- Oranlar (madde 4): 4. hafta slaytı hâlâ yok; formüller dersin kitabından (Gitman & Zutter). Slayt gelirse karşılaştır.
- Bono: %40.65 bileşik faizle bugünkü değer. Mevduat: %38.5, vergi öncesi. Altın/gümüş/kur: 14.12 fiyatı x Yahoo değişimi
  (altın/gümüş için Şubat/Mart 2027 vadeli kontratı; iki tarihte aynı kontrat).
- "Why" slaytlarındaki gerekçeler taslak; kullanıcı onaylamalı.

Sunum ve tüm grafikler **sade, basit İngilizce** olacak.
Bilgi kaynağı olarak sadece dersin slaytları kullanılacak. Risk and Return (10. hafta) ve
Ratio Analysis (4. hafta) slaytları hoca yükleyince gelecek; beta ve oranlar onlara göre kontrol edilecek.

## Farklı bakış açısı: Portföyümüz ödevdeki 4 risk profilinin neresinde? (Madde 2)

Excel'de "Risk Profiles" sayfası: ödevdeki örnek grafiğin aynısı (Conservative, Balanced, Growth,
Aggressive) ve araya bizim portföyümüz. Örnekteki "US stock" = yatırımcının kendi ülkesinin hissesi
→ bizde BIST. Hazine bonosu "short-term investments" içinde (Hafta 2: para piyasası aracı).

| | Conservative | Our portfolio | Balanced | Growth | Aggressive |
|---|---|---|---|---|---|
| Turkish stock (BIST) | 14% | 21.4% | 35% | 49% | 60% |
| Foreign stock (US) | 6% | 14.1% | 15% | 21% | 25% |
| Bond | 50% | 0% | 40% | 25% | 15% |
| Short-term investments | 30% | 44.4% | 10% | 5% | 0% |
| Precious metals | – | 20.0% | – | – | – |
| **Total stocks** | **20%** | **35.6%** | **50%** | **70%** | **85%** |

Sunumda söylenecek sade İngilizce:
> "Our portfolio is between the conservative and the balanced profile: 35.6% is in stocks.
> Two things are different from the examples. First, we have no long-term bonds; we use short-term
> investments instead, like the treasury bill and the deposit. Second, we added 20% gold and silver,
> which the example profiles do not have."

Sunumda bu iki farkın nedeni açıklanacak (kullanıcının kendi gerekçeleriyle).

## Yapılacak 1: "How We Calculated Beta" slaytı (Madde 1)

Haftalık fiyat ve getiri tabloları slayta konmayacak; bunun yerine yöntemi anlatan tek bir slayt olacak.
Tablolar Excel'de yedek (appendix) olarak kalacak.

Slaytta olacaklar:
1. **Data:** Weekly closing prices, 2 years (14.12.2024 – 14.12.2026), source: Yahoo Finance.
   104 weeks for each stock; SpaceX only 27 weeks (listed in June 2026).
2. **Market index:** Turkish stocks → BIST 100, US stocks → S&P 500.
3. **Weekly return** = (this week's price − last week's price) / last week's price.
4. **Beta** = how much the stock moves when the market moves 1%. Calculated in Excel with
   `=SLOPE(stock returns, index returns)`.
5. **Average beta** = weighted by the value of each stock in the stock portfolio.
6. Küçük bir örnek tablo: ASELSAN ve BIST 100 için 2–3 haftalık fiyat → getiri.
7. **Result:** Stock portfolio average beta = **1.38** (Turkish stocks 1.02, US stocks 1.92).

Kısa yöntem cümlesi (beta slaytında da kullanılabilir):
> "Betas are calculated from 2 years of weekly returns (14.12.2024 – 14.12.2026). Turkish stocks
> are compared with BIST 100, US stocks with S&P 500. Source: Yahoo Finance."

Beta değerleri (2 yıllık haftalık, basit getiri):

| Stock | Beta |
|---|---|
| TÜPRAŞ | 0.60 |
| ASELSAN | 0.93 |
| BİM | 0.96 |
| Yapı Kredi | 1.30 |
| Akbank | 1.32 |
| SpaceX | 1.50 |
| NVIDIA | 2.05 |
| Intel | 2.13 |
| Turkish stocks average | 1.02 |
| US stocks average | 1.92 |
| Stock portfolio average | 1.38 |

Yorum dili: β > 1 "more volatile than the market", β < 1 "less volatile than the market".
R², "aggressive/defensive" sınırları ve "whole portfolio beta" kullanılmayacak (derste yok).

## Yapılacak 2: Küsuratlı yüzdeler ve 10,768.57 TL nakit açıklaması (Madde 3)

- Portföy yuvarlak TL tutarlarıyla planlandı (her BIST hissesi 300,000 TL, altın 1,000,000 TL,
  bono 2,000,000 TL). Bütçe 7,000,000 TL olduğu için yüzdeler küsuratlı çıkıyor (300,000 / 7,000,000 = %4.29).
- Hisseler tam adet alınabildiği için her kalemden biraz para arttı. Örnek: 300,000 / 354.50 = 846.26 → 846 ASELSAN.
- Artanların toplamı = 10,768.57 TL nakit (%0.15).

| Varlık | Plan (TL) | Gerçekleşen (TL) | Artan (TL) |
|---|---|---|---|
| Hazine bonosu | 2,000,000 | 1,999,637.10 | 362.90 |
| USD hesabı | 600,000 | 599,989.66 | 10.34 |
| Altın | 1,000,000 | 999,994.06 | 5.94 |
| Gümüş | 400,000 | 399,999.74 | 0.26 |
| ASELSAN | 300,000 | 299,907.00 | 93.00 |
| TÜPRAŞ | 300,000 | 299,976.00 | 24.00 |
| Yapı Kredi | 300,000 | 299,992.98 | 7.02 |
| Akbank | 300,000 | 299,979.60 | 20.40 |
| BİM | 300,000 | 299,924.00 | 76.00 |
| NVIDIA | 300,000 | 297,670.90 | 2,329.10 |
| SpaceX | 300,000 | 293,618.88 | 6,381.12 |
| Intel | 400,000 | 398,541.51 | 1,458.49 |
| **Toplam** | | | **10,768.57** |

(TL mevduat 500,000 TL'nin tamamı yatırıldı, artan yok.)

Sunumda söylenecek sade İngilizce açıklama:
> "We planned the portfolio in round TL amounts, for example 300,000 TL for each Turkish stock.
> Because the total budget is 7,000,000 TL, these amounts give percentages like 4.29%.
> We can only buy whole shares, so we could not spend the full planned amount on each stock.
> For example, 300,000 TL buys 846.26 ASELSAN shares, so we bought 846 shares. The money left
> from all assets adds up to 10,768.57 TL. We kept it as TL cash. It is only 0.15% of the portfolio."

Soru gelirse: *"It is too small to change the portfolio. We also keep it as a small cash buffer."*

## Madde 1 gerekçe metni için slaytlardan kullanılabilecekler

- Hafta 2: Hazine bonosu gibi para piyasası araçları "en az riskli yatırımlar" arasında
  (bono/mevduat seçimi için).
- Hafta 6: r = RF + RP, RF = r* + IP. Türkiye getiri eğrisi Ekim 2025: 2Y %40.70, 5Y %37.09,
  10Y %31.92 (ters eğri, kısa vadeli bono seçimi için).
- Hafta 5 ve 8: PV = FV / (1 + r)ⁿ, bononun 75.83 TL fiyatını açıklamak için.

## Madde 6: USD borç ödeme planı (taslak, Excel'de "USD Debt Plan" sayfası)

Rakamlar (14.12.2026): Borç 30,000 $. USD hesabı 11,711 $ (%39). ABD hisseleri 19,320 $
(NVDA 5,810 $, SPCX 5,731 $, INTC 7,779 $). Toplam USD varlık 31,031 $ (%103). Fazla 1,031 $.
ABD hisseleri %5.3 düşerse fazla biter. -%10'da 901 $ açık (46,152 TL), -%30'da 4,765 $ açık (244,118 TL).
Yedek: TL mevduat 500,000 TL ≈ 9,759 $ (bugünkü kurla).

Taslak cevaplar (sade İngilizce):
- **Do we have enough USD now?** On paper, yes. Our USD assets are 31,031 $, which is 103% of the debt.
  But only 11,711 $ (39%) is cash. The rest, 19,320 $, is in US stocks, and their value can fall.
- **How will we pay?** We keep the 11,711 $ in the USD account. Before 6 May 2027 we sell our
  US stocks and receive USD directly. Together this gives about 31,000 $.
- **Which security will be sold for USD?** Our US stocks: NVIDIA, SpaceX and Intel. They are already
  in USD, so we do not need to convert TL. We need 18,289 $ from them, almost all of their value.
- **Will we buy USD later?** Only if US stocks fall more than 5.3%. Then we buy the missing USD with
  the TL time deposit (500,000 TL ≈ 9,759 $). This covers the gap even if US stocks fall 30%.
- **Why this plan protects us:** Our debt is in USD and most of the money for it is already in USD.
  If the TL loses value, our USD assets gain value in TL too.
- **Future expectations:**
  - We expect the USD to rise against the TL. This is why we hold USD now instead of buying it
    later. Our USD assets already cover 103% of the debt.
  - We hold gold and silver for protection, not for quick profit.
  - We expect our stocks to rise. If our US stocks rise, we will have more than enough USD for the debt.
  - If the USD rises, the TL deposit buys fewer dollars. It still covers the worst case: if US stocks
    fall 30%, we need 4,765 $. The deposit can cover this unless USD/TRY goes above about 105
    (today: 51.23).

Kontrol: Kullanıcının beklentileri (dolar yükselir, altın/gümüş koruma, hisseler yükselir) USD borç
planıyla çelişmiyor.

## Kalan ödev maddeleri

- Madde 4: Hisselerin finansal oran analizi (4. hafta slaytları bekleniyor).
- Madde 5: Bitiş portföyü tablosu (28.12.2026 fiyatlarıyla).
  - Al-tut: 14.12'de alınan aynı adetler, 28.12 fiyatlarıyla yeniden değerlenecek (ara dönemde işlem yok).
  - Alış fiyatları kontrol edildi (19.12): 8 hisse Yahoo 14.12 kapanışıyla birebir aynı. Kur/altın/gümüş banka satış fiyatı, Yahoo'dan biraz farklı; kullanıcı kararı: fark önemsiz, değiştirilmedi.
  - 28.12'de bitiş fiyatları Yahoo'dan çekilecek (hisseler, USD/TRY, gram altın = GC=F×kur/31.1035, gram gümüş = SI=F×kur/31.1035). Bono fiyatı ve mevduat faizi kullanıcıdan alınacak.
  - Excel'e "Ending Portfolio" sayfası: başlangıç/bitiş yan yana, varlık bazında kâr/zarar ve toplam getiri.
- Sunum (PPT): 29.12.2026 saat 20:00'ye kadar teslim.

## Sunum akışı (taslak, 22.12.2026)

| # | Slayt başlığı | İçerik | Madde | Durum |
|---|---|---|---|---|
| 1 | Portfolio Term Paper | Başlık, isim, ders, 29.12.2026 | – | Hazır |
| 2 | Our Company and Our Task | Freight forwarder, 7,000,000 TL (14.12.2026), 30,000 $ borç (06.05.2027), dönem 14–28.12 | – | Hazır |
| 3 | Our Goals | Riski dağıtmak, USD borcu güvenceye almak, makul getiri | 1 | Kullanıcı gerekçesi |
| 4 | Risk and Diversification | Sistematik / sistematik olmayan risk, çeşitlendirme nasıl yapıldı | 1 | Metin yazılacak |
| 5 | Beginning Portfolio – 14.12.2026 | Pasta grafik | 2 | Hazır |
| 6 | Where Is Our Portfolio? | 5 risk profili grafiği | 2 | Hazır (gerekçe: bono yok, %20 altın/gümüş) |
| 7 | Portfolio Table – 14.12.2026 | Alış fiyatları, adetler, değerler | 3 | Hazır |
| 8 | Why These Assets? | Bono/mevduat, USD, altın/gümüş, hisse seçimleri + son gelişmeler | 1 | Kullanıcı gerekçesi |
| 9 | How We Calculated Beta | Yöntem slaytı | 1 | Metin hazır |
| 10 | Stock Betas | Beta grafiği, ortalama 1.38 | 1 | Hazır |
| 11–12 | Financial Ratios | Hisselerin oran analizi (1–2 slayt) | 4 | Slayt bekleniyor |
| 13 | Ending Portfolio – 28.12.2026 | Bitiş tablosu | 5 | 28.12 |
| 14 | Gain / Loss | Başlangıç-bitiş karşılaştırması | 5 | 28.12 |
| 15 | Paying the USD Debt | USD varlıklar %103, satılacak hisseler | 6 | Hazır |
| 16 | What If US Stocks Fall? | Senaryo tablosu, yedek TL mevduat | 6 | Hazır |
| 17 | Future Expectations | Dolar, altın/gümüş, hisseler | 6 | Hazır |
| 18 | Conclusion | 3–4 madde özet | – | Sonda |
| Ek | Appendix | Küsurat/nakit tablosu, haftalık veri | 3 / 1 | Hazır (soru gelirse) |
