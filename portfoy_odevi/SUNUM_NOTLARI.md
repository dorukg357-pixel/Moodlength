# Sunum notları (sunumu hazırlarken kullanılacak)

Sunum ve tüm grafikler **sade, basit İngilizce** olacak.
Bilgi kaynağı olarak sadece dersin slaytları kullanılacak. Risk and Return (10. hafta) ve
Ratio Analysis (4. hafta) slaytları hoca yükleyince gelecek; beta ve oranlar onlara göre kontrol edilecek.

## Sunumun ana fikri: "Bir lojistik şirketinin CFO'su olarak" (Seçenek A)

Karar: Portföy değiştirilmeyecek. Sunum, ödevin ilk cümlesine dayanarak kurulacak:
**"You own a freight forwarder company."** Portföy bir bireysel yatırımcının değil, bir lojistik
şirketinin kasası olarak anlatılacak.

Hoca slaytlarda sürekli denizcilik/lojistik örnekleri kullanıyor: Vural Shipping (Hafta 1–2),
Shrell Shipping (Hafta 5), Term Structure and Charter Rates (Hafta 6), nakliye şirketi tahvilleri
ve DHL (Hafta 8).

### Şirketin ihtiyacı → portföydeki karşılığı

| Company need | Our portfolio | Slide support |
|---|---|---|
| Pay 30,000 $ on 06.05.2027 | USD account + US stocks (103% of the debt) | Assignment |
| Daily cash needs (pay carriers before collecting from clients) | 32-day TL deposit + cash | Week 1–2: finance focuses on cash; Nassau example |
| Keep the core money safe | Treasury bill (largest item, 28.57%) | Week 2: money market securities are among the least risky |
| High short-term interest rates | 10-month bill instead of long bonds | Week 6: inverted yield curve (Oct 2025: 2Y 40.70%, 10Y 31.92%) |

### Eleştiri slaytı: "Is this a good portfolio for a freight forwarder?"

Zayıf yönler saklanmayacak; sunumda bizim tarafımızdan tartışılacak.

- **Strengths:** The USD debt is covered. A deposit is ready for daily cash needs. The largest item
  is the least risky one.
- **Risks:**
  - 35.6% of the money is in stocks, with an average beta of 1.37. This is high for company money
    when a debt is due in 143 days.
  - If US stocks fall more than 5.3%, we must use TL to buy the missing USD ("USD Debt Plan" sheet).
  - The treasury bill matures on 06.10.2027, after the debt date. Selling it early has price risk
    (Week 8: when interest rates rise, bond prices fall).
  - Our stock choices are not linked to the freight business.
- **What a CFO would do:** Change part of the US stocks into USD before the debt date and keep
  the stock share low.

Sunumda söylenebilecek cümle: *"Our grade does not depend on gain or loss, so we also want to show
what we would do differently as the company's finance manager."*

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
7. **Result:** Stock portfolio average beta = **1.37** (Turkish stocks 1.02, US stocks 1.90).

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
| SpaceX | 1.43 |
| NVIDIA | 2.06 |
| Intel | 2.13 |
| Turkish stocks average | 1.02 |
| US stocks average | 1.90 |
| Stock portfolio average | 1.37 |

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
- **Future expectations:** kullanıcının kendi beklentileri eklenecek.

## Kalan ödev maddeleri

- Madde 4: Hisselerin finansal oran analizi (4. hafta slaytları bekleniyor).
- Madde 5: Bitiş portföyü tablosu (28.12.2026 fiyatlarıyla).
- Madde 6: 30,000 USD borcun ödeme planı (06.05.2027).
- Sunum (PPT): 29.12.2026 saat 20:00'ye kadar teslim.
