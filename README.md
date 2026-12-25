# Car Sales — Power BI Dashboard

Ikkilamchi avtomobil savdosi bo'yicha interaktiv hisobot (Power BI yakuniy imtihon loyihasi).
Tozalashdan keyin 548 400 ta sotuv qatori.

## Nima tahlil qilinadi
- Umumiy tushum, sotilgan mashinalar soni, o'rtacha narx, holat va yurgan masofa
- Brend va model bo'yicha savdo, Top 5 brend
- Sotuv narxining bozor narxidan (MMR) og'ishi: Underpriced / Fair / Overpriced
- MMR Margin what-if parametri, oylik o'sish (MoM) va yil boshidan tushum (YTD)

## Fayllar
| Joy | Nima bor |
|---|---|
| `CarSales_Dashboard.pbix` | Tayyor hisobot (Power BI Desktop, akkaunt talab qilmaydi) |
| `powerbi/` | Loyiha formatidagi model va hisobot (PBIP) hamda Python build skriptlari. Bunda xarita eski (Azure Maps) variantda |

## Data
`car_prices.csv` hajmi katta bo'lgani uchun repoga kiritilmagan. Qayta yuklash uchun
`CsvPath` parametriga faylning yo'lini yozib, Refresh qiling.

Data tozalash: surilib qolgan 26 qator olib tashlangan; 999999 odometr qiymati bo'sh deb olingan.
