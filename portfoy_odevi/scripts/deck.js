// Builds Portfolio_Term_Paper.pptx from data/deck_data.json (run scripts/build_all.sh)
const path = require("path"), fs = require("fs");
const pptxgen = require("pptxgenjs");
const H = path.join(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(H, "data/deck_data.json")));
const OUT = path.join(H, "Portfolio_Term_Paper.pptx");
const THEME = { name: "Portfolio", headFontFace: "Calibri", bodyFontFace: "Calibri", colors: {
  dk1: "22303C", lt1: "FFFFFF", dk2: "12344D", lt2: "EEF3F7", accent1: "1F4E79", accent2: "3FA9F5", accent3: "5B8C2A",
  accent4: "F2C200", accent5: "E08A1E", accent6: "6E757B", hlink: "1F4E79", folHlink: "6E757B" } };
const RED = "B3261E", GRN = "2E7D32";
const p = new pptxgen(); p.layout = "LAYOUT_WIDE"; p.title = "Portfolio Term Paper"; p.theme = { headFontFace: "Calibri", bodyFontFace: "Calibri" };
const C = p.SchemeColor;
const f0 = x => Math.round(x).toLocaleString("en-US"), f2 = x => x.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const pc = (x, n = 1) => (x * 100).toFixed(n) + "%", sg = x => (x > 0 ? "+" : x < 0 ? "–" : ""), spc = (x, n = 2) => sg(x) + pc(Math.abs(x), n), sf0 = x => sg(x) + f0(Math.abs(x));
const find = (t, k) => t.find(r => r[0] === k);
const E = D.end, ET = find(E, "TOTAL PORTFOLIO VALUE"), eds = D.ep.date.split("-").reverse().join("."), FINAL = D.ep.final;

p.defineSlideMaster({ title: "DARK", background: { color: C.text2 }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 0.9, w: 11.7, h: 1.2, fontSize: 48, bold: true, color: C.background1, align: "left", valign: "middle", margin: 0 }, text: "" } },
  { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 2.4, w: 11.7, h: 4.3, fontSize: 24, color: C.background1, align: "left", valign: "top", margin: 0 }, text: "" } }] });
p.defineSlideMaster({ title: "CONTENT", background: { color: C.background1 }, slideNumber: { x: 12.1, y: 6.98, w: 0.6, h: 0.32, fontSize: 11, color: C.accent6, align: "right" }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.8, fontSize: 34, bold: true, color: C.text2, align: "left", valign: "middle", margin: 0 }, text: "" } }] });
let sec; const section = t => { sec = t; p.addSection({ title: t }); };
const slide = (title, notes) => { const s = p.addSlide({ masterName: "CONTENT", sectionTitle: sec }); s.addText(title, { placeholder: "title" }); s.addNotes(notes); return s; };
const tx = (s, t, o) => s.addText(t, { isTextBox: true, margin: 0, fontSize: 16, color: C.text1, valign: "top", align: "left", ...o });
const card = (s, x, y, w, h, color = C.background2) => s.addShape("roundRect", { x, y, w, h, rectRadius: 0.08, fill: { color }, line: { color, width: 0 }, objectName: "Card" });
const stat = (s, x, y, w, big, small, color = C.text2) => { card(s, x, y, w, 1.6); tx(s, big, { x: x + 0.2, y: y + 0.15, w: w - 0.4, h: 0.75, fontSize: 34, bold: true, color, valign: "middle" }); tx(s, small, { x: x + 0.2, y: y + 0.92, w: w - 0.4, h: 0.55, fontSize: 14 }); };
const block = (s, x, y, w, h, head, body, fs_ = 16) => { card(s, x, y, w, h); tx(s, head, { x: x + 0.25, y: y + 0.15, w: w - 0.5, h: 0.4, fontSize: 20, bold: true, color: C.accent1 }); tx(s, body, { x: x + 0.25, y: y + 0.6, w: w - 0.5, h: h - 0.7, fontSize: fs_ }); };
const foot = (s, t) => tx(s, t, { x: 0.6, y: 6.98, w: 11.4, h: 0.32, fontSize: 11, color: C.accent6, valign: "middle" });
const bul = a => a.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < a.length - 1, paraSpaceAfter: 6 } }));
const hd = (t, al = "right") => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 }, align: al } });
const LINE = { type: "solid", pt: 0.5, color: "D5DCE2" }, NO = { type: "none" };
const al = (t, b) => ({ text: t, options: { align: "right", bold: !!b } });
const table = (s, rows, o) => s.addTable(rows, { fontSize: 14, color: C.text1, border: [NO, NO, LINE, NO], valign: "middle", margin: [0.02, 0.08, 0.02, 0.08], ...o });
const pie = (s, labels, vals, colors, o) => s.addChart("pie", [{ name: "Portfolio", labels, values: vals }], { chartColors: colors, showPercent: true, showLegend: false, showTitle: false, showLeaderLines: true, dataLabelColor: C.text1, dataLabelFontFace: "+mn-lt", dataLabelFontSize: 14, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%", dataBorder: { pt: 1, color: "FFFFFF" }, ...o });
const AX = { dataLabelFontFace: "+mn-lt", dataLabelFontSize: 13, dataLabelColor: C.text1, catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 13, catAxisLabelColor: C.text1, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showValue: true, dataLabelPosition: "outEnd" };

// ---------- Introduction
section("Introduction");
let s = p.addSlide({ masterName: "DARK", sectionTitle: sec });
s.addText("Portfolio Term Paper", { placeholder: "title" });
s.addText([{ text: "How we invested 7,000,000 TL", options: { breakLine: true, bold: true } }, { text: "14.12.2026 – 28.12.2026", options: { breakLine: true, paraSpaceAfter: 36 } },
  { text: "Financial Management", options: { breakLine: true } }, { text: "[Name – Student number]", options: { breakLine: true } }, { text: "Presentation: 29.12.2026" }], { placeholder: "body" });
s.addNotes("Hello. Today we present our investment portfolio. We started on 14 December 2026 and finished on 28 December 2026.");

s = slide("Our Company and Our Task", "We own a freight forwarder company. We have 7 million TL in the bank. We also have a debt of 30,000 dollars, and we must pay it on 6 May 2027. So we have two jobs: invest the money, and be ready to pay the debt in dollars.");
stat(s, 0.6, 1.6, 3.8, "7,000,000 TL", "in the bank on 14.12.2026"); stat(s, 4.75, 1.6, 3.8, "30,000 USD", "debt, due on 06.05.2027", C.accent5); stat(s, 8.9, 1.6, 3.8, "143 days", "from the start date to the payment");
block(s, 0.6, 3.6, 12.1, 2.7, "What we did", bul(["We own a freight forwarder company and invest its cash.", "We bought all assets on 14.12.2026 and did not trade after that.", "We value the same assets again at the end and compare the two values.", "We make a plan to pay the USD debt."]), 18);

// ---------- Item 1
section("1 – Strategy and risk");
s = slide("Our Goals", "We had three goals. The first is the most important: the debt is in dollars, so we need dollars. The second is to lower the risk by holding many assets. The third is to earn a return, but with limited risk.");
[["Pay the USD debt", "The debt is in USD, so we hold USD and US stocks. They were worth 31,031 $ on 14.12.2026. The debt is 30,000 $."],
 ["Lower the risk", "We are risk-averse. We divide the money between a bill, a deposit, USD, gold, silver and stocks."],
 ["Earn a return", "35.6% of the money is in stocks. Stocks have more risk, so we expect a higher return from them."]].forEach(([h, t], i) => {
  const y = 1.6 + i * 1.75; card(s, 0.6, y, 12.1, 1.5); s.addShape("ellipse", { x: 0.9, y: y + 0.35, w: 0.8, h: 0.8, fill: { color: C.accent1 }, objectName: "Number circle" });
  tx(s, String(i + 1), { x: 0.9, y: y + 0.35, w: 0.8, h: 0.8, align: "center", valign: "middle", fontSize: 24, bold: true, color: C.background1 });
  tx(s, h, { x: 2.0, y: y + 0.2, w: 10.4, h: 0.4, fontSize: 22, bold: true, color: C.accent1 }); tx(s, t, { x: 2.0, y: y + 0.7, w: 10.4, h: 0.65, fontSize: 18 }); });

const corr = D.beta.find(r => r[0] && String(r[0]).startsWith("Correlation"))[5];
s = slide("Risk and Diversification", `There are two types of risk. Unsystematic risk is about one company. We can reduce it with diversification, so we have 8 stocks from different sectors. Systematic risk is about the whole market, like war, inflation or interest rates. Diversification cannot remove it. We measure it with beta. We also use two stock markets. The correlation between BIST 100 and S&P 500 is only ${corr.toFixed(2)}, so they do not move together very much.`);
block(s, 0.6, 1.5, 5.9, 3.5, "Unsystematic risk", bul(["Risk of one company, for example a bad profit report", "Diversification can remove it", "We hold 8 stocks: defence, energy, retail, two banks, two chip companies and space", "No stock is more than 5.7% of the portfolio"]), 18);
block(s, 6.8, 1.5, 5.9, 3.5, "Systematic risk", bul(["Risk of the whole market: war, inflation, politics", "Diversification cannot remove it", "We measure it with beta", "We limit it: 64.4% of the money is not in stocks"]), 18);
card(s, 0.6, 5.3, 12.1, 1.35, C.text2); tx(s, corr.toFixed(2), { x: 0.9, y: 5.45, w: 1.8, h: 1.05, fontSize: 44, bold: true, color: C.accent4, valign: "middle" });
tx(s, "Correlation between BIST 100 and S&P 500 (2 years, weekly returns). It is low, so holding both markets lowers our risk.", { x: 2.9, y: 5.45, w: 9.5, h: 1.05, fontSize: 18, color: C.background1, valign: "middle" });

// ---------- Item 2
section("2 – Beginning portfolio graph");
const cats = D.begin.slice(6, 12).map(r => [r[8], r[9], r[10]]), CC = [C.accent1, C.accent4, "FFE27A", "FFF3C4", C.accent5, C.accent2]; // yellow shades = short-term investments
s = slide("Beginning Portfolio – 14.12.2026", "This is our portfolio on 14 December 2026. The biggest part is TL fixed income, about 36 percent. Turkish and US stocks together are also about 36 percent. The yellow parts are short-term investments, about 44 percent in total. Gold and silver are 20 percent, and the dollar account is about 9 percent. The small cash is money left after buying whole shares.");
pie(s, cats.map(c => c[0]), cats.map(c => c[1]), CC, { x: 0.5, y: 1.35, w: 6.4, h: 5.4, layout: { x: 0.17, y: 0.13, w: 0.66, h: 0.74 }, dataLabelFontSize: 16, dataLabelFormatCode: "[>=0.01]0.00%;;", altText: "Pie chart of the beginning portfolio by category" });
table(s, [[hd("", "left"), hd("Category", "left"), hd("Value (TL)"), hd("%")], ...cats.map((c, i) => [{ text: "", options: { fill: { color: CC[i] } } }, c[0], al(f0(c[1])), al(pc(c[2], 2), 1)]),
  ["", { text: "Total", options: { bold: true } }, al("7,000,000", 1), al("100.00%", 1)]], { x: 7.1, y: 1.8, w: 5.6, colW: [0.3, 2.6, 1.5, 1.2], rowH: 0.5, fontSize: 16 });
tx(s, "Yellow colours: short-term investments, 44.43% in total. The next slide shows them as one group.", { x: 7.1, y: 6.0, w: 5.6, h: 0.6 });

s = slide("Where Is Our Portfolio? – 14.12.2026", "The assignment shows four example profiles. We put our portfolio next to them. We are between conservative and balanced, because 35.6 percent is in stocks. Two things are different. We have no long-term bonds. We use short-term investments: the treasury bill, the deposit and the dollar account. Short-term investments are more liquid and less risky. And we added 20 percent gold and silver for protection.");
const RP = ["Conservative", "Our portfolio", "Balanced", "Growth", "Aggressive growth"], RC = [C.accent1, C.accent3, C.accent4, C.accent5, C.accent2], RT = D.risk.slice(20, 25), RN = RT.map(r => r[1]);
RP.forEach((n, j) => { const x = 0.45 + j * 2.5, v = RT.map(r => r[4 + 2 * j] || 0), k = v.map((_, i) => i).filter(i => v[i] > 0), me = j === 1;
  if (me) s.addShape("roundRect", { x, y: 1.4, w: 2.45, h: 3.55, rectRadius: 0.06, fill: { color: C.background2 }, line: { color: C.text2, width: 1.5 }, objectName: "Our portfolio frame" });
  tx(s, n, { x, y: 1.5, w: 2.45, h: 0.35, align: "center", bold: true, fontSize: 18, color: C.text2 }); tx(s, `Stocks: ${pc(v[0] + v[4], me ? 2 : 0)}`, { x, y: 1.85, w: 2.45, h: 0.3, align: "center", fontSize: 14 });
  pie(s, k.map(i => RN[i]), k.map(i => v[i]), k.map(i => RC[i]), { x: x + 0.05, y: 2.2, w: 2.35, h: 2.7, dataLabelFontSize: 11, dataLabelFormatCode: me ? "0.00%" : "0%", layout: { x: 0.23, y: 0.23, w: 0.54, h: 0.54 }, altText: `Pie chart: ${n}` }); });
RN.forEach((n, i) => { const x = 0.7 + [0, 2.45, 3.6, 6.4, 8.6][i]; s.addShape("rect", { x, y: 5.17, w: 0.2, h: 0.2, fill: { color: RC[i] }, objectName: "Legend key" }); tx(s, n, { x: x + 0.28, y: 5.1, w: 2.4, h: 0.34, fontSize: 14, valign: "middle" }); });
tx(s, bul(["We are between Conservative and Balanced: 35.57% is in stocks.", "Short-term investments (44.43%) = TL fixed income 35.71% + USD 8.57% + cash 0.15%.", "No long-term bonds: short-term investments are more liquid and less risky.", "20% gold and silver: we hold them for protection."]), { x: 0.7, y: 5.55, w: 12, h: 1.4, fontSize: 15 });

// ---------- Item 3
section("3 – Beginning portfolio table");
const isT = r => r[0].startsWith("TOTAL");
function assetTable(s, src, heads, cells, colW, gain) {
  const R = [heads];
  src.forEach(r => { const n = r[0]; if (!n || n.startsWith("Total ")) return;
    if (r[5] == null) { const t = src.find(q => q[0] === "Total " + n); // category line carries its own subtotal
      const c = cells(t).map((v, i) => ({ text: i ? v : n, options: { bold: true, align: i ? "right" : "left", color: C.accent1, fill: { color: C.background2 } } })); return R.push(c); }
    const c = cells(r); R.push(c.map((t, i) => { const o = { align: i ? "right" : "left", bold: isT(r) };
      if (!i && !isT(r)) t = "   " + t;
      if (isT(r)) { o.fill = { color: C.text2 }; o.color = C.background1; } else if (gain && i >= c.length - 2) o.color = r[7] < 0 ? RED : r[7] > 0 ? GRN : C.text1;
      return { text: t, options: o }; })); });
  table(s, R, { x: 0.6, y: 1.25, w: 12.1, colW, rowH: 0.25, fontSize: 12, margin: [0, 0.08, 0, 0.08] });
}
const noPx = r => isT(r) || /^Total|cash|account|deposit/.test(r[0]);
const px = r => noPx(r) ? "" : (r[3] === "USD" ? "$ " : "") + f2(r[2]);
const qty = r => isT(r) || /^Total|cash|deposit/.test(r[0]) ? "" : r[0].includes("account") ? "$ " + f0(r[4]) : r[4].toLocaleString("en-US");
const bEnd = D.begin.findIndex(r => r[0] === "TOTAL PORTFOLIO VALUE");
s = slide("Portfolio Table – 14.12.2026", "This table shows what we bought, the prices, the quantities and the values. All prices are from 14 December 2026. The dollar rate was 51.23. We planned round amounts, like 300,000 TL for each Turkish stock. We can only buy whole shares, so 10,768 TL was left. We kept it as cash.");
assetTable(s, D.begin.slice(6, bEnd + 1), [hd("Investment", "left"), hd("%"), hd("Price"), hd("Quantity"), hd("Value (TL)")], r => [r[0], pc(r[1], 2), px(r), qty(r), f2(r[5])], [4.9, 1.5, 1.7, 1.8, 2.2], false);
foot(s, "USD/TRY: 51.2330. Stocks: closing prices. Treasury bill: price per 100 TL face value. Gold and silver: price per gram.");

// ---------- Item 1, choices
section("1 – Choices and beta");
s = slide("Why These Assets?", "For TL money we chose a treasury bill and a deposit. The bill gives 40.65 percent a year and inflation is about 30 percent, so the bill gives more than inflation. We hold dollars because the debt is in dollars and we expect the dollar to rise. Gold and silver are for protection, not for quick profit. We hold stocks because we expect them to rise.");
[["Treasury bill and TL deposit – 35.7%", "The bill gives 40.65% a year. Inflation is about 30%. Treasury bills are among the least risky investments, and short-term investments are more liquid."],
 ["USD account – 8.6%", "Our debt is in USD, and we expect the USD to rise against the TL. So we hold USD now."],
 ["Gold and silver – 20.0%", "We hold them for protection. The US central bank raised its rate on 09.12.2026. This can push gold down for a short time."],
 ["Stocks – 35.6%", "We expect our stocks to rise. We use two markets, so we do not depend on one country."]].forEach(([h, t], i) => block(s, 0.6 + (i % 2) * 6.2, 1.5 + Math.floor(i / 2) * 2.6, 5.9, 2.35, h, t, 20));
foot(s, "Turkish policy rate: 36% (CBRT, 10.12.2026). Yearly inflation: about 30% (November 2026). US rate: 4.00–4.25% (Fed, 09.12.2026).");

s = slide("Why These Stocks? Recent Developments", "Here are the latest developments in our companies. ASELSAN has a record order backlog. TÜPRAŞ had a very strong quarter. BİM is a food store, and people always buy food. The two banks earned more in nine months, but their third quarter was weaker. NVIDIA and SpaceX grow very fast. Intel is a risky choice: the price fell a lot after the last report, and we expect a recovery.");
const dev = [["ASELSAN", "Defence", "Record order backlog: 30.7 billion $. Sales up 28% in 9 months.", "Many orders mean future sales"],
 ["TÜPRAŞ", "Energy", "Q3 net profit: 68.7 billion TL. It raised its refining margin target.", "Strong profit, low beta"],
 ["BİM", "Food retail", "Q3 net profit up 52%. It has 14,964 stores.", "People always buy food"],
 ["Yapı Kredi", "Bank", "9-month profit up 10%, but Q3 profit fell 29%.", "Low price: P/E 5.2"],
 ["Akbank", "Bank", "9-month profit up 18%, but Q3 profit fell about 18%.", "Low price: P/E 4.5"],
 ["NVIDIA", "AI chips", "Q3 sales: 115.8 billion $, up 103%.", "Very fast growth in AI chips"],
 ["SpaceX", "Space, internet", "Q3 sales: 14.6 billion $, up 161%. New on the stock market (June 2026).", "Very fast growth"],
 ["Intel", "Chips", "Q3 sales up 21%. But the price fell 29% in one day after the report.", "We expect a recovery"]];
table(s, [[hd("Stock", "left"), hd("Sector", "left"), hd("Recent development", "left"), hd("Why we chose it", "left")], ...dev.map(r => r.map((t, i) => ({ text: t, options: { bold: i === 0 } })))], { x: 0.6, y: 1.4, w: 12.1, colW: [1.4, 1.7, 5.9, 3.1], rowH: 0.58, fontSize: 15 });
foot(s, "Q3: third quarter 2026 reports. The full source list is on the last slide.");

const B0 = D.beta.slice(4, 12), W = D.wp, iA = 1, iB = D.wphead.indexOf("BIST 100"), g = (r, k) => W[r][k] / W[r - 1][k] - 1, wd = r => W[r][0].slice(0, 10).split("-").reverse().join(".");
s = slide("How We Calculated Beta", "Beta shows how much a stock moves when the market moves. We took weekly prices for two years. For Turkish stocks the market is BIST 100. For US stocks it is S&P 500. We calculated the weekly returns. Then we found the slope of the line between stock returns and market returns with the SLOPE function in Excel. SpaceX has only 27 weeks of data because it is new on the stock market.");
[["Get weekly prices", "2 years, 104 weeks, Yahoo Finance"], ["Choose the market", "Turkish stocks: BIST 100. US stocks: S&P 500"], ["Find weekly returns", "(this week – last week) / last week"], ["Find the slope", "=SLOPE(stock returns, market returns)"], ["Find the average", "Weight each beta by the value of the stock"]].forEach(([h, t], i) => {
  const y = 1.5 + i * 1.03; s.addShape("ellipse", { x: 0.6, y: y + 0.05, w: 0.65, h: 0.65, fill: { color: C.accent1 }, objectName: "Step circle" }); tx(s, String(i + 1), { x: 0.6, y: y + 0.05, w: 0.65, h: 0.65, align: "center", valign: "middle", bold: true, fontSize: 20, color: C.background1 });
  tx(s, h, { x: 1.5, y, w: 5.1, h: 0.38, fontSize: 20, bold: true, color: C.text2 }); tx(s, t, { x: 1.5, y: y + 0.4, w: 5.1, h: 0.4 }); });
card(s, 7.0, 1.5, 5.7, 4.95); tx(s, "Example: ASELSAN", { x: 7.3, y: 1.7, w: 5.1, h: 0.4, fontSize: 20, bold: true, color: C.accent1 });
table(s, [[hd("Week of", "left"), hd("ASELSAN"), hd("BIST 100")], ...[0, 1, 2].map(r => [wd(r), al(f2(W[r][iA])), al(f0(W[r][iB]))]), ...[1, 2].map(r => [{ text: "Return " + wd(r).slice(0, 5), options: { bold: true } }, al(spc(g(r, iA)), 1), al(spc(g(r, iB)), 1)])], { x: 7.3, y: 2.25, w: 5.1, colW: [1.9, 1.6, 1.6], rowH: 0.42 });
tx(s, `We do this for 104 weeks. The slope is ${B0[0][5].toFixed(2)}. So if BIST 100 rises 1%, ASELSAN rises about ${B0[0][5].toFixed(2)}% on average.`, { x: 7.3, y: 5.1, w: 5.1, h: 1.15 });

const A = k => D.beta.find(r => r[0] === k)[5];
const lo = [...B0].sort((a, b) => a[5] - b[5])[0], hi = [...B0].sort((a, b) => b[5] - a[5])[0], avB = A("Stock portfolio average").toFixed(2);
s = slide("Stock Betas – 14.12.2026", `The dark bars are Turkish stocks and the light bars are US stocks. ${lo[0].split(' (')[0]} has the lowest beta, ${lo[5].toFixed(2)}. ${hi[0].split(' (')[0]} has the highest, ${hi[5].toFixed(2)}. The average beta of our stocks is ${avB}. So if the markets rise 1 percent, our stocks rise about ${avB} percent. If the markets fall, our stocks fall more too. This is why we keep 64 percent of the money outside stocks.`);
const bs = [...B0].sort((a, b) => b[5] - a[5]);
s.addChart("bar", [{ name: "Beta", labels: bs.map(r => r[0].split(" (")[0]), values: bs.map(r => +r[5].toFixed(8)) }], { ...AX, x: 0.5, y: 1.35, w: 7.6, h: 5.4, barDir: "bar", chartColors: bs.map(r => r[2] === "BIST 100" ? THEME.colors.accent1 : THEME.colors.accent2), barGapWidthPct: 45, showLegend: false, dataLabelFormatCode: "0.00", catAxisOrientation: "maxMin", valAxisMinVal: 0, valAxisMaxVal: 2.5, altText: "Bar chart of the beta of each stock" });
stat(s, 8.4, 1.4, 4.3, A("Stock portfolio average").toFixed(2), "average beta of our stock portfolio", C.accent5); stat(s, 8.4, 3.2, 2.05, A("Turkish stocks average").toFixed(2), "Turkish stocks", C.accent1); stat(s, 10.65, 3.2, 2.05, A("US stocks average").toFixed(2), "US stocks", C.accent2);
tx(s, bul(["The market has a beta of 1.", "Above 1: moves more than the market.", "Below 1: moves less than the market.", "Our stocks together are riskier than the market."]), { x: 8.4, y: 5.05, w: 4.3, h: 1.8 });
foot(s, "Dark blue: Turkish stocks (BIST 100). Light blue: US stocks (S&P 500). SpaceX: only 27 weeks of data.");

// ---------- Item 4
section("4 – Financial ratios");
const R5 = D.ratios.slice(4, 14), R4 = D.ratios.slice(18, 27), n2 = v => v.toFixed(2), n1 = v => v.toFixed(1), rf = [n2, n2, n1, pc, n1, pc, pc, pc, pc, n1];
const cell = (i, c) => { const v = R5[i][c]; return typeof v === "number" ? rf[i](v).replace("-", "–") : v; };
s = slide("Financial Ratios of Our Companies", "These are the ratios from the 2025 yearly reports. NVIDIA is the strongest: it earns 56 dollars from every 100 dollars of sales. BİM and TÜPRAŞ have low margins, but they sell their inventory fast. SpaceX and Intel made a loss in 2025, so their profit ratios are negative.");
const grp = { 0: "Liquidity", 2: "Activity", 3: "Debt", 5: "Profitability", 9: "Market" }, rr = [[hd("Ratio", "left"), ...["ASELSAN", "TÜPRAŞ", "BİM", "NVIDIA", "SpaceX", "Intel"].map(x => hd(x))]];
R5.forEach((r, i) => { if (grp[i]) rr.push([{ text: grp[i], options: { colspan: 7, bold: true, color: C.accent1, fill: { color: C.background2 } } }]); rr.push([r[0], ...[1, 2, 3, 4, 5, 6].map(c => ({ text: cell(i, c), options: { align: "right", ...(/^–|loss/.test(cell(i, c)) ? { color: RED, bold: true } : {}) } }))]); });
table(s, rr, { x: 0.6, y: 1.3, w: 12.1, colW: [3.4, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45], rowH: 0.34, fontSize: 14, margin: [0, 0.08, 0, 0.08] });
foot(s, "Fiscal year 2025 (NVIDIA: year to January 2026). P/E: price on 14.12.2026 / profit per share in the last 12 months. Data: Yahoo Finance.");

s = slide("Banks: Different Ratios", "Banks are different. They collect deposits and give loans, so most of their money is debt. Their debt ratio is over 90 percent, and this is normal for a bank. We do not use the current ratio, inventory or gross margin for them. Return on equity rose in both banks. The P/E ratios are low, about 5. This means the price is low compared to the profit.");
table(s, [[hd("Ratio", "left"), hd("Yapı Kredi 2024"), hd("Yapı Kredi 2025"), hd("Akbank 2024"), hd("Akbank 2025")], ...[3, 7, 8].map(i => [R5[i][0], ...[[R4, 7], [R5, 7], [R4, 8], [R5, 8]].map(([t, c]) => al(pc(t[i][c])))]), [R5[9][0] + ", 14.12.2026", al(""), al(n1(R5[9][7])), al(""), al(n1(R5[9][8]))]], { x: 0.6, y: 1.5, w: 12.1, colW: [3.7, 2.1, 2.1, 2.1, 2.1], rowH: 0.52, fontSize: 16 });
block(s, 0.6, 4.5, 5.9, 2.0, "Debt is high, and this is normal", "Banks use deposits from customers to give loans. Deposits are debt. So the debt ratio is over 90%.", 18);
block(s, 6.8, 4.5, 5.9, 2.0, "Profit is rising, price is low", "ROE rose in both banks. A P/E near 5 means we pay about 5 TL for 1 TL of yearly profit.", 18);
foot(s, "Yearly reports 2024 and 2025. P/E: price on 14.12.2026 / profit per share in the last 12 months. Data: Yahoo Finance.");

s = slide("What Do the Ratios Tell Us?", "This chart compares return on equity in 2024 and 2025. NVIDIA is far ahead. The banks, ASELSAN, BİM and TÜPRAŞ earned a positive return. SpaceX and Intel had a loss in 2025. We bought them for future growth, so they are our risky choices.");
const od = [4, 8, 7, 1, 3, 2, 6, 5], RH = D.ratios[3];
tx(s, "Return on equity (net income / equity)", { x: 0.6, y: 1.35, w: 7.5, h: 0.35, fontSize: 16, bold: true, color: C.accent1 });
s.addChart("bar", [["2024", R4], ["2025", R5]].map(([n, t]) => ({ name: n, labels: od.map(c => RH[c]), values: od.map(c => +t[8][c].toFixed(8)) })), { ...AX, x: 0.5, y: 1.75, w: 7.7, h: 5.0, barDir: "col", chartColors: [C.accent2, C.accent1], barGapWidthPct: 18, showLegend: true, legendPos: "t", legendFontSize: 14, legendFontFace: "+mn-lt", legendColor: C.text1, dataLabelFontSize: 11, dataLabelFormatCode: "0.0%", catAxisLabelPos: "low", altText: "Column chart of return on equity in 2024 and 2025" });
[["Strong", "NVIDIA: best margins, very low debt."], ["Solid", "ASELSAN, TÜPRAŞ and BİM make a profit and can pay their interest. The banks earn about 18% on equity."], ["Risky", "SpaceX and Intel made a loss in 2025. We expect growth, but the risk is high."]].forEach(([h, t], i) => block(s, 8.5, [1.4, 3.05, 5.15][i], 4.2, [1.4, 1.85, 1.6][i], h, t));

// ---------- Item 5
section("5 – Ending portfolio");
const tag = s => { if (!FINAL) { s.addShape("roundRect", { x: 9.3, y: 0.52, w: 3.4, h: 0.55, rectRadius: 0.08, fill: { color: RED }, objectName: "Interim label" }); tx(s, "INTERIM: update on 28.12", { x: 9.3, y: 0.52, w: 3.4, h: 0.55, align: "center", valign: "middle", bold: true, color: C.background1, fontSize: 16 }); } };
const eEnd = E.findIndex(isTotal => isTotal[0] === "TOTAL PORTFOLIO VALUE"), up = ET[7] >= 0;
s = slide(`Ending Portfolio – ${eds}`, `This is the same table with the prices of ${eds}. We have the same quantities. Only the prices changed. The total value is ${f0(ET[5])} TL. So we ${up ? "earned" : "lost"} ${f0(Math.abs(ET[7]))} TL, or ${pc(Math.abs(ET[8]), 2)}.`); tag(s);
assetTable(s, E.slice(7, eEnd + 1), [hd("Investment", "left"), hd("%"), hd("Price"), hd("Quantity"), hd("Value (TL)"), hd("Gain / loss (TL)"), hd("Return")], r => [r[0], pc(r[1], 2), px(r), qty(r), f2(r[5]), sf0(r[7]), spc(r[8])], [3.5, 1.1, 1.4, 1.4, 1.9, 1.6, 1.2], true);
foot(s, `USD/TRY: ${D.ep.fx.toFixed(4)}. Treasury bill: present value at 40.65%. Deposit: interest earned until this date at 38.5% a year, before tax.`);

const items = E.slice(7, eEnd).filter(r => r[0] && r[5] != null && !r[0].startsWith("Total ") && !r[0].startsWith("TL cash")).sort((a, b) => b[8] - a[8]), sh = n => n.replace(" TRB061027T19", "").replace("time deposit", "deposit").replace(/ \(.*/, "");
const best = items[0], worst = items[items.length - 1];
s = slide(`Gain and Loss – ${eds}`, `Our portfolio was 7,000,000 TL at the start. It is now ${f0(ET[5])} TL. The best investment was ${sh(best[0])} with ${spc(best[8], 1)}. The weakest was ${sh(worst[0])} with ${spc(worst[8], 1)}. The assets did not move together. This shows why diversification is useful.`); tag(s);
tx(s, "Return of each asset in TL, from 14.12.2026", { x: 0.6, y: 1.35, w: 7.5, h: 0.35, fontSize: 16, bold: true, color: C.accent1 });
s.addChart("bar", [{ name: "Return", labels: items.map(r => sh(r[0])), values: items.map(r => +r[8].toFixed(8)) }], { ...AX, x: 0.5, y: 1.75, w: 7.7, h: 5.1, barDir: "bar", chartColors: items.map(r => r[8] < 0 ? RED : THEME.colors.accent3), invertedColors: [RED], valAxisMinVal: Math.min(0, worst[8]) - (best[8] - worst[8]) * 0.12, valAxisMaxVal: best[8] + (best[8] - worst[8]) * 0.12, barGapWidthPct: 40, showLegend: false, dataLabelFormatCode: "+0.0%;-0.0%;0.0%", catAxisLabelPos: "low", catAxisOrientation: "maxMin", altText: "Bar chart of the return of each asset" });
stat(s, 8.5, 1.4, 4.2, f0(ET[5]) + " TL", "ending value (beginning: 7,000,000 TL)"); stat(s, 8.5, 3.2, 4.2, spc(ET[8]), `${up ? "gain" : "loss"} of ${f0(Math.abs(ET[7]))} TL`, up ? C.accent3 : RED);
const cg = E.filter(r => r[0] && r[0].startsWith("Total ")).sort((a, b) => Math.abs(b[7]) - Math.abs(a[7])), nm = r => r[0].replace("Total ", "").replace(/ \((BIST|USD)\)/, "");
tx(s, bul([`Largest effect: ${nm(cg[0])}, ${sf0(cg[0][7])} TL`, `Best asset: ${sh(best[0])}, ${spc(best[8], 1)}`, `Weakest asset: ${sh(worst[0])}, ${spc(worst[8], 1)}`]), { x: 8.5, y: 5.1, w: 4.2, h: 1.6 });

// ---------- Item 6
section("6 – USD debt");
const G = D.debt, us = G.slice(7, 11), tot = find(G, "Total USD assets"), eU = find(E, "USD assets ($)")[5], eP = find(E, "USD assets / 30,000 $ debt")[5];
s = slide("How Will We Pay the 30,000 USD?", `On 14 December our dollar assets were 31,031 dollars. This is 103 percent of the debt. But only 11,711 dollars is cash. The rest is in US stocks. Before 6 May we will sell our US stocks. They are already in dollars, so we do not need to change TL. On ${eds} our dollar assets were ${f0(eU)} dollars.`);
table(s, [[hd("USD assets, 14.12.2026", "left"), hd("Value ($)"), hd("% of debt")], ...us.map(r => [r[0].replace(/ \(.*/, ""), al(f0(r[3])), al(pc(r[4]))]), [{ text: "Total", options: { bold: true } }, al(f0(tot[3]), 1), al(pc(tot[4]), 1)]], { x: 0.6, y: 1.5, w: 5.9, colW: [3.1, 1.4, 1.4], rowH: 0.5, fontSize: 16 });
stat(s, 0.6, 4.95, 5.9, `${f0(eU)} $ (${pc(eP, 0)})`, `USD assets on ${eds}${FINAL ? "" : " (interim)"}`, C.accent3);
[["Do we have enough USD now?", "On paper, yes: 103% of the debt. But only 39% is in the USD account."], ["Which security will we sell?", "NVIDIA, SpaceX and Intel, before 06.05.2027. They are already in USD."], ["Will we buy USD later?", "Only if US stocks fall more than 5.3%. Then we use the TL deposit to buy USD."]].forEach(([h, t], i) => block(s, 6.8, 1.5 + i * 1.75, 5.9, 1.55, h, t));

const sc = G.filter(r => typeof r[0] === "number" && r[0] < 1 && r[4] != null), bk = find(G, "TL time deposit (32 days)");
s = slide("What If US Stocks Fall?", "This is our risk. We tested five cases. If US stocks fall 10 percent, we need 901 dollars more. If they fall 30 percent, we need 4,765 dollars more. Our TL deposit is worth about 9,759 dollars. So it covers even the worst case here.");
table(s, [[hd("US stocks change", "left"), hd("Total USD ($)"), hd("Surplus / shortfall ($)"), hd("TL needed to buy USD")], ...sc.map(r => [{ text: r[0] ? spc(r[0], 0) : "0%", options: { bold: true } }, al(f0(r[2])), { text: sf0(r[3]), options: { align: "right", bold: true, color: r[3] < 0 ? RED : GRN } }, al(f0(r[4]))])], { x: 0.6, y: 1.5, w: 12.1, colW: [3.1, 3, 3, 3], rowH: 0.52, fontSize: 16 });
stat(s, 0.6, 4.95, 3.9, f0(bk[1]) + " TL", "TL deposit, our backup"); tx(s, "=", { x: 4.5, y: 4.95, w: 0.6, h: 1.6, align: "center", valign: "middle", fontSize: 32, bold: true });
stat(s, 5.1, 4.95, 3.4, f0(bk[3]) + " $", "at 51.23 TL per dollar", C.accent3);
tx(s, `In the worst case we need ${f0(-sc[0][3])} $. The deposit covers this. It is enough until 1 dollar costs about ${Math.floor(500000 / -sc[0][3])} TL.`, { x: 8.9, y: 4.95, w: 3.8, h: 1.6, fontSize: 18, valign: "middle" });
foot(s, "Calculated with the prices of 14.12.2026. The interest on the deposit is not included.");

s = slide("Our Future Expectations", "We expect the dollar to rise. This is why we hold dollars now. We keep gold and silver for protection. We expect our stocks to rise. If US stocks rise, we will have more dollars than we need. If we are wrong, the deposit is our backup.");
[["USD", "We expect the USD to rise against the TL. We already hold USD, so a higher rate does not hurt our plan."], ["Gold and silver", "We keep them for protection, not for quick profit. We do not need to sell them for the debt."],
 ["Stocks", "We expect our stocks to rise. If US stocks rise, we will have more USD than the debt."], ["If we are wrong", "The TL deposit covers the gap even if US stocks fall 30%. The treasury bill continues until 06.10.2027."]].forEach(([h, t], i) => block(s, 0.6 + (i % 2) * 6.2, 1.5 + Math.floor(i / 2) * 2.6, 5.9, 2.35, h, t, 20));

section("Conclusion");
s = p.addSlide({ masterName: "DARK", sectionTitle: sec }); s.addText("Conclusion", { placeholder: "title" });
s.addText(["We divided 7,000,000 TL between a bill, a deposit, USD, gold, silver and 8 stocks.", `Our profile is between conservative and balanced. Average stock beta: ${A("Stock portfolio average").toFixed(2)}.`, `On ${eds} the portfolio is worth ${f0(ET[5])} TL (${spc(ET[8])}).${FINAL ? "" : " [INTERIM]"}`, "We will pay the 30,000 USD with our USD account and our US stocks. The TL deposit is our backup."].map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < 3, paraSpaceAfter: 14 } })), { placeholder: "body" });
s.addNotes("To sum up: we diversified, we measured the risk, and we have a plan for the debt. Thank you for listening. Do you have any questions?");

section("Appendix");
s = slide("Appendix: Why 10,768.57 TL in Cash?", "Use this slide only if the professor asks. We planned round amounts. We can only buy whole shares. For example, 300,000 TL buys 846.26 ASELSAN shares, so we bought 846. The small amounts left add up to 10,768.57 TL. It is only 0.15 percent of the portfolio.");
const plan = [2e6, 6e5, 1e6, 4e5, 3e5, 3e5, 3e5, 3e5, 3e5, 3e5, 3e5, 4e5], bi = D.begin.slice(6, bEnd).filter(r => r[0] && r[5] != null && !r[0].startsWith("Total") && !/deposit|cash/.test(r[0]));
table(s, [[hd("Asset", "left"), hd("Plan (TL)"), hd("Bought (TL)"), hd("Left (TL)")], ...bi.map((r, i) => [sh(r[0]), al(f0(plan[i])), al(f2(r[5])), al(f2(plan[i] - r[5]))]), [{ text: "Total left", options: { bold: true } }, "", "", al(f2(bi.reduce((a, r, i) => a + plan[i] - r[5], 0)), 1)]], { x: 0.6, y: 1.4, w: 7.4, colW: [2.6, 1.5, 1.8, 1.5], rowH: 0.375, fontSize: 14 });
block(s, 8.4, 1.4, 4.3, 4.6, "Explanation", bul(["We planned round TL amounts.", "300,000 / 7,000,000 = 4.29%, so the percentages are not round.", "300,000 TL buys 846.26 ASELSAN shares. We bought 846.", "The money left is our cash: 0.15% of the portfolio."]), 18);

s = slide("Sources", "These are our sources.");
const src = [["Prices, index data, financial statements", "Yahoo Finance"], ["Risk, beta, diversification, interest rates", "Financial Management course slides (weeks 2, 6, 8, 9–10)"], ["Ratio formulas", "Gitman and Zutter, Principles of Managerial Finance (course textbook)"], ["Turkish policy rate and inflation", "CBRT decision of 10.12.2026; Daily Sabah"], ["US interest rate", "Federal Reserve statement of 09.12.2026"], ["ASELSAN", "Hürriyet Daily News; Asia Pacific Defence Reporter (Q3 2026)"], ["TÜPRAŞ", "KAP; QNB Invest (Q3 2026)"], ["BİM", "Foreks; QNB Invest (Q3 2026)"], ["Yapı Kredi and Akbank", "Bloomberg HT; Hisse.net (Q3 2026)"], ["NVIDIA, SpaceX, Intel", "NVIDIA press release (17.11.2026); Pulse 2.0 (Q3 2026); Business Wire (29.10.2026)"]];
table(s, [[hd("Information", "left"), hd("Source", "left")], ...src], { x: 0.6, y: 1.4, w: 12.1, colW: [4.5, 7.6], rowH: 0.45, fontSize: 14 });

const applyThemePath = (() => { const r = "/root/.claude/skills/synced"; for (const d of fs.existsSync(r) ? fs.readdirSync(r) : []) { const f = path.join(r, d, "pptx/scripts/apply_theme.js"); if (fs.existsSync(f)) return f; } throw new Error("pptx skill not found"); })();
(async () => { await p.writeFile({ fileName: OUT }); await require(applyThemePath).applyTheme(OUT, THEME); console.log("deck saved"); })();
