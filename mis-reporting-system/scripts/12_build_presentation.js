// Builds the 12-slide management presentation from 05_Business_Analysis/findings.json
const path = require('path'), fs = require('fs');
const pptxgen = require('pptxgenjs');
const ROOT = path.resolve(__dirname, '..');
const J = JSON.parse(fs.readFileSync(path.join(ROOT, '05_Business_Analysis', 'findings.json')));
const T = J.totals, O = J.opportunities;
const THEME = { name: 'NovaTech', headFontFace: 'Cambria', bodyFontFace: 'Calibri', colors: { dk1: '1B1F2A', lt1: 'FFFFFF', dk2: '14213D', lt2: 'EEF3F6',
  accent1: '0F7C8C', accent2: 'E8A33D', accent3: '14213D', accent4: 'C0504D', accent5: '6AA84F', accent6: '8497B0', hlink: '0F7C8C', folHlink: '5B3A8E' } };
const pres = new pptxgen(); pres.layout = 'LAYOUT_WIDE'; pres.theme = { headFontFace: 'Cambria', bodyFontFace: 'Calibri' };
pres.title = 'NovaTech MIS Management Report';
// theme colours need the optional helper; without it the same colours are written directly
const k = THEME.colors;
const C = process.env.APPLY_THEME ? pres.SchemeColor : { text1: k.dk1, text2: k.dk2, background1: k.lt1, background2: k.lt2, accent1: k.accent1, accent2: k.accent2, accent4: k.accent4, accent6: k.accent6 };
const title = (color) => ({ placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 0.35, w: 12.1, h: 0.85, fontSize: 30, bold: true, color, align: 'left', valign: 'middle', margin: 0 } } });
pres.defineSlideMaster({ title: 'Cover', background: { color: THEME.colors.dk2 }, objects: [
  { placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 1.7, w: 11.7, h: 2.2, fontSize: 42, bold: true, color: C.background1, align: 'left', valign: 'bottom', margin: 0 } } }] });
pres.defineSlideMaster({ title: 'Content', background: { color: 'FFFFFF' }, slideNumber: { x: 12.4, y: 6.95, fontSize: 10, color: C.accent6 },
  objects: [title(C.text2), { text: { text: 'NovaTech Solutions | FY 2025-26 | Simulated data', options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 10, color: C.accent6, margin: 0 } } }] });
pres.defineSlideMaster({ title: 'Closing', background: { color: THEME.colors.dk2 }, objects: [title(C.background1)] });

const cr = v => `₹${(v / 1e7).toFixed(2)} Cr`, lk = v => `${v < 0 ? "-" : ""}₹${Math.abs(v / 1e5).toFixed(1)} L`, pc = v => `${(v * 100).toFixed(1)}%`;
const NAMES = { '04': 'Apr', '05': 'May', '06': 'Jun', '07': 'Jul', '08': 'Aug', '09': 'Sep', '10': 'Oct', '11': 'Nov', '12': 'Dec', '01': 'Jan', '02': 'Feb', '03': 'Mar' };
const labels = J.months.map(m => NAMES[m.m.slice(5)]);
const text = (s, t, o) => s.addText(t, Object.assign({ isTextBox: true, margin: 0, color: C.text1, fontSize: 16, valign: 'top' }, o));
const card = (s, x, y, w, h, fill) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill || C.background2 }, line: { type: 'none' } });
const bullets = (s, items, x, y, w, h, size) => text(s, items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })), { x, y, w, h, fontSize: size || 16, paraSpaceAfter: 10 });
const stat = (s, x, y, w, value, label) => { card(s, x, y, w, 1.35); text(s, value, { x: x + 0.15, y: y + 0.12, w: w - 0.3, h: 0.7, fontSize: 30, bold: true, color: C.accent1, fontFace: '+mj-lt' });
  text(s, label, { x: x + 0.15, y: y + 0.85, w: w - 0.3, h: 0.35, fontSize: 14, color: C.text2 }); };
const circle = (s, x, y, n) => s.addText(String(n), { shape: pres.shapes.OVAL, x, y, w: 0.55, h: 0.55, fill: { color: C.accent1 }, color: C.background1, fontSize: 16, bold: true, align: 'center', valign: 'middle', margin: 0 });
const rows = (s, items, x, y, w, gap) => items.forEach(([h, b], i) => { const yy = y + i * gap; circle(s, x, yy, i + 1);
  text(s, h, { x: x + 0.75, y: yy, w: w - 0.75, h: 0.32, fontSize: 18, bold: true, color: C.text2 }); text(s, b, { x: x + 0.75, y: yy + 0.34, w: w - 0.75, h: gap - 0.45, fontSize: 14 }); });
const table = (s, data, x, y, w, colW, size) => s.addTable(data.map((r, i) => r.map(v => ({ text: String(v), options: i === 0 ? { bold: true, color: C.background1, fill: { color: C.text2 } } : {} }))),
  { x, y, w, colW, fontSize: size || 13, color: C.text1, border: { type: 'solid', pt: 0.5, color: 'BFC9D4' }, rowH: 0.34, valign: 'middle' });
const axis = () => ({ catAxisLabelColor: '1B1F2A', valAxisLabelColor: '1B1F2A', catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt',
  valGridLine: { color: 'DDE3EA', size: 0.5 }, catGridLine: { style: 'none' }, showTitle: true, titleColor: '14213D', titleFontSize: 14, titleFontFace: '+mn-lt', dataLabelFontSize: 10, dataLabelFontFace: '+mn-lt' });
let section = '';
const sec = n => { section = n; pres.addSection({ title: n }); };
const slide = (t, master, note) => { const s = pres.addSlide({ masterName: master || 'Content', sectionTitle: section }); s.addText(t, { placeholder: 'title' }); s.addNotes(note); return s; };
const best = J.months.reduce((a, b) => b.revenue > a.revenue ? b : a), worst = J.months.reduce((a, b) => b.revenue < a.revenue ? b : a);
const E = J.employees, D = J.departments, low = E.filter(e => e.ach < 0.8);

sec('Background');
let s = slide('Integrated Sales & Business Operations MIS Reporting System', 'Cover', 'This project turns raw sales, target and expense records into management reports. The company and data are simulated for portfolio practice.');
text(s, 'Management report, April 2025 to March 2026\nNovaTech Solutions (simulated company and data)\nPresented by: [Your Name], MIS Executive (practice project)', { x: 0.8, y: 4.3, w: 11, h: 1.5, fontSize: 18, color: C.background2, paraSpaceAfter: 6 });

s = slide('Company background', 'Content', 'NovaTech is a fictional IT products and services company created for this project.');
text(s, 'NovaTech Solutions sells IT hardware, networking equipment, software and services to business, government, education and individual customers.', { x: 0.6, y: 1.55, w: 12, h: 0.8, fontSize: 20 });
[['30', 'employees, 22 of them in sales'], ['4', 'sales departments, plus 4 support'], ['5', 'sales regions'], ['12', 'products in 5 categories']].forEach((v, i) => stat(s, 0.6 + i * 3.1, 2.7, 2.8, v[0], v[1]));
table(s, [['Sales department', 'People', 'FY target'], ...D.map(d => [d.department_name, d.people, cr(d.target)])], 0.6, 4.55, 12.1, [6.1, 3, 3], 14);

s = slide('Business problem', 'Content', 'The problem is both data quality and the lack of one agreed set of numbers.');
rows(s, [['Unreliable raw data', 'The sales export has duplicates, missing values, mixed date formats and invalid records.'], ['Slow manual reporting', 'Daily, weekly and monthly figures need to be rebuilt each time.'],
  ['No single view of performance', 'Sales, targets and expenses sit in separate files, so profit and achievement are hard to see.'], ['Late action', 'Weak months and low performers are noticed after the period has closed.']], 0.6, 1.6, 7.4, 1.28);
card(s, 8.6, 1.6, 4.1, 4.9);
text(s, '1,245', { x: 8.95, y: 2.0, w: 3.4, h: 0.9, fontSize: 54, bold: true, color: C.accent1, fontFace: '+mj-lt' });
text(s, 'rows in the raw sales export', { x: 8.95, y: 2.95, w: 3.4, h: 0.4 });
text(s, '45', { x: 8.95, y: 3.9, w: 3.4, h: 0.9, fontSize: 54, bold: true, color: C.accent4, fontFace: '+mj-lt' });
text(s, 'duplicate or unusable rows that would have distorted the totals', { x: 8.95, y: 4.85, w: 3.4, h: 0.8 });

s = slide('Project objectives', 'Content', 'Each objective maps to one of the deliverables.');
rows(s, [['One clean dataset', 'Apply written cleaning rules and reconcile record counts.'], ['Automated reporting', 'Daily, weekly and monthly reports driven by Excel formulas and SQL.'], ['Performance tracking', 'Achievement by employee, department and month.']], 0.6, 1.75, 6, 1.5);
[['Profit visibility', 'Monthly profit and loss from sales, cost and expense records.'], ['Actionable advice', 'Recommendations with evidence, owner and measure.'], ['Consistent numbers', 'Excel and MySQL agree on the same totals.']].forEach(([h, b], i) => {
  const y = 1.75 + i * 1.5; circle(s, 6.9, y, i + 4); text(s, h, { x: 7.65, y, w: 5, h: 0.32, fontSize: 18, bold: true, color: C.text2 }); text(s, b, { x: 7.65, y: y + 0.34, w: 5, h: 0.9, fontSize: 14 }); });

s = slide('Dataset overview', 'Content', 'Tables are linked by ID columns. Revenue is quantity times unit price less discount.');
table(s, [['Table', 'Records', 'Primary key', 'Linked to'], ['Sales transactions', '1,200', 'transaction_id', 'employees, products, regions'], ['Monthly targets', '264', 'target_id', 'employees'], ['Expenses', '240', 'expense_id', 'departments'],
  ['Employees', '30', 'employee_id', 'departments, regions'], ['Products', '12', 'product_id', ''], ['Departments', '8', 'department_id', ''], ['Regions', '5', 'region_id', '']], 0.6, 1.6, 8.4, [2.4, 1.1, 1.9, 3], 14);
stat(s, 9.4, 1.6, 3.3, cr(T.revenue), 'revenue in 12 months'); stat(s, 9.4, 3.15, 3.3, T.quantity.toLocaleString('en-IN'), 'units sold'); stat(s, 9.4, 4.7, 3.3, cr(T.opex), 'operating expenses');

sec('Method');
s = slide('Excel reporting methodology', 'Content', 'Raw data is never overwritten. All report sheets calculate from Cleaned_Data.');
[['1. Raw data', 'Original export kept unchanged, with audit flags for every row.'], ['2. Clean', 'Remove duplicates, reject invalid rows, fill recoverable values.'], ['3. Calculate', 'Lookups add names; formulas add revenue, cost and month.'], ['4. Report', 'SUMIFS and COUNTIFS build the report sheets and pivots.']].forEach(([h, b], i) => {
  const x = 0.6 + i * 3.1; card(s, x, 1.65, 2.8, 2.2); text(s, h, { x: x + 0.18, y: 1.85, w: 2.45, h: 0.4, fontSize: 18, bold: true, color: C.accent1 }); text(s, b, { x: x + 0.18, y: 2.45, w: 2.45, h: 1.25, fontSize: 14 });
  if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.82, y: 2.6, w: 0.26, h: 0.3, fill: { color: C.accent2 }, line: { type: 'none' } }); });
table(s, [['Excel feature', 'Where it is used'], ['XLOOKUP, VLOOKUP, INDEX and MATCH', 'Names, departments and selected-month KPIs'], ['SUMIFS, COUNTIFS', 'Daily, weekly, monthly, product and region totals'], ['IF, nested IF, IFERROR', 'Audit status, achievement status, performer category'], ['Pivot tables and charts', 'Revenue by product, region and department'], ['Validation and conditional formatting', 'Drop-downs, status colours, data bars']], 0.6, 4.3, 12.1, [4.6, 7.5]);

sec('Results');
s = slide(`Sales peaked in March and fell lowest in January`, 'Content', `Revenue was ${cr(best.revenue)} in ${NAMES[best.m.slice(5)]} and ${cr(worst.revenue)} in ${NAMES[worst.m.slice(5)]}. With one year of data we cannot call this a seasonal pattern.`);
s.addChart(pres.charts.BAR, [{ name: 'Revenue (₹ lakh)', labels, values: J.months.map(m => +(m.revenue / 1e5).toFixed(1)) }], Object.assign(axis(), { x: 0.5, y: 1.45, w: 8.8, h: 5.3, barDir: 'col', chartColors: ['0F7C8C'], title: 'Monthly revenue (₹ lakh)', showValue: true, dataLabelFormatCode: '0', dataLabelPosition: 'outEnd', showLegend: false }));
stat(s, 9.6, 1.6, 3.1, cr(T.revenue), 'full-year revenue'); stat(s, 9.6, 3.15, 3.1, pc(J.half.H2.revenue / J.half.H1.revenue - 1), 'second half over first half'); stat(s, 9.6, 4.7, 3.1, pc(J.products[0].share), 'from business laptops alone');

s = slide(`${low.length} of ${E.length} salespeople are below 80% of annual target`, 'Content', `Vikram Singh leads on revenue; Neha Sharma leads on achievement. The review list is a prompt for coaching, not a judgement on its own.`);
const sorted = [...E].sort((a, b) => a.ach - b.ach);
s.addChart(pres.charts.BAR, [{ name: 'Achievement %', labels: sorted.map(e => e.employee_name), values: sorted.map(e => +(e.ach * 100).toFixed(0)) }], Object.assign(axis(), { x: 0.5, y: 1.35, w: 7.4, h: 5.55, barDir: 'bar', catAxisLabelFontSize: 10, chartColors: ['0F7C8C'], title: 'Annual target achievement (%)', showValue: true, dataLabelPosition: 'outEnd', showLegend: false }));
table(s, [['Top 3 by achievement', 'Achieved', 'Revenue'], ...E.slice(0, 3).map(e => [e.employee_name, pc(e.ach), lk(e.revenue)])], 8.2, 1.55, 4.5, [2.2, 1.1, 1.2]);
table(s, [['Below 80%', 'Achieved', 'Revenue'], ...[...low].sort((a, b) => a.ach - b.ach).map(e => [e.employee_name, pc(e.ach), lk(e.revenue)])], 8.2, 3.3, 4.5, [2.2, 1.1, 1.2]);

s = slide(`Sales reached ${pc(T.ach)} of target; only Enterprise Sales achieved`, 'Content', `The company met the monthly target in ${J.months.filter(m => m.ach >= 1).length} of 12 months.`);
s.addChart(pres.charts.BAR, [{ name: 'Target', labels, values: J.months.map(m => +(m.target / 1e5).toFixed(1)) }, { name: 'Actual', labels, values: J.months.map(m => +(m.revenue / 1e5).toFixed(1)) }],
  Object.assign(axis(), { x: 0.5, y: 1.4, w: 12.3, h: 3.25, barDir: 'col', chartColors: ['8497B0', '0F7C8C'], title: 'Monthly target and actual (₹ lakh)', showLegend: true, legendPos: 'r', legendFontSize: 12 }));
table(s, [['Department', 'Target', 'Actual', 'Achievement', 'Gap', 'Months missed'], ...D.map(d => [d.department_name, cr(d.target), cr(d.revenue), pc(d.ach), lk(d.gap), `${d.months_missed} of 12`])], 0.6, 4.95, 12.1, [3.1, 1.8, 1.8, 1.8, 1.8, 1.8]);

s = slide(`Net profit was ${cr(T.net)}, a thin ${pc(T.nm)} margin`, 'Content', `Profit is before tax, interest and depreciation. January made a loss because sales were below the level needed to cover expenses.`);
s.addChart(pres.charts.BAR, [{ name: 'Net profit (₹ lakh)', labels, values: J.months.map(m => +(m.net / 1e5).toFixed(1)) }], Object.assign(axis(), { x: 0.5, y: 1.4, w: 8, h: 3.4, barDir: 'col', chartColors: ['0F7C8C'], invertedColors: ['C0504D'], title: 'Monthly net profit (₹ lakh)', showValue: true, dataLabelFormatCode: '0.0', dataLabelPosition: 'outEnd', showLegend: false, catAxisLabelPos: 'low' }));
table(s, [['Profit and loss', 'FY 2025-26'], ['Revenue', cr(T.revenue)], ['Cost of goods sold', cr(T.cogs)], ['Gross profit', cr(T.gross_profit)], ['Operating expenses', cr(T.opex)], ['Net profit', cr(T.net)], ['Gross margin', pc(T.gm)]], 8.9, 1.55, 3.8, [2.3, 1.5]);
table(s, [['Largest expenses', 'Amount', 'Share of expenses'], ...J.expenses.slice(0, 4).map(e => [e.category, lk(e.amount), pc(e.amount / T.opex)])], 0.6, 5.0, 12.1, [6.1, 3, 3]);

sec('Actions');
s = slide('Business recommendations', 'Content', 'The rupee figures are what-if arithmetic, not forecasts. Discount saving assumes no sales are lost.');
table(s, [['Action', 'Evidence', 'Possible value', 'Owner'],
  ['90-day plan for those below 80%', `${low.length} of ${E.length} salespeople`, `${lk(O.lift_low_to_80_gp)} gross profit`, 'Sales Managers'],
  ['Approve discounts above 5%', `Margin ${pc(J.discounts[0].margin)} at 0%, ${pc(J.discounts[J.discounts.length - 1].margin)} at 10%`, `Up to ${lk(O.discount_1pt)} per point`, 'Sales and Finance'],
  ['Bundle software and services', 'Software and services margins are far above hardware', `${lk(O.software_services_5pct_gp)} at a 5% mix shift`, 'Product and Sales'],
  ['Review Online and Retail pipelines', 'Missed target in most months', 'Close the department gaps', 'Department Heads'],
  ['Plan ahead for weak months', `About ${cr(T.opex / 12 / T.gm)} monthly sales needed to break even`, 'Avoid loss months', 'Sales and Finance'],
  ['Fix data entry at source', '45 of 1,245 rows unusable or duplicated', 'Reliable reports', 'MIS and IT']], 0.6, 1.6, 12.1, [3.5, 4.3, 2.6, 1.7], 14);

s = slide('Conclusion and next steps', 'Closing', 'Close by asking management to agree the first two actions.');
[['What was built', 'A clean dataset, an Excel MIS workbook, a MySQL database, 12 monthly reports and this review.'], ['What it shows', `Sales at ${pc(T.ach)} of target and a ${pc(T.nm)} net margin, with three sales departments short of target.`], ['Decide now', 'Approve the discount rule and start the 90-day improvement plan.'], ['Review next', 'Check achievement, discount % and break-even monthly from the same reports.']].forEach(([h, b], i) => {
  const x = 0.6 + (i % 2) * 6.2, y = 1.7 + Math.floor(i / 2) * 2.35; card(s, x, y, 5.9, 2.05, C.background1);
  text(s, h, { x: x + 0.3, y: y + 0.25, w: 5.3, h: 0.4, fontSize: 20, bold: true, color: C.accent1 }); text(s, b, { x: x + 0.3, y: y + 0.8, w: 5.3, h: 1.05, fontSize: 16 }); });
text(s, 'Thank you. Questions?', { x: 0.6, y: 6.55, w: 8, h: 0.45, fontSize: 20, color: C.background1 });

const out = path.join(ROOT, '06_Presentation', 'NovaTech_Management_Report.pptx');
pres.writeFile({ fileName: out }).then(async () => {
  // optional: writes the colour theme into the file when the helper is available
  if (process.env.APPLY_THEME) await require(process.env.APPLY_THEME).applyTheme(out, THEME);
  // remove empty folder entries, which some cloud editors refuse to open
  const JSZip = require(require.resolve('jszip', { paths: [path.dirname(require.resolve('pptxgenjs'))] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(out));
  Object.keys(zip.files).filter(n => zip.files[n].dir).forEach(n => delete zip.files[n]);
  fs.writeFileSync(out, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log('saved', out);
});
