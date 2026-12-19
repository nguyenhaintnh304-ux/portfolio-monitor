const fs = require('fs'), vm = require('vm'), assert = require('node:assert/strict');
const context = {Date, Utilities: {formatDate: d => new Intl.DateTimeFormat('en-CA', {
  timeZone: 'Asia/Ho_Chi_Minh', year: 'numeric', month: '2-digit', day: '2-digit'
}).format(d)}};
vm.createContext(context);
vm.runInContext(fs.readFileSync(require('node:path').join(__dirname, '../Code.gs'), 'utf8'), context);
const tx = (day, total) => [1, new Date(day+'T00:00:00+07:00'), 'buy', 'FPT', 'FPT', 'STOCK', 'TCBS', 100, 0, 0, total];
const price = (day, close) => ({asset_code: 'FPT', price_date: new Date(day+'T00:00:00+07:00'), close_vnd: close, source_url: 'https://example.org/FPT'});
const trades = [tx('2026-09-15', 1000)];
const history = [price('2026-09-30', 12), price('2026-10-01', 13), price('2026-10-30', 15)];
let r = context.pimsBuildMtd(trades, [], history, '2026-11-01');
assert.equal(r.start, '2026-10-01'); assert.equal(r.end, '2026-10-30');
assert.equal(r.points.length, 30); assert.equal(r.points[0].pnl, 300);
assert.equal(r.points.at(-1).pnl, 500); assert.equal(r.baselinePnl, 200);
assert.match(r.note, /2026-11/); assert.match(r.note, /2026-10/);
// A trade in the new month must never leak into the prior month's series.
r = context.pimsBuildMtd([...trades, tx('2026-11-01', 1600)], [], history, '2026-11-01');
assert.equal(r.points.at(-1).pnl, 500);
// Before the first new-month close, keep the prior month; then switch automatically.
r = context.pimsBuildMtd(trades, [], history, '2026-11-02');
assert.equal(r.start, '2026-10-01');
r = context.pimsBuildMtd(trades, [], [...history, price('2026-11-02', 16)], '2026-11-02');
assert.equal(r.start, '2026-11-01'); assert.equal(r.end, '2026-11-02');
assert.equal(r.points[0].pnl, 500); assert.equal(r.points.at(-1).pnl, 600);
assert.equal(r.baselinePnl, 500);
// Year rollover follows the same rule; future and invalid quotes do not select a month.
r = context.pimsBuildMtd(trades, [], [price('2026-12-31', 17), price('2027-01-04', 18)], '2027-01-01');
assert.equal(r.start, '2026-12-01'); assert.equal(r.end, '2026-12-31');
r = context.pimsBuildMtd(trades, [], [], '2026-11-01');
assert.equal(r.end, null); assert.equal(r.points.length, 0);
assert.match(r.note, /Chưa có lịch sử/);
console.log('PASS: month/year rollover, historical PnL, no future trades/quotes, automatic new-month switch, empty history.');
