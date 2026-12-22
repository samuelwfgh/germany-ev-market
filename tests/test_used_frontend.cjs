const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const html=fs.readFileSync('index.html','utf8');
const source=html.slice(html.indexOf('function normaliseUsedData('),html.indexOf('function normaliseRoadJSON('));
const {normaliseUsedData,contiguousSegments,usedSummary}=vm.runInThisContext(source+'\n;({normaliseUsedData,contiguousSegments,usedSummary})');
const dataset={
  coverage_start:'202601', expected_through:'202603',
  month_status:{202601:{total:'validated',split:'validated'},202602:{total:'missing',split:'missing'},202603:{total:'validated',split:'invalidated'}},
  market_totals:[{ym:'202601',Used:500000,New:250000},{ym:'202603',Used:520000,New:null}],
  drivetrain_shares:[{ym:'202601',total:100,denominator:500000,BatteryElectric:5},{ym:'202603',total:100,denominator:530000,BatteryElectric:6}]
};
test('missing months and invalidated splits are blank; null new is not zero',()=>{
  const {market,shares}=normaliseUsedData(dataset);
  assert.deepEqual(market.map(r=>r.Used),[500000,null,520000]);
  assert.deepEqual(market.map(r=>r.New),[250000,null,null]);
  assert.deepEqual(shares.map(r=>r.total),[100,null,null]);
  assert.deepEqual(contiguousSegments(market,r=>Number.isFinite(r.Used)),[[0],[2]]);
});
test('incomplete YTD and unavailable ratio are N/A',()=>{
  const {market,shares}=normaliseUsedData(dataset);
  const s=usedSummary(market,shares);
  assert.equal(s.ytd,null);
  assert.equal(s.ratio,null);
  assert.equal(s.detailed.ym,'202601');
});
test('year boundaries and a retained reconciled split',()=>{
  const data=normaliseUsedData({coverage_start:'202612',expected_through:'202701',
    month_status:{202612:{total:'validated',split:'validated'},202701:{total:'retained',split:'retained'}},
    market_totals:[{ym:'202612',Used:500000,New:250000},{ym:'202701',Used:540000,New:270000}],
    drivetrain_shares:[{ym:'202701',total:100,denominator:540000,BatteryElectric:5}]});
  const s=usedSummary(data.market,data.shares);
  assert.equal(s.ytd,540000);assert.equal(s.ratio,2);assert.equal(s.detailed.splitStatus,'retained');
});
test('empty source does not revive historical fallback',()=>{
  assert.deepEqual(normaliseUsedData({}),{market:[],shares:[]});
});

const chargeSource=html.slice(html.indexOf('function normaliseChargingJSON('),html.indexOf('function updateRoadFuelCard('));
const chargeScaleSource=html.slice(html.indexOf('function chargingTimeScale('),html.indexOf('function chargingStackedChart('));
const {normaliseCharge,scale}=vm.runInThisContext(`
  (()=>{let CHARGING_DATA=[];
    ${chargeSource}
    ${chargeScaleSource}
    return {normaliseCharge:j=>{normaliseChargingJSON(j);return CHARGING_DATA},scale:chargingTimeScale};
  })()
`);
test('charging rejects null counts, sorts real dates, preserves missing power',()=>{
  const rows=normaliseCharge({rows:[
    {date:'2026-11-01',normal:160783,fast:59109,power_mw:9818.99},
    {date:'2017-01-01',normal:6079,fast:665,power_mw:null},
    {date:'2026-01-01',normal:null,fast:1000}
  ]});
  assert.deepEqual(rows.map(r=>r.date),['2017-01-01','2026-11-01']);
  assert.equal(rows[0].power_mw,null);
  assert.equal(rows[1].normal+rows[1].fast,219892);
});
test('charging chart spaces snapshots by their true dates',()=>{
  const dates=['2026-01-01','2026-10-01','2026-11-01'].map(date=>({date,label:date}));
  const {x}=scale(dates,{m:{l:50},iw:600});
  assert.ok(x(1)-x(0)>8*(x(2)-x(1)));
});
