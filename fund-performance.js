// forecast_funds.js
// Usage: node forecast_funds.js /path/to/folder [riskFreeRate]
// Example: node forecast_funds.js ./fund_excels 0.02

const fs = require('fs');
const path = require('path');
const glob = require('glob');
const XLSX = require('xlsx');
const { createObjectCsvWriter } = require('csv-writer');
const _ = require('lodash');

const folder ="./funds";
const riskFreeRate = parseFloat(process.argv[3] || '0.02'); // annual risk-free rate (e.g. 0.02 => 2%)

// Config
const sims = 3000;         // Monte Carlo paths per fund (increase for smoother results)
const years = 15;
const periodsPerYear = 12; // monthly
const periods = years * periodsPerYear;

// Helpers
function readExcelFile(filepath) {
  const wb = XLSX.readFile(filepath);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(sheet, { raw: true });
  // Expect columns: label (date string) and nav (number)
  return data.map(r => ({
    date: new Date(r.label || r.Date || r.date),
    nav: parseFloat(r.nav ?? r.NAV ?? r.Value ?? r.value)
  })).filter(r => r.date instanceof Date && !isNaN(r.date) && isFinite(r.nav));
}

function toMonthlySeries(rows) {
  // aggregate by month (choose last available NAV in month)
  const byMonth = {};
  rows.forEach(r => {
    const key = `${r.date.getFullYear()}-${String(r.date.getMonth()+1).padStart(2,'0')}`;
    if (!byMonth[key] || byMonth[key].date < r.date) {
      byMonth[key] = r;
    }
  });
  const sortedKeys = Object.keys(byMonth).sort();
  return sortedKeys.map(k => ({ date: byMonth[k].date, nav: byMonth[k].nav }));
}

function pct(x) { return (x * 100); }

function mean(arr) {
  if (!arr.length) return NaN;
  return arr.reduce((a,b)=>a+b,0)/arr.length;
}

function std(arr) {
  if (arr.length <=1) return 0;
  const m = mean(arr);
  const v = arr.reduce((s,x)=>s + (x-m)*(x-m),0) / (arr.length - 1);
  return Math.sqrt(v);
}

function maxDrawdown(series) {
  // series: array of navs in time order
  let peak = -Infinity;
  let maxDD = 0;
  series.forEach(v => {
    if (v > peak) peak = v;
    const dd = (peak - v) / peak;
    if (dd > maxDD) maxDD = dd;
  });
  return maxDD; // fraction e.g. 0.3 for 30%
}

function geometricCAGR(startValue, endValue, years) {
  if (startValue <= 0 || endValue <= 0) return NaN;
  return Math.pow(endValue / startValue, 1/years) - 1;
}

// Monte Carlo GBM using monthly log-returns
function simulateGBM(startNav, muMonthly, sigmaMonthly, periods, sims) {
  // muMonthly = mean(log returns), sigmaMonthly = std(log returns)
  const drift = muMonthly - 0.5 * sigmaMonthly * sigmaMonthly;
  const results = new Array(sims);
  for (let s=0; s<sims; s++) {
    let price = startNav;
    for (let t=0; t<periods; t++) {
      const z = randNormal();
      const factor = Math.exp(drift + sigmaMonthly * z);
      price = price * factor;
    }
    results[s] = price;
  }
  return results;
}

// Box-Muller
function randNormal() {
  let u = 0, v = 0;
  while(u === 0) u = Math.random();
  while(v === 0) v = Math.random();
  return Math.sqrt(-2.0 * Math.log(u)) * Math.cos(2.0 * Math.PI * v);
}

function percentile(arr, p) {
  if (!arr.length) return NaN;
  const a = arr.slice().sort((x,y)=>x-y);
  const idx = (p/100) * (a.length-1);
  const lo = Math.floor(idx), hi = Math.ceil(idx);
  if (lo === hi) return a[lo];
  return a[lo] + (idx - lo) * (a[hi] - a[lo]);
}


// Main
(async () => {
  const files = glob.sync(path.join(folder, '*.*'));
  if (!files.length) {
    console.error('No files found in', folder);
    process.exit(1);
  }

  const summary = [];

  for (const f of files) {
    console.log('Processing', path.basename(f));
    try {
      const raw = readExcelFile(f);
      if (raw.length < 12) {
        console.warn('  -> Not enough data (need at least 12 rows). Skipping.');
        continue;
      }
      const monthly = toMonthlySeries(raw);
      if (monthly.length < 12) {
        console.warn('  -> Not enough monthly data. Skipping.');
        continue;
      }

      const navs = monthly.map(r => r.nav);
      const dates = monthly.map(r => r.date);
      const startNav = navs[0];
      const endNav = navs[navs.length - 1];
      const totalYears = (dates[dates.length-1] - dates[0]) / (1000*60*60*24*365.25);

      // compute log returns per month
      const logReturns = [];
      for (let i=1;i<navs.length;i++){
        const r = Math.log(navs[i] / navs[i-1]);
        if (isFinite(r)) logReturns.push(r);
      }

      const muMonthly = mean(logReturns);
      const sigmaMonthly = std(logReturns);

      // Historical metrics
      const histCAGR = geometricCAGR(startNav, endNav, totalYears);
      const annVol = sigmaMonthly * Math.sqrt(12); // annualized volatility
      const histMaxDD = maxDrawdown(navs);
      const histMeanReturnAnnual = Math.exp(muMonthly*12) - 1; // approx
      const sharpe = (histMeanReturnAnnual - riskFreeRate) / annVol;

      // Monte Carlo simulation
      const simsResults = simulateGBM(endNav, muMonthly, sigmaMonthly, periods, sims);
      // compute terminal CAGR per sim
      const terminalCAGRs = simsResults.map(term => geometricCAGR(endNav, term, years)); // starting from current NAV for future 15y
      // Stats
      const medianTerminal = percentile(simsResults, 50);
      const p10 = percentile(simsResults, 10);
      const p90 = percentile(simsResults, 90);
      const medianCAGR = percentile(terminalCAGRs, 50);
      const probPositiveNominal = simsResults.filter(x => x > endNav).length / simsResults.length;
      const probCAGRAbove5pc = terminalCAGRs.filter(x => x > 0.05).length / terminalCAGRs.length;

      summary.push({
        fundFile: path.basename(f),
        observations: navs.length,
        historyYears: +totalYears.toFixed(2),
        startNav,
        endNav,
        histCAGR: + (histCAGR || 0).toFixed(4),
        annVol: + annVol.toFixed(4),
        histMaxDD: + histMaxDD.toFixed(4),
        histSharpe: isFinite(sharpe) ? +sharpe.toFixed(4) : null,
        muMonthly: +muMonthly.toFixed(6),
        sigmaMonthly: +sigmaMonthly.toFixed(6),
        simMedianTerminal: +medianTerminal.toFixed(4),
        simP10: +p10.toFixed(4),
        simP90: +p90.toFixed(4),
        simMedianCAGR: +medianCAGR.toFixed(4),
        probTerminalAboveCurrent: +probPositiveNominal.toFixed(4),
        probCAGRAbove5pc: +probCAGRAbove5pc.toFixed(4),
        simsUsed: sims
      });

      // Save the raw simulations for this fund to JSON (useful to make charts later)
      const outSim = {
        meta: { fundFile: path.basename(f), endNav, sims, years, periodsPerYear },
        simsResults,
        terminalCAGRs
      };
      fs.writeFileSync(path.join(folder, path.basename(f) + '.sim.json'), JSON.stringify(outSim));

    } catch (err) {
      console.error('Error processing', f, err.message);
    }
  }

  // Write summary CSV
  const csvWriter = createObjectCsvWriter({
    path: path.join(folder, 'funds_forecast_summary.csv'),
    header: Object.keys(summary[0] || {}).map(k => ({id:k, title:k}))
  });
  await csvWriter.writeRecords(summary);
  fs.writeFileSync(path.join(folder, 'funds_forecast_summary.json'), JSON.stringify(summary, null, 2));

  console.log('Done. Summary written to funds_forecast_summary.csv and .json in the folder.');
  console.log('Per-fund .sim.json files created (terminal distributions).');
})();