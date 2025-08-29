const XLSX = require("xlsx");
const fs = require("fs");
const math = require("mathjs");
const path = require("path");

// Folder containing all your Excel files
const folder = "./funds";

// Risk-free rate (3% = 0.03)
const RISK_FREE = 0.03;
function parseDate(str) {
  let [day, month, year] = str.split("/").map(Number);
  return new Date(year, month - 1, day); // month is 0-based
}


function calculateMetrics(filePath) {
    const workbook = XLSX.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

    // Sort by date
    data.sort((a, b) => parseDate(a.label) - parseDate(b.label));

    const initial = data[0].value;
    const final = data[data.length - 1].value;
    const end = parseDate(data[data.length - 1].label);

    // Daily returns
    const returns = [];
    for (let i = 1; i < data.length; i++) {
        if (data[i - 1].value > 0) {
            returns.push((data[i].value - data[i - 1].value) / data[i - 1].value);
        }
    }

    const vol = math.std(returns) * Math.sqrt(252);
    const sharpe = vol > 0 ? (Math.pow(final / initial, 1 / ((end - parseDate(data[0].label)) / (1000*60*60*24*365))) - 1 - RISK_FREE) / vol : 0;

    let peak = -Infinity, maxDrawdown = 0;
    data.forEach(row => {
        if (row.value > peak) peak = row.value;
        const drawdown = (row.value - peak) / peak;
        if (drawdown < maxDrawdown) maxDrawdown = drawdown;
    });

    // Calculate CAGR for multiple periods
    const periods = [1, 3, 5, 10, 15];
    const cagrPeriods = {};

    periods.forEach(years => {
        const startDate = new Date(end);
        startDate.setFullYear(end.getFullYear() - years);

        // Find closest available date >= startDate
        const startRow = data.find(row => parseDate(row.label) >= startDate) || data[0];
        const yearsDiff = (end - parseDate(startRow.label)) / (1000*60*60*24*365);
        const cagr = Math.pow(final / startRow.value, 1 / yearsDiff) - 1;
        cagrPeriods[`${years}Y`] = (cagr * 100).toFixed(2) + "%";
    });

    return {
        Fund: path.basename(filePath),
        ...cagrPeriods,
        Volatility: (vol * 100).toFixed(2) + "%",
        Sharpe: sharpe.toFixed(2),
        MaxDrawdown: (maxDrawdown * 100).toFixed(2) + "%"
    };
}

// Process all Excel files in folder
const results = fs.readdirSync(folder)
    .filter(file => file.endsWith(".xlsx"))
    .map(file => calculateMetrics(path.join(folder, file)));

console.table(results);
fs.writeFileSync("funds_forecast_summary.json", JSON.stringify(results, null, 2));
// Generate CSV header dynamically
const headers = ["Fund", "1Y", "3Y", "5Y", "10Y", "15Y", "Volatility", "Sharpe", "MaxDrawdown"];

fs.writeFileSync("funds_forecast_summary.csv", 
  [
    headers.join(","), 
    ...results.map(r => 
      `${r.Fund},${r["1Y"]},${r["3Y"]},${r["5Y"]},${r["10Y"]},${r["15Y"]},${r.Volatility},${r.Sharpe},${r.MaxDrawdown}`
    )
  ].join("\n")
);

// --------------------
// RANKING SECTION
// --------------------
function sortByNumericField(arr, field, desc = true) {
  return [...arr].sort((a, b) => {
    const av = parseFloat(a[field]);
    const bv = parseFloat(b[field]);
    return desc ? bv - av : av - bv;
  });
}

console.log("\n🏆 Best Funds by Metrics:\n");

const best1Y = sortByNumericField(results, "1Y")[0];
const best3Y = sortByNumericField(results, "3Y")[0];
const best5Y = sortByNumericField(results, "5Y")[0];
const bestSharpe = sortByNumericField(results, "Sharpe")[0];
const bestVolatility = sortByNumericField(results, "Volatility", false)[0]; // lower is better
const bestDrawdown = sortByNumericField(results, "MaxDrawdown", false)[0];  // lower is better

console.table([
  { Metric: "Best 1Y CAGR", Fund: best1Y.Fund, Value: best1Y["1Y"] },
  { Metric: "Best 3Y CAGR", Fund: best3Y.Fund, Value: best3Y["3Y"] },
  { Metric: "Best 5Y CAGR", Fund: best5Y.Fund, Value: best5Y["5Y"] },
  { Metric: "Highest Sharpe Ratio", Fund: bestSharpe.Fund, Value: bestSharpe.Sharpe },
  { Metric: "Lowest Volatility", Fund: bestVolatility.Fund, Value: bestVolatility.Volatility },
  { Metric: "Lowest Max Drawdown", Fund: bestDrawdown.Fund, Value: bestDrawdown.MaxDrawdown }
]);
results.forEach(fund => {
    // Convert percentages to numbers
    const cagr1 = parseFloat(fund["1Y"]);
    const cagr3 = parseFloat(fund["3Y"]);
    const cagr5 = parseFloat(fund["5Y"]);
    const avgCAGR = (cagr1 + cagr3 + cagr5) / 3;

    const sharpe = parseFloat(fund.Sharpe)||0;
    const drawdown = parseFloat(fund.MaxDrawdown)||0;

    // Composite score: higher is better
    // CAGR and Sharpe positive, Drawdown negative
    fund.CompositeScore = (avgCAGR * 0.5) + (sharpe * 0.3 * 100) + ((-drawdown) * 0.2);
});

// Sort by composite score
const bestOverall = [...results].sort((a,b) => b.CompositeScore - a.CompositeScore)[0];

console.log("\n🌟 Best Overall Fund:\n");
console.table([
    { Fund: bestOverall.Fund, "Composite Score": bestOverall.CompositeScore.toFixed(2), 
      "1Y": bestOverall["1Y"], "3Y": bestOverall["3Y"], "5Y": bestOverall["5Y"],
      Sharpe: bestOverall.Sharpe, MaxDrawdown: bestOverall.MaxDrawdown
    }
]);