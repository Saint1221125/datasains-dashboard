// stats.js

export function formatPValue(p) {
  if (p === null || p === undefined || Number.isNaN(p)) return "-";
  if (p < 0.0001) return "< 0.0001";
  return p.toFixed(4);
}

// --- Fungsi Distribusi Statistik Eksak ---
function logGamma(z) {
  const c = [
    676.5203681218851, -1259.1392167224028, 771.32342877765313,
    -176.61502916214059, 12.507343278686905, -0.13857109526572012,
    9.9843695780195716e-6, 1.5056327351493116e-7,
  ];
  if (z < 0.5) {
    return Math.log(Math.PI / Math.sin(Math.PI * z)) - logGamma(1 - z);
  }
  z -= 1;
  let x = 0.99999999999980993;
  for (let i = 0; i < c.length; i++) {
    x += c[i] / (z + i + 1);
  }
  const t = z + c.length - 0.5;
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(x);
}

function betacf(a, b, x) {
  const MAXIT = 200;
  const EPS = 3e-12;
  const FPMIN = 1e-30;
  const qab = a + b;
  const qap = a + 1;
  const qam = a - 1;
  let c = 1;
  let d = 1 - (qab * x) / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= MAXIT; m++) {
    const m2 = 2 * m;
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    h *= d * c;
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < EPS) break;
  }
  return h;
}

function regularizedBeta(x, a, b) {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(
    logGamma(a + b) - logGamma(a) - logGamma(b) + a * Math.log(x) + b * Math.log(1 - x)
  );
  if (x < (a + 1) / (a + b + 2)) {
    return (bt * betacf(a, b, x)) / a;
  }
  return 1 - (bt * betacf(b, a, 1 - x)) / b;
}

function upperIncompleteGamma(a, x) {
  if (x <= 0) return 1;
  const gln = logGamma(a);
  if (x < a + 1) {
    let ap = a;
    let sum = 1 / a;
    let del = sum;
    for (let n = 1; n <= 200; n++) {
      ap += 1;
      del *= x / ap;
      sum += del;
      if (Math.abs(del) < Math.abs(sum) * 3e-12) break;
    }
    const p = sum * Math.exp(-x + a * Math.log(x) - gln);
    return Math.max(0, 1 - p);
  } else {
    let b = x + 1 - a;
    let c = 1e30;
    let d = 1 / b;
    let h = d;
    for (let i = 1; i <= 200; i++) {
      const an = -i * (i - a);
      b += 2;
      d = an * d + b;
      if (Math.abs(d) < 1e-30) d = 1e-30;
      c = b + an / c;
      if (Math.abs(c) < 1e-30) c = 1e-30;
      d = 1 / d;
      const del = d * c;
      h *= del;
      if (Math.abs(del - 1) < 3e-12) break;
    }
    return Math.max(0, Math.exp(-x + a * Math.log(x) - gln) * h);
  }
}

function normalCDF(z) {
  const sign = z < 0 ? -1 : 1;
  const x = Math.abs(z) / Math.SQRT2;
  const t = 1 / (1 + 0.3275911 * x);
  const erf =
    1 -
    (((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t +
      0.254829592) *
      t) *
      Math.exp(-x * x);
  return 0.5 * (1 + sign * erf);
}

// --- Pembersihan & Deteksi Kolom Otomatis ---
export function cleanAndParseRows(rawRows, autoClean = true) {
  if (!Array.isArray(rawRows) || rawRows.length === 0) return [];

  return rawRows
    .map((row) => {
      const cleaned = {};
      for (const [key, val] of Object.entries(row)) {
        const cleanKey = String(key).trim();
        if (val === null || val === undefined || val === "") {
          cleaned[cleanKey] = null;
        } else if (typeof val === "number") {
          cleaned[cleanKey] = Number.isFinite(val) ? val : null;
        } else {
          const str = String(val).trim();
          const num = Number(str);
          cleaned[cleanKey] = str !== "" && !Number.isNaN(num) && !/^\d{4}-\d{2}-\d{2}/.test(str) ? num : str;
        }
      }
      if (cleaned.Jam === undefined && cleaned.Waktu) {
        const match = String(cleaned.Waktu).match(/^(\d{1,2}):/);
        if (match) cleaned.Jam = Number(match[1]);
      }
      return cleaned;
    })
    .filter((row) => {
      const vals = Object.values(row);
      if (vals.every((v) => v === null)) return false;
      if (!autoClean) return true;
      if (vals.some((v) => v === null)) return false;
      const suhuKey = Object.keys(row).find((k) => k.toLowerCase().includes("suhu") && typeof row[k] === "number");
      if (suhuKey && row[suhuKey] < 10) return false;
      return true;
    });
}

export function detectColumns(rows) {
  if (!rows || rows.length === 0) {
    return { numericCols: [], categoricalCols: [], timeCol: null };
  }
  const keys = Object.keys(rows[0]);
  const numericCols = [];
  const categoricalCols = [];

  for (const k of keys) {
    const sampleVals = rows.slice(0, 100).map((r) => r[k]).filter((v) => v !== null);
    if (sampleVals.length === 0) continue;
    const numCount = sampleVals.filter((v) => typeof v === "number").length;
    if (numCount / sampleVals.length > 0.8 && k.toLowerCase() !== "jam") {
      numericCols.push(k);
    } else {
      const uniqueCount = new Set(rows.map((r) => r[k])).size;
      if (uniqueCount >= 2 && uniqueCount <= 30) {
        categoricalCols.push(k);
      }
    }
  }

  const timeCol =
    keys.find((k) => k.toLowerCase() === "jam") ||
    keys.find((k) => k.toLowerCase().includes("waktu") || k.toLowerCase().includes("time")) ||
    null;

  return { numericCols, categoricalCols, timeCol };
}

// --- 1. Statistik Deskriptif (EDA) ---
export function computeSummary(values) {
  const clean = values.filter((v) => typeof v === "number" && Number.isFinite(v)).sort((a, b) => a - b);
  const n = clean.length;
  if (n === 0) return { count: 0, mean: 0, sd: 0, min: 0, median: 0, max: 0 };
  const mean = clean.reduce((s, v) => s + v, 0) / n;
  const variance = n > 1 ? clean.reduce((s, v) => s + (v - mean) ** 2, 0) / (n - 1) : 0;
  const median = n % 2 === 1 ? clean[Math.floor(n / 2)] : (clean[n / 2 - 1] + clean[n / 2]) / 2;
  return {
    count: n,
    mean,
    sd: Math.sqrt(variance),
    min: clean[0],
    median,
    max: clean[n - 1],
  };
}

// --- Agregasi Tren per Jam / Waktu ---
export function computeHourlyTrend(rows, timeCol, groupCol, metricCol) {
  if (!timeCol || !metricCol) return { chartData: [], groups: [] };
  const groups = groupCol ? [...new Set(rows.map((r) => String(r[groupCol])))].sort() : ["Semua Data"];
  const bucketMap = new Map();

  for (const r of rows) {
    const tKey = r[timeCol];
    const val = r[metricCol];
    if (tKey === null || typeof val !== "number") continue;
    const gKey = groupCol ? String(r[groupCol]) : "Semua Data";
    if (!bucketMap.has(tKey)) bucketMap.set(tKey, {});
    const entry = bucketMap.get(tKey);
    if (!entry[gKey]) entry[gKey] = { sum: 0, count: 0 };
    entry[gKey].sum += val;
    entry[gKey].count += 1;
  }

  const sortedKeys = [...bucketMap.keys()].sort((a, b) => (typeof a === "number" && typeof b === "number" ? a - b : String(a).localeCompare(String(b))));

  const chartData = sortedKeys.map((k) => {
    const label = typeof k === "number" ? `${String(k).padStart(2, "0")}:00` : String(k);
    const point = { timeLabel: label };
    const entry = bucketMap.get(k);
    for (const g of groups) {
      point[g] = entry[g] ? Number((entry[g].sum / entry[g].count).toFixed(2)) : null;
    }
    return point;
  });

  return { chartData, groups };
}

// --- 2. Uji Normalitas (Kolmogorov-Smirnov) ---
export function computeNormalityKS(values) {
  const stats = computeSummary(values);
  const n = stats.count;
  if (n < 5 || stats.sd === 0) return { d: 0, pValue: 1, isNormal: true };
  const sorted = values.filter((v) => typeof v === "number" && Number.isFinite(v)).sort((a, b) => a - b);

  let dMax = 0;
  for (let i = 0; i < n; i++) {
    const z = (sorted[i] - stats.mean) / stats.sd;
    const cdf = normalCDF(z);
    const d1 = Math.abs((i + 1) / n - cdf);
    const d2 = Math.abs(cdf - i / n);
    if (d1 > dMax) dMax = d1;
    if (d2 > dMax) dMax = d2;
  }

  const sqN = Math.sqrt(n);
  const lambda = (sqN + 0.12 + 0.11 / sqN) * dMax;
  let p = 0;
  for (let k = 1; k <= 100; k++) {
    const term = 2 * Math.pow(-1, k - 1) * Math.exp(-2 * k * k * lambda * lambda);
    p += term;
    if (Math.abs(term) < 1e-12) break;
  }
  p = Math.min(1, Math.max(0, p));
  return { d: dMax, pValue: p, isNormal: p >= 0.05 };
}

// --- 3. Korelasi Pearson & Regresi Linear Sederhana ---
export function computePearsonAndRegression(rows, xCol, yCol) {
  const pairs = rows
    .filter((r) => typeof r[xCol] === "number" && typeof r[yCol] === "number")
    .map((r) => ({ x: r[xCol], y: r[yCol] }));

  const n = pairs.length;
  if (n < 3) return { n, r: 0, r2: 0, pValue: 1, slope: 0, intercept: 0 };

  const meanX = pairs.reduce((s, p) => s + p.x, 0) / n;
  const meanY = pairs.reduce((s, p) => s + p.y, 0) / n;

  let sxy = 0, sxx = 0, syy = 0;
  for (const p of pairs) {
    const dx = p.x - meanX;
    const dy = p.y - meanY;
    sxy += dx * dy;
    sxx += dx * dx;
    syy += dy * dy;
  }

  if (sxx === 0 || syy === 0) return { n, r: 0, r2: 0, pValue: 1, slope: 0, intercept: meanY };

  const r = Math.max(-1, Math.min(1, sxy / Math.sqrt(sxx * syy)));
  const r2 = r * r;
  const slope = sxy / sxx;
  const intercept = meanY - slope * meanX;

  let pValue = 0;
  if (Math.abs(r) < 0.999999) {
    const df = n - 2;
    const tStat = Math.abs(r) * Math.sqrt(df / (1 - r2));
    pValue = regularizedBeta(df / (df + tStat * tStat), df / 2, 0.5);
  }

  return { n, r, r2, pValue, slope, intercept };
}

// --- 4. Independent Welch's t-Test ---
export function computeWelchTTest(vals1, vals2) {
  const s1 = computeSummary(vals1);
  const s2 = computeSummary(vals2);
  if (s1.count < 2 || s2.count < 2) return { t: 0, df: 0, pValue: 1, mean1: s1.mean, mean2: s2.mean };

  const v1 = (s1.sd ** 2) / s1.count;
  const v2 = (s2.sd ** 2) / s2.count;
  const se = Math.sqrt(v1 + v2);
  if (se === 0) return { t: 0, df: s1.count + s2.count - 2, pValue: 1, mean1: s1.mean, mean2: s2.mean };

  const t = (s1.mean - s2.mean) / se;
  const df = (v1 + v2) ** 2 / ((v1 ** 2) / (s1.count - 1) + (v2 ** 2) / (s2.count - 1));
  const pValue = regularizedBeta(df / (df + t * t), df / 2, 0.5);

  return { t, df, pValue, mean1: s1.mean, mean2: s2.mean };
}

// --- 5. One-Way ANOVA ---
export function computeOneWayAnova(rows, groupCol, metricCol) {
  if (!groupCol || !metricCol) return { f: 0, df1: 0, df2: 0, pValue: 1, eta2: 0 };
  const groupMap = new Map();
  for (const r of rows) {
    const g = r[groupCol];
    const v = r[metricCol];
    if (g === null || typeof v !== "number") continue;
    const key = String(g);
    if (!groupMap.has(key)) groupMap.set(key, []);
    groupMap.get(key).push(v);
  }

  const groups = [...groupMap.values()].filter((arr) => arr.length > 0);
  const k = groups.length;
  const allVals = groups.flat();
  const N = allVals.length;
  if (k < 2 || N <= k) return { f: 0, df1: 0, df2: 0, pValue: 1, eta2: 0 };

  const grandMean = allVals.reduce((s, v) => s + v, 0) / N;
  let ssBetween = 0;
  let ssWithin = 0;

  for (const arr of groups) {
    const gMean = arr.reduce((s, v) => s + v, 0) / arr.length;
    ssBetween += arr.length * (gMean - grandMean) ** 2;
    for (const v of arr) {
      ssWithin += (v - gMean) ** 2;
    }
  }

  const df1 = k - 1;
  const df2 = N - k;
  const msBetween = ssBetween / df1;
  const msWithin = ssWithin / df2;
  const f = msWithin > 0 ? msBetween / msWithin : 0;
  const eta2 = ssBetween + ssWithin > 0 ? ssBetween / (ssBetween + ssWithin) : 0;
  const pValue = f > 0 ? regularizedBeta(df2 / (df2 + df1 * f), df2 / 2, df1 / 2) : 1;

  return { f, df1, df2, pValue, eta2 };
}

// --- 6. Uji Chi-Square ---
export function computeChiSquare(rows, colA, colB) {
  if (!colA || !colB) return { chi2: 0, dof: 0, pValue: 1, rowKeys: [], colKeys: [], matrix: [] };
  const rowSet = new Set();
  const colSet = new Set();
  const counts = new Map();
  let total = 0;

  for (const r of rows) {
    const a = r[colA];
    const b = r[colB];
    if (a === null || b === null) continue;
    const ka = String(a);
    const kb = String(b);
    rowSet.add(ka);
    colSet.add(kb);
    const pairKey = `${ka}|||${kb}`;
    counts.set(pairKey, (counts.get(pairKey) || 0) + 1);
    total++;
  }

  const rowKeys = [...rowSet].sort();
  const colKeys = [...colSet].sort();
  if (rowKeys.length < 2 || colKeys.length < 2 || total === 0) {
    return { chi2: 0, dof: 0, pValue: 1, rowKeys, colKeys, matrix: [] };
  }

  const matrix = rowKeys.map((rk) => colKeys.map((ck) => counts.get(`${rk}|||${ck}`) || 0));
  const rowSums = matrix.map((row) => row.reduce((s, v) => s + v, 0));
  const colSums = colKeys.map((_, j) => matrix.reduce((s, row) => s + row[j], 0));

  let chi2 = 0;
  for (let i = 0; i < rowKeys.length; i++) {
    for (let j = 0; j < colKeys.length; j++) {
      const expected = (rowSums[i] * colSums[j]) / total;
      if (expected > 0) {
        chi2 += (matrix[i][j] - expected) ** 2 / expected;
      }
    }
  }

  const dof = (rowKeys.length - 1) * (colKeys.length - 1);
  const pValue = upperIncompleteGamma(dof / 2, chi2 / 2);

  return { chi2, dof, pValue, rowKeys, colKeys, matrix };
}