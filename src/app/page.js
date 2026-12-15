"use client";

import React, { useState, useEffect, useMemo, useRef } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  Upload,
  RotateCcw,
  Activity,
  Thermometer,
  Droplets,
  TrendingUp,
  BarChart3,
  FlaskConical,
  Table2,
  CheckCircle2,
  Sparkles,
  Filter,
  Search,
  SlidersHorizontal,
} from "lucide-react";
import {
  ResponsiveContainer,
  LineChart,
  Line,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ScatterChart,
  Scatter,
  BarChart,
  Bar,
  ReferenceLine,
} from "recharts";
import {
  cleanAndParseRows,
  detectColumns,
  computeSummary,
  computeHourlyTrend,
  computePearsonAndRegression,
  computeWelchTTest,
  computeOneWayAnova,
  computeChiSquare,
  computeNormalityKS,
  formatPValue,
} from "./lib/stats";

const CHART_COLORS = ["#5aa9e6", "#52b788", "#9d83e0", "#e9a23b", "#e07aa5", "#6c8ae4"];

// Tooltip gelap seragam untuk seluruh grafik (2 angka di belakang koma)
function CustomTooltip({ active, payload, label }) {
  if (!active || !payload || payload.length === 0) return null;
  const fmt = (v) => (typeof v === "number" ? v.toFixed(2) : v);
  const isScatter = payload[0]?.payload && "x" in payload[0].payload && "y" in payload[0].payload;
  return (
    <div className="rounded-xl border border-[#cdc6df] bg-[#f3f0f8]/95 px-3 py-2 text-xs shadow-xl backdrop-blur">
      {!isScatter && label !== undefined && label !== "" && (
        <div className="mb-1 font-semibold text-slate-800">{label}</div>
      )}
      <div className="space-y-0.5">
        {payload.map((p, i) => (
          <div key={`${p.name}-${i}`} className="flex items-center justify-between gap-4">
            <span className="inline-flex items-center gap-1.5 text-slate-600">
              <span
                className="h-2 w-2 rounded-full"
                style={{ backgroundColor: p.color || p.fill || p.stroke }}
              />
              {p.name}
            </span>
            <span className="font-mono tabular-nums text-slate-800">{fmt(p.value)}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

// Badge status signifikansi (p < 0,05)
function SigBadge({ p, signLabel = "Signifikan", nonLabel = "Tidak Signifikan" }) {
  const sig = typeof p === "number" && p < 0.05;
  return (
    <span
      className={`inline-flex items-center gap-1 whitespace-nowrap rounded-full border px-2.5 py-0.5 text-xs font-medium ${
        sig
          ? "border-emerald-500/30 bg-emerald-500/10 text-emerald-700"
          : "border-amber-500/30 bg-amber-500/10 text-amber-700"
      }`}
    >
      {sig && <CheckCircle2 className="h-3.5 w-3.5" />}
      {sig ? signLabel : nonLabel}
    </span>
  );
}

// Merapikan format tanggal & waktu bawaan Excel maupun CSV
function normalizeRows(rows) {
  if (!Array.isArray(rows)) return [];
  return rows.map((r) => {
    const copy = {};
    for (const [k, v] of Object.entries(r)) {
      copy[String(k).trim()] = v;
    }

    if (typeof copy.Tanggal === "number" && copy.Tanggal > 20000) {
      const d = XLSX.SSF.parse_date_code(copy.Tanggal);
      if (d) {
        copy.Tanggal = `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
      }
    }

    if (typeof copy.Waktu === "number") {
      const totalMins = Math.round(copy.Waktu * 24 * 60);
      const hh = Math.floor(totalMins / 60) % 24;
      const mm = totalMins % 60;
      copy.Waktu = `${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}`;
      if (copy.Jam === undefined) copy.Jam = hh;
    } else if (typeof copy.Waktu === "string" && copy.Jam === undefined) {
      const match = copy.Waktu.trim().match(/^(\d{1,2}):/);
      if (match) copy.Jam = Number(match[1]);
    }

    if (copy.Jam === undefined && typeof copy.Timestamp === "string") {
      const match = copy.Timestamp.trim().match(/\s(\d{1,2}):/);
      if (match) copy.Jam = Number(match[1]);
    }

    return copy;
  });
}

export default function DashboardPage() {
  const [rawRows, setRawRows] = useState([]);
  const [fileName, setFileName] = useState("");
  const [autoClean, setAutoClean] = useState(true);
  const [isDragging, setIsDragging] = useState(false);
  const [activeTab, setActiveTab] = useState("visualisasi");

  const [groupCol, setGroupCol] = useState("");
  const [metric1Col, setMetric1Col] = useState("");
  const [metric2Col, setMetric2Col] = useState("");
  const [statusCol, setStatusCol] = useState("");
  const [timeCol, setTimeCol] = useState("");

  const [selectedGroups, setSelectedGroups] = useState([]);
  const [tTestGroupA, setTTestGroupA] = useState("");
  const [tTestGroupB, setTTestGroupB] = useState("");
  const [searchQuery, setSearchQuery] = useState("");

  const fileInputRef = useRef(null);
  const [showFilters, setShowFilters] = useState(false);

  const applyNewDataset = (parsedData, name) => {
    const normalized = normalizeRows(parsedData);
    setRawRows(normalized);
    setFileName(name);
    setSearchQuery("");

    const cleanedSample = cleanAndParseRows(normalized, true);
    const { numericCols, categoricalCols, timeCol: detectedTime } = detectColumns(cleanedSample);

    const gCol = categoricalCols.includes("Titik") ? "Titik" : categoricalCols[0] || "";
    const m1 = numericCols.includes("Suhu_C")
      ? "Suhu_C"
      : numericCols.find((c) => c.toLowerCase().includes("suhu")) || numericCols[0] || "";
    const m2 = numericCols.includes("Kelembapan_Persen")
      ? "Kelembapan_Persen"
      : numericCols.find((c) => c.toLowerCase().includes("kelembap")) ||
        numericCols[1] ||
        numericCols[0] ||
        "";
    const sCol = categoricalCols.includes("Status_Kelembapan")
      ? "Status_Kelembapan"
      : categoricalCols.find((c) => c.toLowerCase().includes("status")) ||
        categoricalCols.find((c) => c !== gCol) ||
        gCol;

    setGroupCol(gCol);
    setMetric1Col(m1);
    setMetric2Col(m2);
    setStatusCol(sCol);
    setTimeCol(detectedTime || "");

    if (gCol) {
      const uniqueGroups = [...new Set(cleanedSample.map((r) => String(r[gCol])))].sort();
      setSelectedGroups(uniqueGroups);
      setTTestGroupA(uniqueGroups[1] || uniqueGroups[0] || "");
      setTTestGroupB(uniqueGroups[2] || uniqueGroups[1] || uniqueGroups[0] || "");
    } else {
      setSelectedGroups([]);
    }
  };

  const processFile = (file) => {
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();

    if (ext === "csv") {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => applyNewDataset(results.data, file.name),
      });
    } else if (ext === "xlsx" || ext === "xls") {
      const reader = new FileReader();
      reader.onload = (evt) => {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(ws);
        applyNewDataset(jsonData, file.name);
      };
      reader.readAsArrayBuffer(file);
    }
  };

  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    processFile(file);
    e.target.value = "";
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    processFile(file);
  };

  const handleResetDashboard = () => {
    setRawRows([]);
    setFileName("");
    setGroupCol("");
    setMetric1Col("");
    setMetric2Col("");
    setStatusCol("");
    setTimeCol("");
    setSelectedGroups([]);
    setTTestGroupA("");
    setTTestGroupB("");
    setSearchQuery("");
    setActiveTab("visualisasi");
  };

  const cleanRows = useMemo(() => cleanAndParseRows(rawRows, autoClean), [rawRows, autoClean]);

  const { numericCols, categoricalCols, timeCol: autoTimeCol } = useMemo(
    () => detectColumns(cleanRows),
    [cleanRows]
  );

  const allGroups = useMemo(() => {
    if (!groupCol) return [];
    return [...new Set(cleanRows.map((r) => String(r[groupCol])))].sort();
  }, [cleanRows, groupCol]);

  useEffect(() => {
    if (allGroups.length > 0) {
      setSelectedGroups(allGroups);
      setTTestGroupA(allGroups[0]);
      setTTestGroupB(allGroups[1] || allGroups[0]);
    }
  }, [groupCol]);

  const filteredRows = useMemo(() => {
    if (!groupCol || selectedGroups.length === 0) return cleanRows;
    return cleanRows.filter((r) => selectedGroups.includes(String(r[groupCol])));
  }, [cleanRows, groupCol, selectedGroups]);

  const toggleGroup = (grp) => {
    setSelectedGroups((prev) =>
      prev.includes(grp) ? (prev.length > 1 ? prev.filter((g) => g !== grp) : prev) : [...prev, grp]
    );
  };

  const summaryM1 = useMemo(
    () => computeSummary(filteredRows.map((r) => r[metric1Col])),
    [filteredRows, metric1Col]
  );
  const summaryM2 = useMemo(
    () => computeSummary(filteredRows.map((r) => r[metric2Col])),
    [filteredRows, metric2Col]
  );
  const pearsonReg = useMemo(
    () => computePearsonAndRegression(filteredRows, metric1Col, metric2Col),
    [filteredRows, metric1Col, metric2Col]
  );
  const hourlyM1 = useMemo(
    () => computeHourlyTrend(filteredRows, timeCol || autoTimeCol, groupCol, metric1Col),
    [filteredRows, timeCol, autoTimeCol, groupCol, metric1Col]
  );
  const hourlyM2 = useMemo(
    () => computeHourlyTrend(filteredRows, timeCol || autoTimeCol, groupCol, metric2Col),
    [filteredRows, timeCol, autoTimeCol, groupCol, metric2Col]
  );

  const { scatterByGroup, regressionLine } = useMemo(() => {
    const valid = filteredRows.filter(
      (r) => typeof r[metric1Col] === "number" && typeof r[metric2Col] === "number"
    );
    const step = Math.max(1, Math.floor(valid.length / 600));
    const sampled = valid.filter((_, idx) => idx % step === 0);

    const groups = groupCol ? selectedGroups : ["Semua Data"];
    const byGroup = groups.map((g) => ({
      name: g,
      points: sampled
        .filter((r) => !groupCol || String(r[groupCol]) === g)
        .map((r) => ({ x: r[metric1Col], y: r[metric2Col] })),
    }));

    const regPoints =
      valid.length >= 2
        ? [
            {
              x: Number(summaryM1.min.toFixed(2)),
              y: Number((pearsonReg.intercept + pearsonReg.slope * summaryM1.min).toFixed(2)),
            },
            {
              x: Number(summaryM1.max.toFixed(2)),
              y: Number((pearsonReg.intercept + pearsonReg.slope * summaryM1.max).toFixed(2)),
            },
          ]
        : [];

    return { scatterByGroup: byGroup, regressionLine: regPoints };
  }, [filteredRows, groupCol, selectedGroups, metric1Col, metric2Col, summaryM1, pearsonReg]);

  const groupComparisonData = useMemo(() => {
    if (!groupCol) return [];
    return selectedGroups.map((g) => {
      const sub = filteredRows.filter((r) => String(r[groupCol]) === g);
      const s1 = computeSummary(sub.map((r) => r[metric1Col]));
      const s2 = computeSummary(sub.map((r) => r[metric2Col]));
      return {
        group: g.replace(/\s*\(.*?\)/, ""),
        fullGroup: g,
        count: s1.count,
        mean1: Number(s1.mean.toFixed(2)),
        sd1: Number(s1.sd.toFixed(2)),
        min1: Number(s1.min.toFixed(2)),
        max1: Number(s1.max.toFixed(2)),
        mean2: Number(s2.mean.toFixed(2)),
        sd2: Number(s2.sd.toFixed(2)),
        min2: Number(s2.min.toFixed(2)),
        max2: Number(s2.max.toFixed(2)),
      };
    });
  }, [filteredRows, groupCol, selectedGroups, metric1Col, metric2Col]);

  const normM1 = useMemo(
    () => computeNormalityKS(filteredRows.map((r) => r[metric1Col])),
    [filteredRows, metric1Col]
  );
  const normM2 = useMemo(
    () => computeNormalityKS(filteredRows.map((r) => r[metric2Col])),
    [filteredRows, metric2Col]
  );
  const anovaM1 = useMemo(
    () => computeOneWayAnova(filteredRows, groupCol, metric1Col),
    [filteredRows, groupCol, metric1Col]
  );
  const anovaM2 = useMemo(
    () => computeOneWayAnova(filteredRows, groupCol, metric2Col),
    [filteredRows, groupCol, metric2Col]
  );
  // Analisis singkat otomatis untuk tiap grafik
  const insights = useMemo(() => {
    const peak = (hourly, label) => {
      const pts = hourly.chartData
        .map((row) => {
          const vals = hourly.groups.map((g) => row[g]).filter((v) => typeof v === "number");
          return vals.length ? { t: row.timeLabel, v: vals.reduce((x, y) => x + y, 0) / vals.length } : null;
        })
        .filter(Boolean);
      if (pts.length < 2) return "";
      const hi = pts.reduce((x, y) => (y.v > x.v ? y : x));
      const lo = pts.reduce((x, y) => (y.v < x.v ? y : x));
      return `${label} tertinggi sekitar pukul ${hi.t} (${hi.v.toFixed(2)}) dan terendah pukul ${lo.t} (${lo.v.toFixed(2)}), selisih ${(hi.v - lo.v).toFixed(2)}.`;
    };

    let regresi = "";
    const r = pearsonReg.r;
    if (Number.isFinite(r) && metric1Col !== metric2Col) {
      const ar = Math.abs(r);
      const kuat = ar >= 0.7 ? "kuat" : ar >= 0.4 ? "sedang" : "lemah";
      regresi = `Korelasi ${kuat} dan ${r >= 0 ? "searah" : "berlawanan arah"} (r = ${r.toFixed(2)}). Tiap kenaikan 1 pada ${metric1Col} diikuti perubahan ${pearsonReg.slope.toFixed(2)} pada ${metric2Col}; ${(pearsonReg.r2 * 100).toFixed(1)}% variasi terjelaskan.`;
    }

    let kelompok = "";
    if (groupComparisonData.length >= 2) {
      const hi = groupComparisonData.reduce((x, y) => (y.mean1 > x.mean1 ? y : x));
      const lo = groupComparisonData.reduce((x, y) => (y.mean1 < x.mean1 ? y : x));
      kelompok = `Rata-rata ${metric1Col} tertinggi di ${hi.group} (${hi.mean1}) dan terendah di ${lo.group} (${lo.mean1}); perbedaannya ${anovaM1.pValue < 0.05 ? "signifikan" : "tidak signifikan"} (ANOVA).`;
    }

    return { tren1: peak(hourlyM1, metric1Col), tren2: peak(hourlyM2, metric2Col), regresi, kelompok };
  }, [hourlyM1, hourlyM2, metric1Col, metric2Col, pearsonReg, groupComparisonData, anovaM1]);

  const tTestResult = useMemo(() => {
    if (!groupCol || !tTestGroupA || !tTestGroupB) return null;
    const v1 = cleanRows.filter((r) => String(r[groupCol]) === tTestGroupA).map((r) => r[metric1Col]);
    const v2 = cleanRows.filter((r) => String(r[groupCol]) === tTestGroupB).map((r) => r[metric1Col]);
    return computeWelchTTest(v1, v2);
  }, [cleanRows, groupCol, tTestGroupA, tTestGroupB, metric1Col]);
  const chiSquareResult = useMemo(
    () => computeChiSquare(filteredRows, groupCol, statusCol),
    [filteredRows, groupCol, statusCol]
  );

  const { previewRows, matchedCount } = useMemo(() => {
    const q = searchQuery.toLowerCase().trim();
    const list = q
      ? filteredRows.filter((r) => Object.values(r).some((v) => String(v).toLowerCase().includes(q)))
      : filteredRows;
    return { previewRows: list.slice(0, 50), matchedCount: list.length };
  }, [filteredRows, searchQuery]);

  const hasData = rawRows.length > 0;

  const navItems = [
    { id: "visualisasi", label: "Visualisasi", icon: BarChart3 },
    { id: "statistik", label: "Uji Statistik", icon: FlaskConical },
    { id: "dataset", label: "Tabel Data", icon: Table2 },
  ];

  const controls = (
    <div className="space-y-4">
      <div>
        <div className="mb-2 flex items-center justify-between">
          <span className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wide text-slate-500">
            <Filter className="h-3.5 w-3.5 text-cyan-700" />
            {groupCol || "Titik"}
          </span>
          <button
            onClick={() => setSelectedGroups(allGroups)}
            disabled={selectedGroups.length === allGroups.length}
            className="cursor-pointer text-xs font-medium text-cyan-700 transition hover:underline disabled:cursor-default disabled:no-underline disabled:opacity-40"
          >
            Pilih semua
          </button>
        </div>
        <div className="flex flex-wrap gap-2">
          {allGroups.map((grp, i) => {
            const active = selectedGroups.includes(grp);
            const dotColor = CHART_COLORS[i % CHART_COLORS.length];
            return (
              <button
                key={grp}
                onClick={() => toggleGroup(grp)}
                className={`inline-flex items-center gap-2 rounded-full border px-3 py-1.5 text-xs font-medium transition cursor-pointer ${
                  active
                    ? "border-[#b9b0d0] bg-[#ddd7ea] text-slate-800"
                    : "border-[#d5cfe4] bg-transparent text-slate-500 hover:text-slate-700"
                }`}
              >
                <span
                  className="h-2 w-2 rounded-full"
                  style={{ backgroundColor: active ? dotColor : "#a8a2bd" }}
                />
                {grp}
              </button>
            );
          })}
        </div>
      </div>

      <label className="flex cursor-pointer select-none items-center gap-2 rounded-lg border border-[#d5cfe4] bg-[#ebe7f3] px-3 py-2 text-xs transition hover:border-[#b9b0d0]">
        <input
          type="checkbox"
          checked={autoClean}
          onChange={(e) => setAutoClean(e.target.checked)}
          className="rounded accent-cyan-500"
        />
        <span className="text-slate-600">Auto-Clean Outlier &amp; NaN</span>
      </label>

      <div className="grid grid-cols-2 gap-2 text-xs lg:grid-cols-1">
        {[
          { label: "X", value: metric1Col, set: setMetric1Col },
          { label: "Y", value: metric2Col, set: setMetric2Col },
        ].map((v) => (
          <div
            key={v.label}
            className="flex min-w-0 items-center gap-1.5 rounded-lg border border-[#d5cfe4] bg-[#ebe7f3] px-2.5 py-2 transition focus-within:border-cyan-500/50"
          >
            <span className="font-semibold text-slate-500">{v.label}</span>
            <select
              value={v.value}
              onChange={(e) => v.set(e.target.value)}
              className="min-w-0 flex-1 cursor-pointer bg-transparent font-medium text-slate-700 focus:outline-none"
            >
              {numericCols.map((c) => (
                <option key={c} value={c} className="bg-[#f3f0f8]">
                  {c}
                </option>
              ))}
            </select>
          </div>
        ))}
      </div>
    </div>
  );

  const uploadBtn = (cls) => (
    <button
      onClick={() => fileInputRef.current?.click()}
      className={`inline-flex items-center justify-center gap-2 rounded-lg border border-cyan-500/30 bg-cyan-500/15 font-medium text-cyan-700 transition hover:bg-cyan-500/25 cursor-pointer ${cls}`}
    >
      <Upload className="h-4 w-4" />
      <span>Upload File</span>
    </button>
  );

  return (
    <div className="min-h-screen bg-[#e6e2ef] text-slate-800 lg:flex">
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        onChange={handleFileUpload}
        className="hidden"
      />

      {/* Sidebar desktop */}
      <aside className="hidden lg:sticky lg:top-0 lg:flex lg:h-screen lg:w-72 lg:shrink-0 lg:flex-col lg:gap-6 lg:overflow-y-auto lg:border-r lg:border-[#d5cfe4] lg:bg-[#efebf6] lg:p-5">
        <div className="flex items-center gap-2.5">
          <div className="flex h-9 w-9 items-center justify-center rounded-lg border border-cyan-500/30 bg-cyan-500/15 text-cyan-700">
            <Activity className="h-4 w-4" />
          </div>
          <h1 className="text-lg font-semibold tracking-tight text-slate-800">DataSains</h1>
        </div>

        <div className="space-y-2">
          {uploadBtn("h-10 w-full text-sm")}
          {hasData && (
            <div className="flex items-center gap-2">
              <span
                title={fileName}
                className="flex min-w-0 flex-1 items-center gap-1.5 rounded-lg border border-emerald-500/20 bg-emerald-500/10 px-3 py-2 text-xs font-medium text-emerald-700"
              >
                <span className="h-1.5 w-1.5 shrink-0 rounded-full bg-emerald-500" />
                <span className="truncate">{fileName}</span>
              </span>
              <button
                onClick={handleResetDashboard}
                title="Reset"
                aria-label="Reset"
                className="inline-flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-[#cdc6df] bg-[#ebe7f3] text-slate-500 transition hover:bg-[#ddd7ea] hover:text-slate-800 cursor-pointer"
              >
                <RotateCcw className="h-4 w-4" />
              </button>
            </div>
          )}
        </div>

        {hasData && (
          <>
            <nav>
              <div className="mb-2 text-xs font-semibold uppercase tracking-wide text-slate-500">Buka</div>
              <div className="space-y-1">
                {navItems.map((tab) => {
                  const Icon = tab.icon;
                  const active = activeTab === tab.id;
                  return (
                    <button
                      key={tab.id}
                      onClick={() => setActiveTab(tab.id)}
                      className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2.5 text-left text-sm font-medium transition cursor-pointer ${
                        active
                          ? "bg-[#ddd7ea] text-slate-800"
                          : "text-slate-500 hover:bg-[#e6e1f0] hover:text-slate-800"
                      }`}
                    >
                      <Icon className="h-4 w-4 shrink-0" />
                      {tab.label}
                    </button>
                  );
                })}
              </div>
            </nav>
            {controls}
          </>
        )}
      </aside>

      <div className="min-w-0 flex-1">
        {/* Header mobile */}
        <header className="sticky top-0 z-30 flex h-14 items-center justify-between gap-2 border-b border-[#d5cfe4] bg-[#e6e2ef]/90 px-4 backdrop-blur-md lg:hidden">
          <div className="flex items-center gap-2">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg border border-cyan-500/30 bg-cyan-500/15 text-cyan-700">
              <Activity className="h-4 w-4" />
            </div>
            <h1 className="text-base font-semibold tracking-tight text-slate-800">DataSains</h1>
          </div>
          <div className="flex items-center gap-2">
            {hasData && (
              <>
                <button
                  onClick={() => setShowFilters((v) => !v)}
                  aria-expanded={showFilters}
                  className={`inline-flex h-9 items-center gap-1.5 rounded-lg border px-3 text-xs font-medium transition cursor-pointer ${
                    showFilters
                      ? "border-cyan-500/40 bg-cyan-500/15 text-cyan-700"
                      : "border-[#cdc6df] bg-[#ebe7f3] text-slate-600"
                  }`}
                >
                  <SlidersHorizontal className="h-4 w-4" />
                  <span className="tabular-nums">
                    {selectedGroups.length}/{allGroups.length}
                  </span>
                </button>
                <button
                  onClick={handleResetDashboard}
                  title="Reset"
                  aria-label="Reset"
                  className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-[#cdc6df] bg-[#ebe7f3] text-slate-500 cursor-pointer"
                >
                  <RotateCcw className="h-4 w-4" />
                </button>
              </>
            )}
            <button
              onClick={() => fileInputRef.current?.click()}
              aria-label="Upload File"
              className="inline-flex h-9 items-center gap-2 rounded-lg border border-cyan-500/30 bg-cyan-500/15 px-3 text-sm font-medium text-cyan-700 cursor-pointer"
            >
              <Upload className="h-4 w-4" />
              <span className={hasData ? "sr-only" : ""}>Upload File</span>
            </button>
          </div>
        </header>

        {hasData && showFilters && (
          <div className="border-b border-[#d5cfe4] bg-[#efebf6] px-4 py-4 lg:hidden">{controls}</div>
        )}

        {!hasData ? (
          <main className="mx-auto flex min-h-[calc(100vh-3.5rem)] max-w-xl items-center px-4 sm:px-6 lg:min-h-screen">
            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`w-full cursor-pointer rounded-2xl border border-dashed p-10 text-center transition-all duration-300 sm:p-12 ${
                isDragging
                  ? "border-cyan-600/60 bg-cyan-500/10"
                  : "border-[#cdc6df] bg-[#f3f0f8] hover:border-cyan-500/40"
              }`}
            >
              <div className="mx-auto mb-5 flex h-14 w-14 items-center justify-center rounded-xl border border-cyan-500/30 bg-cyan-500/15 text-cyan-700">
                <Upload className="h-7 w-7" />
              </div>
              <h2 className="mb-1.5 text-xl font-semibold text-slate-800">Unggah Dataset CSV / Excel</h2>
              <p className="text-sm text-slate-500">Seret file ke sini, atau klik untuk memilih.</p>
            </div>
          </main>
        ) : (
        <main className="mx-auto max-w-7xl space-y-4 px-4 pb-24 pt-4 sm:space-y-6 sm:px-6 sm:pt-6 lg:pb-10">
          <section className="no-scrollbar -mx-4 flex snap-x snap-mandatory gap-3 overflow-x-auto px-4 pb-1 sm:mx-0 sm:grid sm:grid-cols-2 sm:gap-4 sm:overflow-visible sm:px-0 sm:pb-0 lg:grid-cols-4">
            <div className="w-[72%] shrink-0 snap-start sm:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-2">
              <div className="flex items-center justify-between text-slate-500 text-xs font-medium">
                <span>TOTAL OBSERVASI BERSIH</span>
                <span className="flex h-8 w-8 items-center justify-center rounded-lg border border-emerald-500/30 bg-emerald-500/10">
                  <Sparkles className="w-4 h-4 text-emerald-700" />
                </span>
              </div>
              <div className="font-mono text-xl sm:text-3xl font-bold text-slate-800 tracking-tight tabular-nums">
                {filteredRows.length.toLocaleString("id-ID")}
              </div>
              <div className="flex flex-col items-start gap-1 text-xs text-slate-500 sm:flex-row sm:items-center sm:justify-between">
                <span>Dari {rawRows.length.toLocaleString("id-ID")} baris mentah</span>
                <span className="px-2 py-0.5 rounded-full bg-emerald-500/10 text-emerald-700 border border-emerald-500/20">
                  {selectedGroups.length} Kelompok
                </span>
              </div>
            </div>

            <div className="w-[72%] shrink-0 snap-start sm:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-2">
              <div className="flex items-center justify-between gap-2 text-slate-500 text-xs font-medium">
                <span className="min-w-0 break-all sm:truncate">RATA-RATA {metric1Col.toUpperCase()}</span>
                <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-amber-500/30 bg-amber-500/10">
                  <Thermometer className="w-4 h-4 text-amber-400" />
                </span>
              </div>
              <div className="font-mono text-xl sm:text-3xl font-bold text-slate-800 tracking-tight tabular-nums">
                {summaryM1.mean.toFixed(2)}
                {metric1Col.toLowerCase().includes("suhu") ? " °C" : ""}
              </div>
              <div className="flex flex-col items-start gap-1 text-xs tabular-nums text-slate-500 sm:flex-row sm:items-center sm:justify-between">
                <span>
                  Min: {summaryM1.min.toFixed(1)} | Maks: {summaryM1.max.toFixed(1)}
                </span>
                <span className="text-slate-600">SD: {summaryM1.sd.toFixed(2)}</span>
              </div>
            </div>

            <div className="w-[72%] shrink-0 snap-start sm:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-2">
              <div className="flex items-center justify-between gap-2 text-slate-500 text-xs font-medium">
                <span className="min-w-0 break-all sm:truncate">RATA-RATA {metric2Col.toUpperCase()}</span>
                <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-cyan-500/30 bg-cyan-500/10">
                  <Droplets className="w-4 h-4 text-cyan-700" />
                </span>
              </div>
              <div className="font-mono text-xl sm:text-3xl font-bold text-slate-800 tracking-tight tabular-nums">
                {summaryM2.mean.toFixed(2)}
                {metric2Col.toLowerCase().includes("kelembap") ? "%" : ""}
              </div>
              <div className="flex flex-col items-start gap-1 text-xs tabular-nums text-slate-500 sm:flex-row sm:items-center sm:justify-between">
                <span>
                  Min: {summaryM2.min.toFixed(1)} | Maks: {summaryM2.max.toFixed(1)}
                </span>
                <span className="text-slate-600">SD: {summaryM2.sd.toFixed(2)}</span>
              </div>
            </div>

            <div className="w-[72%] shrink-0 snap-start sm:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-2">
              <div className="flex items-center justify-between text-slate-500 text-xs font-medium">
                <span>KORELASI PEARSON (r)</span>
                <span className="flex h-8 w-8 items-center justify-center rounded-lg border border-violet-500/30 bg-violet-500/10">
                  <TrendingUp className="w-4 h-4 text-violet-700" />
                </span>
              </div>
              <div className="font-mono text-xl sm:text-3xl font-bold text-slate-800 tracking-tight tabular-nums">
                {pearsonReg.r.toFixed(4)}
              </div>
              <div className="flex flex-col items-start gap-1 text-xs tabular-nums text-slate-500 sm:flex-row sm:items-center sm:justify-between">
                <span>R² = {(pearsonReg.r2 * 100).toFixed(1)}%</span>
                <span className="px-2 py-0.5 rounded-full bg-violet-500/10 text-violet-700 border border-violet-500/20">
                  {Math.abs(pearsonReg.r) >= 0.5 ? "Korelasi Kuat" : "Korelasi Sedang"}
                </span>
              </div>
            </div>
          </section>

          {activeTab === "visualisasi" && (
            <div className="space-y-3 sm:space-y-6">
              <p className="text-center text-xs text-slate-500 lg:hidden">Geser ke samping untuk melihat yang lain ›</p>
              <div className="no-scrollbar -mx-4 flex snap-x snap-mandatory items-start gap-3 overflow-x-auto px-4 pb-2 lg:mx-0 lg:grid lg:grid-cols-2 lg:items-stretch lg:gap-6 lg:overflow-visible lg:px-0 lg:pb-0">
                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4]">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-slate-800">
                      Tren {metric1Col} per Jam
                    </h2>
<p className="mt-0.5 text-xs text-slate-500">Rata-rata tiap jam per kelompok, untuk melihat pola harian.</p>
                  </div>
                  <div className="h-64 sm:h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <LineChart data={hourlyM1.chartData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#d5cfe4" />
                        <XAxis dataKey="timeLabel" stroke="#64748b" fontSize={11} />
                        <YAxis stroke="#64748b" fontSize={11} domain={["auto", "auto"]} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: "12px", paddingTop: 8 }} />
                        {hourlyM1.groups.map((grp, idx) => (
                          <Line
                            key={grp}
                            type="monotone"
                            dataKey={grp}
                            stroke={CHART_COLORS[idx % CHART_COLORS.length]}
                            strokeWidth={2.4}
                            dot={{ r: 3 }}
                            activeDot={{ r: 5 }}
                          />
                        ))}
                      </LineChart>
                    </ResponsiveContainer>
                  </div>
                  {insights.tren1 && (
                    <p className="mt-4 border-t border-[#d5cfe4] pt-3 text-sm leading-relaxed text-slate-600">
                      <span className="font-semibold text-slate-800">Analisis: </span>
                      {insights.tren1}
                    </p>
                  )}
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4]">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-slate-800">
                      Regresi {metric1Col} vs {metric2Col}
                    </h2>
<p className="mt-0.5 text-xs text-slate-500">Satu titik = satu observasi. Garis menunjukkan arah hubungan X dan Y.</p>
                    <div className="mt-2 flex flex-wrap items-center gap-2">
                      <code className="rounded-lg border border-[#d5cfe4] bg-[#ebe7f3] px-2.5 py-1 font-mono text-xs tabular-nums text-cyan-700">
                        ŷ = {pearsonReg.intercept.toFixed(2)} {pearsonReg.slope >= 0 ? "+" : "−"}{" "}
                        {Math.abs(pearsonReg.slope).toFixed(2)}·x
                      </code>
                      <code className="rounded-lg border border-[#d5cfe4] bg-[#ebe7f3] px-2.5 py-1 font-mono text-xs tabular-nums text-slate-800">
                        R² = {pearsonReg.r2.toFixed(4)}
                      </code>
                    </div>
                  </div>
                  <div className="h-64 sm:h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <ScatterChart margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#d5cfe4" />
                        <XAxis
                          type="number"
                          dataKey="x"
                          name={metric1Col}
                          stroke="#64748b"
                          fontSize={11}
                          domain={["auto", "auto"]}
                        />
                        <YAxis
                          type="number"
                          dataKey="y"
                          name={metric2Col}
                          stroke="#64748b"
                          fontSize={11}
                          domain={["auto", "auto"]}
                        />
                        <Tooltip
                          cursor={{ strokeDasharray: "3 3", stroke: "#a8a2bd" }}
                          content={<CustomTooltip />}
                        />
                        <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: "11px", paddingTop: 8 }} />
                        {scatterByGroup.map((grpObj, idx) => (
                          <Scatter
                            key={grpObj.name}
                            name={grpObj.name.replace(/\s*\(.*?\)/, "")}
                            data={grpObj.points}
                            fill={CHART_COLORS[idx % CHART_COLORS.length]}
                            fillOpacity={0.65}
                          />
                        ))}
                        {regressionLine.length === 2 && (
                          <Scatter
                            name="Garis Regresi"
                            data={regressionLine}
                            line={{ stroke: "#334155", strokeWidth: 2.5 }}
                            shape={() => null}
                          />
                        )}
                      </ScatterChart>
                    </ResponsiveContainer>
                  </div>
                  {insights.regresi && (
                    <p className="mt-4 border-t border-[#d5cfe4] pt-3 text-sm leading-relaxed text-slate-600">
                      <span className="font-semibold text-slate-800">Analisis: </span>
                      {insights.regresi}
                    </p>
                  )}
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4]">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-slate-800">
                      Tren {metric2Col} per Jam
                    </h2>
<p className="mt-0.5 text-xs text-slate-500">Rata-rata tiap jam per kelompok, untuk melihat pola harian.</p>
                  </div>
                  <div className="h-64 sm:h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <LineChart data={hourlyM2.chartData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#d5cfe4" />
                        <XAxis dataKey="timeLabel" stroke="#64748b" fontSize={11} />
                        <YAxis stroke="#64748b" fontSize={11} domain={["auto", "auto"]} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: "12px", paddingTop: 8 }} />
                        {hourlyM2.groups.map((grp, idx) => (
                          <Line
                            key={grp}
                            type="monotone"
                            dataKey={grp}
                            stroke={CHART_COLORS[idx % CHART_COLORS.length]}
                            strokeWidth={2.4}
                            dot={{ r: 3 }}
                          />
                        ))}
                      </LineChart>
                    </ResponsiveContainer>
                  </div>
                  {insights.tren2 && (
                    <p className="mt-4 border-t border-[#d5cfe4] pt-3 text-sm leading-relaxed text-slate-600">
                      <span className="font-semibold text-slate-800">Analisis: </span>
                      {insights.tren2}
                    </p>
                  )}
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4]">
                  <div className="mb-4 flex items-start justify-between gap-2">
                    <div>
                      <h2 className="text-base font-semibold text-slate-800">Rata-Rata per Kelompok</h2>
<p className="mt-0.5 text-xs text-slate-500">Batang membandingkan rata-rata X dan Y antar kelompok.</p>
                    </div>
                    <SigBadge p={anovaM1.pValue} />
                  </div>
                  <div className="h-64 sm:h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={groupComparisonData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#d5cfe4" />
                        <XAxis dataKey="group" stroke="#64748b" fontSize={11} />
                        <YAxis stroke="#64748b" fontSize={11} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: "12px", paddingTop: 8 }} />
                        <Bar
                          dataKey="mean1"
                          name={`Mean ${metric1Col}`}
                          fill="#e9a23b"
                          radius={[6, 6, 0, 0]}
                        />
                        <Bar
                          dataKey="mean2"
                          name={`Mean ${metric2Col}`}
                          fill="#5aa9e6"
                          radius={[6, 6, 0, 0]}
                        />
                        <ReferenceLine y={summaryM1.mean} stroke="#f59e0b" strokeDasharray="3 3" />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                  {insights.kelompok && (
                    <p className="mt-4 border-t border-[#d5cfe4] pt-3 text-sm leading-relaxed text-slate-600">
                      <span className="font-semibold text-slate-800">Analisis: </span>
                      {insights.kelompok}
                    </p>
                  )}
                </div>
              </div>
            </div>
          )}

          {activeTab === "statistik" && (
            <div className="space-y-3 sm:space-y-6">
              <p className="text-center text-xs text-slate-500 lg:hidden">Geser ke samping untuk melihat yang lain ›</p>
              <div className="no-scrollbar -mx-4 flex snap-x snap-mandatory items-start gap-3 overflow-x-auto px-4 pb-2 lg:mx-0 lg:grid lg:grid-cols-2 lg:items-stretch lg:gap-6 lg:overflow-visible lg:px-0 lg:pb-0">
                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div><h3 className="font-semibold text-slate-800">1. Normalitas (Kolmogorov-Smirnov)</h3><p className="mt-0.5 text-xs text-slate-500">Menguji apakah data berdistribusi normal. p &lt; 0,05 berarti tidak normal.</p></div>
                    <span className="text-xs px-2.5 py-0.5 rounded-full bg-[#ddd7ea] text-slate-600">
                      α = 0,05
                    </span>
                  </div>
                  <div className="space-y-2 text-sm">
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] flex items-center justify-between">
                      <div>
                        <div className="font-medium text-slate-700">{metric1Col}</div>
                        <div className="text-xs text-slate-500">
                          Statistik D = {normM1.d.toFixed(4)} | p-value {formatPValue(normM1.pValue)}
                        </div>
                      </div>
                      <SigBadge p={normM1.pValue} signLabel="Tidak Normal" nonLabel="Normal" />
                    </div>

                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] flex items-center justify-between">
                      <div>
                        <div className="font-medium text-slate-700">{metric2Col}</div>
                        <div className="text-xs text-slate-500">
                          Statistik D = {normM2.d.toFixed(4)} | p-value {formatPValue(normM2.pValue)}
                        </div>
                      </div>
                      <SigBadge p={normM2.pValue} signLabel="Tidak Normal" nonLabel="Normal" />
                    </div>
                  </div>
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div><h3 className="font-semibold text-slate-800">
                      2. Korelasi Pearson &amp; Regresi
                    </h3><p className="mt-0.5 text-xs text-slate-500">Mengukur kekuatan hubungan linear X dan Y, dari −1 sampai 1.</p></div>
                    <SigBadge p={pearsonReg.pValue} />
                  </div>
                  <div className="grid grid-cols-3 gap-2 text-center">
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4]">
                      <div className="text-xs text-slate-500">Koefisien r</div>
                      <div className="whitespace-nowrap text-base font-bold sm:text-lg text-cyan-700">{pearsonReg.r.toFixed(4)}</div>
                    </div>
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4]">
                      <div className="text-xs text-slate-500">Determinasi R²</div>
                      <div className="whitespace-nowrap text-base font-bold sm:text-lg text-slate-800">
                        {(pearsonReg.r2 * 100).toFixed(2)}%
                      </div>
                    </div>
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4]">
                      <div className="text-xs text-slate-500">p-value</div>
                      <div className="whitespace-nowrap text-base font-bold sm:text-lg text-emerald-700">
                        {formatPValue(pearsonReg.pValue)}
                      </div>
                    </div>
                  </div>
                  <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] text-xs font-mono text-slate-700">
                    Model: {metric2Col} = {pearsonReg.intercept.toFixed(2)}{" "}
                    {pearsonReg.slope >= 0 ? "+" : "−"} {Math.abs(pearsonReg.slope).toFixed(2)} ×{" "}
                    {metric1Col}
                  </div>
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div><h3 className="font-semibold text-slate-800">3. Welch t-Test</h3><p className="mt-0.5 text-xs text-slate-500">Membandingkan rata-rata X pada dua kelompok yang dipilih.</p></div>
                    {tTestResult && <SigBadge p={tTestResult.pValue} />}
                  </div>

                  <div className="grid grid-cols-2 gap-2 text-xs">
                    <select
                      value={tTestGroupA}
                      onChange={(e) => setTTestGroupA(e.target.value)}
                      className="p-2 rounded-lg bg-[#ebe7f3] border border-[#d5cfe4] text-slate-700"
                    >
                      {allGroups.map((g) => (
                        <option key={g} value={g}>
                          {g}
                        </option>
                      ))}
                    </select>
                    <select
                      value={tTestGroupB}
                      onChange={(e) => setTTestGroupB(e.target.value)}
                      className="p-2 rounded-lg bg-[#ebe7f3] border border-[#d5cfe4] text-slate-700"
                    >
                      {allGroups.map((g) => (
                        <option key={g} value={g}>
                          {g}
                        </option>
                      ))}
                    </select>
                  </div>

                  {tTestResult && (
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] space-y-1 text-xs">
                      <div className="flex justify-between text-slate-600">
                        <span>Rata-rata A vs B:</span>
                        <span className="font-semibold">
                          {tTestResult.mean1.toFixed(2)} vs {tTestResult.mean2.toFixed(2)}
                        </span>
                      </div>
                      <div className="flex justify-between text-slate-600">
                        <span>t (df):</span>
                        <span className="font-mono">
                          t = {tTestResult.t.toFixed(4)} (df = {tTestResult.df.toFixed(0)})
                        </span>
                      </div>
                      <div className="flex justify-between text-emerald-700 font-semibold">
                        <span>p-value:</span>
                        <span>{formatPValue(tTestResult.pValue)}</span>
                      </div>
                    </div>
                  )}
                </div>

                <div className="w-[88%] shrink-0 snap-center lg:w-auto p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div><h3 className="font-semibold text-slate-800">4. One-Way ANOVA</h3><p className="mt-0.5 text-xs text-slate-500">Menguji apakah rata-rata X dan Y berbeda di antara semua kelompok.</p></div>
                    <SigBadge
                      p={Math.max(anovaM1.pValue, anovaM2.pValue)}
                      signLabel="H₀ Ditolak"
                      nonLabel="H₀ Gagal Ditolak"
                    />
                  </div>

                  <div className="space-y-2 text-xs">
                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] flex items-center justify-between">
                      <div>
                        <div className="font-semibold text-slate-700">{metric1Col}</div>
                        <div className="text-slate-500">
                          F({anovaM1.df1}, {anovaM1.df2}) = {anovaM1.f.toFixed(4)} | η² ={" "}
                          {anovaM1.eta2.toFixed(4)}
                        </div>
                      </div>
                      <div className="text-right">
                        <div className="mb-1 font-mono font-bold tabular-nums text-slate-800">
                          p {formatPValue(anovaM1.pValue)}
                        </div>
                        <SigBadge p={anovaM1.pValue} />
                      </div>
                    </div>

                    <div className="p-3 rounded-xl bg-[#ebe7f3] border border-[#d5cfe4] flex items-center justify-between">
                      <div>
                        <div className="font-semibold text-slate-700">{metric2Col}</div>
                        <div className="text-slate-500">
                          F({anovaM2.df1}, {anovaM2.df2}) = {anovaM2.f.toFixed(4)} | η² ={" "}
                          {anovaM2.eta2.toFixed(4)}
                        </div>
                      </div>
                      <div className="text-right">
                        <div className="mb-1 font-mono font-bold tabular-nums text-slate-800">
                          p {formatPValue(anovaM2.pValue)}
                        </div>
                        <SigBadge p={anovaM2.pValue} />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="w-[88%] shrink-0 snap-center lg:w-auto lg:col-span-2 p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="flex flex-wrap items-center gap-2">
                      <h3 className="font-semibold text-slate-800">
                        5. Chi-Square (χ²)
                      </h3>
                      <SigBadge p={chiSquareResult.pValue} />
                    </div>
                    <p className="mt-0.5 text-xs text-slate-500">Menguji apakah ada hubungan antara kelompok dan kategori.</p>
                    <p className="font-mono text-xs tabular-nums text-slate-500">
                      χ² = {chiSquareResult.chi2.toFixed(4)} | df = {chiSquareResult.dof} | p-value{" "}
                      {formatPValue(chiSquareResult.pValue)}
                    </p>
                  </div>

                  <div className="flex items-center gap-2 text-xs">
                    <span className="text-slate-500">Kategori:</span>
                    <select
                      value={statusCol}
                      onChange={(e) => setStatusCol(e.target.value)}
                      className="p-2 rounded-lg bg-[#ebe7f3] border border-[#d5cfe4] text-slate-700"
                    >
                      {categoricalCols.map((c) => (
                        <option key={c} value={c}>
                          {c}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                {chiSquareResult.rowKeys.length > 0 && (
                  <div className="max-h-80 overflow-auto rounded-xl border border-[#d5cfe4]">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="sticky top-0 z-10 bg-[#f3f0f8]">
                        <tr className="border-b border-[#d5cfe4] text-slate-500">
                          <th className="py-2.5 px-3 font-medium">{groupCol}</th>
                          {chiSquareResult.colKeys.map((ck) => (
                            <th key={ck} className="py-2.5 px-3 font-medium text-right">
                              {ck}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#ddd7ea]">
                        {chiSquareResult.rowKeys.map((rk, i) => (
                          <tr key={rk} className="hover:bg-[#ebe7f3]">
                            <td className="py-2.5 px-3 font-medium text-slate-700">{rk}</td>
                            {chiSquareResult.matrix[i].map((val, j) => (
                              <td key={j} className="py-2.5 px-3 text-right font-mono text-slate-600">
                                {val.toLocaleString("id-ID")}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </div>
          )}

          {activeTab === "dataset" && (
            <div className="space-y-6">
              <div className="p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-3">
                <h3 className="font-semibold text-slate-800">
                  Statistik Deskriptif
                </h3>
<p className="mt-0.5 text-xs text-slate-500">Jumlah data, rata-rata, simpangan baku (SD), dan rentang nilai per kelompok.</p>
                <div className="max-h-96 overflow-auto rounded-xl border border-[#d5cfe4]">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-[#f3f0f8]">
                      <tr className="border-b border-[#d5cfe4] text-slate-500">
                        <th className="py-2.5 px-3">Kelompok</th>
                        <th className="py-2.5 px-3 text-right">Jumlah (N)</th>
                        <th className="py-2.5 px-3 text-right">Mean {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">SD {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">Min–Maks {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">Mean {metric2Col}</th>
                        <th className="py-2.5 px-3 text-right">SD {metric2Col}</th>
                        <th className="py-2.5 px-3 text-right">Min–Maks {metric2Col}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#ddd7ea]">
                      {groupComparisonData.map((row) => (
                        <tr key={row.fullGroup} className="hover:bg-[#ebe7f3]">
                          <td className="py-2.5 px-3 font-medium text-slate-700">{row.fullGroup}</td>
                          <td className="py-2.5 px-3 text-right font-mono">{row.count}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-amber-700">
                            {row.mean1}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-slate-500">{row.sd1}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-slate-600">
                            {row.min1} – {row.max1}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-cyan-700">
                            {row.mean2}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-slate-500">{row.sd2}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-slate-600">
                            {row.min2} – {row.max2}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="p-4 sm:p-6 rounded-xl bg-[#f3f0f8] border border-[#d5cfe4] space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="font-semibold text-slate-800">Pratinjau Data</h3>
<p className="mt-0.5 text-xs text-slate-500">Cuplikan data bersih. Gunakan pencarian untuk menyaring baris.</p>
                    <p className="text-xs tabular-nums text-slate-500">
                      {searchQuery.trim()
                        ? `Ditemukan ${matchedCount.toLocaleString("id-ID")} baris cocok dari ${filteredRows.length.toLocaleString("id-ID")} baris`
                        : `Menampilkan sampel dari total ${filteredRows.length.toLocaleString("id-ID")} baris`}
                      {matchedCount > 50 && ` (menampilkan ${previewRows.length} baris pertama)`}
                    </p>
                  </div>
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                    <input
                      type="text"
                      placeholder="Cari data..."
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      className="w-full sm:w-72 rounded-lg border border-[#d5cfe4] bg-[#ebe7f3] py-1.5 pl-8 pr-3 text-xs text-slate-700 transition focus:border-cyan-500 focus:outline-none"
                    />
                  </div>
                </div>

                <div className="max-h-[28rem] overflow-auto rounded-xl border border-[#d5cfe4]">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-[#f3f0f8]">
                      <tr className="border-b border-[#d5cfe4] text-slate-500">
                        {previewRows[0] &&
                          Object.keys(previewRows[0]).map((col) => (
                            <th key={col} className="py-2.5 px-3 font-medium whitespace-nowrap">
                              {col}
                            </th>
                          ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#ddd7ea]">
                      {previewRows.map((row, idx) => (
                        <tr key={idx} className="hover:bg-[#ebe7f3]">
                          {Object.values(row).map((val, j) => (
                            <td key={j} className="py-2 px-3 whitespace-nowrap font-mono tabular-nums text-slate-600">
                              {val === null ? "-" : String(val)}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </main>
        )}
      </div>

      {/* Navigasi bawah (HP) */}
      {hasData && (
        <nav className="fixed inset-x-0 bottom-0 z-40 grid grid-cols-3 border-t border-[#d5cfe4] bg-[#efebf6]/95 pb-[env(safe-area-inset-bottom)] backdrop-blur-md lg:hidden">
          {navItems.map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => {
                  setActiveTab(tab.id);
                  window.scrollTo({ top: 0 });
                }}
                className={`flex flex-col items-center gap-0.5 py-2.5 text-[11px] font-medium transition cursor-pointer ${
                  active ? "text-cyan-700" : "text-slate-500"
                }`}
              >
                <Icon className="h-5 w-5" />
                {tab.label}
              </button>
            );
          })}
        </nav>
      )}
    </div>
  );
}