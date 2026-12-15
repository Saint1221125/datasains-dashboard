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
  FileSpreadsheet,
  Clock,
  Tags,
  Search,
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

const CHART_COLORS = ["#06b6d4", "#10b981", "#8b5cf6", "#f59e0b", "#ec4899", "#3b82f6"];

// Tooltip gelap seragam untuk seluruh grafik (2 angka di belakang koma)
function CustomTooltip({ active, payload, label }) {
  if (!active || !payload || payload.length === 0) return null;
  const fmt = (v) => (typeof v === "number" ? v.toFixed(2) : v);
  const isScatter = payload[0]?.payload && "x" in payload[0].payload && "y" in payload[0].payload;
  return (
    <div className="rounded-xl border border-zinc-700 bg-zinc-900/95 px-3 py-2 text-xs shadow-xl backdrop-blur">
      {!isScatter && label !== undefined && label !== "" && (
        <div className="mb-1 font-semibold text-zinc-100">{label}</div>
      )}
      <div className="space-y-0.5">
        {payload.map((p, i) => (
          <div key={`${p.name}-${i}`} className="flex items-center justify-between gap-4">
            <span className="inline-flex items-center gap-1.5 text-zinc-300">
              <span
                className="h-2 w-2 rounded-full"
                style={{ backgroundColor: p.color || p.fill || p.stroke }}
              />
              {p.name}
            </span>
            <span className="font-mono tabular-nums text-white">{fmt(p.value)}</span>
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
          ? "border-emerald-500/30 bg-emerald-500/10 text-emerald-400"
          : "border-amber-500/30 bg-amber-500/10 text-amber-300"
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

  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100 pb-16">
      <header className="sticky top-0 z-30 border-b border-zinc-800/80 bg-zinc-950/85 backdrop-blur-md">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="w-9 h-9 rounded-xl bg-cyan-500/15 border border-cyan-500/30 flex items-center justify-center text-cyan-400">
              <Activity className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-semibold text-base sm:text-lg tracking-tight text-white">
                DataSains Dashboard
              </h1>
              <p className="text-xs text-zinc-400 hidden sm:block">
                Platform Eksplorasi Data &amp; Analisis Statistik Interaktif
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 sm:gap-3">
            {hasData ? (
              <>
                <span
                  title={fileName}
                  className="hidden md:inline-flex max-w-[16rem] items-center gap-1.5 px-3 py-1 rounded-full text-xs font-medium bg-emerald-500/10 border border-emerald-500/30 text-emerald-300"
                >
                  <span className="w-2 h-2 shrink-0 rounded-full bg-emerald-400 animate-pulse" />
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                  <span className="truncate">{fileName}</span>
                </span>

                <button
                  onClick={handleResetDashboard}
                  title="Kosongkan Dashboard"
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-zinc-900 hover:bg-zinc-800 border border-zinc-800 text-zinc-300 transition cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span className="hidden sm:inline">Reset Data</span>
                </button>
              </>
            ) : (
              <span className="hidden md:inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-medium bg-zinc-900 border border-zinc-800 text-zinc-400">
                <span className="w-2 h-2 rounded-full bg-amber-400" />
                Menunggu Dataset
              </span>
            )}

            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.xlsx,.xls"
              onChange={handleFileUpload}
              className="hidden"
            />
            <button
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold bg-white text-zinc-950 hover:bg-zinc-200 transition shadow-sm cursor-pointer"
            >
              <Upload className="w-4 h-4" />
              <span>Upload CSV / XLSX</span>
            </button>
          </div>
        </div>
      </header>

      {!hasData ? (
        <main className="max-w-3xl mx-auto px-4 sm:px-6 pt-16 sm:pt-24">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            className={`rounded-3xl border-2 border-dashed p-10 sm:p-14 text-center transition-all duration-300 cursor-pointer ${
              isDragging
                ? "border-cyan-400 bg-cyan-500/10 shadow-[0_0_48px_-8px_rgba(34,211,238,0.45)] scale-[1.01]"
                : "border-zinc-800 bg-zinc-900/50 hover:border-cyan-500/50 hover:bg-zinc-900/80 hover:shadow-[0_0_40px_-12px_rgba(34,211,238,0.35)]"
            }`}
          >
            <div className="w-14 h-14 mx-auto mb-5 rounded-2xl bg-cyan-500/15 border border-cyan-500/30 flex items-center justify-center text-cyan-400">
              <Upload className="w-7 h-7" />
            </div>

            <h2 className="text-xl sm:text-2xl font-semibold text-white mb-2">
              Belum Ada Dataset yang Dimuat
            </h2>
            <p className="text-sm text-zinc-400 max-w-lg mx-auto mb-7 leading-relaxed">
              Unggah file dataset berformat <strong className="text-zinc-200">.CSV</strong>,{" "}
              <strong className="text-zinc-200">.XLSX</strong>, atau{" "}
              <strong className="text-zinc-200">.XLS</strong> untuk menampilkan ringkasan KPI,
              visualisasi grafik interaktif, dan evaluasi 5 uji statistik TOR secara otomatis.
            </p>

            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                fileInputRef.current?.click();
              }}
              className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold bg-white text-zinc-950 hover:bg-zinc-200 transition shadow-sm cursor-pointer"
            >
              <Upload className="w-4 h-4" />
              <span>Pilih File CSV / Excel</span>
            </button>

            <p className="text-xs text-zinc-500 mt-4">
              Atau seret dan lepas (drag &amp; drop) file dataset kamu ke dalam kotak ini
            </p>
          </div>

          <ol className="mt-8 grid grid-cols-1 sm:grid-cols-3 gap-3">
            {[
              { n: 1, icon: Upload, title: "Unggah CSV/Excel", desc: "Seret atau pilih file dataset" },
              {
                n: 2,
                icon: Sparkles,
                title: "Pembersihan Otomatis & EDA",
                desc: "Outlier & NaN dibersihkan, statistik deskriptif disusun",
              },
              {
                n: 3,
                icon: FlaskConical,
                title: "Grafik & 5 Uji Statistik TOR",
                desc: "Visualisasi interaktif dan interpretasi uji",
              },
            ].map((step) => {
              const Icon = step.icon;
              return (
                <li
                  key={step.n}
                  className="flex items-start gap-3 rounded-2xl border border-zinc-800/80 bg-zinc-900/50 p-4 text-left"
                >
                  <span className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl border border-cyan-500/30 bg-cyan-500/10 text-cyan-400">
                    <Icon className="h-4 w-4" />
                  </span>
                  <div>
                    <div className="text-[11px] font-semibold uppercase tracking-wider text-cyan-400/80">
                      Langkah {step.n}
                    </div>
                    <div className="text-sm font-medium text-zinc-100">{step.title}</div>
                    <div className="mt-0.5 text-xs leading-relaxed text-zinc-400">{step.desc}</div>
                  </div>
                </li>
              );
            })}
          </ol>

          <div className="mt-6 rounded-2xl border border-zinc-800/80 bg-zinc-900/40 p-4">
            <div className="mb-3 text-xs font-medium text-zinc-400">Format kolom yang didukung</div>
            <div className="flex flex-wrap gap-2">
              <span className="inline-flex items-center gap-1.5 rounded-full border border-violet-500/30 bg-violet-500/10 px-3 py-1 text-xs text-violet-300">
                <Tags className="h-3.5 w-3.5" /> Kolom kelompok / titik (kategori)
              </span>
              <span className="inline-flex items-center gap-1.5 rounded-full border border-amber-500/30 bg-amber-500/10 px-3 py-1 text-xs text-amber-300">
                <Thermometer className="h-3.5 w-3.5" /> Variabel numerik (mis. suhu, kelembapan)
              </span>
              <span className="inline-flex items-center gap-1.5 rounded-full border border-cyan-500/30 bg-cyan-500/10 px-3 py-1 text-xs text-cyan-300">
                <Clock className="h-3.5 w-3.5" /> Kolom waktu / jam
              </span>
            </div>
          </div>
        </main>
      ) : (
        <main className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
          <section className="p-4 rounded-2xl bg-zinc-900/60 border border-zinc-800/80 flex flex-col xl:flex-row xl:items-center justify-between gap-4">
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1.5 text-xs font-medium text-zinc-400 mr-1">
                <Filter className="w-3.5 h-3.5 text-cyan-400" />
                Filter {groupCol || "Grup"}:
              </span>
              {allGroups.map((grp, i) => {
                const active = selectedGroups.includes(grp);
                const dotColor = CHART_COLORS[i % CHART_COLORS.length];
                return (
                  <button
                    key={grp}
                    onClick={() => toggleGroup(grp)}
                    className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-full text-xs font-medium border transition cursor-pointer ${
                      active
                        ? "bg-zinc-800 border-zinc-600 text-white shadow-sm"
                        : "bg-zinc-950/60 border-zinc-800/70 text-zinc-500 hover:text-zinc-300"
                    }`}
                  >
                    <span
                      className="w-2.5 h-2.5 rounded-full"
                      style={{ backgroundColor: active ? dotColor : "#52525b" }}
                    />
                    {grp}
                  </button>
                );
              })}
            </div>

            <div className="grid grid-cols-2 sm:flex sm:flex-wrap items-stretch gap-2 sm:gap-3 text-xs">
              <label className="col-span-2 sm:col-auto inline-flex items-center gap-2 cursor-pointer select-none bg-zinc-950 px-3 py-1.5 rounded-lg border border-zinc-800 hover:border-zinc-700 transition">
                <input
                  type="checkbox"
                  checked={autoClean}
                  onChange={(e) => setAutoClean(e.target.checked)}
                  className="accent-cyan-500 rounded"
                />
                <span className="text-zinc-300">Auto-Clean Outlier &amp; NaN</span>
              </label>

              <div className="flex min-w-0 items-center gap-1.5 bg-zinc-950 px-2.5 py-1.5 rounded-lg border border-zinc-800 focus-within:border-cyan-500/60 transition">
                <span className="text-zinc-500">Var X:</span>
                <select
                  value={metric1Col}
                  onChange={(e) => setMetric1Col(e.target.value)}
                  className="min-w-0 flex-1 bg-transparent text-zinc-200 font-medium focus:outline-none cursor-pointer"
                >
                  {numericCols.map((c) => (
                    <option key={c} value={c} className="bg-zinc-900">
                      {c}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex min-w-0 items-center gap-1.5 bg-zinc-950 px-2.5 py-1.5 rounded-lg border border-zinc-800 focus-within:border-cyan-500/60 transition">
                <span className="text-zinc-500">Var Y:</span>
                <select
                  value={metric2Col}
                  onChange={(e) => setMetric2Col(e.target.value)}
                  className="min-w-0 flex-1 bg-transparent text-zinc-200 font-medium focus:outline-none cursor-pointer"
                >
                  {numericCols.map((c) => (
                    <option key={c} value={c} className="bg-zinc-900">
                      {c}
                    </option>
                  ))}
                </select>
              </div>
            </div>
          </section>

          <section className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 border-t-2 border-t-emerald-500/60 space-y-2">
              <div className="flex items-center justify-between text-zinc-400 text-xs font-medium">
                <span>TOTAL OBSERVASI BERSIH</span>
                <span className="flex h-8 w-8 items-center justify-center rounded-lg border border-emerald-500/30 bg-emerald-500/10">
                  <Sparkles className="w-4 h-4 text-emerald-400" />
                </span>
              </div>
              <div className="text-3xl font-bold text-white tracking-tight tabular-nums">
                {filteredRows.length.toLocaleString("id-ID")}
              </div>
              <div className="flex items-center justify-between text-xs text-zinc-400">
                <span>Dari {rawRows.length.toLocaleString("id-ID")} baris mentah</span>
                <span className="px-2 py-0.5 rounded-full bg-emerald-500/10 text-emerald-400 border border-emerald-500/20">
                  {selectedGroups.length} Kelompok
                </span>
              </div>
            </div>

            <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 border-t-2 border-t-amber-500/60 space-y-2">
              <div className="flex items-center justify-between gap-2 text-zinc-400 text-xs font-medium">
                <span className="truncate">RATA-RATA {metric1Col.toUpperCase()}</span>
                <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-amber-500/30 bg-amber-500/10">
                  <Thermometer className="w-4 h-4 text-amber-400" />
                </span>
              </div>
              <div className="text-3xl font-bold text-white tracking-tight tabular-nums">
                {summaryM1.mean.toFixed(2)}
                {metric1Col.toLowerCase().includes("suhu") ? " °C" : ""}
              </div>
              <div className="flex items-center justify-between text-xs tabular-nums text-zinc-400">
                <span>
                  Min: {summaryM1.min.toFixed(1)} | Maks: {summaryM1.max.toFixed(1)}
                </span>
                <span className="text-zinc-300">SD: {summaryM1.sd.toFixed(2)}</span>
              </div>
            </div>

            <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 border-t-2 border-t-cyan-500/60 space-y-2">
              <div className="flex items-center justify-between gap-2 text-zinc-400 text-xs font-medium">
                <span className="truncate">RATA-RATA {metric2Col.toUpperCase()}</span>
                <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-cyan-500/30 bg-cyan-500/10">
                  <Droplets className="w-4 h-4 text-cyan-400" />
                </span>
              </div>
              <div className="text-3xl font-bold text-white tracking-tight tabular-nums">
                {summaryM2.mean.toFixed(2)}
                {metric2Col.toLowerCase().includes("kelembap") ? "%" : ""}
              </div>
              <div className="flex items-center justify-between text-xs tabular-nums text-zinc-400">
                <span>
                  Min: {summaryM2.min.toFixed(1)} | Maks: {summaryM2.max.toFixed(1)}
                </span>
                <span className="text-zinc-300">SD: {summaryM2.sd.toFixed(2)}</span>
              </div>
            </div>

            <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 border-t-2 border-t-violet-500/60 space-y-2">
              <div className="flex items-center justify-between text-zinc-400 text-xs font-medium">
                <span>KORELASI PEARSON (r)</span>
                <span className="flex h-8 w-8 items-center justify-center rounded-lg border border-violet-500/30 bg-violet-500/10">
                  <TrendingUp className="w-4 h-4 text-violet-400" />
                </span>
              </div>
              <div className="text-3xl font-bold text-white tracking-tight tabular-nums">
                {pearsonReg.r.toFixed(4)}
              </div>
              <div className="flex items-center justify-between text-xs tabular-nums text-zinc-400">
                <span>R² ={(pearsonReg.r2 * 100).toFixed(1)}%</span>
                <span className="px-2 py-0.5 rounded-full bg-violet-500/10 text-violet-300 border border-violet-500/20">
                  {Math.abs(pearsonReg.r) >= 0.5 ? "Korelasi Kuat" : "Korelasi Sedang"}
                </span>
              </div>
            </div>
          </section>

          <div className="flex items-center gap-2 border-b border-zinc-800 pb-px overflow-x-auto">
            {[
              { id: "visualisasi", label: "Visualisasi & Tren", icon: BarChart3 },
              { id: "statistik", label: "Uji Statistik TOR (5 Uji + Regresi)", icon: FlaskConical },
              { id: "dataset", label: "Eksplorasi Dataset & EDA", icon: Table2 },
            ].map((tab) => {
              const Icon = tab.icon;
              const active = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  onClick={() => setActiveTab(tab.id)}
                  className={`inline-flex items-center gap-2 px-4 py-2.5 text-sm font-medium border-b-2 transition whitespace-nowrap cursor-pointer ${
                    active
                      ? "border-cyan-400 text-cyan-400"
                      : "border-transparent text-zinc-400 hover:text-zinc-200"
                  }`}
                >
                  <Icon className="w-4 h-4" />
                  {tab.label}
                </button>
              );
            })}
          </div>

          {activeTab === "visualisasi" && (
            <div className="space-y-6">
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <div className="lg:col-span-7 p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-white">
                      Tren Rata-Rata {metric1Col} per Jam (24 Jam)
                    </h2>
                    <p className="text-xs text-zinc-400">
                      Agregasi rata-rata per jam untuk memudahkan pembacaan pola harian di setiap titik
                    </p>
                  </div>
                  <div className="h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <LineChart data={hourlyM1.chartData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#27272a" />
                        <XAxis dataKey="timeLabel" stroke="#a1a1aa" fontSize={11} />
                        <YAxis stroke="#a1a1aa" fontSize={11} domain={["auto", "auto"]} />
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
                </div>

                <div className="lg:col-span-5 p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-white">
                      Scatter Plot &amp; Regresi: {metric1Col} vs {metric2Col}
                    </h2>
                    <div className="mt-2 flex flex-wrap items-center gap-2">
                      <code className="rounded-lg border border-zinc-800 bg-zinc-950 px-2.5 py-1 font-mono text-xs tabular-nums text-cyan-300">
                        ŷ = {pearsonReg.intercept.toFixed(2)} {pearsonReg.slope >= 0 ? "+" : "−"}{" "}
                        {Math.abs(pearsonReg.slope).toFixed(2)}·x
                      </code>
                      <code className="rounded-lg border border-zinc-800 bg-zinc-950 px-2.5 py-1 font-mono text-xs tabular-nums text-white">
                        R² = {pearsonReg.r2.toFixed(4)}
                      </code>
                    </div>
                    <p className="mt-1.5 text-xs text-zinc-500">
                      x = {metric1Col} · ŷ = {metric2Col}
                    </p>
                  </div>
                  <div className="h-96">
                    <ResponsiveContainer width="100%" height="100%">
                      <ScatterChart margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#27272a" />
                        <XAxis
                          type="number"
                          dataKey="x"
                          name={metric1Col}
                          stroke="#a1a1aa"
                          fontSize={11}
                          domain={["auto", "auto"]}
                        />
                        <YAxis
                          type="number"
                          dataKey="y"
                          name={metric2Col}
                          stroke="#a1a1aa"
                          fontSize={11}
                          domain={["auto", "auto"]}
                        />
                        <Tooltip
                          cursor={{ strokeDasharray: "3 3", stroke: "#52525b" }}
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
                            line={{ stroke: "#f8fafc", strokeWidth: 2.5 }}
                            shape={() => null}
                          />
                        )}
                      </ScatterChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                <div className="lg:col-span-7 p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80">
                  <div className="mb-4">
                    <h2 className="text-base font-semibold text-white">
                      Tren Rata-Rata {metric2Col} per Jam (24 Jam)
                    </h2>
                    <p className="text-xs text-zinc-400">
                      Memperlihatkan pola fluktuasi harian berlawanan arah dengan variabel pertama
                    </p>
                  </div>
                  <div className="h-72">
                    <ResponsiveContainer width="100%" height="100%">
                      <LineChart data={hourlyM2.chartData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#27272a" />
                        <XAxis dataKey="timeLabel" stroke="#a1a1aa" fontSize={11} />
                        <YAxis stroke="#a1a1aa" fontSize={11} domain={["auto", "auto"]} />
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
                </div>

                <div className="lg:col-span-5 p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80">
                  <div className="mb-4 flex items-start justify-between gap-2">
                    <div>
                      <h2 className="text-base font-semibold text-white">
                        Perbandingan Rata-Rata Antar Kelompok (ANOVA)
                      </h2>
                      <p className="text-xs text-zinc-400">
                        F({metric1Col}) = {anovaM1.f.toFixed(2)} | F({metric2Col}) ={" "}
                        {anovaM2.f.toFixed(2)} (p {formatPValue(anovaM1.pValue)})
                      </p>
                    </div>
                    <SigBadge p={anovaM1.pValue} />
                  </div>
                  <div className="h-72">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={groupComparisonData} margin={{ top: 8, right: 16, bottom: 4, left: 0 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#27272a" />
                        <XAxis dataKey="group" stroke="#a1a1aa" fontSize={11} />
                        <YAxis stroke="#a1a1aa" fontSize={11} />
                        <Tooltip content={<CustomTooltip />} />
                        <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: "12px", paddingTop: 8 }} />
                        <Bar
                          dataKey="mean1"
                          name={`Mean ${metric1Col}`}
                          fill="#f59e0b"
                          radius={[6, 6, 0, 0]}
                        />
                        <Bar
                          dataKey="mean2"
                          name={`Mean ${metric2Col}`}
                          fill="#06b6d4"
                          radius={[6, 6, 0, 0]}
                        />
                        <ReferenceLine y={summaryM1.mean} stroke="#f59e0b" strokeDasharray="3 3" />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </div>
          )}

          {activeTab === "statistik" && (
            <div className="space-y-6">
              <div className="p-4 rounded-xl bg-cyan-950/30 border border-cyan-800/40 text-xs text-cyan-200 flex items-center justify-between flex-wrap gap-2">
                <span>
                  Seluruh uji statistik dievaluasi otomatis pada{" "}
                  <strong>{filteredRows.length.toLocaleString("id-ID")} observasi aktif</strong>{" "}
                  dengan taraf signifikansi <strong>α = 0,05</strong>.
                </span>
                <span className="font-mono text-cyan-300">H₀ ditolak jika p-value &lt; 0,05</span>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-semibold text-white">1. Uji Normalitas (Kolmogorov-Smirnov)</h3>
                    <span className="text-xs px-2.5 py-0.5 rounded-full bg-zinc-800 text-zinc-300">
                      α = 0,05
                    </span>
                  </div>
                  <div className="space-y-2 text-sm">
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 flex items-center justify-between">
                      <div>
                        <div className="font-medium text-zinc-200">{metric1Col}</div>
                        <div className="text-xs text-zinc-400">
                          Statistik D = {normM1.d.toFixed(4)} | p-value {formatPValue(normM1.pValue)}
                        </div>
                      </div>
                      <SigBadge p={normM1.pValue} signLabel="Tidak Normal" nonLabel="Normal" />
                    </div>

                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 flex items-center justify-between">
                      <div>
                        <div className="font-medium text-zinc-200">{metric2Col}</div>
                        <div className="text-xs text-zinc-400">
                          Statistik D = {normM2.d.toFixed(4)} | p-value {formatPValue(normM2.pValue)}
                        </div>
                      </div>
                      <SigBadge p={normM2.pValue} signLabel="Tidak Normal" nonLabel="Normal" />
                    </div>
                  </div>
                  <p className="text-xs text-zinc-400 leading-relaxed">
                    Catatan: Karena ukuran sampel besar, penyimpangan kecil akibat siklus harian
                    terdeteksi; berdasarkan Teorema Limit Pusat, uji parametrik tetap valid digunakan.
                  </p>
                </div>

                <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-semibold text-white">
                      2. Korelasi Pearson &amp; Regresi Linear
                    </h3>
                    <SigBadge p={pearsonReg.pValue} />
                  </div>
                  <div className="grid grid-cols-3 gap-2 text-center">
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800">
                      <div className="text-xs text-zinc-400">Koefisien r</div>
                      <div className="text-lg font-bold text-cyan-400">{pearsonReg.r.toFixed(4)}</div>
                    </div>
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800">
                      <div className="text-xs text-zinc-400">Determinasi R²</div>
                      <div className="text-lg font-bold text-white">
                        {(pearsonReg.r2 * 100).toFixed(2)}%
                      </div>
                    </div>
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800">
                      <div className="text-xs text-zinc-400">p-value</div>
                      <div className="text-lg font-bold text-emerald-400">
                        {formatPValue(pearsonReg.pValue)}
                      </div>
                    </div>
                  </div>
                  <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 text-xs font-mono text-zinc-200">
                    Model: {metric2Col} = {pearsonReg.intercept.toFixed(2)}{" "}
                    {pearsonReg.slope >= 0 ? "+" : "−"} {Math.abs(pearsonReg.slope).toFixed(2)} ×{" "}
                    {metric1Col}
                  </div>
                </div>

                <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-semibold text-white">3. Independent t-Test (Welch)</h3>
                    {tTestResult && <SigBadge p={tTestResult.pValue} />}
                  </div>

                  <div className="grid grid-cols-2 gap-2 text-xs">
                    <select
                      value={tTestGroupA}
                      onChange={(e) => setTTestGroupA(e.target.value)}
                      className="p-2 rounded-lg bg-zinc-950 border border-zinc-800 text-zinc-200"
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
                      className="p-2 rounded-lg bg-zinc-950 border border-zinc-800 text-zinc-200"
                    >
                      {allGroups.map((g) => (
                        <option key={g} value={g}>
                          {g}
                        </option>
                      ))}
                    </select>
                  </div>

                  {tTestResult && (
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 space-y-1 text-xs">
                      <div className="flex justify-between text-zinc-300">
                        <span>Rata-rata Kelompok 1 vs 2 ({metric1Col}):</span>
                        <span className="font-semibold">
                          {tTestResult.mean1.toFixed(2)} vs {tTestResult.mean2.toFixed(2)}
                        </span>
                      </div>
                      <div className="flex justify-between text-zinc-300">
                        <span>Statistik t &amp; Derajat Bebas (df):</span>
                        <span className="font-mono">
                          t = {tTestResult.t.toFixed(4)} (df = {tTestResult.df.toFixed(0)})
                        </span>
                      </div>
                      <div className="flex justify-between text-emerald-400 font-semibold">
                        <span>p-value:</span>
                        <span>{formatPValue(tTestResult.pValue)}</span>
                      </div>
                    </div>
                  )}
                </div>

                <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="font-semibold text-white">4. One-Way ANOVA (Antar Semua Kelompok)</h3>
                    <SigBadge
                      p={Math.max(anovaM1.pValue, anovaM2.pValue)}
                      signLabel="H₀ Ditolak"
                      nonLabel="H₀ Gagal Ditolak"
                    />
                  </div>

                  <div className="space-y-2 text-xs">
                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 flex items-center justify-between">
                      <div>
                        <div className="font-semibold text-zinc-200">{metric1Col}</div>
                        <div className="text-zinc-400">
                          F({anovaM1.df1}, {anovaM1.df2}) = {anovaM1.f.toFixed(4)} | η² ={" "}
                          {anovaM1.eta2.toFixed(4)}
                        </div>
                      </div>
                      <div className="text-right">
                        <div className="mb-1 font-mono font-bold tabular-nums text-white">
                          p {formatPValue(anovaM1.pValue)}
                        </div>
                        <SigBadge p={anovaM1.pValue} />
                      </div>
                    </div>

                    <div className="p-3 rounded-xl bg-zinc-950 border border-zinc-800 flex items-center justify-between">
                      <div>
                        <div className="font-semibold text-zinc-200">{metric2Col}</div>
                        <div className="text-zinc-400">
                          F({anovaM2.df1}, {anovaM2.df2}) = {anovaM2.f.toFixed(4)} | η² ={" "}
                          {anovaM2.eta2.toFixed(4)}
                        </div>
                      </div>
                      <div className="text-right">
                        <div className="mb-1 font-mono font-bold tabular-nums text-white">
                          p {formatPValue(anovaM2.pValue)}
                        </div>
                        <SigBadge p={anovaM2.pValue} />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <div className="flex flex-wrap items-center gap-2">
                      <h3 className="font-semibold text-white">
                        5. Uji Chi-Square (χ²) — Hubungan Kelompok &amp; Kategori Status
                      </h3>
                      <SigBadge p={chiSquareResult.pValue} />
                    </div>
                    <p className="font-mono text-xs tabular-nums text-zinc-400">
                      χ² = {chiSquareResult.chi2.toFixed(4)} | df = {chiSquareResult.dof} | p-value{" "}
                      {formatPValue(chiSquareResult.pValue)}
                    </p>
                  </div>

                  <div className="flex items-center gap-2 text-xs">
                    <span className="text-zinc-400">Variabel Kategori:</span>
                    <select
                      value={statusCol}
                      onChange={(e) => setStatusCol(e.target.value)}
                      className="p-2 rounded-lg bg-zinc-950 border border-zinc-800 text-zinc-200"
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
                  <div className="max-h-80 overflow-auto rounded-xl border border-zinc-800">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="sticky top-0 z-10 bg-zinc-900">
                        <tr className="border-b border-zinc-800 text-zinc-400">
                          <th className="py-2.5 px-3 font-medium">{groupCol}</th>
                          {chiSquareResult.colKeys.map((ck) => (
                            <th key={ck} className="py-2.5 px-3 font-medium text-right">
                              {ck}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-zinc-800/60">
                        {chiSquareResult.rowKeys.map((rk, i) => (
                          <tr key={rk} className="hover:bg-zinc-800/30">
                            <td className="py-2.5 px-3 font-medium text-zinc-200">{rk}</td>
                            {chiSquareResult.matrix[i].map((val, j) => (
                              <td key={j} className="py-2.5 px-3 text-right font-mono text-zinc-300">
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
              <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-3">
                <h3 className="font-semibold text-white">
                  Ringkasan Statistik Deskriptif (EDA) per {groupCol || "Kelompok"}
                </h3>
                <div className="max-h-96 overflow-auto rounded-xl border border-zinc-800">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-zinc-900">
                      <tr className="border-b border-zinc-800 text-zinc-400">
                        <th className="py-2.5 px-3">Kelompok / Titik</th>
                        <th className="py-2.5 px-3 text-right">Jumlah (N)</th>
                        <th className="py-2.5 px-3 text-right">Mean {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">SD {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">Min–Maks {metric1Col}</th>
                        <th className="py-2.5 px-3 text-right">Mean {metric2Col}</th>
                        <th className="py-2.5 px-3 text-right">SD {metric2Col}</th>
                        <th className="py-2.5 px-3 text-right">Min–Maks {metric2Col}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-zinc-800/60">
                      {groupComparisonData.map((row) => (
                        <tr key={row.fullGroup} className="hover:bg-zinc-800/30">
                          <td className="py-2.5 px-3 font-medium text-zinc-200">{row.fullGroup}</td>
                          <td className="py-2.5 px-3 text-right font-mono">{row.count}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-amber-300">
                            {row.mean1}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-zinc-400">{row.sd1}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-zinc-300">
                            {row.min1} – {row.max1}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-cyan-300">
                            {row.mean2}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono text-zinc-400">{row.sd2}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-zinc-300">
                            {row.min2} – {row.max2}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="p-5 rounded-2xl bg-zinc-900/70 border border-zinc-800/80 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="font-semibold text-white">Pratinjau Data Bersih (50 Baris Awal)</h3>
                    <p className="text-xs tabular-nums text-zinc-400">
                      {searchQuery.trim()
                        ? `Ditemukan ${matchedCount.toLocaleString("id-ID")} baris cocok dari ${filteredRows.length.toLocaleString("id-ID")} baris`
                        : `Menampilkan sampel dari total ${filteredRows.length.toLocaleString("id-ID")} baris`}
                      {matchedCount > 50 && ` (menampilkan ${previewRows.length} baris pertama)`}
                    </p>
                  </div>
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-zinc-500" />
                    <input
                      type="text"
                      placeholder="Cari waktu, titik, atau status..."
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      className="w-full sm:w-72 rounded-lg border border-zinc-800 bg-zinc-950 py-1.5 pl-8 pr-3 text-xs text-zinc-200 transition focus:border-cyan-500 focus:outline-none"
                    />
                  </div>
                </div>

                <div className="max-h-[28rem] overflow-auto rounded-xl border border-zinc-800">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-zinc-900">
                      <tr className="border-b border-zinc-800 text-zinc-400">
                        {previewRows[0] &&
                          Object.keys(previewRows[0]).map((col) => (
                            <th key={col} className="py-2.5 px-3 font-medium whitespace-nowrap">
                              {col}
                            </th>
                          ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-zinc-800/60">
                      {previewRows.map((row, idx) => (
                        <tr key={idx} className="hover:bg-zinc-800/30">
                          {Object.values(row).map((val, j) => (
                            <td key={j} className="py-2 px-3 whitespace-nowrap text-zinc-300">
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
  );
}