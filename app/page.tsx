"use client";

import { useCallback, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

const COL_DATE_TIME = 1; // B - Date Time
const COL_TRANSACTION_ID = 4; // E - Transaction ID
const COL_TRANSACTION_TYPE = 6; // G - NORMAL
const COL_CATEGORY = 13; // N - Product Category (L1)
const COL_PRODUCT_NAME = 16; // Q - Product Name
const COL_QTY = 18; // S - Qty
const COL_PRICE = 20; // U - Product Sales Price

const VALID_CATEGORIES = new Set(["OPTICAL", "SUNGLASS"]);
const USD_TO_KRW = 1560;

const REPORT_TYPES = [
  "Sales Report",
  "Store Operations Report",
  "Inventory Report",
  "Customer Analysis Report",
] as const;

const LANGUAGES = ["English", "Korean", "Bilingual"] as const;

type CategoryKey = "SUNGLASS" | "OPTICAL";

type TopProduct = {
  productName: string;
  qty: number;
};

type ReportData = {
  totalSales: number;
  totalUnitsSold: number;
  transactionCount: number;
  categoryUnits: Record<CategoryKey, number>;
  hourlyUnits: number[];
  topProducts: TopProduct[];
};

function normalizeText(value: unknown) {
  return String(value ?? "").trim().toUpperCase();
}

function parseNumber(value: unknown) {
  if (typeof value === "number") return value;
  const cleaned = String(value ?? "").replace(/[^0-9.-]/g, "");
  return Number(cleaned) || 0;
}

function getHourFromExcelValue(value: unknown): number | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.getHours();
  }

  if (typeof value === "number") {
    const totalMinutes = Math.round((value % 1) * 24 * 60);
    return Math.floor(totalMinutes / 60);
  }

  const text = String(value ?? "").trim();
  if (!text) return null;

  const date = new Date(text);
  if (!Number.isNaN(date.getTime())) return date.getHours();

  const match = text.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    const hour = Number(match[1]);
    if (hour >= 0 && hour <= 23) return hour;
  }

  return null;
}

async function calculateReportData(file: File): Promise<ReportData> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, {
    type: "array",
    cellDates: true,
  });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: true,
  }) as unknown[][];

  let totalSales = 0;
  let totalUnitsSold = 0;
  const transactionSet = new Set<string>();
  const categoryUnits: Record<CategoryKey, number> = {
    SUNGLASS: 0,
    OPTICAL: 0,
  };
  const hourlyUnits = Array.from({ length: 10 }, () => 0); // 10:00 - 19:00
  const productQtyMap = new Map<string, number>();

  for (const row of rows) {
    const category = normalizeText(row[COL_CATEGORY]);
    if (!VALID_CATEGORIES.has(category)) continue;

    const qty = parseNumber(row[COL_QTY]);
    const price = parseNumber(row[COL_PRICE]);
    const transactionType = normalizeText(row[COL_TRANSACTION_TYPE]);
    const transactionId = String(row[COL_TRANSACTION_ID] ?? "").trim();

    totalSales += qty * Math.abs(price);
    totalUnitsSold += qty;

    if (
      transactionType === "NORMAL" &&
      transactionId !== "" &&
      (category === "OPTICAL" || category === "SUNGLASS")
    ) {
      transactionSet.add(transactionId);
    }

    // Category sales must match Total Units Sold.
    // Therefore, categoryUnits uses the same logic as totalUnitsSold:
    // include both positive sales and negative refund quantities.
    categoryUnits[category] += qty;

    // Hourly sales flow is based on positive sales only.
    if (qty > 0) {
      const hour = getHourFromExcelValue(row[COL_DATE_TIME]);
      if (hour !== null && hour >= 10 && hour <= 19) {
        hourlyUnits[hour - 10] += qty;
      }
    }

    // Product ranking must match Total Units Sold when all products are summed.
    // Therefore, productQtyMap uses the same net quantity logic as totalUnitsSold:
    // include both positive sales and negative refund quantities.
    const productName = String(row[COL_PRODUCT_NAME] ?? "").trim();
    if (productName) {
      productQtyMap.set(productName, (productQtyMap.get(productName) ?? 0) + qty);
    }
  }

  const topProducts = Array.from(productQtyMap.entries())
    .map(([productName, qty]) => ({ productName, qty }))
    .filter((product) => product.qty !== 0)
    .sort((a, b) => b.qty - a.qty)
    .slice(0, 10);

  return {
    totalSales,
    totalUnitsSold,
    transactionCount: transactionSet.size,
    categoryUnits,
    hourlyUnits,
    topProducts,
  };
}

function formatUSD(value: number) {
  return new Intl.NumberFormat("en-US", {
    style: "currency",
    currency: "USD",
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(value);
}

function formatKRW(value: number) {
  return new Intl.NumberFormat("ko-KR", {
    style: "currency",
    currency: "KRW",
    maximumFractionDigits: 0,
  }).format(value);
}

function formatNumber(value: number) {
  return new Intl.NumberFormat("en-US", {
    maximumFractionDigits: 0,
  }).format(value);
}

function CategoryPieChart({ categoryUnits }: { categoryUnits: Record<CategoryKey, number> }) {
  const sunglass = categoryUnits.SUNGLASS;
  const optical = categoryUnits.OPTICAL;
  const total = sunglass + optical;
  const sunglassPercent = total > 0 ? (sunglass / total) * 100 : 0;
  const opticalPercent = total > 0 ? (optical / total) * 100 : 0;

  const radius = 42;
  const circumference = 2 * Math.PI * radius;
  const sunglassDash = total > 0 ? (sunglass / total) * circumference : 0;
  const opticalDash = total > 0 ? (optical / total) * circumference : 0;

  return (
    <div className="flex items-center gap-6">
      <svg viewBox="0 0 120 120" className="h-28 w-28 shrink-0 print:h-24 print:w-24">
        <circle cx="60" cy="60" r={radius} fill="none" stroke="#e5e7eb" strokeWidth="20" />
        {total > 0 && (
          <>
            <circle
              cx="60"
              cy="60"
              r={radius}
              fill="none"
              stroke="#2563eb"
              strokeWidth="20"
              strokeDasharray={`${sunglassDash} ${circumference - sunglassDash}`}
              strokeDashoffset={circumference * 0.25}
              strokeLinecap="butt"
            />
            <circle
              cx="60"
              cy="60"
              r={radius}
              fill="none"
              stroke="#f97316"
              strokeWidth="20"
              strokeDasharray={`${opticalDash} ${circumference - opticalDash}`}
              strokeDashoffset={circumference * 0.25 - sunglassDash}
              strokeLinecap="butt"
            />
          </>
        )}
        <text x="60" y="56" textAnchor="middle" className="fill-zinc-900 text-[13px] font-bold">
          {formatNumber(total)}
        </text>
        <text x="60" y="72" textAnchor="middle" className="fill-zinc-500 text-[9px]">
          ea
        </text>
      </svg>

      <div className="space-y-3 text-sm">
        <div>
          <div className="flex items-center gap-2 font-semibold text-zinc-900">
            <span className="h-3 w-3 rounded-full bg-blue-600" />
            SUNGLASS
          </div>
          <p className="mt-1 text-zinc-600">
            {formatNumber(sunglass)} ea · {sunglassPercent.toFixed(1)}%
          </p>
        </div>
        <div>
          <div className="flex items-center gap-2 font-semibold text-zinc-900">
            <span className="h-3 w-3 rounded-full bg-orange-500" />
            OPTICAL
          </div>
          <p className="mt-1 text-zinc-600">
            {formatNumber(optical)} ea · {opticalPercent.toFixed(1)}%
          </p>
        </div>
      </div>
    </div>
  );
}

function HourlySalesFlow({ hourlyUnits }: { hourlyUnits: number[] }) {
  const labels = ["10", "11", "12", "13", "14", "15", "16", "17", "18", "19"];
  const width = 430;
  const height = 210;
  const padding = { top: 24, right: 16, bottom: 34, left: 32 };
  const chartWidth = width - padding.left - padding.right;
  const chartHeight = height - padding.top - padding.bottom;
  const maxValue = Math.max(...hourlyUnits, 1);

  const points = hourlyUnits.map((value, index) => {
    const x = padding.left + (chartWidth / (hourlyUnits.length - 1)) * index;
    const y = padding.top + chartHeight - (value / maxValue) * chartHeight;
    return { x, y, value };
  });

  const path = points.map((point, index) => `${index === 0 ? "M" : "L"} ${point.x} ${point.y}`).join(" ");

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className="h-52 w-full print:h-44">
      <line x1={padding.left} y1={padding.top} x2={padding.left} y2={padding.top + chartHeight} stroke="#d4d4d8" strokeWidth="1" />
      <line x1={padding.left} y1={padding.top + chartHeight} x2={padding.left + chartWidth} y2={padding.top + chartHeight} stroke="#d4d4d8" strokeWidth="1" />
      <path d={path} fill="none" stroke="#2563eb" strokeWidth="4" strokeLinecap="round" strokeLinejoin="round" />
      {points.map((point, index) => (
        <g key={labels[index]}>
          <circle cx={point.x} cy={point.y} r="4.5" fill="#2563eb" />
          <text x={point.x} y={point.y - 10} textAnchor="middle" className="fill-zinc-700 text-[11px] font-semibold">
            {point.value}
          </text>
          <text x={point.x} y={padding.top + chartHeight + 22} textAnchor="middle" className="fill-zinc-500 text-[10px]">
            {labels[index]}
          </text>
        </g>
      ))}
    </svg>
  );
}

function TopProductsTable({ products }: { products: TopProduct[] }) {
  return (
    <div className="overflow-hidden rounded-xl border border-zinc-200 bg-white">
      <table className="w-full text-left text-sm print:text-[11px]">
        <thead className="bg-zinc-50 text-xs uppercase tracking-wide text-zinc-500 print:text-[9px]">
          <tr>
            <th className="px-4 py-3 print:px-3 print:py-2">Product Name</th>
            <th className="px-4 py-3 text-right print:px-3 print:py-2">Qty</th>
          </tr>
        </thead>
        <tbody className="divide-y divide-zinc-100">
          {products.length > 0 ? (
            products.map((product) => (
              <tr key={product.productName}>
                <td className="px-4 py-2 font-medium text-zinc-900 print:px-3 print:py-1.5">{product.productName}</td>
                <td className="px-4 py-2 text-right font-semibold text-zinc-900 print:px-3 print:py-1.5">{formatNumber(product.qty)}</td>
              </tr>
            ))
          ) : (
            <tr>
              <td colSpan={2} className="px-4 py-6 text-center text-zinc-500">
                No product data
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [reportData, setReportData] = useState<ReportData | null>(null);
  const [footfall, setFootfall] = useState("");
  const [footfallKpi, setFootfallKpi] = useState<number | null>(null);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [reportType, setReportType] = useState<string>(REPORT_TYPES[0]);
  const [language, setLanguage] = useState<string>(LANGUAGES[0]);
  const inputRef = useRef<HTMLInputElement>(null);

  const handleFile = useCallback((selected: File | null) => {
    if (!selected) return;
    const valid =
      selected.name.endsWith(".xlsx") ||
      selected.name.endsWith(".xls") ||
      selected.type === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
      selected.type === "application/vnd.ms-excel";

    if (valid) {
      setFile(selected);
      setReportData(null);
      setFootfallKpi(null);
    }
  }, []);

  const onDrop = useCallback(
    (event: React.DragEvent) => {
      event.preventDefault();
      setIsDragging(false);
      handleFile(event.dataTransfer.files[0] ?? null);
    },
    [handleFile],
  );

  const onDragOver = useCallback((event: React.DragEvent) => {
    event.preventDefault();
    setIsDragging(true);
  }, []);

  const onDragLeave = useCallback((event: React.DragEvent) => {
    event.preventDefault();
    setIsDragging(false);
  }, []);

  const handleGenerate = useCallback(async () => {
    if (!file) return;
    setIsGenerating(true);
    try {
      const data = await calculateReportData(file);
      setReportData(data);
      setFootfallKpi(footfall ? Number(footfall) : 0);
    } finally {
      setIsGenerating(false);
    }
  }, [file, footfall]);

  const handlePrint = useCallback(() => {
    window.print();
  }, []);

  const metrics = useMemo(() => {
    if (!reportData || footfallKpi === null) return null;
    const totalSalesKRW = reportData.totalSales * USD_TO_KRW;
    const conversionRate = footfallKpi > 0 ? (reportData.transactionCount / footfallKpi) * 100 : 0;
    const customerSpendUSD = reportData.transactionCount > 0 ? reportData.totalSales / reportData.transactionCount : 0;
    const customerSpendKRW = customerSpendUSD * USD_TO_KRW;

    return [
      { label: "전체 매출(USD)", value: formatUSD(reportData.totalSales) },
      { label: "전체 매출(KRW)", value: formatKRW(totalSalesKRW) },
      { label: "전체 판매 수량", value: `${formatNumber(reportData.totalUnitsSold)} ea` },
      { label: "입점객", value: `${formatNumber(footfallKpi)} 명` },
      { label: "거래 건수", value: formatNumber(reportData.transactionCount) },
      { label: "전환률", value: `${conversionRate.toFixed(1)}%` },
      { label: "객단가(USD)", value: formatUSD(customerSpendUSD) },
      { label: "객단가(KRW)", value: formatKRW(customerSpendKRW) },
    ];
  }, [reportData, footfallKpi]);

  const selectClass =
    "w-full appearance-none rounded-xl border border-zinc-200 bg-white px-4 py-3 pr-10 text-sm text-zinc-900 shadow-sm transition-colors focus:border-zinc-400 focus:outline-none focus:ring-2 focus:ring-zinc-900/5";

  return (
    <div className="min-h-screen bg-zinc-50 px-4 py-10 text-zinc-900 sm:px-6 lg:px-8">
      <style jsx global>{`
        @media print {
          @page {
            size: A4 portrait;
            margin: 7mm;
          }

          html,
          body {
            width: 210mm;
            height: 297mm;
            margin: 0 !important;
            padding: 0 !important;
            background: white !important;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }

          body * {
            visibility: hidden !important;
          }

          #print-report,
          #print-report * {
            visibility: visible !important;
          }

          #print-report {
            position: fixed !important;
            left: 0 !important;
            top: 0 !important;
            width: 196mm !important;
            min-height: auto !important;
            max-height: 283mm !important;
            margin: 0 !important;
            padding: 0 !important;
            background: white !important;
            box-shadow: none !important;
            border: none !important;
            overflow: hidden !important;
            transform: none !important;
          }

          .no-print {
            display: none !important;
          }

          .report-card {
            box-shadow: none !important;
            page-break-inside: avoid !important;
            break-inside: avoid !important;
          }

          .print-compact {
            padding: 13px !important;
          }
        }
      `}</style>

      <main className="mx-auto max-w-6xl space-y-8">
        <section className="no-print rounded-3xl border border-zinc-200 bg-white p-8 shadow-sm">
          <div className="mb-8 text-center">
            <span className="mb-5 inline-flex items-center rounded-full border border-zinc-200 bg-zinc-50 px-3 py-1 text-xs font-medium tracking-wide text-zinc-600">
              AI-Powered Reporting
            </span>
            <h1 className="text-4xl font-semibold tracking-tight text-zinc-900 sm:text-5xl">
              Excel to PDF Report Generator
            </h1>
            <p className="mx-auto mt-5 max-w-xl text-base leading-relaxed text-zinc-500 sm:text-lg">
              Upload an Excel file and generate a professional one-page PDF report in seconds.
            </p>
          </div>

          <div className="grid gap-6 lg:grid-cols-[1.4fr_1fr]">
            <div
              role="button"
              tabIndex={0}
              onClick={() => inputRef.current?.click()}
              onKeyDown={(event) => {
                if (event.key === "Enter" || event.key === " ") inputRef.current?.click();
              }}
              onDrop={onDrop}
              onDragOver={onDragOver}
              onDragLeave={onDragLeave}
              className={`flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-6 py-16 transition-all duration-200 ${
                isDragging
                  ? "scale-[1.01] border-zinc-900 bg-zinc-50"
                  : "border-zinc-200 bg-zinc-50/60 hover:border-zinc-300 hover:bg-zinc-50"
              }`}
            >
              <input
                ref={inputRef}
                type="file"
                accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
                className="hidden"
                onChange={(event) => handleFile(event.target.files?.[0] ?? null)}
              />

              <div className="mb-4 flex h-14 w-14 items-center justify-center rounded-2xl bg-white shadow-sm ring-1 ring-zinc-200">
                <svg className="h-7 w-7 text-zinc-400" fill="none" viewBox="0 0 24 24" strokeWidth={1.5} stroke="currentColor" aria-hidden="true">
                  <path strokeLinecap="round" strokeLinejoin="round" d="M3 16.5v2.25A2.25 2.25 0 0 0 5.25 21h13.5A2.25 2.25 0 0 0 21 18.75V16.5m-13.5-9L12 3m0 0 4.5 4.5M12 3v13.5" />
                </svg>
              </div>

              {file ? (
                <>
                  <p className="text-sm font-medium text-zinc-900">{file.name}</p>
                  <p className="mt-1 text-xs text-zinc-500">Click or drag to replace</p>
                </>
              ) : (
                <>
                  <p className="text-sm font-medium text-zinc-900">Drag and drop your Excel file here</p>
                  <p className="mt-1 text-xs text-zinc-500">or click to browse · .xlsx, .xls</p>
                </>
              )}
            </div>

            <div className="space-y-4">
              <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-1">
                <div>
                  <label htmlFor="report-type" className="mb-2 block text-sm font-medium text-zinc-700">
                    Report Type
                  </label>
                  <select id="report-type" value={reportType} onChange={(event) => setReportType(event.target.value)} className={selectClass}>
                    {REPORT_TYPES.map((type) => (
                      <option key={type} value={type}>
                        {type}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label htmlFor="language" className="mb-2 block text-sm font-medium text-zinc-700">
                    Language
                  </label>
                  <select id="language" value={language} onChange={(event) => setLanguage(event.target.value)} className={selectClass}>
                    {LANGUAGES.map((lang) => (
                      <option key={lang} value={lang}>
                        {lang}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <label htmlFor="footfall" className="mb-2 block text-sm font-medium text-zinc-700">
                  Footfall
                </label>
                <input
                  id="footfall"
                  type="text"
                  inputMode="numeric"
                  placeholder="Enter total footfall"
                  value={footfall}
                  onChange={(event) => setFootfall(event.target.value.replace(/\D/g, ""))}
                  className="w-full rounded-xl border border-zinc-200 bg-white px-4 py-3 text-sm text-zinc-900 shadow-sm transition-colors placeholder:text-zinc-400 focus:border-zinc-400 focus:outline-none focus:ring-2 focus:ring-zinc-900/5"
                />
              </div>

              <button
                type="button"
                onClick={handleGenerate}
                disabled={!file || isGenerating}
                className="w-full rounded-xl bg-zinc-900 px-6 py-4 text-base font-semibold text-white shadow-sm transition-all duration-200 hover:bg-zinc-800 focus:outline-none focus:ring-2 focus:ring-zinc-900 focus:ring-offset-2 disabled:cursor-not-allowed disabled:bg-zinc-200 disabled:text-zinc-400"
              >
                {isGenerating ? "Generating..." : "Generate Report"}
              </button>

              {reportData && (
                <button
                  type="button"
                  onClick={handlePrint}
                  className="w-full rounded-xl border border-zinc-300 bg-white px-6 py-4 text-base font-semibold text-zinc-900 shadow-sm transition-all duration-200 hover:bg-zinc-50 focus:outline-none focus:ring-2 focus:ring-zinc-900 focus:ring-offset-2"
                >
                  Save as One-Page PDF
                </button>
              )}
            </div>
          </div>
        </section>

        {reportData && metrics && (
          <section id="print-report" className="mx-auto w-full max-w-5xl rounded-3xl border border-zinc-200 bg-white p-8 shadow-sm print:w-[196mm] print:max-w-none print:rounded-none print:p-0">
            <header className="mb-6 border-b border-zinc-200 pb-5 print:mb-4 print:pb-3">
              <h2 className="text-3xl font-bold tracking-tight text-zinc-950 print:text-2xl">Sales Report</h2>
            </header>

            <section className="report-card print-compact mb-6 rounded-2xl border border-zinc-200 bg-white p-6 print:mb-4 print:rounded-xl">
              <h3 className="mb-5 text-lg font-bold text-zinc-950 print:mb-3 print:text-base">핵심지표</h3>
              <div className="grid grid-cols-4 gap-4 print:gap-2.5">
                {metrics.map((metric) => (
                  <div key={metric.label} className="rounded-xl border border-zinc-100 bg-zinc-50 p-4 print:p-3">
                    <p className="text-xs font-medium text-zinc-500 print:text-[10px]">{metric.label}</p>
                    <p className="mt-2 text-xl font-bold text-zinc-950 print:mt-1 print:text-base">{metric.value}</p>
                  </div>
                ))}
              </div>
            </section>

            <section className="report-card print-compact rounded-2xl border border-zinc-200 bg-white p-6 print:rounded-xl">
              <h3 className="mb-5 text-lg font-bold text-zinc-950 print:mb-3 print:text-base">판매 분석</h3>

              <div className="grid gap-6 lg:grid-cols-2 print:grid-cols-2 print:gap-4">
                <div>
                  <h4 className="mb-4 text-base font-bold text-zinc-950 print:mb-2 print:text-sm">카테고리별 판매</h4>
                  <CategoryPieChart categoryUnits={reportData.categoryUnits} />
                </div>

                <div>
                  <h4 className="mb-4 text-base font-bold text-zinc-950 print:mb-2 print:text-sm">판매량 TOP 10</h4>
                  <TopProductsTable products={reportData.topProducts} />
                </div>
              </div>

              <div className="mt-6 print:mt-4">
                <h4 className="mb-4 text-base font-bold text-zinc-950 print:mb-2 print:text-sm">시간대별 판매흐름</h4>
                <HourlySalesFlow hourlyUnits={reportData.hourlyUnits} />
              </div>
            </section>
          </section>
        )}
      </main>
    </div>
  );
}