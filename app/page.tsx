"use client";

import { useCallback, useRef, useState } from "react";
import * as XLSX from "xlsx";

const COL_DATE_TIME = 1; // B - Date & Time
const COL_TRANSACTION_ID = 4; // E - Transaction ID
const COL_TRANSACTION_TYPE = 6; // G - Transaction Type
const COL_CATEGORY = 13; // N - Product Category (L1)
const COL_PRODUCT_NAME = 16; // Q - Product Name
const COL_QTY = 18; // S - Qty
const COL_PRICE = 20; // U - Product Sales Price

const USD_TO_KRW = 1560;

const REPORT_TYPES = [
  "Sales Report",
  "Store Operations Report",
  "Inventory Report",
  "Customer Analysis Report",
] as const;

const LANGUAGES = ["English", "Korean", "Bilingual"] as const;

type TopProduct = {
  name: string;
  qty: number;
};

type HourlySales = {
  hour: number;
  label: string;
  qty: number;
};

type ReportData = {
  totalSales: number;
  totalUnitsSold: number;
  transactionCount: number;
  categoryUnits: {
    SUNGLASS: number;
    OPTICAL: number;
  };
  hourlySales: HourlySales[];
  topProducts: TopProduct[];
};

function normalizeText(value: unknown): string {
  return String(value ?? "").trim().toUpperCase();
}

function toNumber(value: unknown): number {
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  const cleaned = String(value ?? "").replace(/,/g, "").trim();
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

function isValidCategory(category: string): boolean {
  return category === "OPTICAL" || category === "SUNGLASS";
}

function getHourFromExcelDateTime(value: unknown): number | null {
  if (value instanceof Date) return value.getHours();

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && typeof parsed.H === "number") return parsed.H;
  }

  const text = String(value ?? "").trim();
  if (!text) return null;

  const date = new Date(text);
  if (!Number.isNaN(date.getTime())) return date.getHours();

  const match = text.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    const hour = Number(match[1]);
    if (Number.isFinite(hour) && hour >= 0 && hour <= 23) return hour;
  }

  return null;
}

function formatUSD(value: number): string {
  return new Intl.NumberFormat("en-US", {
    style: "currency",
    currency: "USD",
    maximumFractionDigits: 0,
  }).format(value);
}

function formatKRW(value: number): string {
  return new Intl.NumberFormat("ko-KR", {
    style: "currency",
    currency: "KRW",
    maximumFractionDigits: 0,
  }).format(value);
}

function formatNumber(value: number): string {
  return new Intl.NumberFormat("en-US", {
    maximumFractionDigits: 0,
  }).format(value);
}

async function analyzeExcel(file: File): Promise<ReportData> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const firstSheetName = workbook.SheetNames[0];

  if (!firstSheetName) {
    return {
      totalSales: 0,
      totalUnitsSold: 0,
      transactionCount: 0,
      categoryUnits: { SUNGLASS: 0, OPTICAL: 0 },
      hourlySales: Array.from({ length: 10 }, (_, index) => ({
        hour: 10 + index,
        label: `${10 + index}:00`,
        qty: 0,
      })),
      topProducts: [],
    };
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: false,
  }) as unknown[][];

  let totalSales = 0;
  let totalUnitsSold = 0;
  const categoryUnits = { SUNGLASS: 0, OPTICAL: 0 };
  const transactionSet = new Set<string>();
  const productQtyMap = new Map<string, number>();
  const hourlyMap = new Map<number, number>();

  for (let hour = 10; hour <= 19; hour += 1) {
    hourlyMap.set(hour, 0);
  }

  for (const row of rows) {
    const category = normalizeText(row[COL_CATEGORY]);
    if (!isValidCategory(category)) continue;

    const qty = toNumber(row[COL_QTY]);
    const price = toNumber(row[COL_PRICE]);
    const productName = String(row[COL_PRODUCT_NAME] ?? "").trim();
    const transactionId = String(row[COL_TRANSACTION_ID] ?? "").trim();
    const transactionType = normalizeText(row[COL_TRANSACTION_TYPE]);

    totalSales += qty * Math.abs(price);
    totalUnitsSold += qty;

    if (category === "SUNGLASS") {
      categoryUnits.SUNGLASS += qty;
    } else if (category === "OPTICAL") {
      categoryUnits.OPTICAL += qty;
    }

    if (transactionType === "NORMAL" && transactionId) {
      transactionSet.add(transactionId);
    }

    if (productName) {
      productQtyMap.set(productName, (productQtyMap.get(productName) ?? 0) + qty);
    }

    if (qty > 0) {
      const hour = getHourFromExcelDateTime(row[COL_DATE_TIME]);
      if (hour !== null && hour >= 10 && hour <= 18) {
        hourlyMap.set(hour, (hourlyMap.get(hour) ?? 0) + qty);
      }
    }
  }

  const hourlySales: HourlySales[] = Array.from({ length: 10 }, (_, index) => {
    const hour = 10 + index;
    return {
      hour,
      label: `${hour}:00`,
      qty: hourlyMap.get(hour) ?? 0,
    };
  });

  const topProducts: TopProduct[] = Array.from(productQtyMap.entries())
    .map(([name, qty]) => ({ name, qty }))
    .filter((item) => item.qty !== 0)
    .sort((a, b) => b.qty - a.qty)
    .slice(0, 10);

  return {
    totalSales,
    totalUnitsSold,
    transactionCount: transactionSet.size,
    categoryUnits,
    hourlySales,
    topProducts,
  };
}

function PieChart({ sunglasses, optical }: { sunglasses: number; optical: number }) {
  const safeSunglasses = Math.max(0, sunglasses);
  const safeOptical = Math.max(0, optical);
  const total = safeSunglasses + safeOptical;
  const sunglassesPercent = total > 0 ? safeSunglasses / total : 0;
  const radius = 54;
  const circumference = 2 * Math.PI * radius;
  const sunglassesDash = circumference * sunglassesPercent;
  const opticalDash = circumference - sunglassesDash;

  return (
    <div className="flex items-center justify-center gap-6">
      <svg width="150" height="150" viewBox="0 0 150 150" className="shrink-0">
        <circle cx="75" cy="75" r={radius} fill="none" stroke="#f97316" strokeWidth="24" />
        {total > 0 && (
          <circle
            cx="75"
            cy="75"
            r={radius}
            fill="none"
            stroke="#2563eb"
            strokeWidth="24"
            strokeDasharray={`${sunglassesDash} ${opticalDash}`}
            strokeDashoffset={circumference * 0.25}
            strokeLinecap="butt"
            transform="rotate(-90 75 75)"
          />
        )}
        <text x="75" y="71" textAnchor="middle" className="fill-zinc-900 text-[15px] font-bold">
          {formatNumber(total)}
        </text>
        <text x="75" y="90" textAnchor="middle" className="fill-zinc-500 text-[10px]">
          ea
        </text>
      </svg>

      <div className="space-y-3 text-sm">
        <div>
          <div className="flex items-center gap-2">
            <span className="h-3 w-3 rounded-full bg-blue-600" />
            <span className="font-medium text-zinc-700">SUNGLASS</span>
          </div>
          <p className="mt-1 text-zinc-500">{formatNumber(sunglasses)} ea</p>
        </div>
        <div>
          <div className="flex items-center gap-2">
            <span className="h-3 w-3 rounded-full bg-orange-500" />
            <span className="font-medium text-zinc-700">OPTICAL</span>
          </div>
          <p className="mt-1 text-zinc-500">{formatNumber(optical)} ea</p>
        </div>
      </div>
    </div>
  );
}

function HourlyLineChart({ data }: { data: HourlySales[] }) {
  const width = 760;
  const height = 260;
  const paddingLeft = 54;
  const paddingRight = 54;
  const paddingTop = 34;
  const paddingBottom = 58;
  const chartWidth = width - paddingLeft - paddingRight;
  const chartHeight = height - paddingTop - paddingBottom;
  const maxQty = Math.max(1, ...data.map((item) => item.qty));

  const points = data.map((item, index) => {
    const x = paddingLeft + (chartWidth / Math.max(1, data.length - 1)) * index;
    const y = paddingTop + chartHeight - (item.qty / maxQty) * chartHeight;
    return { ...item, x, y };
  });

  const linePath = points
    .map((point, index) => `${index === 0 ? "M" : "L"} ${point.x} ${point.y}`)
    .join(" ");

  return (
    <div className="h-full w-full overflow-visible px-2 pb-4 pt-2">
      <svg viewBox={`0 0 ${width} ${height}`} className="h-full w-full overflow-visible" preserveAspectRatio="xMidYMid meet">
        {[0, 0.25, 0.5, 0.75, 1].map((ratio) => {
          const y = paddingTop + chartHeight * ratio;
          return (
            <line
              key={ratio}
              x1={paddingLeft}
              y1={y}
              x2={width - paddingRight}
              y2={y}
              stroke="#e4e4e7"
              strokeWidth="1"
            />
          );
        })}

        <path d={linePath} fill="none" stroke="#2563eb" strokeWidth="5" strokeLinejoin="round" strokeLinecap="round" />

        {points.map((point) => {
          const valueLabelY = Math.max(16, point.y - 16);
          return (
            <g key={point.label}>
              <circle cx={point.x} cy={point.y} r="7" fill="#2563eb" />
              <text
                x={point.x}
                y={valueLabelY}
                textAnchor="middle"
                className="fill-zinc-900 text-[13px] font-bold"
              >
                {formatNumber(point.qty)}
              </text>
              <text x={point.x} y={height - 18} textAnchor="middle" className="fill-zinc-500 text-[12px]">
                {point.label}
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
}

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [footfall, setFootfall] = useState("");
  const [reportType, setReportType] = useState<string>(REPORT_TYPES[0]);
  const [language, setLanguage] = useState<string>(LANGUAGES[0]);
  const [reportData, setReportData] = useState<ReportData | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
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
    }
  }, []);

  const onDrop = useCallback(
    (event: React.DragEvent<HTMLDivElement>) => {
      event.preventDefault();
      setIsDragging(false);
      handleFile(event.dataTransfer.files[0] ?? null);
    },
    [handleFile],
  );

  const onDragOver = useCallback((event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(true);
  }, []);

  const onDragLeave = useCallback((event: React.DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setIsDragging(false);
  }, []);

  const handleGenerate = useCallback(async () => {
    if (!file) return;
    setIsGenerating(true);
    try {
      const data = await analyzeExcel(file);
      setReportData(data);
    } finally {
      setIsGenerating(false);
    }
  }, [file]);

  const handlePrint = useCallback(() => {
    window.print();
  }, []);

  const footfallNumber = toNumber(footfall);
  const transactionCount = reportData?.transactionCount ?? 0;
  const totalSales = reportData?.totalSales ?? 0;
  const totalSalesKRW = totalSales * USD_TO_KRW;
  const customerSpendUSD = transactionCount > 0 ? totalSales / transactionCount : 0;
  const customerSpendKRW = customerSpendUSD * USD_TO_KRW;
  const conversionRate = footfallNumber > 0 && transactionCount > 0 ? (transactionCount / footfallNumber) * 100 : 0;

  const kpiItems = reportData
    ? [
        { label: "전체 매출(USD)", value: formatUSD(totalSales) },
        { label: "전체 매출(KRW)", value: formatKRW(totalSalesKRW) },
        { label: "전체 판매 수량", value: `${formatNumber(reportData.totalUnitsSold)} ea` },
        { label: "입점객", value: `${formatNumber(footfallNumber)} 명` },
        { label: "거래 건수", value: formatNumber(transactionCount) },
        { label: "전환률", value: `${conversionRate.toFixed(1)}%` },
        { label: "객단가(USD)", value: formatUSD(customerSpendUSD) },
        { label: "객단가(KRW)", value: formatKRW(customerSpendKRW) },
      ]
    : [];

  const selectClass =
    "w-full appearance-none rounded-xl border border-zinc-200 bg-white px-4 py-3 pr-10 text-sm text-zinc-900 shadow-sm transition-colors focus:border-zinc-400 focus:outline-none focus:ring-2 focus:ring-zinc-900/5";

  return (
    <div className="min-h-screen bg-zinc-100 px-4 py-10 text-zinc-900 sm:px-6 lg:px-8">
      <style jsx global>{`
        @media print {
          @page {
            size: A4 portrait;
            margin: 8mm;
          }

          html,
          body {
            background: white !important;
            -webkit-print-color-adjust: exact !important;
            print-color-adjust: exact !important;
          }

          .no-print {
            display: none !important;
          }

          .print-container {
            width: 100% !important;
            max-width: none !important;
            margin: 0 !important;
            padding: 0 !important;
          }

          .report-card {
            box-shadow: none !important;
            border: 1px solid #e4e4e7 !important;
            padding: 14px !important;
          }

          .print-compact-title {
            margin-bottom: 8px !important;
          }

          .print-kpi-grid {
            gap: 6px !important;
          }

          .print-kpi-card {
            padding: 8px !important;
          }

          .print-kpi-value {
            font-size: 14px !important;
          }

          .print-analysis-grid {
            gap: 8px !important;
          }

          .print-section-card {
            padding: 10px !important;
          }

          .print-hourly {
            height: 180px !important;
            overflow: visible !important;
          }
        }
      `}</style>

      <main className="print-container mx-auto max-w-7xl">
        <section className="no-print mb-8 rounded-3xl border border-zinc-200 bg-white p-6 shadow-sm">
          <div className="mb-8 text-center">
            <span className="mb-4 inline-flex items-center rounded-full border border-zinc-200 bg-zinc-50 px-3 py-1 text-xs font-medium tracking-wide text-zinc-600">
              AI-Powered Reporting
            </span>
            <h1 className="text-4xl font-semibold tracking-tight text-zinc-900 sm:text-5xl">
              Excel to PDF Report Generator
            </h1>
            <p className="mx-auto mt-4 max-w-2xl text-base leading-relaxed text-zinc-500 sm:text-lg">
              Upload an Excel file and generate a professional one-page PDF report in seconds.
            </p>
          </div>

          <div className="grid gap-6 lg:grid-cols-[1fr_360px]">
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
              className={`flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-6 py-14 transition-all duration-200 ${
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

        {reportData ? (
          <section id="report" className="report-card rounded-3xl border border-zinc-200 bg-white p-6 shadow-sm">
            <div className="print-compact-title mb-6 flex items-center justify-between">
              <div>
                <h2 className="text-3xl font-bold tracking-tight text-zinc-950">Sales Report</h2>
              </div>
            </div>

            <section className="mb-6">
              <h3 className="mb-3 text-lg font-bold text-zinc-900">핵심지표</h3>
              <div className="print-kpi-grid grid grid-cols-2 gap-3 md:grid-cols-4">
                {kpiItems.map((item) => (
                  <div key={item.label} className="print-kpi-card rounded-2xl border border-zinc-200 bg-zinc-50 p-4">
                    <p className="text-xs font-medium text-zinc-500">{item.label}</p>
                    <p className="print-kpi-value mt-2 text-xl font-bold tracking-tight text-zinc-950">{item.value}</p>
                  </div>
                ))}
              </div>
            </section>

            <section>
              <h3 className="mb-3 text-lg font-bold text-zinc-900">판매 분석</h3>

              <div className="print-analysis-grid grid gap-4 lg:grid-cols-2">
                <div className="print-section-card rounded-2xl border border-zinc-200 bg-white p-5">
                  <h4 className="mb-4 text-base font-bold text-zinc-900">카테고리별 판매</h4>
                  <PieChart sunglasses={reportData.categoryUnits.SUNGLASS} optical={reportData.categoryUnits.OPTICAL} />
                </div>

                <div className="print-section-card rounded-2xl border border-zinc-200 bg-white p-5">
                  <h4 className="mb-4 text-base font-bold text-zinc-900">판매량 TOP 10</h4>
                  <div className="overflow-hidden rounded-xl border border-zinc-200">
                    <table className="w-full text-left text-sm">
                      <thead className="bg-zinc-50 text-xs font-semibold uppercase tracking-wide text-zinc-500">
                        <tr>
                          <th className="px-3 py-2">Product Name</th>
                          <th className="px-3 py-2 text-right">Qty</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-zinc-100">
                        {reportData.topProducts.map((product) => (
                          <tr key={product.name}>
                            <td className="max-w-[280px] truncate px-3 py-2 font-medium text-zinc-800">{product.name}</td>
                            <td className="px-3 py-2 text-right font-semibold text-zinc-950">{formatNumber(product.qty)} ea</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>

              <div className="print-section-card mt-4 rounded-2xl border border-zinc-200 bg-white p-5">
                <h4 className="mb-4 text-base font-bold text-zinc-900">시간대별 판매흐름</h4>
                <div className="print-hourly h-[280px]">
                  <HourlyLineChart data={reportData.hourlySales} />
                </div>
              </div>
            </section>
          </section>
        ) : (
          <section className="rounded-3xl border border-dashed border-zinc-300 bg-white p-10 text-center text-zinc-500">
            Excel 파일과 입점객을 입력한 뒤 Generate Report를 누르면 리포트가 표시됩니다.
          </section>
        )}
      </main>
    </div>
  );
}