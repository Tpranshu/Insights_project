import { useState, useCallback, useMemo, useRef } from 'react';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import {
  BarChart, Bar, LineChart, Line, AreaChart, Area, ScatterChart, Scatter,
  PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, ComposedChart
} from 'recharts';
import {
  Upload, BarChart3, Table2, Lightbulb, Settings, ChevronLeft, ChevronRight,
  FileSpreadsheet, ArrowUpDown, Download, Eye, X, RefreshCw,
  TrendingUp, Sparkles, Database, Filter
} from 'lucide-react';
import html2canvas from 'html2canvas';
import jsPDF from 'jspdf';

// ─── Types ───────────────────────────────────────────────────────────────────

type ColumnType = 'numeric' | 'categorical' | 'date' | 'boolean' | 'unknown';
type ActiveView = 'dashboard' | 'charts' | 'table' | 'insights' | 'settings';
type AggregationMethod = 'sum' | 'average' | 'count' | 'min' | 'max';
type ChartType = 'bar' | 'line' | 'area' | 'scatter' | 'pie' | 'donut' | 'histogram';

interface ColumnInfo {
  name: string;
  type: ColumnType;
  values: (string | number | null)[];
  uniqueCount: number;
  nullCount: number;
  stats?: {
    sum: number;
    avg: number;
    min: number;
    max: number;
    median: number;
    stdDev: number;
  };
}

interface ParsedData {
  columns: ColumnInfo[];
  rows: Record<string, string | number | null>[];
  fileName: string;
  fileSize: number;
}

interface ChartConfig {
  xColumn: string;
  yColumns: string[];
  chartType: ChartType;
  aggregation: AggregationMethod;
  colorTheme: string;
}

// ─── Color Themes ────────────────────────────────────────────────────────────

const COLOR_THEMES: Record<string, string[]> = {
  ocean: ['#00d4ff', '#0099cc', '#006699', '#33ccff', '#66d9ff', '#004466'],
  sunset: ['#ff6b6b', '#ffa500', '#ff6347', '#ff8c42', '#ffb347', '#e74c3c'],
  forest: ['#2ecc71', '#27ae60', '#1abc9c', '#16a085', '#3498db', '#2980b9'],
  neon: ['#00d4ff', '#a855f7', '#f472b6', '#34d399', '#fbbf24', '#f87171'],
  pastel: ['#a78bfa', '#f9a8d4', '#86efac', '#fcd34d', '#93c5fd', '#fca5a5'],
  monochrome: ['#e2e8f0', '#94a3b8', '#64748b', '#475569', '#334155', '#1e293b'],
};

const DEFAULT_THEME = 'neon';

// ─── Sample Data ─────────────────────────────────────────────────────────────

const SAMPLE_DATA = [
  { Month: '2024-01', Region: 'North', Product: 'Widget A', Units_Sold: 450, Revenue: 22500, Profit: 6750, Customer_Rating: 4.2 },
  { Month: '2024-01', Region: 'South', Product: 'Widget B', Units_Sold: 320, Revenue: 19200, Profit: 5280, Customer_Rating: 3.8 },
  { Month: '2024-01', Region: 'East', Product: 'Widget C', Units_Sold: 280, Revenue: 16800, Profit: 5040, Customer_Rating: 4.5 },
  { Month: '2024-01', Region: 'West', Product: 'Widget A', Units_Sold: 390, Revenue: 19500, Profit: 5850, Customer_Rating: 4.0 },
  { Month: '2024-02', Region: 'North', Product: 'Widget B', Units_Sold: 510, Revenue: 30600, Profit: 9180, Customer_Rating: 4.3 },
  { Month: '2024-02', Region: 'South', Product: 'Widget A', Units_Sold: 440, Revenue: 26400, Profit: 7920, Customer_Rating: 4.1 },
  { Month: '2024-02', Region: 'East', Product: 'Widget C', Units_Sold: 350, Revenue: 21000, Profit: 6300, Customer_Rating: 4.6 },
  { Month: '2024-02', Region: 'West', Product: 'Widget B', Units_Sold: 290, Revenue: 17400, Profit: 4350, Customer_Rating: 3.7 },
  { Month: '2024-03', Region: 'North', Product: 'Widget C', Units_Sold: 600, Revenue: 36000, Profit: 10800, Customer_Rating: 4.7 },
  { Month: '2024-03', Region: 'South', Product: 'Widget C', Units_Sold: 480, Revenue: 28800, Profit: 8640, Customer_Rating: 4.4 },
  { Month: '2024-03', Region: 'East', Product: 'Widget A', Units_Sold: 310, Revenue: 18600, Profit: 5580, Customer_Rating: 3.9 },
  { Month: '2024-03', Region: 'West', Product: 'Widget C', Units_Sold: 420, Revenue: 25200, Profit: 7560, Customer_Rating: 4.2 },
  { Month: '2024-04', Region: 'North', Product: 'Widget A', Units_Sold: 550, Revenue: 27500, Profit: 8250, Customer_Rating: 4.5 },
  { Month: '2024-04', Region: 'South', Product: 'Widget B', Units_Sold: 370, Revenue: 22200, Profit: 5550, Customer_Rating: 3.6 },
  { Month: '2024-04', Region: 'East', Product: 'Widget B', Units_Sold: 415, Revenue: 24900, Profit: 7470, Customer_Rating: 4.0 },
  { Month: '2024-04', Region: 'West', Product: 'Widget A', Units_Sold: 480, Revenue: 24000, Profit: 7200, Customer_Rating: 4.3 },
  { Month: '2024-05', Region: 'North', Product: 'Widget B', Units_Sold: 620, Revenue: 37200, Profit: 11160, Customer_Rating: 4.6 },
  { Month: '2024-05', Region: 'South', Product: 'Widget A', Units_Sold: 510, Revenue: 30600, Profit: 9180, Customer_Rating: 4.2 },
  { Month: '2024-05', Region: 'East', Product: 'Widget C', Units_Sold: 430, Revenue: 25800, Profit: 7740, Customer_Rating: 4.8 },
  { Month: '2024-05', Region: 'West', Product: 'Widget B', Units_Sold: 360, Revenue: 21600, Profit: 5400, Customer_Rating: 3.9 },
  { Month: '2024-06', Region: 'North', Product: 'Widget C', Units_Sold: 710, Revenue: 42600, Profit: 12780, Customer_Rating: 4.9 },
  { Month: '2024-06', Region: 'South', Product: 'Widget C', Units_Sold: 590, Revenue: 35400, Profit: 10620, Customer_Rating: 4.5 },
  { Month: '2024-06', Region: 'East', Product: 'Widget A', Units_Sold: 470, Revenue: 28200, Profit: 8460, Customer_Rating: 4.1 },
  { Month: '2024-06', Region: 'West', Product: 'Widget C', Units_Sold: 530, Revenue: 31800, Profit: 9540, Customer_Rating: 4.4 },
];

// ─── Utility Functions ───────────────────────────────────────────────────────

function detectColumnType(values: (string | number | null)[]): ColumnType {
  const nonNull = values.filter(v => v !== null && v !== '');
  if (nonNull.length === 0) return 'unknown';

  let numericCount = 0;
  let dateCount = 0;
  let boolCount = 0;

  for (const v of nonNull) {
    const str = String(v).trim().toLowerCase();
    if (str === 'true' || str === 'false' || str === 'yes' || str === 'no' || str === '0' || str === '1') {
      boolCount++;
    }
    if (!isNaN(Number(str)) && str !== '') {
      numericCount++;
    }
    if (/^\d{4}[-/]\d{1,2}([-/]\d{1,2})?/.test(str) || /^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}/.test(str)) {
      dateCount++;
    }
  }

  const total = nonNull.length;
  if (numericCount / total > 0.8) return 'numeric';
  if (dateCount / total > 0.8) return 'date';
  if (boolCount / total > 0.8) return 'boolean';
  return 'categorical';
}

function computeStats(values: (string | number | null)[]) {
  const nums = values.filter(v => v !== null && v !== '').map(Number).filter(n => !isNaN(n));
  if (nums.length === 0) return undefined;
  const sum = nums.reduce((a, b) => a + b, 0);
  const avg = sum / nums.length;
  const sorted = [...nums].sort((a, b) => a - b);
  const median = sorted.length % 2 === 0
    ? (sorted[sorted.length / 2 - 1] + sorted[sorted.length / 2]) / 2
    : sorted[Math.floor(sorted.length / 2)];
  const variance = nums.reduce((a, v) => a + (v - avg) ** 2, 0) / nums.length;
  return { sum, avg, min: sorted[0], max: sorted[sorted.length - 1], median, stdDev: Math.sqrt(variance) };
}

function getUniqueCount(values: (string | number | null)[]): number {
  return new Set(values.filter(v => v !== null && v !== '').map(String)).size;
}

function getNullCount(values: (string | number | null)[]): number {
  return values.filter(v => v === null || v === '' || v === undefined).length;
}

function formatNumber(n: number): string {
  if (Math.abs(n) >= 1e6) return (n / 1e6).toFixed(1) + 'M';
  if (Math.abs(n) >= 1e3) return (n / 1e3).toFixed(1) + 'K';
  if (Number.isInteger(n)) return n.toLocaleString();
  return n.toFixed(2);
}

function aggregateData(
  rows: Record<string, string | number | null>[],
  xCol: string,
  yCols: string[],
  method: AggregationMethod
) {
  const groups: Record<string, Record<string, number[]>> = {};
  for (const row of rows) {
    const key = String(row[xCol] ?? 'Unknown');
    if (!groups[key]) groups[key] = {};
    for (const yc of yCols) {
      if (!groups[key][yc]) groups[key][yc] = [];
      const v = Number(row[yc]);
      if (!isNaN(v)) groups[key][yc].push(v);
    }
  }

  return Object.entries(groups).map(([key, colVals]) => {
    const entry: Record<string, string | number> = { name: key };
    for (const yc of yCols) {
      const arr = colVals[yc] || [];
      if (arr.length === 0) { entry[yc] = 0; continue; }
      switch (method) {
        case 'sum': entry[yc] = arr.reduce((a, b) => a + b, 0); break;
        case 'average': entry[yc] = arr.reduce((a, b) => a + b, 0) / arr.length; break;
        case 'count': entry[yc] = arr.length; break;
        case 'min': entry[yc] = Math.min(...arr); break;
        case 'max': entry[yc] = Math.max(...arr); break;
      }
    }
    return entry;
  });
}

function buildHistogramData(values: (string | number | null)[], bins = 12) {
  const nums = values.filter(v => v !== null && v !== '').map(Number).filter(n => !isNaN(n));
  if (nums.length === 0) return [];
  const min = Math.min(...nums);
  const max = Math.max(...nums);
  const binWidth = (max - min) / bins || 1;
  const histogram = Array.from({ length: bins }, (_, i) => ({
    range: `${(min + i * binWidth).toFixed(1)}-${(min + (i + 1) * binWidth).toFixed(1)}`,
    count: 0,
  }));
  for (const n of nums) {
    let idx = Math.floor((n - min) / binWidth);
    if (idx >= bins) idx = bins - 1;
    histogram[idx].count++;
  }
  return histogram;
}

function autoSelectCharts(columns: ColumnInfo[]): { title: string; config: ChartConfig }[] {
  const charts: { title: string; config: ChartConfig }[] = [];
  const numericCols = columns.filter(c => c.type === 'numeric');
  const categoricalCols = columns.filter(c => c.type === 'categorical');
  const dateCols = columns.filter(c => c.type === 'date');

  for (const col of numericCols.slice(0, 3)) {
    charts.push({
      title: `Distribution: ${col.name}`,
      config: { xColumn: col.name, yColumns: [], chartType: 'histogram', aggregation: 'count', colorTheme: DEFAULT_THEME },
    });
  }

  for (const col of categoricalCols.slice(0, 2)) {
    const firstNumCol = numericCols[0]?.name;
    if (firstNumCol) {
      charts.push({
        title: `${col.name} Breakdown`,
        config: { xColumn: col.name, yColumns: [firstNumCol], chartType: 'pie', aggregation: 'sum', colorTheme: DEFAULT_THEME },
      });
    }
  }

  for (const dc of dateCols.slice(0, 1)) {
    for (const nc of numericCols.slice(0, 2)) {
      charts.push({
        title: `${nc.name} over ${dc.name}`,
        config: { xColumn: dc.name, yColumns: [nc.name], chartType: 'line', aggregation: 'average', colorTheme: DEFAULT_THEME },
      });
    }
  }

  for (const cc of categoricalCols.slice(0, 2)) {
    for (const nc of numericCols.slice(0, 2)) {
      charts.push({
        title: `${nc.name} by ${cc.name}`,
        config: { xColumn: cc.name, yColumns: [nc.name], chartType: 'bar', aggregation: 'sum', colorTheme: DEFAULT_THEME },
      });
    }
  }

  if (numericCols.length >= 2) {
    charts.push({
      title: `${numericCols[0].name} vs ${numericCols[1].name}`,
      config: { xColumn: numericCols[0].name, yColumns: [numericCols[1].name], chartType: 'scatter', aggregation: 'sum', colorTheme: DEFAULT_THEME },
    });
  }

  return charts.slice(0, 8);
}

// ─── Main App ─────────────────────────────────────────────────────────────────

export default function App() {
  const [data, setData] = useState<ParsedData | null>(null);
  const [activeView, setActiveView] = useState<ActiveView>('dashboard');
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);

  const [tablePage, setTablePage] = useState(0);
  const [tableSortCol, setTableSortCol] = useState<string | null>(null);
  const [tableSortDir, setTableSortDir] = useState<'asc' | 'desc'>('asc');
  const [tableSearch, setTableSearch] = useState<Record<string, string>>({});

  const [chartConfig, setChartConfig] = useState<ChartConfig | null>(null);
  const [autoCharts, setAutoCharts] = useState<{ title: string; config: ChartConfig }[]>([]);

  const [insights, setInsights] = useState<string | null>(null);
  const [insightLoading, setInsightLoading] = useState(false);
  const [insightError, setInsightError] = useState(false);

  const [insightDrawerOpen, setInsightDrawerOpen] = useState(false);

  const dashboardRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // ─── File Parsing ─────────────────────────────────────────────────────────

  const fetchDataInsights = useCallback(async (parsed: ParsedData) => {
    setInsightLoading(true);
    setInsightError(false);

    const summary = {
      columns: parsed.columns.map(c => ({
        name: c.name,
        type: c.type,
        uniqueCount: c.uniqueCount,
        nullCount: c.nullCount,
        stats: c.stats,
      })),
      sampleRows: parsed.rows.slice(0, 5),
      totalRows: parsed.rows.length,
    };

    const prompt = `Analyze this dataset and provide 5-7 key insights. For each insight, include a brief title and explanation. Also note any anomalies, trends, or patterns. Format as numbered points with bold titles.\n\nDataset Summary:\n${JSON.stringify(summary, null, 2)}`;

    try {
      const res = await fetch('https://api.anthropic.com/v1/messages', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'anthropic-version': '2023-06-01',
        },
        body: JSON.stringify({
          model: 'claude-sonnet-4-20250514',
          max_tokens: 1000,
          messages: [{ role: 'user', content: prompt }],
        }),
      });

      if (!res.ok) throw new Error('API request failed');
      const json = await res.json();
      const text = json.content?.[0]?.text || '';
      setInsights(text);
    } catch {
      setInsightError(true);
      const lines = parsed.columns.filter(c => c.type === 'numeric').map(c =>
        `**${c.name}**: Sum=${formatNumber(c.stats!.sum)}, Avg=${formatNumber(c.stats!.avg)}, Min=${formatNumber(c.stats!.min)}, Max=${formatNumber(c.stats!.max)}, Median=${formatNumber(c.stats!.median)}`
      );
      const catLines = parsed.columns.filter(c => c.type === 'categorical').map(c =>
        `**${c.name}**: ${c.uniqueCount} unique values`
      );
      setInsights(`Insights unavailable — showing statistical summary instead:\n\nNumeric Columns:\n${lines.join('\n')}\n\nCategorical Columns:\n${catLines.join('\n')}`);
    }
    setInsightLoading(false);
  }, []);

  const processData = useCallback((rawRows: Record<string, string | number | null>[], fileName: string, fileSize: number) => {
    const colNames = Object.keys(rawRows[0] || {});
    const columns: ColumnInfo[] = colNames.map(name => {
      const values = rawRows.map(row => row[name] ?? null);
      const type = detectColumnType(values);
      return {
        name,
        type,
        values,
        uniqueCount: getUniqueCount(values),
        nullCount: getNullCount(values),
        stats: type === 'numeric' ? computeStats(values) : undefined,
      };
    });

    const parsed: ParsedData = { columns, rows: rawRows, fileName, fileSize };
    setData(parsed);
    setError(null);

    const charts = autoSelectCharts(columns);
    setAutoCharts(charts);

    if (columns.length > 0) {
      const numericCols = columns.filter(c => c.type === 'numeric');
      const catCols = columns.filter(c => c.type === 'categorical');
      setChartConfig({
        xColumn: catCols[0]?.name || columns[0].name,
        yColumns: numericCols.length > 0 ? [numericCols[0].name] : [],
        chartType: catCols.length > 0 && numericCols.length > 0 ? 'bar' : 'histogram',
        aggregation: 'sum',
        colorTheme: DEFAULT_THEME,
      });
    }

    setInsightLoading(true);
    setInsightError(false);
    setInsights(null);
    fetchDataInsights(parsed);
  }, [fetchDataInsights]);

  const handleCSV = useCallback((file: File) => {
    setIsLoading(true);
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      dynamicTyping: true,
      complete: (results) => {
        const rows = results.data as Record<string, string | number | null>[];
        processData(rows, file.name, file.size);
        setIsLoading(false);
      },
      error: () => {
        setError('Failed to parse CSV file.');
        setIsLoading(false);
      },
    });
  }, [processData]);

  const handleExcel = useCallback((file: File) => {
    setIsLoading(true);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target?.result, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json<Record<string, string | number | null>>(ws, { defval: null });
        processData(rows, file.name, file.size);
      } catch {
        setError('Failed to parse Excel file.');
      }
      setIsLoading(false);
    };
    reader.readAsArrayBuffer(file);
  }, [processData]);

  const handleFile = useCallback((file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (ext === 'csv') handleCSV(file);
    else if (ext === 'xlsx' || ext === 'xls') handleExcel(file);
    else setError(`Unsupported file type: .${ext}. Please upload .csv, .xlsx, or .xls files.`);
  }, [handleCSV, handleExcel]);

  const loadSampleData = useCallback(() => {
    setIsLoading(true);
    const rows = SAMPLE_DATA.map(row => {
      const entry: Record<string, string | number | null> = {};
      for (const [k, v] of Object.entries(row)) entry[k] = v as string | number;
      return entry;
    });
    processData(rows, 'sample_sales_data.csv', 2048);
    setIsLoading(false);
  }, [processData]);

  // ─── Export ───────────────────────────────────────────────────────────────

  const exportDashboardPNG = useCallback(async () => {
    if (!dashboardRef.current) return;
    const canvas = await html2canvas(dashboardRef.current, { backgroundColor: '#0f1117' });
    const link = document.createElement('a');
    link.download = 'dashboard.png';
    link.href = canvas.toDataURL();
    link.click();
  }, []);

  const exportCSV = useCallback(() => {
    if (!data) return;
    const csv = Papa.unparse(data.rows);
    const blob = new Blob([csv], { type: 'text/csv' });
    const link = document.createElement('a');
    link.download = 'export.csv';
    link.href = URL.createObjectURL(blob);
    link.click();
  }, [data]);

  const exportInsightsPDF = useCallback(() => {
    if (!insights) return;
    const doc = new jsPDF();
    doc.setFontSize(16);
    doc.text('DataLens Insights Report', 20, 20);
    doc.setFontSize(10);
    const lines = doc.splitTextToSize(insights, 170);
    doc.text(lines, 20, 35);
    doc.save('insights.pdf');
  }, [insights]);

  // ─── Drag & Drop ─────────────────────────────────────────────────────────

  const onDragOver = useCallback((e: React.DragEvent) => { e.preventDefault(); setIsDragging(true); }, []);
  const onDragLeave = useCallback(() => setIsDragging(false), []);
  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  }, [handleFile]);

  // ─── Sorted/Filtered Table Data ──────────────────────────────────────────

  const tableData = useMemo(() => {
    if (!data) return [];
    let rows = [...data.rows];

    for (const [col, search] of Object.entries(tableSearch)) {
      if (search.trim()) {
        rows = rows.filter(row => String(row[col] ?? '').toLowerCase().includes(search.toLowerCase()));
      }
    }

    if (tableSortCol) {
      rows.sort((a, b) => {
        const aVal = a[tableSortCol] ?? '';
        const bVal = b[tableSortCol] ?? '';
        const aNum = Number(aVal);
        const bNum = Number(bVal);
        if (!isNaN(aNum) && !isNaN(bNum)) {
          return tableSortDir === 'asc' ? aNum - bNum : bNum - aNum;
        }
        const cmp = String(aVal).localeCompare(String(bVal));
        return tableSortDir === 'asc' ? cmp : -cmp;
      });
    }

    return rows;
  }, [data, tableSearch, tableSortCol, tableSortDir]);

  const PAGE_SIZE = 25;
  const totalPages = Math.ceil(tableData.length / PAGE_SIZE);
  const pagedRows = tableData.slice(tablePage * PAGE_SIZE, (tablePage + 1) * PAGE_SIZE);

  // ─── Navigation ───────────────────────────────────────────────────────────

  const NAV_ITEMS: { key: ActiveView; icon: React.ReactNode; label: string }[] = [
    { key: 'dashboard', icon: <BarChart3 size={20} />, label: 'Dashboard' },
    { key: 'charts', icon: <TrendingUp size={20} />, label: 'Chart Builder' },
    { key: 'table', icon: <Table2 size={20} />, label: 'Data Table' },
    { key: 'insights', icon: <Lightbulb size={20} />, label: 'Insights' },
    { key: 'settings', icon: <Settings size={20} />, label: 'Settings' },
  ];

  const colors = COLOR_THEMES[DEFAULT_THEME];

  // ─── Chart Renderer ───────────────────────────────────────────────────────

  const renderChart = (config: ChartConfig, width: number | `${number}%` = '100%', height: number = 280) => {
    if (!data) return null;
    const themeColors = COLOR_THEMES[config.colorTheme] || colors;

    if (config.chartType === 'histogram') {
      const col = data.columns.find(c => c.name === config.xColumn);
      if (!col) return null;
      const histData = buildHistogramData(col.values);
      return (
        <ResponsiveContainer width={width} height={height}>
          <BarChart data={histData}>
            <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
            <XAxis dataKey="range" tick={{ fill: '#94a3b8', fontSize: 10 }} />
            <YAxis tick={{ fill: '#94a3b8', fontSize: 10 }} />
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Bar dataKey="count" fill={themeColors[0]} radius={[4, 4, 0, 0]} />
          </BarChart>
        </ResponsiveContainer>
      );
    }

    if (config.chartType === 'scatter') {
      const scatterData = data.rows.map(row => ({
        x: Number(row[config.xColumn]) || 0,
        y: Number(row[config.yColumns[0]]) || 0,
      }));
      return (
        <ResponsiveContainer width={width} height={height}>
          <ScatterChart>
            <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
            <XAxis dataKey="x" name={config.xColumn} tick={{ fill: '#94a3b8', fontSize: 10 }} />
            <YAxis dataKey="y" name={config.yColumns[0]} tick={{ fill: '#94a3b8', fontSize: 10 }} />
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Scatter data={scatterData} fill={themeColors[0]} />
          </ScatterChart>
        </ResponsiveContainer>
      );
    }

    if (config.chartType === 'pie' || config.chartType === 'donut') {
      const aggData = aggregateData(data.rows, config.xColumn, config.yColumns.slice(0, 1), config.aggregation);
      return (
        <ResponsiveContainer width={width} height={height}>
          <PieChart>
            <Pie
              data={aggData}
              dataKey={config.yColumns[0]}
              nameKey="name"
              cx="50%"
              cy="50%"
              innerRadius={config.chartType === 'donut' ? 50 : 0}
              outerRadius={90}
              label={({ name, percent }: any) => `${name ?? ''} ${((percent ?? 0) * 100).toFixed(0)}%`}
            >
              {aggData.map((_, i) => <Cell key={i} fill={themeColors[i % themeColors.length]} />)}
            </Pie>
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Legend />
          </PieChart>
        </ResponsiveContainer>
      );
    }

    const aggData = aggregateData(data.rows, config.xColumn, config.yColumns, config.aggregation);
    const commonProps = { data: aggData, margin: { top: 5, right: 20, bottom: 5, left: 0 } };
    const axisProps = { tick: { fill: '#94a3b8', fontSize: 10 } };

    if (config.chartType === 'bar') {
      return (
        <ResponsiveContainer width={width} height={height}>
          <BarChart {...commonProps}>
            <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
            <XAxis dataKey="name" {...axisProps} />
            <YAxis {...axisProps} />
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Legend />
            {config.yColumns.map((yc, i) => (
              <Bar key={yc} dataKey={yc} fill={themeColors[i % themeColors.length]} radius={[4, 4, 0, 0]} />
            ))}
          </BarChart>
        </ResponsiveContainer>
      );
    }

    if (config.chartType === 'line') {
      return (
        <ResponsiveContainer width={width} height={height}>
          <LineChart {...commonProps}>
            <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
            <XAxis dataKey="name" {...axisProps} />
            <YAxis {...axisProps} />
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Legend />
            {config.yColumns.map((yc, i) => (
              <Line key={yc} type="monotone" dataKey={yc} stroke={themeColors[i % themeColors.length]} strokeWidth={2} dot={{ r: 3 }} />
            ))}
          </LineChart>
        </ResponsiveContainer>
      );
    }

    if (config.chartType === 'area') {
      return (
        <ResponsiveContainer width={width} height={height}>
          <AreaChart {...commonProps}>
            <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
            <XAxis dataKey="name" {...axisProps} />
            <YAxis {...axisProps} />
            <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
            <Legend />
            {config.yColumns.map((yc, i) => (
              <Area key={yc} type="monotone" dataKey={yc} stroke={themeColors[i % themeColors.length]} fill={themeColors[i % themeColors.length]} fillOpacity={0.3} />
            ))}
          </AreaChart>
        </ResponsiveContainer>
      );
    }

    return (
      <ResponsiveContainer width={width} height={height}>
        <ComposedChart {...commonProps}>
          <CartesianGrid strokeDasharray="3 3" stroke="#1e293b" />
          <XAxis dataKey="name" {...axisProps} />
          <YAxis {...axisProps} />
          <Tooltip contentStyle={{ backgroundColor: '#1a1e2e', border: '1px solid #334155', borderRadius: 8 }} />
          <Legend />
          {config.yColumns.map((yc, i) => (
            <Bar key={yc} dataKey={yc} fill={themeColors[i % themeColors.length]} radius={[4, 4, 0, 0]} />
          ))}
        </ComposedChart>
      </ResponsiveContainer>
    );
  };

  // ─── Insight Text Renderer ────────────────────────────────────────────────

  const renderInsightText = (text: string, compact = false) => {
    return text.split('\n').filter(l => l.trim()).map((line, i) => {
      const boldMatch = line.match(/^\d+\.\s+\*\*(.+?)\*\*:?\s*(.*)/);
      if (boldMatch) {
        return (
          <div key={i} className={compact ? 'mb-2' : 'mb-3'}>
            <div className={`text-cyan-400 font-semibold ${compact ? 'text-xs' : 'text-sm'}`}>{boldMatch[1]}</div>
            {boldMatch[2] && <p className={`text-slate-400 mt-0.5 leading-relaxed ${compact ? 'text-xs' : 'text-sm'}`}>{boldMatch[2]}</p>}
          </div>
        );
      }
      const bulletMatch = line.match(/^[-*]\s+\*\*(.+?)\*\*:?\s*(.*)/);
      if (bulletMatch) {
        return (
          <div key={i} className={compact ? 'mb-1 ml-2' : 'mb-2 ml-2'}>
            <span className={`text-cyan-400 font-semibold ${compact ? 'text-xs' : 'text-sm'}`}>{bulletMatch[1]}</span>
            {bulletMatch[2] && <span className={`text-slate-400 ml-1 ${compact ? 'text-xs' : 'text-sm'}`}>{bulletMatch[2]}</span>}
          </div>
        );
      }
      if (line.startsWith('**') && line.endsWith('**')) {
        return <h4 key={i} className={`text-white font-semibold mt-4 mb-1 ${compact ? 'text-xs' : 'text-sm'}`}>{line.replace(/\*\*/g, '')}</h4>;
      }
      if (line.startsWith('**')) {
        const parts = line.split('**');
        return (
          <p key={i} className={`text-slate-400 mb-1 leading-relaxed ${compact ? 'text-xs' : 'text-sm'}`}>
            {parts.map((p, j) => j % 2 === 1 ? <span key={j} className="text-cyan-400 font-semibold">{p}</span> : p)}
          </p>
        );
      }
      return <p key={i} className={`text-slate-400 mb-1 leading-relaxed ${compact ? 'text-xs' : 'text-sm'}`}>{line}</p>;
    });
  };

  // ─── Empty State ──────────────────────────────────────────────────────────

  if (!data && !isLoading) {
    return (
      <div
        className="min-h-screen flex items-center justify-center p-4"
        style={{ backgroundColor: '#0f1117' }}
        onDragOver={onDragOver}
        onDragLeave={onDragLeave}
        onDrop={onDrop}
      >
        <div className={`max-w-lg w-full text-center transition-all duration-300 ${isDragging ? 'scale-105' : ''}`}>
          <div className="mb-8">
            <div className={`w-28 h-28 mx-auto rounded-2xl flex items-center justify-center mb-6 transition-all duration-500 ${isDragging ? 'animate-pulse-glow' : ''}`} style={{ backgroundColor: isDragging ? 'rgba(0,212,255,0.15)' : '#1a1e2e', border: isDragging ? '2px solid rgba(0,212,255,0.4)' : '2px solid #242838' }}>
              <Upload size={48} className="transition-colors" style={{ color: isDragging ? '#00d4ff' : '#64748b' }} />
            </div>
            <h1 className="text-3xl font-bold mb-2 tracking-tight" style={{ fontFamily: 'DM Sans, sans-serif' }}>
              <span style={{ color: '#00d4ff' }}>Data</span>
              <span className="text-white">Lens</span>
            </h1>
            <p className="text-lg mb-1" style={{ color: '#94a3b8' }}>Drop your data here and watch it come alive</p>
            <p className="text-sm" style={{ color: '#64748b' }}>Supports CSV, XLSX, and XLS files</p>
          </div>

          <div
            className="border-2 border-dashed rounded-xl p-8 mb-6 transition-all cursor-pointer hover:border-[#00d4ff]/60"
            style={{ borderColor: isDragging ? '#00d4ff' : '#242838', backgroundColor: isDragging ? 'rgba(0,212,255,0.05)' : 'transparent' }}
            onClick={() => fileInputRef.current?.click()}
          >
            <FileSpreadsheet size={32} className="mx-auto mb-3" style={{ color: '#64748b' }} />
            <p className="mb-1" style={{ color: '#e2e8f0' }}>Click to browse or drag & drop</p>
            <p className="text-sm" style={{ color: '#64748b' }}>.csv, .xlsx, .xls</p>
          </div>

          <input ref={fileInputRef} type="file" accept=".csv,.xlsx,.xls" className="hidden" onChange={e => { if (e.target.files?.[0]) handleFile(e.target.files[0]); }} />

          <button
            onClick={loadSampleData}
            className="px-6 py-3 rounded-lg border transition-all flex items-center gap-2 mx-auto"
            style={{ backgroundColor: '#1a1e2e', borderColor: '#242838', color: '#00d4ff' }}
          >
            <Database size={16} /> Load Sample Dataset
          </button>

          {error && (
            <div className="mt-4 p-3 rounded-lg border text-sm flex items-center gap-2" style={{ backgroundColor: 'rgba(239,68,68,0.1)', borderColor: 'rgba(239,68,68,0.3)', color: '#f87171' }}>
              {error}
            </div>
          )}
        </div>
      </div>
    );
  }

  // ─── Loading State ────────────────────────────────────────────────────────

  if (isLoading && !data) {
    return (
      <div className="min-h-screen flex items-center justify-center" style={{ backgroundColor: '#0f1117' }}>
        <div className="text-center">
          <RefreshCw size={32} className="animate-spin mx-auto mb-4" style={{ color: '#00d4ff' }} />
          <p style={{ color: '#94a3b8' }}>Parsing your data...</p>
        </div>
      </div>
    );
  }

  // ─── Main Layout ──────────────────────────────────────────────────────────

  return (
    <div className="min-h-screen flex" style={{ backgroundColor: '#0f1117' }}>
      {/* Sidebar */}
      <aside className="flex flex-col transition-all duration-300" style={{ width: sidebarCollapsed ? 64 : 240, backgroundColor: '#151823', borderRight: '1px solid #242838' }}>
        <div className="p-4 flex items-center gap-3" style={{ borderBottom: '1px solid #242838' }}>
          <div className="w-8 h-8 rounded-lg flex items-center justify-center flex-shrink-0" style={{ backgroundColor: 'rgba(0,212,255,0.15)' }}>
            <BarChart3 size={16} style={{ color: '#00d4ff' }} />
          </div>
          {!sidebarCollapsed && <span className="text-lg font-bold tracking-tight" style={{ fontFamily: 'DM Sans, sans-serif' }}><span style={{ color: '#00d4ff' }}>Data</span>Lens</span>}
        </div>

        <nav className="flex-1 py-2">
          {NAV_ITEMS.map(item => (
            <button
              key={item.key}
              onClick={() => setActiveView(item.key)}
              className="w-full flex items-center gap-3 px-4 py-3 text-sm transition-all"
              style={{
                color: activeView === item.key ? '#00d4ff' : '#94a3b8',
                backgroundColor: activeView === item.key ? 'rgba(0,212,255,0.08)' : 'transparent',
                borderRight: activeView === item.key ? '2px solid #00d4ff' : '2px solid transparent',
              }}
            >
              {item.icon}
              {!sidebarCollapsed && <span>{item.label}</span>}
            </button>
          ))}
        </nav>

        <button
          onClick={() => setSidebarCollapsed(!sidebarCollapsed)}
          className="p-3 transition-colors"
          style={{ borderTop: '1px solid #242838', color: '#94a3b8' }}
        >
          {sidebarCollapsed ? <ChevronRight size={18} className="mx-auto" /> : <ChevronLeft size={18} className="mx-auto" />}
        </button>
      </aside>

      {/* Main Content */}
      <div className="flex-1 flex flex-col min-h-screen overflow-hidden">
        {/* Header */}
        <header className="h-14 flex items-center justify-between px-6 flex-shrink-0" style={{ backgroundColor: '#151823', borderBottom: '1px solid #242838' }}>
          <div className="flex items-center gap-3">
            {data && (
              <span className="px-3 py-1 rounded-full text-sm" style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', fontFamily: 'Space Mono, monospace', color: '#e2e8f0' }}>
                {data.fileName}
              </span>
            )}
            <span className="text-xs" style={{ color: '#64748b', fontFamily: 'Space Mono, monospace' }}>
              {data ? `${data.rows.length} rows / ${data.columns.length} cols` : ''}
            </span>
          </div>
          <button
            onClick={() => { setData(null); setInsights(null); setAutoCharts([]); setChartConfig(null); setError(null); }}
            className="flex items-center gap-2 px-3 py-1.5 rounded-lg text-sm transition-colors"
            style={{ backgroundColor: 'rgba(0,212,255,0.1)', color: '#00d4ff' }}
          >
            <Upload size={14} /> Upload New
          </button>
        </header>

        {/* Content Area */}
        <main className="flex-1 overflow-y-auto p-6" ref={dashboardRef}>
          {/* ─── DASHBOARD VIEW ─────────────────────────────────────────────── */}
          {activeView === 'dashboard' && data && (
            <div className="space-y-6">
              {/* KPI Cards */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                {data.columns.filter(c => c.type === 'numeric' && c.stats).map((col, idx) => (
                  <div key={col.name} className="animate-fade-in-up" style={{ animationDelay: `${idx * 80}ms` }}>
                    <div className="rounded-xl p-4 transition-all" style={{ backgroundColor: 'rgba(26,30,46,0.6)', backdropFilter: 'blur(8px)', border: '1px solid #242838' }}>
                      <div className="text-xs uppercase tracking-wider mb-2" style={{ color: '#64748b' }}>{col.name}</div>
                      <div className="grid grid-cols-2 gap-3">
                        <div>
                          <div className="text-[10px]" style={{ color: '#64748b' }}>Sum</div>
                          <div className="text-sm font-bold" style={{ color: '#00d4ff', fontFamily: 'Space Mono, monospace' }}>{formatNumber(col.stats!.sum)}</div>
                        </div>
                        <div>
                          <div className="text-[10px]" style={{ color: '#64748b' }}>Avg</div>
                          <div className="text-sm font-bold" style={{ color: '#a855f7', fontFamily: 'Space Mono, monospace' }}>{formatNumber(col.stats!.avg)}</div>
                        </div>
                        <div>
                          <div className="text-[10px]" style={{ color: '#64748b' }}>Min</div>
                          <div className="text-sm font-bold" style={{ color: '#34d399', fontFamily: 'Space Mono, monospace' }}>{formatNumber(col.stats!.min)}</div>
                        </div>
                        <div>
                          <div className="text-[10px]" style={{ color: '#64748b' }}>Max</div>
                          <div className="text-sm font-bold" style={{ color: '#fbbf24', fontFamily: 'Space Mono, monospace' }}>{formatNumber(col.stats!.max)}</div>
                        </div>
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              {/* Data Preview */}
              <div className="rounded-xl p-4 animate-fade-in-up" style={{ animationDelay: '300ms', backgroundColor: '#151823', border: '1px solid #242838' }}>
                <h3 className="text-sm font-semibold mb-3 flex items-center gap-2" style={{ color: '#e2e8f0' }}>
                  <Eye size={14} style={{ color: '#00d4ff' }} /> Data Preview
                </h3>
                <div className="overflow-x-auto">
                  <table className="w-full text-sm">
                    <thead>
                      <tr style={{ borderBottom: '1px solid #242838' }}>
                        {data.columns.map(c => (
                          <th key={c.name} className="text-left px-3 py-2 text-xs whitespace-nowrap" style={{ color: '#94a3b8', fontFamily: 'Space Mono, monospace' }}>{c.name}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {data.rows.slice(0, 10).map((row, i) => (
                        <tr key={i} style={{ borderBottom: '1px solid rgba(36,40,56,0.5)' }}>
                          {data.columns.map(c => (
                            <td key={c.name} className="px-3 py-2 text-xs whitespace-nowrap" style={{ fontFamily: 'Space Mono, monospace', color: (row[c.name] === null || row[c.name] === '') ? '#f87171' : '#e2e8f0' }}>
                              {row[c.name] === null || row[c.name] === '' ? 'null' : String(row[c.name])}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="mt-2 text-xs" style={{ color: '#64748b' }}>Showing first 10 of {data.rows.length} rows</div>
              </div>

              {/* Auto Charts */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                {autoCharts.map((chart, i) => (
                  <div key={i} className="rounded-xl p-4 animate-fade-in-scale" style={{ animationDelay: `${400 + i * 100}ms`, backgroundColor: '#151823', border: '1px solid #242838' }}>
                    <h3 className="text-sm font-semibold mb-3" style={{ color: '#e2e8f0' }}>{chart.title}</h3>
                    {renderChart(chart.config)}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* ─── CHART BUILDER VIEW ─────────────────────────────────────────── */}
          {activeView === 'charts' && data && (
            <div className="space-y-6">
              <div className="rounded-xl p-5" style={{ backgroundColor: '#151823', border: '1px solid #242838' }}>
                <h3 className="text-lg font-semibold text-white mb-4 flex items-center gap-2">
                  <TrendingUp size={18} style={{ color: '#00d4ff' }} /> Chart Builder
                </h3>
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 mb-4">
                  <div>
                    <label className="block text-xs mb-1.5" style={{ color: '#94a3b8' }}>X Axis</label>
                    <select
                      className="w-full rounded-lg px-3 py-2 text-sm focus:outline-none"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      value={chartConfig?.xColumn || ''}
                      onChange={e => setChartConfig(c => c ? { ...c, xColumn: e.target.value } : null)}
                    >
                      {data.columns.map(c => <option key={c.name} value={c.name}>{c.name} ({c.type})</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs mb-1.5" style={{ color: '#94a3b8' }}>Y Axis (hold Ctrl for multiple)</label>
                    <select
                      multiple
                      className="w-full rounded-lg px-3 py-2 text-sm focus:outline-none h-20"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      value={chartConfig?.yColumns || []}
                      onChange={e => {
                        const vals = Array.from(e.target.selectedOptions, o => o.value);
                        setChartConfig(c => c ? { ...c, yColumns: vals } : null);
                      }}
                    >
                      {data.columns.map(c => <option key={c.name} value={c.name}>{c.name} ({c.type})</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs mb-1.5" style={{ color: '#94a3b8' }}>Chart Type</label>
                    <select
                      className="w-full rounded-lg px-3 py-2 text-sm focus:outline-none"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      value={chartConfig?.chartType || 'bar'}
                      onChange={e => setChartConfig(c => c ? { ...c, chartType: e.target.value as ChartType } : null)}
                    >
                      {['bar', 'line', 'area', 'scatter', 'pie', 'donut', 'histogram'].map(t => (
                        <option key={t} value={t}>{t.charAt(0).toUpperCase() + t.slice(1)}</option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs mb-1.5" style={{ color: '#94a3b8' }}>Aggregation</label>
                    <select
                      className="w-full rounded-lg px-3 py-2 text-sm focus:outline-none"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      value={chartConfig?.aggregation || 'sum'}
                      onChange={e => setChartConfig(c => c ? { ...c, aggregation: e.target.value as AggregationMethod } : null)}
                    >
                      {['sum', 'average', 'count', 'min', 'max'].map(m => (
                        <option key={m} value={m}>{m.charAt(0).toUpperCase() + m.slice(1)}</option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs mb-1.5" style={{ color: '#94a3b8' }}>Color Theme</label>
                    <select
                      className="w-full rounded-lg px-3 py-2 text-sm focus:outline-none"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      value={chartConfig?.colorTheme || DEFAULT_THEME}
                      onChange={e => setChartConfig(c => c ? { ...c, colorTheme: e.target.value } : null)}
                    >
                      {Object.keys(COLOR_THEMES).map(t => (
                        <option key={t} value={t}>{t.charAt(0).toUpperCase() + t.slice(1)}</option>
                      ))}
                    </select>
                  </div>
                </div>

                {chartConfig && (
                  <div className="rounded-xl p-4 mt-4" style={{ backgroundColor: 'rgba(15,17,23,0.5)', border: '1px solid #242838' }}>
                    <h4 className="text-sm mb-3 flex items-center gap-2" style={{ color: '#94a3b8' }}>
                      <Eye size={14} /> Live Preview
                    </h4>
                    {renderChart(chartConfig, '100%', 350)}
                  </div>
                )}
              </div>
            </div>
          )}

          {/* ─── DATA TABLE VIEW ────────────────────────────────────────────── */}
          {activeView === 'table' && data && (
            <div className="rounded-xl overflow-hidden" style={{ backgroundColor: '#151823', border: '1px solid #242838' }}>
              {/* Column Filters */}
              <div className="p-3 flex flex-wrap gap-2 items-center" style={{ borderBottom: '1px solid #242838' }}>
                <div className="flex items-center gap-2 text-xs" style={{ color: '#64748b' }}>
                  <Filter size={12} /> Filters:
                </div>
                {data.columns.slice(0, 6).map(c => (
                  <div key={c.name} className="flex items-center gap-1">
                    <span className="text-xs" style={{ color: '#94a3b8' }}>{c.name}:</span>
                    <input
                      type="text"
                      className="rounded px-2 py-0.5 text-xs w-24 focus:outline-none"
                      style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838', color: '#e2e8f0' }}
                      placeholder="filter..."
                      value={tableSearch[c.name] || ''}
                      onChange={e => setTableSearch(s => ({ ...s, [c.name]: e.target.value }))}
                    />
                  </div>
                ))}
                <button
                  onClick={() => setTableSearch({})}
                  className="text-xs transition-colors"
                  style={{ color: '#64748b' }}
                >
                  Clear
                </button>
              </div>

              {/* Table */}
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr style={{ borderBottom: '1px solid #242838' }}>
                      <th className="text-left px-3 py-2 text-xs" style={{ color: '#64748b' }}>#</th>
                      {data.columns.map(c => (
                        <th
                          key={c.name}
                          className="text-left px-3 py-2 text-xs whitespace-nowrap cursor-pointer transition-colors"
                          style={{ color: '#94a3b8', fontFamily: 'Space Mono, monospace' }}
                          onClick={() => {
                            if (tableSortCol === c.name) {
                              setTableSortDir(d => d === 'asc' ? 'desc' : 'asc');
                            } else {
                              setTableSortCol(c.name);
                              setTableSortDir('asc');
                            }
                          }}
                        >
                          <span className="flex items-center gap-1 hover:text-white">
                            {c.name} {tableSortCol === c.name && <ArrowUpDown size={10} style={{ color: '#00d4ff' }} />}
                          </span>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {pagedRows.map((row, i) => (
                      <tr key={i} className="transition-colors" style={{ borderBottom: '1px solid rgba(36,40,56,0.5)' }}>
                        <td className="px-3 py-2 text-xs" style={{ color: '#475569', fontFamily: 'Space Mono, monospace' }}>{tablePage * PAGE_SIZE + i + 1}</td>
                        {data.columns.map(c => {
                          const val = row[c.name];
                          const isNull = val === null || val === '';
                          return (
                            <td key={c.name} className="px-3 py-2 text-xs whitespace-nowrap" style={{ fontFamily: 'Space Mono, monospace', color: isNull ? '#f87171' : '#e2e8f0', backgroundColor: isNull ? 'rgba(248,113,113,0.05)' : 'transparent' }}>
                              {isNull ? 'null' : String(val)}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Pagination */}
              <div className="p-3 flex items-center justify-between" style={{ borderTop: '1px solid #242838' }}>
                <span className="text-xs" style={{ color: '#64748b' }}>
                  {tableData.length} rows (filtered from {data.rows.length})
                </span>
                <div className="flex items-center gap-2">
                  <button
                    onClick={() => setTablePage(p => Math.max(0, p - 1))}
                    disabled={tablePage === 0}
                    className="px-2 py-1 rounded text-xs disabled:opacity-30"
                    style={{ backgroundColor: '#1a1e2e', color: '#94a3b8' }}
                  >
                    Prev
                  </button>
                  <span className="text-xs" style={{ color: '#94a3b8', fontFamily: 'Space Mono, monospace' }}>
                    {tablePage + 1} / {Math.max(1, totalPages)}
                  </span>
                  <button
                    onClick={() => setTablePage(p => Math.min(totalPages - 1, p + 1))}
                    disabled={tablePage >= totalPages - 1}
                    className="px-2 py-1 rounded text-xs disabled:opacity-30"
                    style={{ backgroundColor: '#1a1e2e', color: '#94a3b8' }}
                  >
                    Next
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* ─── INSIGHTS VIEW ──────────────────────────────────────────────── */}
          {activeView === 'insights' && (
            <div className="space-y-4">
              <div className="rounded-xl p-6" style={{ backgroundColor: '#151823', border: '1px solid #242838' }}>
                <div className="flex items-center justify-between mb-4">
                  <h3 className="text-lg font-semibold text-white flex items-center gap-2">
                    <Sparkles size={18} style={{ color: '#a855f7' }} /> AI Insights
                  </h3>
                  {data && (
                    <button
                      onClick={() => fetchDataInsights(data)}
                      className="px-3 py-1.5 rounded-lg text-sm transition-colors flex items-center gap-2"
                      style={{ backgroundColor: 'rgba(168,85,247,0.1)', color: '#a855f7' }}
                    >
                      <RefreshCw size={12} /> Regenerate
                    </button>
                  )}
                </div>

                {insightLoading && (
                  <div className="space-y-3">
                    {[1, 2, 3, 4, 5].map(i => (
                      <div key={i} className="animate-pulse">
                        <div className="h-4 rounded w-3/4 mb-2" style={{ backgroundColor: '#242838' }} />
                        <div className="h-3 rounded w-full mb-1" style={{ backgroundColor: '#1a1e2e' }} />
                        <div className="h-3 rounded w-5/6" style={{ backgroundColor: '#1a1e2e' }} />
                      </div>
                    ))}
                  </div>
                )}

                {!insightLoading && insights && (
                  <div>
                    {insightError && (
                      <div className="mb-4 p-3 rounded-lg border text-sm flex items-center gap-2" style={{ backgroundColor: 'rgba(245,158,11,0.1)', borderColor: 'rgba(245,158,11,0.3)', color: '#f59e0b' }}>
                        Insights unavailable — showing statistical summary instead
                      </div>
                    )}
                    {renderInsightText(insights)}
                  </div>
                )}

                {!insightLoading && !insights && !data && (
                  <div className="text-center py-8" style={{ color: '#64748b' }}>
                    <Lightbulb size={32} className="mx-auto mb-2 opacity-50" />
                    <p>Upload data to generate AI insights</p>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* ─── SETTINGS VIEW ─────────────────────────────────────────────── */}
          {activeView === 'settings' && (
            <div className="space-y-4">
              <div className="rounded-xl p-6" style={{ backgroundColor: '#151823', border: '1px solid #242838' }}>
                <h3 className="text-lg font-semibold text-white mb-4 flex items-center gap-2">
                  <Download size={18} style={{ color: '#00d4ff' }} /> Export
                </h3>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <button
                    onClick={exportDashboardPNG}
                    className="flex items-center gap-3 p-4 rounded-xl transition-colors text-left"
                    style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838' }}
                  >
                    <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ backgroundColor: 'rgba(0,212,255,0.1)' }}>
                      <Download size={18} style={{ color: '#00d4ff' }} />
                    </div>
                    <div>
                      <div className="text-sm font-semibold" style={{ color: '#e2e8f0' }}>Export as PNG</div>
                      <div className="text-xs" style={{ color: '#64748b' }}>Dashboard screenshot</div>
                    </div>
                  </button>

                  <button
                    onClick={exportCSV}
                    className="flex items-center gap-3 p-4 rounded-xl transition-colors text-left"
                    style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838' }}
                  >
                    <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ backgroundColor: 'rgba(168,85,247,0.1)' }}>
                      <FileSpreadsheet size={18} style={{ color: '#a855f7' }} />
                    </div>
                    <div>
                      <div className="text-sm font-semibold" style={{ color: '#e2e8f0' }}>Export as CSV</div>
                      <div className="text-xs" style={{ color: '#64748b' }}>Filtered data download</div>
                    </div>
                  </button>

                  <button
                    onClick={exportInsightsPDF}
                    className="flex items-center gap-3 p-4 rounded-xl transition-colors text-left"
                    style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838' }}
                  >
                    <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ backgroundColor: 'rgba(52,211,153,0.1)' }}>
                      <FileSpreadsheet size={18} style={{ color: '#34d399' }} />
                    </div>
                    <div>
                      <div className="text-sm font-semibold" style={{ color: '#e2e8f0' }}>Export Insights PDF</div>
                      <div className="text-xs" style={{ color: '#64748b' }}>AI analysis report</div>
                    </div>
                  </button>
                </div>
              </div>

              <div className="rounded-xl p-6" style={{ backgroundColor: '#151823', border: '1px solid #242838' }}>
                <h3 className="text-lg font-semibold text-white mb-4 flex items-center gap-2">
                  <Lightbulb size={18} style={{ color: '#94a3b8' }} /> About
                </h3>
                <div className="text-sm space-y-2" style={{ color: '#94a3b8' }}>
                  <p><span className="font-semibold" style={{ color: '#00d4ff' }}>DataLens</span> — Data Insights Platform</p>
                  <p>Upload CSV or Excel files to auto-generate dashboards, charts, and AI-powered insights.</p>
                  <p style={{ color: '#475569' }}>Supports .csv, .xlsx, .xls formats</p>
                </div>
              </div>
            </div>
          )}
        </main>

        {/* Insights Floating Drawer */}
        {data && !insightDrawerOpen && (
          <button
            onClick={() => setInsightDrawerOpen(true)}
            className="fixed bottom-4 right-4 px-4 py-2.5 rounded-xl shadow-lg transition-all flex items-center gap-2 text-sm"
            style={{ backgroundColor: '#1a1e2e', border: '1px solid #242838' }}
          >
            <Sparkles size={14} style={{ color: '#a855f7' }} />
            <span style={{ color: '#e2e8f0' }}>Quick Insights</span>
            {insightLoading && <RefreshCw size={12} className="animate-spin" style={{ color: '#a855f7' }} />}
          </button>
        )}

        {insightDrawerOpen && (
          <div className="fixed bottom-0 right-0 w-full md:w-[480px] rounded-tl-2xl shadow-2xl z-50 flex flex-col" style={{ backgroundColor: '#151823', borderTop: '1px solid #242838', borderLeft: '1px solid #242838', maxHeight: '60vh' }}>
            <div className="flex items-center justify-between p-4 flex-shrink-0" style={{ borderBottom: '1px solid #242838' }}>
              <h3 className="text-sm font-semibold flex items-center gap-2">
                <Sparkles size={14} style={{ color: '#a855f7' }} /> AI Quick Insights
              </h3>
              <button onClick={() => setInsightDrawerOpen(false)} style={{ color: '#64748b' }}>
                <X size={16} />
              </button>
            </div>
            <div className="p-4 overflow-y-auto flex-1">
              {insightLoading && (
                <div className="space-y-3">
                  {[1, 2, 3].map(i => (
                    <div key={i} className="animate-pulse">
                      <div className="h-3 rounded w-3/4 mb-2" style={{ backgroundColor: '#242838' }} />
                      <div className="h-3 rounded w-full" style={{ backgroundColor: '#1a1e2e' }} />
                    </div>
                  ))}
                </div>
              )}
              {!insightLoading && insights && renderInsightText(insights, true)}
            </div>
          </div>
        )}
      </div>

      {/* Hidden file input for re-upload */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={e => { if (e.target.files?.[0]) handleFile(e.target.files[0]); }}
      />
    </div>
  );
}
