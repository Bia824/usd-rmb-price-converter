import { ChangeEvent, FormEvent, useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { ParsedQuoteRow, TEXT_QUOTE_HEADERS, parseTextQuotes } from "./textQuotes";

type Direction = "usd-to-rmb" | "rmb-to-usd";
type ToolPage = "number-converter" | "text-quote-converter" | "excel-converter";

const TOOL_PAGE_TITLES: Record<ToolPage, string> = {
  "number-converter": "数字转换",
  "text-quote-converter": "文字报价转表格",
  "excel-converter": "表格美金转人民币",
};

const getToolPageFromHash = (): ToolPage => {
  const hash = window.location.hash.slice(1);
  return hash in TOOL_PAGE_TITLES ? (hash as ToolPage) : "number-converter";
};

type PriceColumnCandidate = {
  id: string;
  sheetName: string;
  colIndex: number;
  headerRows: number[];
  headerText: string;
  reason: string;
  confidence: number;
  numericCount: number;
};

type ConvertedColumn = {
  sheetName: string;
  columnLabel: string;
  headerText: string;
};

type UpdateStatusPayload = {
  type: "checking" | "available" | "not-available" | "downloaded" | "error";
  message: string;
};

declare global {
  interface Window {
    priceConverterUpdater?: {
      checkForUpdates: () => Promise<{ ok: boolean; message: string }>;
      onUpdateStatus: (callback: (payload: UpdateStatusPayload) => void) => () => void;
    };
  }
}

const DEFAULT_RATE = 6.6;
const OUTPUT_HEADER = "RMB Price / 人民币价格";
const NO_USD_COLUMN_MESSAGE =
  "未识别到美金价格列，请确认表格中是否包含 USD / 美金 / 美元 / Price 等字段，或价格列是否为纯数字报价列。";

const normalizeHeader = (value: unknown) =>
  String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "")
    .replace(/[_\-\/()（）:：.]/g, "");

const getCellText = (value: unknown) => String(value ?? "").trim();

const getWorksheetCellText = (cell: XLSX.CellObject | undefined) =>
  String(cell?.w ?? cell?.v ?? "").trim();

const cellHasDollarFormat = (cell: XLSX.CellObject | undefined) =>
  getWorksheetCellText(cell).includes("$") || String(cell?.z ?? "").includes("$");

const cellHasRmbFormat = (cell: XLSX.CellObject | undefined) => {
  const text = getWorksheetCellText(cell);
  const format = String(cell?.z ?? "");
  return /￥|¥|人民币|rmb/i.test(text) || /￥|¥|人民币|rmb/i.test(format);
};

const columnLabel = (colIndex: number) => XLSX.utils.encode_col(colIndex);

const formatCellRef = (rowIndex: number, colIndex: number) =>
  `${columnLabel(colIndex)}${rowIndex + 1}`;

const priceHeaderScore = (value: unknown) => {
  const raw = getCellText(value);
  const text = normalizeHeader(raw);

  if (!text) return 0;

  const exactMatches = new Set([
    "usd",
    "usdprice",
    "priceusd",
    "美金",
    "美金价格",
    "美元",
    "美元价格",
    "price",
    "unitprice",
    "fob",
    "报价",
    "价格",
    "单价",
  ]);

  if (exactMatches.has(text)) return 100;
  if (text.includes("pricelist")) return 15;
  if (text.includes("usd") && /(price|amount|cost|unit|报价|价格|金额|单价)/i.test(raw)) return 98;
  if (/美金|美元/.test(raw) && /价格|金额|报价|单价|价/.test(raw)) return 98;
  if (/unit\s*price/i.test(raw)) return 96;
  if (/(selling|sale|wholesale|fob)\s*price/i.test(raw)) return 94;
  if (/price|报价|价格|单价/.test(text)) return 90;
  if (/origional\s*screen|original\s*screen|oem\s*screen/i.test(raw)) return 84;
  if (/^oem$/i.test(raw)) return 84;
  if (text.includes("usd")) return 78;
  if (/美金|美元/.test(raw)) return 78;

  return 0;
};

const isStorageLike = (value: unknown) => {
  const text = getCellText(value).toLowerCase();
  if (!text) return false;

  return (
    /\d+\s*(g|gb|tb)\b/.test(text) ||
    /\d+\s*\+\s*\d+/.test(text) ||
    /\d+\s*升\s*\d+/.test(text) ||
    /\bi[3579]-?\d*/.test(text) ||
    /wifi|e-sim|config|cpu|ram|rom/.test(text)
  );
};

const parsePrice = (value: unknown): number | null => {
  if (value === null || value === undefined || value === "") return null;
  if (typeof value === "number" && Number.isFinite(value)) return value;

  const text = String(value).trim();
  if (!text || /^undefined|null$/i.test(text)) return null;

  const compact = text.replace(/,/g, "");
  const match = compact.match(/-?\d+(?:\.\d+)?/);
  if (!match) return null;

  const parsed = Number(match[0]);
  return Number.isFinite(parsed) ? parsed : null;
};

const isReasonablePrice = (value: unknown) => {
  if (isStorageLike(value)) return false;
  const parsed = parsePrice(value);
  return parsed !== null && parsed > 0 && parsed < 100000;
};

const formatNumber = (value: number) =>
  new Intl.NumberFormat("zh-CN", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(value);

const getBaseName = (filename: string) => filename.replace(/\.[^.]+$/, "");

const makeDownloadName = (filename: string) => {
  const stamp = new Date().toISOString().slice(0, 10);
  return `${getBaseName(filename)}_RMB_${stamp}.xlsx`;
};

const makeTextQuoteDownloadName = () => {
  const stamp = new Date().toISOString().slice(0, 10);
  return `文字报价_${stamp}.xlsx`;
};

const createTextQuoteWorkbookBlob = (rows: ParsedQuoteRow[]) => {
  const data = rows.map((row) => ({
    品类: row.category,
    型号: row.model,
    内存: row.storage,
    要求: row.requirement,
    价格: row.price,
    数量: row.quantity,
    原文: row.original,
  }));
  const worksheet = XLSX.utils.json_to_sheet(data, { header: TEXT_QUOTE_HEADERS });
  worksheet["!cols"] = [
    { wch: 10 },
    { wch: 22 },
    { wch: 12 },
    { wch: 18 },
    { wch: 10 },
    { wch: 8 },
    { wch: 42 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "文字报价");
  const output = XLSX.write(workbook, {
    bookType: "xlsx",
    type: "array",
    cellStyles: true,
  });

  return new Blob([output], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
};

const getColumnStats = (worksheet: XLSX.WorkSheet, range: XLSX.Range, colIndex: number) => {
  let nonEmptyCount = 0;
  let numericCount = 0;
  let storageLikeCount = 0;
  let dollarCount = 0;
  let rmbCount = 0;
  const sampleRows: number[] = [];

  for (let row = range.s.r; row <= range.e.r; row += 1) {
    const address = XLSX.utils.encode_cell({ r: row, c: colIndex });
    const cell = worksheet[address];
    const value = cell?.v;
    const text = getWorksheetCellText(cell);

    if (!text || /^undefined|null$/i.test(text)) continue;

    nonEmptyCount += 1;
    if (cellHasDollarFormat(cell)) dollarCount += 1;
    if (cellHasRmbFormat(cell)) rmbCount += 1;

    if (isStorageLike(value)) {
      storageLikeCount += 1;
      continue;
    }

    if (isReasonablePrice(value)) {
      numericCount += 1;
      if (sampleRows.length < 5) sampleRows.push(row);
    }
  }

  return {
    nonEmptyCount,
    numericCount,
    storageLikeCount,
    dollarCount,
    rmbCount,
    numericRatio: nonEmptyCount ? numericCount / nonEmptyCount : 0,
    storageRatio: nonEmptyCount ? storageLikeCount / nonEmptyCount : 0,
    dollarRatio: nonEmptyCount ? dollarCount / nonEmptyCount : 0,
    rmbRatio: nonEmptyCount ? rmbCount / nonEmptyCount : 0,
    firstNumericRow: sampleRows[0] ?? range.s.r + 1,
  };
};

const columnHasRmbSignal = (worksheet: XLSX.WorkSheet, range: XLSX.Range, colIndex: number) => {
  if (colIndex < range.s.c || colIndex > range.e.c) return false;
  const stats = getColumnStats(worksheet, range, colIndex);
  return stats.rmbCount > 0 || stats.rmbRatio >= 0.2;
};

const rightSideAlreadyHasRmbColumn = (
  worksheet: XLSX.WorkSheet,
  range: XLSX.Range,
  candidate: PriceColumnCandidate,
) => {
  const rightCol = candidate.colIndex + 1;
  if (rightCol > range.e.c) return false;

  if (columnHasRmbSignal(worksheet, range, rightCol)) return true;

  return candidate.headerRows.some((rowIndex) => {
    const header = worksheet[XLSX.utils.encode_cell({ r: rowIndex, c: rightCol })];
    return cellHasRmbFormat(header);
  });
};

const rowHasContextLabel = (worksheet: XLSX.WorkSheet, rowIndex: number, range: XLSX.Range) => {
  const labels = /model|ram|rom|config|configuration|configuracion|cpu|screen|price|型号|内存|配置|价格|单价/i;

  for (let col = range.s.c; col <= range.e.c; col += 1) {
    const address = XLSX.utils.encode_cell({ r: rowIndex, c: col });
    if (labels.test(getCellText(worksheet[address]?.v))) return true;
  }

  return false;
};

const nearbyContextScore = (worksheet: XLSX.WorkSheet, range: XLSX.Range, colIndex: number) => {
  const context = /model|ram|rom|config|configuration|configuracion|cpu|型号|内存|配置|容量/i;
  let score = 0;

  for (let col = Math.max(range.s.c, colIndex - 3); col < colIndex; col += 1) {
    for (let row = range.s.r; row <= Math.min(range.e.r, range.s.r + 40); row += 1) {
      const address = XLSX.utils.encode_cell({ r: row, c: col });
      if (context.test(getCellText(worksheet[address]?.v))) score += 1;
    }
  }

  const previousCol = colIndex - 1;

  if (previousCol >= range.s.c) {
    const previousStats = getColumnStats(worksheet, range, previousCol);
    if (previousStats.storageLikeCount >= 3) score += 3;
  }

  for (let modelCol = Math.max(range.s.c, colIndex - 6); modelCol < colIndex; modelCol += 1) {
    let textLikeCount = 0;
    for (let row = range.s.r; row <= Math.min(range.e.r, range.s.r + 80); row += 1) {
      const address = XLSX.utils.encode_cell({ r: row, c: modelCol });
      const value = worksheet[address]?.v;
      const text = getCellText(value);
      if (text && !isReasonablePrice(value) && !isStorageLike(value)) textLikeCount += 1;
    }
    if (textLikeCount >= 3) score += 2;
    if (textLikeCount >= 10) score += 2;
  }

  return score;
};

const mergeCandidate = (
  candidates: Map<string, PriceColumnCandidate>,
  candidate: PriceColumnCandidate,
) => {
  const existing = candidates.get(candidate.id);

  if (!existing) {
    candidates.set(candidate.id, candidate);
    return;
  }

  const headerRows = Array.from(new Set([...existing.headerRows, ...candidate.headerRows])).sort((a, b) => a - b);
  candidates.set(candidate.id, {
    ...existing,
    headerRows,
    headerText:
      candidate.confidence > existing.confidence || existing.headerText === "自动推断价格列"
        ? candidate.headerText
        : existing.headerText,
    reason:
      candidate.confidence > existing.confidence
        ? candidate.reason
        : existing.reason,
    confidence: Math.max(existing.confidence, candidate.confidence),
    numericCount: Math.max(existing.numericCount, candidate.numericCount),
  });
};

const detectPriceColumnsInSheet = (worksheet: XLSX.WorkSheet, sheetName: string) => {
  const rangeRef = worksheet["!ref"];
  if (!rangeRef) return [];

  const range = XLSX.utils.decode_range(rangeRef);
  const candidates = new Map<string, PriceColumnCandidate>();
  const scanEndRow = Math.min(range.e.r, range.s.r + 90);

  for (let row = range.s.r; row <= scanEndRow; row += 1) {
    for (let col = range.s.c; col <= range.e.c; col += 1) {
      const address = XLSX.utils.encode_cell({ r: row, c: col });
      const cell = worksheet[address];
      const score = priceHeaderScore(cell?.v);

      if (score < 70) continue;

      const stats = getColumnStats(worksheet, range, col);
      if (stats.rmbCount > 0) continue;
      const rowLooksLikeHeader = rowHasContextLabel(worksheet, row, range) || score >= 84;
      const hasPriceData = stats.numericCount >= 1 && stats.storageRatio < 0.5;

      if (!rowLooksLikeHeader || !hasPriceData) continue;

      mergeCandidate(candidates, {
        id: `${sheetName}::${col}`,
        sheetName,
        colIndex: col,
        headerRows: [row],
        headerText: getCellText(cell?.v) || "价格列",
        reason: "通过表头关键词识别",
        confidence: Math.min(100, score),
        numericCount: stats.numericCount,
      });
    }
  }

  for (let col = range.s.c; col <= range.e.c; col += 1) {
    const stats = getColumnStats(worksheet, range, col);
    if (stats.rmbCount > 0) continue;
    const contextScore = nearbyContextScore(worksheet, range, col);
    const isDollarPriceColumn =
      stats.numericCount >= 2 &&
      stats.dollarCount >= 2 &&
      stats.storageRatio <= 0.25;
    const isNumericPriceColumn =
      stats.numericCount >= 3 &&
      stats.numericRatio >= 0.45 &&
      stats.storageRatio <= 0.25 &&
      contextScore > 0;

    if (!isNumericPriceColumn && !isDollarPriceColumn) continue;

    const inferredHeaderRow = Math.max(range.s.r, stats.firstNumericRow - 1);
    mergeCandidate(candidates, {
      id: `${sheetName}::${col}`,
      sheetName,
      colIndex: col,
      headerRows: [inferredHeaderRow],
      headerText: isDollarPriceColumn ? "$ 价格列" : "自动推断价格列",
      reason: isDollarPriceColumn ? "通过 $ 符号识别" : "通过数字报价结构推断",
      confidence: isDollarPriceColumn ? 82 : 72,
      numericCount: stats.numericCount,
    });
  }

  return Array.from(candidates.values()).filter((candidate) => !rightSideAlreadyHasRmbColumn(worksheet, range, candidate)).sort((a, b) => {
    if (a.sheetName !== b.sheetName) return a.sheetName.localeCompare(b.sheetName);
    return a.colIndex - b.colIndex;
  });
};

const detectPriceColumns = (workbook: XLSX.WorkBook) =>
  workbook.SheetNames.flatMap((sheetName) =>
    detectPriceColumnsInSheet(workbook.Sheets[sheetName], sheetName),
  );

const shiftCellsRight = (worksheet: XLSX.WorkSheet, insertCol: number) => {
  const rangeRef = worksheet["!ref"];
  if (!rangeRef) return;

  const range = XLSX.utils.decode_range(rangeRef);

  for (let row = range.s.r; row <= range.e.r; row += 1) {
    for (let col = range.e.c; col >= insertCol; col -= 1) {
      const from = XLSX.utils.encode_cell({ r: row, c: col });
      const to = XLSX.utils.encode_cell({ r: row, c: col + 1 });

      if (worksheet[from]) {
        worksheet[to] = { ...worksheet[from] };
      } else {
        delete worksheet[to];
      }
      delete worksheet[from];
    }
  }

  range.e.c += 1;
  worksheet["!ref"] = XLSX.utils.encode_range(range);

  if (worksheet["!cols"]) {
    const cols = worksheet["!cols"];
    cols.splice(insertCol, 0, { ...cols[Math.max(0, insertCol - 1)], wch: 18 });
  }

  if (worksheet["!merges"]) {
    worksheet["!merges"] = worksheet["!merges"].map((merge) => ({
      s: {
        r: merge.s.r,
        c: merge.s.c >= insertCol ? merge.s.c + 1 : merge.s.c,
      },
      e: {
        r: merge.e.r,
        c: merge.e.c >= insertCol ? merge.e.c + 1 : merge.e.c,
      },
    }));
  }
};

const addRmbColumn = (worksheet: XLSX.WorkSheet, candidate: PriceColumnCandidate, rate: number) => {
  const rangeRef = worksheet["!ref"];
  if (!rangeRef) return;

  const originalRange = XLSX.utils.decode_range(rangeRef);
  const insertCol = candidate.colIndex + 1;
  const headerRows = new Set(candidate.headerRows);
  shiftCellsRight(worksheet, insertCol);

  headerRows.forEach((rowIndex) => {
    const headerAddress = XLSX.utils.encode_cell({ r: rowIndex, c: insertCol });
    worksheet[headerAddress] = { t: "s", v: OUTPUT_HEADER };
  });

  for (let row = originalRange.s.r; row <= originalRange.e.r; row += 1) {
    if (headerRows.has(row)) continue;

    const sourceAddress = XLSX.utils.encode_cell({ r: row, c: candidate.colIndex });
    const targetAddress = XLSX.utils.encode_cell({ r: row, c: insertCol });
    const sourceValue = worksheet[sourceAddress]?.v;
    const parsed = isStorageLike(sourceValue) ? null : parsePrice(sourceValue);

    if (parsed === null) {
      delete worksheet[targetAddress];
      continue;
    }

    worksheet[targetAddress] = {
      t: "n",
      v: Math.round(parsed * rate),
      z: '"￥"0',
    };
  }
};

const autoBeautifyWorksheet = (worksheet: XLSX.WorkSheet) => {
  const rangeRef = worksheet["!ref"];
  if (!rangeRef) return;

  const range = XLSX.utils.decode_range(rangeRef);
  const nextCols: XLSX.ColInfo[] = worksheet["!cols"] ? [...worksheet["!cols"]] : [];

  for (let col = range.s.c; col <= range.e.c; col += 1) {
    let maxLength = 8;

    for (let row = range.s.r; row <= range.e.r; row += 1) {
      const cell = worksheet[XLSX.utils.encode_cell({ r: row, c: col })];
      const text = getWorksheetCellText(cell);
      if (!text) continue;
      maxLength = Math.max(maxLength, Math.min(text.length + 2, 22));
    }

    const existingWidth = nextCols[col]?.wch ?? 0;
    nextCols[col] = {
      ...nextCols[col],
      wch: Math.max(existingWidth, Math.min(Math.max(maxLength, 10), 22)),
    };
  }

  worksheet["!cols"] = nextCols;
};

const readWorkbookFromFile = async (file: File) => {
  const data = await file.arrayBuffer();
  return XLSX.read(data, {
    type: "array",
    cellDates: true,
    cellNF: true,
    cellStyles: true,
  });
};

const convertWorkbook = async (file: File, rate: number, selectedIds: Set<string>) => {
  const workbook = await readWorkbookFromFile(file);
  const candidates = detectPriceColumns(workbook).filter((candidate) => selectedIds.has(candidate.id));

  if (candidates.length === 0) {
    throw new Error(NO_USD_COLUMN_MESSAGE);
  }

  const candidatesBySheet = new Map<string, PriceColumnCandidate[]>();
  candidates.forEach((candidate) => {
    candidatesBySheet.set(candidate.sheetName, [...(candidatesBySheet.get(candidate.sheetName) ?? []), candidate]);
  });

  candidatesBySheet.forEach((sheetCandidates, sheetName) => {
    sheetCandidates
      .sort((a, b) => b.colIndex - a.colIndex)
      .forEach((candidate) => addRmbColumn(workbook.Sheets[sheetName], candidate, rate));
  });

  workbook.SheetNames.forEach((sheetName) => {
    autoBeautifyWorksheet(workbook.Sheets[sheetName]);
  });

  const output = XLSX.write(workbook, {
    bookType: "xlsx",
    type: "array",
    cellStyles: true,
  });

  return {
    blob: new Blob([output], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }),
    convertedColumns: candidates.map((candidate) => ({
      sheetName: candidate.sheetName,
      columnLabel: columnLabel(candidate.colIndex),
      headerText: candidate.headerText,
    })),
  };
};

function App() {
  const [activeTool, setActiveTool] = useState<ToolPage>(getToolPageFromHash);
  const [amount, setAmount] = useState("");
  const [direction, setDirection] = useState<Direction>("usd-to-rmb");
  const [manualRate, setManualRate] = useState(String(DEFAULT_RATE));
  const [manualResult, setManualResult] = useState<string | null>(null);

  const [excelRate, setExcelRate] = useState(String(DEFAULT_RATE));
  const [file, setFile] = useState<File | null>(null);
  const [detectedColumns, setDetectedColumns] = useState<PriceColumnCandidate[]>([]);
  const [selectedColumnIds, setSelectedColumnIds] = useState<Set<string>>(new Set());
  const [excelStatus, setExcelStatus] = useState("");
  const [excelError, setExcelError] = useState("");
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isConverting, setIsConverting] = useState(false);

  const [textQuoteInput, setTextQuoteInput] = useState("");
  const [textQuoteRows, setTextQuoteRows] = useState<ParsedQuoteRow[]>([]);
  const [textQuoteSkipped, setTextQuoteSkipped] = useState<Array<{ lineNumber: number; text: string; reason: string }>>([]);
  const [textQuoteStatus, setTextQuoteStatus] = useState("");
  const [textQuoteError, setTextQuoteError] = useState("");
  const [updateStatus, setUpdateStatus] = useState("");
  const [isCheckingUpdate, setIsCheckingUpdate] = useState(false);

  const manualRateNumber = useMemo(() => Number(manualRate), [manualRate]);
  const excelRateNumber = useMemo(() => Number(excelRate), [excelRate]);
  const canCheckUpdates = Boolean(window.priceConverterUpdater);

  useEffect(() => {
    const removeListener = window.priceConverterUpdater?.onUpdateStatus((payload) => {
      setUpdateStatus(payload.message);
      if (payload.type !== "checking" && payload.type !== "available") {
        setIsCheckingUpdate(false);
      }
    });

    return () => {
      removeListener?.();
    };
  }, []);

  useEffect(() => {
    const handleHashChange = () => setActiveTool(getToolPageFromHash());
    window.addEventListener("hashchange", handleHashChange);
    return () => window.removeEventListener("hashchange", handleHashChange);
  }, []);

  const handleManualConvert = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const parsedAmount = Number(amount);

    if (!Number.isFinite(parsedAmount)) {
      setManualResult("请输入有效金额。");
      return;
    }

    if (!Number.isFinite(manualRateNumber) || manualRateNumber <= 0) {
      setManualResult("请输入有效汇率。");
      return;
    }

    if (direction === "usd-to-rmb") {
      setManualResult(`${formatNumber(parsedAmount)} USD = ${formatNumber(parsedAmount * manualRateNumber)} RMB`);
      return;
    }

    setManualResult(`${formatNumber(parsedAmount)} RMB = ${formatNumber(parsedAmount / manualRateNumber)} USD`);
  };

  const analyzeFile = async (nextFile: File) => {
    setIsAnalyzing(true);
    setExcelStatus("");
    setExcelError("");
    setDetectedColumns([]);
    setSelectedColumnIds(new Set());

    try {
      const workbook = await readWorkbookFromFile(nextFile);
      const candidates = detectPriceColumns(workbook);
      setDetectedColumns(candidates);
      setSelectedColumnIds(new Set(candidates.map((candidate) => candidate.id)));

      if (candidates.length === 0) {
        setExcelError(NO_USD_COLUMN_MESSAGE);
      } else {
        setExcelStatus(`已识别到 ${candidates.length} 个候选价格列，请确认后再转换。`);
      }
    } catch {
      setExcelError("读取 Excel 失败，请确认文件没有损坏且格式为 .xlsx。");
    } finally {
      setIsAnalyzing(false);
    }
  };

  const handleFileChange = (event: ChangeEvent<HTMLInputElement>) => {
    const nextFile = event.target.files?.[0] ?? null;
    setFile(nextFile);

    if (!nextFile) {
      setDetectedColumns([]);
      setSelectedColumnIds(new Set());
      setExcelStatus("");
      setExcelError("");
      return;
    }

    if (!nextFile.name.toLowerCase().endsWith(".xlsx")) {
      setExcelError("请上传 .xlsx 格式的 Excel 文件。");
      return;
    }

    void analyzeFile(nextFile);
  };

  const toggleColumn = (columnId: string) => {
    setSelectedColumnIds((current) => {
      const next = new Set(current);
      if (next.has(columnId)) {
        next.delete(columnId);
      } else {
        next.add(columnId);
      }
      return next;
    });
  };

  const handleExcelConvert = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    setExcelStatus("");
    setExcelError("");

    if (!file) {
      setExcelError("请先上传 Excel 文件。");
      return;
    }

    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      setExcelError("请上传 .xlsx 格式的 Excel 文件。");
      return;
    }

    if (!Number.isFinite(excelRateNumber) || excelRateNumber <= 0) {
      setExcelError("请输入有效汇率。");
      return;
    }

    if (selectedColumnIds.size === 0) {
      setExcelError("请至少选择一个候选价格列。");
      return;
    }

    setIsConverting(true);

    try {
      const { blob, convertedColumns } = await convertWorkbook(file, excelRateNumber, selectedColumnIds);
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = makeDownloadName(file.name);
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      URL.revokeObjectURL(url);

      setExcelStatus(
        `转换完成，已处理 ${convertedColumns.length} 个价格列：${convertedColumns
          .map((column) => `${column.sheetName}!${column.columnLabel}（${column.headerText}）`)
          .join("、")}。`,
      );
    } catch (error) {
      setExcelError(error instanceof Error ? error.message : "转换失败，请检查 Excel 文件后重试。");
    } finally {
      setIsConverting(false);
    }
  };

  const handleTextQuoteParse = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    setTextQuoteStatus("");
    setTextQuoteError("");

    const result = parseTextQuotes(textQuoteInput);
    setTextQuoteRows(result.rows);
    setTextQuoteSkipped(result.skipped);

    if (result.rows.length === 0) {
      setTextQuoteError("没有可导出的内容，请先粘贴文字报价。");
      return;
    }

    const blankPriceCount = result.rows.filter((row) => row.price === "").length;
    const blankPriceText = blankPriceCount > 0 ? `，其中 ${blankPriceCount} 条价格为空` : "";
    setTextQuoteStatus(`已整理 ${result.rows.length} 条报价${blankPriceText}，请检查预览后下载 Excel。`);
  };

  const handleTextQuoteDownload = () => {
    setTextQuoteStatus("");
    setTextQuoteError("");

    if (textQuoteRows.length === 0) {
      setTextQuoteError("请先解析报价，再下载 Excel。");
      return;
    }

    const blob = createTextQuoteWorkbookBlob(textQuoteRows);
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = makeTextQuoteDownloadName();
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    URL.revokeObjectURL(url);
    setTextQuoteStatus(`已下载 ${textQuoteRows.length} 条报价。`);
  };

  const handleCheckUpdates = async () => {
    if (!window.priceConverterUpdater) return;

    setIsCheckingUpdate(true);
    setUpdateStatus("正在检查更新...");

    const result = await window.priceConverterUpdater.checkForUpdates();
    setUpdateStatus(result.message);
    if (!result.ok) {
      setIsCheckingUpdate(false);
    }
  };

  return (
    <div className="app-layout">
      <aside className="side-nav">
        <div className="brand">
          <div className="brand-mark">¥</div>
          <div>
            <strong>Price Lab</strong>
            <span>USD / RMB</span>
          </div>
        </div>

        <div className="nav-group-title">基础工具</div>
        <nav className="nav-list" aria-label="Tool sections">
          {(Object.entries(TOOL_PAGE_TITLES) as Array<[ToolPage, string]>).map(([tool, title]) => (
            <a
              className={`nav-item${activeTool === tool ? " active" : ""}`}
              href={`#${tool}`}
              key={tool}
              onClick={() => setActiveTool(tool)}
            >
              {title}
            </a>
          ))}
        </nav>

        <div className="nav-group-title">识别能力</div>
        <div className="nav-note">
          USD、$、Price、Unit price、OEM Screen、纯数字报价列
        </div>
      </aside>

      <main className="app-shell">
        <section className="workspace-card">
          <div className="workspace-title">
            <h2>{TOOL_PAGE_TITLES[activeTool]}</h2>
            <span>当前工具</span>
            {canCheckUpdates && (
              <div className="update-panel">
                <button className="secondary-button" type="button" disabled={isCheckingUpdate} onClick={handleCheckUpdates}>
                  {isCheckingUpdate ? "检查中..." : "检查更新"}
                </button>
                {updateStatus && <span>{updateStatus}</span>}
              </div>
            )}
          </div>

          <div className="tool-grid">
            <form className={`panel${activeTool === "number-converter" ? "" : " is-hidden"}`} id="number-converter" onSubmit={handleManualConvert}>
              <div className="panel-heading">
                <h3>数字转换</h3>
                <p>输入金额，选择方向后按当前汇率换算。</p>
              </div>

              <label className="field">
                <span>金额</span>
                <input
                  inputMode="decimal"
                  placeholder="例如 128.50"
                  type="number"
                  step="0.01"
                  value={amount}
                  onChange={(event) => setAmount(event.target.value)}
                />
              </label>

              <label className="field">
                <span>转换方向</span>
                <select value={direction} onChange={(event) => setDirection(event.target.value as Direction)}>
                  <option value="usd-to-rmb">USD → RMB</option>
                  <option value="rmb-to-usd">RMB → USD</option>
                </select>
              </label>

              <label className="field">
                <span>汇率</span>
                <input
                  inputMode="decimal"
                  type="number"
                  step="0.0001"
                  min="0"
                  value={manualRate}
                  onChange={(event) => setManualRate(event.target.value)}
                />
              </label>

              <button className="primary-button" type="submit">
                转换
              </button>

              <output className="result-box">{manualResult ?? "转换结果会显示在这里。"}</output>
            </form>

            <form className={`panel text-quote-panel${activeTool === "text-quote-converter" ? "" : " is-hidden"}`} id="text-quote-converter" onSubmit={handleTextQuoteParse}>
              <div className="text-quote-entry">
                <div className="panel-heading">
                <h3>文字报价转表格</h3>
                <p>粘贴微信或聊天里的文字报价，自动拆成型号、内存、要求、价格和数量。</p>
              </div>

              <label className="field">
                <span>文字报价</span>
                <textarea
                  placeholder={`例如：
S10e¥800
S24+:512g¥2750
Iwatch ultra 2 49mm 3000¥ 5 pieces`}
                  value={textQuoteInput}
                  onChange={(event) => setTextQuoteInput(event.target.value)}
                />
              </label>

              <div className="button-row">
                <button className="primary-button" type="submit">
                  解析报价
                </button>
                <button className="secondary-button" type="button" onClick={handleTextQuoteDownload}>
                  下载 Excel
                </button>
              </div>

              </div>

              <div className="text-quote-results">
              {textQuoteStatus && <div className="success-message">{textQuoteStatus}</div>}
              {textQuoteError && <div className="error-message">{textQuoteError}</div>}

              {textQuoteRows.length > 0 && (
                <div className="quote-preview">
                  <div className="detected-header">
                    <strong>解析预览</strong>
                    <span>{textQuoteRows.length} 条</span>
                  </div>
                  <div className="quote-table-wrap">
                    <table className="quote-table">
                      <thead>
                        <tr>
                          {TEXT_QUOTE_HEADERS.map((header) => (
                            <th key={header}>{header}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {textQuoteRows.map((row, index) => (
                          <tr key={`${row.original}-${index}`}>
                            <td>{row.category}</td>
                            <td>{row.model}</td>
                            <td>{row.storage}</td>
                            <td>{row.requirement}</td>
                            <td>{row.price}</td>
                            <td>{row.quantity}</td>
                            <td>{row.original}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {textQuoteSkipped.length > 0 && (
                <div className="skipped-panel">
                  <strong>跳过的行</strong>
                  {textQuoteSkipped.map((item) => (
                    <span key={`${item.lineNumber}-${item.text}`}>
                      第 {item.lineNumber} 行：{item.reason}（{item.text}）
                    </span>
                  ))}
                </div>
              )}
              </div>
            </form>

            <form className={`panel${activeTool === "excel-converter" ? "" : " is-hidden"}`} id="excel-converter" onSubmit={handleExcelConvert}>
              <div className="panel-heading">
                <h3>表格美金转人民币</h3>
                <p>先识别候选价格列，确认后在右侧新增人民币价格列并下载新文件。</p>
              </div>

              <label className="field">
                <span>Excel 文件（.xlsx）</span>
                <input type="file" accept=".xlsx" onChange={handleFileChange} />
              </label>

              {file && <div className="file-pill">{file.name}</div>}

              <label className="field">
                <span>汇率</span>
                <input
                  inputMode="decimal"
                  type="number"
                  step="0.0001"
                  min="0"
                  value={excelRate}
                  onChange={(event) => setExcelRate(event.target.value)}
                />
              </label>

              {isAnalyzing && <div className="hint-box">正在分析 Excel 结构...</div>}

              {detectedColumns.length > 0 && (
                <div className="detected-panel">
                  <div className="detected-header">
                    <strong>候选价格列</strong>
                    <span>{selectedColumnIds.size} / {detectedColumns.length} 已选择</span>
                  </div>

                  <div className="candidate-list">
                    {detectedColumns.map((candidate) => (
                      <label className="candidate-item" key={candidate.id}>
                        <input
                          type="checkbox"
                          checked={selectedColumnIds.has(candidate.id)}
                          onChange={() => toggleColumn(candidate.id)}
                        />
                        <span>
                          <strong>
                            {candidate.sheetName}!{columnLabel(candidate.colIndex)}
                          </strong>
                          <small>
                            {candidate.headerText} · {candidate.reason} · 约 {candidate.numericCount} 个价格
                          </small>
                          <small>
                            表头位置：{candidate.headerRows.map((row) => formatCellRef(row, candidate.colIndex)).join("、")}
                          </small>
                        </span>
                      </label>
                    ))}
                  </div>
                </div>
              )}

              <button className="primary-button" disabled={isConverting || isAnalyzing} type="submit">
                {isConverting ? "转换中..." : "转换并下载"}
              </button>

              {excelStatus && <div className="success-message">{excelStatus}</div>}
              {excelError && <div className="error-message">{excelError}</div>}

              <div className="hint-box">
                支持 USD、美金、美元、Price、Unit price、OEM Screen 等表头，也会推断没有表头的纯数字报价列。
              </div>
            </form>
          </div>
        </section>
      </main>
    </div>
  );
}

export default App;
