import React, { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
  PieChart,
  Pie,
  Cell,
  Legend,
  LineChart,
  Line,
} from "recharts";

function prettyHeader(value) {
  return String(value ?? "")
    .trim()
    .replace(/[_-]+/g, " ")
    .replace(/\s+/g, " ")
    .replace(/^\s+|\s+$/g, "")
    .replace(/\b\w/g, (c) => c.toUpperCase());
}

function normalizeValue(value) {
  return String(value ?? "")
    .trim()
    .replace(/\s+/g, " ");
}

function normalizeCompare(value) {
  return normalizeValue(value).toLowerCase();
}

function isEmptyCell(cell) {
  return String(cell ?? "").trim() === "";
}

function isEmptyRow(row) {
  return !row || row.every((cell) => isEmptyCell(cell));
}

function scoreHeaderRow(row) {
  if (!row || !row.length) return -1;
  const values = row.map((v) => String(v ?? "").trim()).filter(Boolean);
  if (!values.length) return -1;
  const uniqueCount = new Set(values.map((v) => v.toLowerCase())).size;
  const textCount = values.filter((v) => Number.isNaN(Number(v))).length;
  return values.length * 3 + uniqueCount * 2 + textCount;
}

function detectHeaderRow(rows) {
  const maxScan = Math.min(rows.length, 10);
  let bestIndex = 0;
  let bestScore = -1;
  for (let i = 0; i < maxScan; i++) {
    const score = scoreHeaderRow(rows[i] || []);
    if (score > bestScore) {
      bestScore = score;
      bestIndex = i;
    }
  }
  return bestIndex;
}

function removeEmptyColumns(rows) {
  if (!rows.length) return rows;
  const maxCols = Math.max(...rows.map((r) => r.length));
  const keepIndexes = [];
  for (let c = 0; c < maxCols; c++) {
    const hasValue = rows.some((row) => !isEmptyCell(row[c]));
    if (hasValue) keepIndexes.push(c);
  }
  return rows.map((row) => keepIndexes.map((i) => row[i] ?? ""));
}

function parseSheet(rawRows) {
  const cleanedRows = removeEmptyColumns(rawRows).filter((row) => !isEmptyRow(row));
  if (!cleanedRows.length) {
    return { headerRowIndex: 0, headers: [], objects: [], previewRows: [], sheetSummary: { totalRows: 0, totalColumns: 0 } };
  }
  const headerRowIndex = detectHeaderRow(cleanedRows);
  const rawHeader = cleanedRows[headerRowIndex] || [];
  const headers = rawHeader.map((h, idx) => {
    const value = prettyHeader(h);
    return value || `Column ${idx + 1}`;
  });
  const dataRows = cleanedRows.slice(headerRowIndex + 1).filter((row) => !isEmptyRow(row));
  const objects = dataRows.map((row, idx) => {
    const obj = {};
    headers.forEach((header, colIdx) => {
      obj[header] = row[colIdx] ?? "";
    });
    obj.__rowId = `${headerRowIndex + 2}-${idx}-${Math.random().toString(36).slice(2, 8)}`;
    return obj;
  });
  return {
    headerRowIndex,
    headers,
    objects,
    previewRows: [headers, ...dataRows.slice(0, 8)],
    sheetSummary: {
      totalRows: dataRows.length,
      totalColumns: headers.length,
    },
  };
}

function autoWidth(headers, rows) {
  return headers.map((header) => {
    let maxLen = String(header).length + 2;
    rows.forEach((row) => {
      const len = String(row[header] ?? "").length + 2;
      if (len > maxLen) maxLen = len;
    });
    return { wch: Math.min(maxLen, 35) };
  });
}

function buildPivotData(rows, groupBy, valueField, agg) {
  if (!groupBy) return [];
  const map = new Map();
  rows.forEach((row) => {
    const key = String(row[groupBy] ?? "(Blank)") || "(Blank)";
    const current = map.get(key) || { key, count: 0, sum: 0 };
    current.count += 1;
    const num = Number(String(row[valueField] ?? "").replace(/,/g, ""));
    if (!Number.isNaN(num) && valueField) current.sum += num;
    map.set(key, current);
  });
  return Array.from(map.values())
    .map((item) => ({
      label: item.key,
      value:
        agg === "count"
          ? item.count
          : agg === "avg"
          ? item.count
            ? Number((item.sum / item.count).toFixed(2))
            : 0
          : Number(item.sum.toFixed(2)),
    }))
    .sort((a, b) => b.value - a.value)
    .slice(0, 50);
}

function levenshtein(a, b) {
  const s = normalizeCompare(a);
  const t = normalizeCompare(b);
  if (s === t) return 0;
  const dp = Array.from({ length: s.length + 1 }, () => Array(t.length + 1).fill(0));
  for (let i = 0; i <= s.length; i++) dp[i][0] = i;
  for (let j = 0; j <= t.length; j++) dp[0][j] = j;
  for (let i = 1; i <= s.length; i++) {
    for (let j = 1; j <= t.length; j++) {
      const cost = s[i - 1] === t[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[s.length][t.length];
}

function detectCellIssues(rows, columns) {
  const issues = [];
  const normalizedMapByColumn = {};

  columns.forEach((column) => {
    normalizedMapByColumn[column] = new Map();
    rows.forEach((row) => {
      const raw = row[column];
      if (isEmptyCell(raw)) return;
      const clean = normalizeValue(raw);
      const key = clean.toLowerCase();
      if (!normalizedMapByColumn[column].has(key)) normalizedMapByColumn[column].set(key, new Set());
      normalizedMapByColumn[column].get(key).add(clean);
    });
  });

  rows.forEach((row) => {
    columns.forEach((column) => {
      const raw = row[column];
      if (isEmptyCell(raw)) {
        issues.push({ rowId: row.__rowId, column, type: "Blank", current: "", suggestion: "Fill this blank cell" });
        return;
      }
      const value = String(raw);
      const trimmed = normalizeValue(value);
      if (value !== trimmed) {
        issues.push({ rowId: row.__rowId, column, type: "Spacing", current: value, suggestion: trimmed });
      }
      if (/[A-Z]/.test(trimmed) && /[a-z]/.test(trimmed) && trimmed !== prettyHeader(trimmed) && !/^https?:/i.test(trimmed) && Number.isNaN(Number(trimmed))) {
        issues.push({ rowId: row.__rowId, column, type: "Case", current: trimmed, suggestion: prettyHeader(trimmed) });
      }
      const numericLike = trimmed.replace(/,/g, "");
      if (/^\d+(\.\d+)?$/.test(numericLike) === false && /amount|total|sales|revenue|qty|quantity|price|cost/i.test(column) && trimmed !== "") {
        const maybe = Number(numericLike);
        if (Number.isNaN(maybe)) {
          issues.push({ rowId: row.__rowId, column, type: "Numeric format", current: trimmed, suggestion: "Expected a number" });
        }
      }
    });
  });

  columns.forEach((column) => {
    const variants = Array.from(normalizedMapByColumn[column].entries()).filter(([, set]) => set.size > 1);
    variants.forEach(([_, set]) => {
      const variantList = Array.from(set);
      const canonical = variantList.slice().sort((a, b) => a.length - b.length)[0];
      variantList.forEach((variant) => {
        if (variant !== canonical) {
          rows.forEach((row) => {
            if (normalizeCompare(row[column]) === normalizeCompare(variant) && normalizeValue(row[column]) === variant) {
              issues.push({ rowId: row.__rowId, column, type: "Case mismatch", current: variant, suggestion: canonical });
            }
          });
        }
      });
    });
  });

  columns.forEach((column) => {
    const uniqueValues = Array.from(new Set(rows.map((row) => normalizeValue(row[column])).filter(Boolean)));
    const limited = uniqueValues.slice(0, 150);
    for (let i = 0; i < limited.length; i++) {
      for (let j = i + 1; j < limited.length; j++) {
        const a = limited[i];
        const b = limited[j];
        if (a.toLowerCase() === b.toLowerCase()) continue;
        const distance = levenshtein(a, b);
        const maxLen = Math.max(a.length, b.length);
        if (maxLen >= 4 && distance > 0 && distance <= 2) {
          const better = a.length <= b.length ? a : b;
          const worse = a.length <= b.length ? b : a;
          rows.forEach((row) => {
            if (normalizeValue(row[column]) === worse) {
              issues.push({ rowId: row.__rowId, column, type: "Possible misspelling", current: worse, suggestion: better });
            }
          });
        }
      }
    }
  });

  const deduped = [];
  const seen = new Set();
  issues.forEach((issue) => {
    const key = `${issue.rowId}|${issue.column}|${issue.type}|${issue.current}|${issue.suggestion}`;
    if (!seen.has(key)) {
      seen.add(key);
      deduped.push(issue);
    }
  });
  return deduped;
}

const chartColors = ["#0f172a", "#334155", "#64748b", "#94a3b8", "#cbd5e1", "#1d4ed8", "#7c3aed", "#059669"];

export default function App() {
  const [files, setFiles] = useState([]);
  const [selectedFileName, setSelectedFileName] = useState("");
  const [selectedSheetName, setSelectedSheetName] = useState("");
  const [message, setMessage] = useState("");
  const [editedRows, setEditedRows] = useState([]);
  const [columnOrder, setColumnOrder] = useState([]);
  const [hiddenColumns, setHiddenColumns] = useState([]);
  const [newColumnName, setNewColumnName] = useState("");
  const [renameFrom, setRenameFrom] = useState("");
  const [renameTo, setRenameTo] = useState("");
  const [sortColumn, setSortColumn] = useState("");
  const [sortDirection, setSortDirection] = useState("asc");
  const [draggedColumn, setDraggedColumn] = useState("");
  const [pivotGroupBy, setPivotGroupBy] = useState("");
  const [pivotValueField, setPivotValueField] = useState("");
  const [pivotAgg, setPivotAgg] = useState("count");
  const [chartType, setChartType] = useState("bar");
  const [issueTypeFilter, setIssueTypeFilter] = useState("");
  const [autoCleanEnabled, setAutoCleanEnabled] = useState(true);
  const [issueSuggestions, setIssueSuggestions] = useState({});
  const [aiQuestion, setAiQuestion] = useState("");
  const [aiInsights, setAiInsights] = useState([]);
  const [aiSuggestedMappings, setAiSuggestedMappings] = useState([]);

  async function handleFiles(fileList) {
    try {
      const parsedFiles = await Promise.all(
        Array.from(fileList).map(async (file) => {
          const data = await file.arrayBuffer();
          const workbook = XLSX.read(data, { type: "array" });
          const sheets = workbook.SheetNames.map((sheetName) => {
            const rawRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
              header: 1,
              defval: "",
              raw: false,
            });
            const parsed = parseSheet(rawRows);
            return { name: sheetName, rawRows, ...parsed };
          });
          return { name: file.name, sheets };
        })
      );
      const nextFiles = [...files, ...parsedFiles];
      setFiles(nextFiles);
      if (!selectedFileName && nextFiles[0]) {
        setSelectedFileName(nextFiles[0].name);
        setSelectedSheetName(nextFiles[0].sheets[0]?.name || "");
      }
      setMessage(`${parsedFiles.length} file(s) uploaded successfully.`);
    } catch (error) {
      console.error(error);
      setMessage("Failed to import Excel files.");
    }
  }

  const detectedColumns = useMemo(() => {
    const set = new Set(["Source File", "Source Sheet"]);
    files.forEach((file) => {
      file.sheets.forEach((sheet) => {
        sheet.headers.forEach((header) => {
          if (header && header.trim() !== "") set.add(header);
        });
      });
    });
    return Array.from(set);
  }, [files]);

  const workbookPages = useMemo(() => {
    return files.flatMap((file) => file.sheets.map((sheet) => ({ workbook: file.name, page: sheet.name, detectedHeaderRow: sheet.headerRowIndex + 1, totalRows: sheet.sheetSummary.totalRows, totalColumns: sheet.sheetSummary.totalColumns })));
  }, [files]);

  const mergedRowsBase = useMemo(() => {
    const rows = [];
    files.forEach((file) => {
      file.sheets.forEach((sheet) => {
        sheet.objects.forEach((obj) => {
          const normalized = {};
          Object.keys(obj).forEach((key) => {
            normalized[key] = autoCleanEnabled ? normalizeValue(obj[key]) : obj[key];
          });
          rows.push({ ...normalized, __rowId: obj.__rowId, "Source File": file.name, "Source Sheet": sheet.name });
        });
      });
    });
    return rows;
  }, [files, autoCleanEnabled]);

  useEffect(() => {
    setEditedRows(mergedRowsBase);
  }, [mergedRowsBase]);

  useEffect(() => {
    if (detectedColumns.length) {
      setColumnOrder((prev) => {
        const preserved = prev.filter((col) => detectedColumns.includes(col));
        const added = detectedColumns.filter((col) => !preserved.includes(col));
        return [...preserved, ...added];
      });
      setHiddenColumns((prev) => prev.filter((col) => detectedColumns.includes(col)));
      setRenameFrom((prev) => (prev && detectedColumns.includes(prev) ? prev : ""));
      setSortColumn((prev) => (prev && detectedColumns.includes(prev) ? prev : ""));
      setPivotGroupBy((prev) => (prev && detectedColumns.includes(prev) ? prev : detectedColumns[0] || ""));
      setPivotValueField((prev) => (prev && detectedColumns.includes(prev) ? prev : ""));
    }
  }, [detectedColumns]);

  const visibleColumns = useMemo(() => columnOrder.filter((col) => !hiddenColumns.includes(col)), [columnOrder, hiddenColumns]);

  const mergedRows = useMemo(() => {
    const rows = [...editedRows];
    if (sortColumn && visibleColumns.includes(sortColumn)) {
      rows.sort((a, b) => {
        const av = a[sortColumn] ?? "";
        const bv = b[sortColumn] ?? "";
        const an = Number(String(av).replace(/,/g, ""));
        const bn = Number(String(bv).replace(/,/g, ""));
        const bothNumbers = !Number.isNaN(an) && !Number.isNaN(bn) && av !== "" && bv !== "";
        const result = bothNumbers ? an - bn : String(av).localeCompare(String(bv), undefined, { numeric: true, sensitivity: "base" });
        return sortDirection === "desc" ? -result : result;
      });
    }
    return rows;
  }, [editedRows, sortColumn, sortDirection, visibleColumns]);

  const selectedSheet = useMemo(() => {
    const file = files.find((f) => f.name === selectedFileName);
    return file?.sheets.find((s) => s.name === selectedSheetName) || null;
  }, [files, selectedFileName, selectedSheetName]);

  const pivotData = useMemo(() => buildPivotData(mergedRows, pivotGroupBy, pivotValueField, pivotAgg), [mergedRows, pivotGroupBy, pivotValueField, pivotAgg]);
  const issues = useMemo(() => detectCellIssues(mergedRows, visibleColumns.filter((c) => c !== "Source File" && c !== "Source Sheet")), [mergedRows, visibleColumns]);

  useEffect(() => {
    const initial = {};
    issues.forEach((issue, index) => {
      initial[index] = issue.suggestion;
    });
    setIssueSuggestions(initial);
  }, [issues]);

  const filteredIssues = useMemo(() => (issueTypeFilter ? issues.filter((issue) => issue.type === issueTypeFilter) : issues), [issues, issueTypeFilter]);
  const issueSummaryRows = useMemo(() => {
    const counts = new Map();
    issues.forEach((issue) => counts.set(issue.type, (counts.get(issue.type) || 0) + 1));
    return [["Issue Type", "Count"], ...Array.from(counts.entries()).map(([type, count]) => [type, count])];
  }, [issues]);

  const aiContext = useMemo(() => {
    const numericColumns = visibleColumns.filter((col) => mergedRows.some((row) => !Number.isNaN(Number(String(row[col] ?? "").replace(/,/g, ""))) && String(row[col] ?? "") !== ""));
    const topIssues = issueSummaryRows.slice(1, 6).map((row) => `${row[0]}: ${row[1]}`);
    return { rowCount: mergedRows.length, columnCount: visibleColumns.length, numericColumns, topIssues };
  }, [visibleColumns, mergedRows, issueSummaryRows]);

  useEffect(() => {
    if (!visibleColumns.length) {
      setAiSuggestedMappings([]);
      return;
    }
    const mappings = visibleColumns
      .filter((col) => col !== "Source File" && col !== "Source Sheet")
      .map((col) => {
        const n = normalizeCompare(col);
        let standard = col;
        if (/emp|staff.*id|employee.*id|idpekerja/.test(n)) standard = "Employee ID";
        else if (/name|employee.*name|fullname|staffname/.test(n)) standard = "Employee Name";
        else if (/dept|department|division|unit/.test(n)) standard = "Department";
        else if (/region|state|location|area/.test(n)) standard = "Region";
        else if (/sales|amount|revenue|total|price|cost/.test(n)) standard = "Sales Amount";
        else if (/date|month|period/.test(n)) standard = "Date";
        else if (/vendor|supplier/.test(n)) standard = "Vendor";
        return { source: col, standard, changed: standard !== col };
      });
    setAiSuggestedMappings(mappings);
  }, [visibleColumns]);

  function updateCell(rowId, columnName, value) {
    setEditedRows((prev) => prev.map((row) => (row.__rowId === rowId ? { ...row, [columnName]: value } : row)));
  }

  function deleteRow(rowId) {
    setEditedRows((prev) => prev.filter((row) => row.__rowId !== rowId));
  }

  function addColumn() {
    const col = prettyHeader(newColumnName);
    if (!col) return;
    if (columnOrder.includes(col)) {
      setNewColumnName("");
      return;
    }
    setColumnOrder((prev) => [...prev, col]);
    setEditedRows((prev) => prev.map((row) => ({ ...row, [col]: "" })));
    setNewColumnName("");
    setMessage(`Column "${col}" added.`);
  }

  function renameColumn() {
    const from = renameFrom.trim();
    const to = prettyHeader(renameTo);
    if (!from || !to || from === to) return;
    setColumnOrder((prev) => prev.map((col) => (col === from ? to : col)));
    setHiddenColumns((prev) => prev.map((col) => (col === from ? to : col)));
    setSortColumn((prev) => (prev === from ? to : prev));
    setPivotGroupBy((prev) => (prev === from ? to : prev));
    setPivotValueField((prev) => (prev === from ? to : prev));
    setEditedRows((prev) => prev.map((row) => {
      const next = { ...row };
      next[to] = next[from] ?? "";
      delete next[from];
      return next;
    }));
    setRenameFrom("");
    setRenameTo("");
    setMessage(`Column "${from}" renamed to "${to}".`);
  }

  function toggleColumn(col) {
    setHiddenColumns((prev) => (prev.includes(col) ? prev.filter((c) => c !== col) : [...prev, col]));
  }

  function handleDragStart(col) {
    setDraggedColumn(col);
  }

  function handleDrop(targetCol) {
    if (!draggedColumn || draggedColumn === targetCol) return;
    setColumnOrder((prev) => {
      const next = [...prev];
      const fromIndex = next.indexOf(draggedColumn);
      const toIndex = next.indexOf(targetCol);
      if (fromIndex === -1 || toIndex === -1) return prev;
      next.splice(fromIndex, 1);
      next.splice(toIndex, 0, draggedColumn);
      return next;
    });
    setDraggedColumn("");
  }

  function updateSuggestion(index, value) {
    setIssueSuggestions((prev) => ({ ...prev, [index]: value }));
  }

  function applySuggestion(issue, suggestionValue) {
    setEditedRows((prev) => prev.map((row) => (row.__rowId === issue.rowId ? { ...row, [issue.column]: suggestionValue } : row)));
  }

  function applyAllSuggestions() {
    let nextRows = [...editedRows];
    filteredIssues.forEach((issue) => {
      const originalIndex = issues.findIndex((x) => x === issue);
      const suggestionValue = issueSuggestions[originalIndex] ?? issue.suggestion;
      nextRows = nextRows.map((row) => (row.__rowId === issue.rowId ? { ...row, [issue.column]: suggestionValue } : row));
    });
    setEditedRows(nextRows);
    setMessage("Detected suggestions applied.");
  }

  function runAiAssistant(mode = "overview") {
    const insights = [];
    if (!mergedRows.length) {
      setAiInsights([{ title: "No data loaded", body: "Import Excel files first so the assistant can analyze them." }]);
      return;
    }
    if (mode === "overview") {
      insights.push({ title: "Dataset overview", body: `I found ${aiContext.rowCount} rows and ${aiContext.columnCount} visible columns. Numeric columns: ${aiContext.numericColumns.join(", ") || "none detected"}.` });
      if (aiContext.topIssues.length) insights.push({ title: "Main data quality issues", body: aiContext.topIssues.join(" | ") });
      if (pivotValueField) {
        const total = mergedRows.reduce((sum, row) => {
          const n = Number(String(row[pivotValueField] ?? "").replace(/,/g, ""));
          return Number.isNaN(n) ? sum : sum + n;
        }, 0);
        insights.push({ title: "Sales insight", body: `Using ${pivotValueField} as the main numeric field, the total is ${total.toFixed(2)} across ${mergedRows.length} rows.` });
      }
    }
    if (mode === "mapping") {
      const changed = aiSuggestedMappings.filter((m) => m.changed);
      insights.push({ title: "Suggested standard columns", body: changed.length ? changed.map((m) => `${m.source} → ${m.standard}`).join(" | ") : "Your current columns already look standardized." });
    }
    if (mode === "join") {
      const bestJoinKey = aiSuggestedMappings.find((m) => /employee id|invoice no|vendor/i.test(m.standard)) || aiSuggestedMappings[0];
      insights.push({ title: "Recommended join key", body: bestJoinKey ? `The best column to join data across pages is likely ${bestJoinKey.standard} based on the detected structure.` : "No strong join key detected yet." });
    }
    if (mode === "question") {
      const q = normalizeCompare(aiQuestion);
      if (!q) insights.push({ title: "Ask something", body: "Type a question first, for example: Which column should I use for sales?" });
      else if (q.includes("sales")) insights.push({ title: "AI answer", body: `The best sales-like columns I found are: ${aiContext.numericColumns.join(", ") || "none"}.` });
      else if (q.includes("join") || q.includes("merge")) {
        const bestJoinKey = aiSuggestedMappings.find((m) => /employee id|invoice no|vendor/i.test(m.standard)) || aiSuggestedMappings[0];
        insights.push({ title: "AI answer", body: bestJoinKey ? `I would try merging by ${bestJoinKey.standard}.` : "I could not confidently identify a join key yet." });
      } else if (q.includes("problem") || q.includes("issue") || q.includes("error")) insights.push({ title: "AI answer", body: aiContext.topIssues.length ? aiContext.topIssues.join(" | ") : "I do not see major quality issues right now." });
      else insights.push({ title: "AI answer", body: `I analyzed your dataset and found ${aiContext.rowCount} rows, ${aiContext.columnCount} columns, and ${issues.length} detected quality issues.` });
    }
    setAiInsights(insights);
  }

  function applyAiMappings() {
    const changed = aiSuggestedMappings.filter((m) => m.changed);
    if (!changed.length) {
      setMessage("No AI column mapping changes to apply.");
      return;
    }
    let nextRows = [...editedRows];
    let nextColumns = [...columnOrder];
    changed.forEach((mapping) => {
      nextColumns = nextColumns.map((col) => (col === mapping.source ? mapping.standard : col));
      nextRows = nextRows.map((row) => {
        const next = { ...row };
        next[mapping.standard] = next[mapping.source] ?? next[mapping.standard] ?? "";
        if (mapping.source !== mapping.standard) delete next[mapping.source];
        return next;
      });
    });
    setColumnOrder(Array.from(new Set(nextColumns)));
    setEditedRows(nextRows);
    setMessage("AI column mapping suggestions applied.");
  }

  function exportWorkbook() {
    if (!mergedRows.length) {
      setMessage("Please import Excel files first.");
      return;
    }
    try {
      const exportHeaders = visibleColumns;
      const exportObjects = mergedRows.map((row) => Object.fromEntries(exportHeaders.map((header) => [header, row[header] ?? ""])));
      const mergedSheetRows = [exportHeaders, ...exportObjects.map((row) => exportHeaders.map((h) => row[h] ?? ""))];
      const pagesRows = [["Workbook", "Sheet/Page", "Detected Header Row", "Detected Columns", "Data Rows"], ...files.flatMap((file) => file.sheets.map((sheet) => [file.name, sheet.name, sheet.headerRowIndex + 1, sheet.headers.join(", "), sheet.objects.length]))];
      const qualityRows = [["Issue Type", "Count"], ...issueSummaryRows.slice(1)];
      const pivotExport = [[pivotGroupBy || "Group", pivotAgg === "count" ? "Count" : pivotAgg === "avg" ? "Average" : "Sum"], ...pivotData.map((r) => [r.label, r.value])];
      const workbook = XLSX.utils.book_new();
      const mergedWs = XLSX.utils.aoa_to_sheet(mergedSheetRows);
      mergedWs["!cols"] = autoWidth(exportHeaders, exportObjects);
      XLSX.utils.book_append_sheet(workbook, mergedWs, "Merged_Data");
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(pagesRows), "Pages_Detected");
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(pivotExport), "Pivot_Summary");
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(qualityRows), "Quality_Checks");
      const buffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      saveAs(blob, "auto-detected-merged-output.xlsx");
      setMessage("Workbook exported successfully.");
    } catch (error) {
      console.error(error);
      setMessage("Failed to export workbook.");
    }
  }

  return (
    <div style={styles.page}>
      <div style={styles.container}>
        <div style={styles.hero}>
          <div>
            <div style={styles.badge}>AI-enhanced big-data workspace</div>
            <h1 style={styles.title}>Excel Auto Formatter AI</h1>
            <p style={styles.subtitle}>Import Excel, detect workbook pages, drag columns to rearrange, review editable corrections, and use the built-in AI assistant for smarter mapping and analysis.</p>
          </div>
          <div style={styles.actions}>
            <label style={styles.primaryButton}>
              Import Excel
              <input type="file" accept=".xlsx,.xls" multiple style={{ display: "none" }} onChange={(e) => handleFiles(e.target.files)} />
            </label>
            <button style={styles.secondaryButton} onClick={exportWorkbook}>Export Workbook</button>
          </div>
        </div>

        <div style={styles.grid}>
          <div style={styles.card}>
            <h2 style={styles.cardTitle}>1. Imported files and pages</h2>
            {!files.length ? <div style={styles.empty}>No files uploaded yet.</div> : files.map((file) => (
              <div key={file.name} style={styles.fileBox}>
                <div style={styles.fileName}>{file.name}</div>
                <div style={styles.sheetList}>
                  {file.sheets.map((sheet) => (
                    <button key={sheet.name} style={{ ...styles.sheetButton, ...(selectedFileName === file.name && selectedSheetName === sheet.name ? styles.sheetButtonActive : {}) }} onClick={() => { setSelectedFileName(file.name); setSelectedSheetName(sheet.name); }}>
                      {sheet.name}
                    </button>
                  ))}
                </div>
              </div>
            ))}
            <label style={styles.checkboxRow}>
              <input type="checkbox" checked={autoCleanEnabled} onChange={(e) => setAutoCleanEnabled(e.target.checked)} />
              Auto trim spaces during import
            </label>
            {message ? <div style={styles.success}>{message}</div> : null}
          </div>

          <div style={styles.card}>
            <h2 style={styles.cardTitle}>2. Pages detected in workbook</h2>
            {!workbookPages.length ? <div style={styles.empty}>Import a workbook to detect sheets/pages.</div> : <StaticTable rows={[["Workbook", "Page", "Header Row", "Rows", "Columns"], ...workbookPages.map((p) => [p.workbook, p.page, p.detectedHeaderRow, p.totalRows, p.totalColumns])]} />}
            {!selectedSheet ? null : (
              <>
                <div style={styles.previewTitle}>Selected page preview</div>
                <div style={styles.infoRow}><strong>Detected Header Row:</strong> {selectedSheet.headerRowIndex + 1}</div>
                <div style={styles.infoRow}><strong>Detected Columns:</strong> {selectedSheet.headers.join(", ")}</div>
                <StaticTable rows={selectedSheet.previewRows} />
              </>
            )}
          </div>
        </div>

        <div style={styles.grid}>
          <div style={styles.card}>
            <h2 style={styles.cardTitle}>3. Column tools</h2>
            <div style={styles.field}>
              <label style={styles.label}>Add new column</label>
              <div style={styles.inlineRow}>
                <input value={newColumnName} onChange={(e) => setNewColumnName(e.target.value)} style={styles.input} placeholder="Example: Region" />
                <button style={styles.smallButton} onClick={addColumn}>Add</button>
              </div>
            </div>
            <div style={styles.field}>
              <label style={styles.label}>Rename column</label>
              <div style={styles.inlineWrapWide}>
                <select value={renameFrom} onChange={(e) => setRenameFrom(e.target.value)} style={styles.input}>
                  <option value="">Select detected column</option>
                  {columnOrder.map((col) => <option key={col} value={col}>{col}</option>)}
                </select>
                <input value={renameTo} onChange={(e) => setRenameTo(e.target.value)} style={styles.input} placeholder="New column name" />
                <button style={styles.smallButton} onClick={renameColumn}>Rename</button>
              </div>
            </div>
            <div style={styles.field}>
              <label style={styles.label}>Sort merged rows</label>
              <div style={styles.inlineWrapWide}>
                <select value={sortColumn} onChange={(e) => setSortColumn(e.target.value)} style={styles.input}>
                  <option value="">No sorting</option>
                  {visibleColumns.map((col) => <option key={col} value={col}>{col}</option>)}
                </select>
                <select value={sortDirection} onChange={(e) => setSortDirection(e.target.value)} style={styles.input}>
                  <option value="asc">Ascending</option>
                  <option value="desc">Descending</option>
                </select>
                <div />
              </div>
            </div>
            <div style={styles.field}>
              <label style={styles.label}>Drag to arrange and show or hide columns</label>
              <div style={{ display: "grid", gap: 8 }}>
                {columnOrder.map((col) => (
                  <div key={col} style={{ ...styles.columnItem, ...(draggedColumn === col ? styles.dragActive : {}) }} draggable onDragStart={() => handleDragStart(col)} onDragOver={(e) => e.preventDefault()} onDrop={() => handleDrop(col)}>
                    <label style={styles.checkboxRowInline}>
                      <input type="checkbox" checked={!hiddenColumns.includes(col)} onChange={() => toggleColumn(col)} />
                      {col}
                    </label>
                    <div style={styles.dragHint}>Drag</div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div style={styles.card}>
            <h2 style={styles.cardTitle}>4. Editable merged preview</h2>
            {!mergedRows.length ? <div style={styles.empty}>Import files to see editable merged data.</div> : <EditableTable headers={visibleColumns} rows={mergedRows.slice(0, 50)} onCellChange={updateCell} onDeleteRow={deleteRow} />}
            <div style={styles.helperText}>Preview is limited to 50 rows for performance. Export still includes the full dataset.</div>
          </div>
        </div>

        <div style={styles.grid}>
          <div style={styles.card}>
            <h2 style={styles.cardTitle}>5. Sales calculator</h2>
            <div style={styles.field}>
              <label style={styles.label}>Sales column</label>
              <select value={pivotValueField} onChange={(e) => setPivotValueField(e.target.value)} style={styles.input}>
                <option value="">Select sales column</option>
                {visibleColumns.map((col) => <option key={col} value={col}>{col}</option>)}
              </select>
            </div>
            <StaticTable rows={[["Metric", "Value"],["Total Rows", mergedRows.length],["Total Sales", pivotValueField ? mergedRows.reduce((sum, row) => { const n = Number(String(row[pivotValueField]).replace(/,/g, "")); return Number.isNaN(n) ? sum : sum + n; }, 0).toFixed(2) : "0.00"],["Average Sale", pivotValueField && mergedRows.length ? (() => { const nums = mergedRows.map((row) => Number(String(row[pivotValueField]).replace(/,/g, ""))).filter((n) => !Number.isNaN(n)); return nums.length ? (nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2) : "0.00"; })() : "0.00"],["Max Sale", pivotValueField ? (() => { const nums = mergedRows.map((row) => Number(String(row[pivotValueField]).replace(/,/g, ""))).filter((n) => !Number.isNaN(n)); return nums.length ? Math.max(...nums).toFixed(2) : "0.00"; })() : "0.00"],["Min Sale", pivotValueField ? (() => { const nums = mergedRows.map((row) => Number(String(row[pivotValueField]).replace(/,/g, ""))).filter((n) => !Number.isNaN(n)); return nums.length ? Math.min(...nums).toFixed(2) : "0.00"; })() : "0.00"]]} />
          </div>

          <div style={styles.card}>
            <h2 style={styles.cardTitle}>6. Pivot table and charts</h2>
            <div style={styles.inlineTriple}>
              <select value={pivotGroupBy} onChange={(e) => setPivotGroupBy(e.target.value)} style={styles.input}>
                <option value="">Group by column</option>
                {visibleColumns.map((col) => <option key={col} value={col}>{col}</option>)}
              </select>
              <select value={pivotValueField} onChange={(e) => setPivotValueField(e.target.value)} style={styles.input}>
                <option value="">Value column</option>
                {visibleColumns.map((col) => <option key={col} value={col}>{col}</option>)}
              </select>
              <select value={pivotAgg} onChange={(e) => setPivotAgg(e.target.value)} style={styles.input}>
                <option value="count">Count</option>
                <option value="sum">Sum</option>
                <option value="avg">Average</option>
              </select>
            </div>
            <div style={styles.field}>
              <label style={styles.label}>Chart type</label>
              <select value={chartType} onChange={(e) => setChartType(e.target.value)} style={styles.input}>
                <option value="bar">Bar chart</option>
                <option value="pie">Pie chart</option>
                <option value="line">Line chart</option>
              </select>
            </div>
            <StaticTable rows={[[pivotGroupBy || "Group", pivotAgg === "count" ? "Count" : pivotAgg === "avg" ? "Average" : "Sum"], ...pivotData.map((r) => [r.label, r.value])].slice(0, 15)} />
            <div style={{ width: "100%", height: 320, marginTop: 16 }}>
              <ResponsiveContainer>
                {chartType === "pie" ? (
                  <PieChart>
                    <Pie data={pivotData.slice(0, 8)} dataKey="value" nameKey="label" outerRadius={100} label>
                      {pivotData.slice(0, 8).map((_, index) => <Cell key={index} fill={chartColors[index % chartColors.length]} />)}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                ) : chartType === "line" ? (
                  <LineChart data={pivotData.slice(0, 20)}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="label" />
                    <YAxis />
                    <Tooltip />
                    <Line type="monotone" dataKey="value" stroke="#0f172a" />
                  </LineChart>
                ) : (
                  <BarChart data={pivotData.slice(0, 20)}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="label" />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="value" fill="#0f172a" />
                  </BarChart>
                )}
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        <div style={styles.card}>
          <h2 style={styles.cardTitle}>7. Data quality detection</h2>
          <div style={styles.inlineWrapQuality}>
            <select value={issueTypeFilter} onChange={(e) => setIssueTypeFilter(e.target.value)} style={styles.input}>
              <option value="">All issue types</option>
              {Array.from(new Set(issues.map((issue) => issue.type))).map((type) => <option key={type} value={type}>{type}</option>)}
            </select>
            <div style={styles.infoChip}>Issues found: {filteredIssues.length}</div>
            <button style={styles.smallButton} onClick={applyAllSuggestions}>Apply all shown suggestions</button>
          </div>
          <div style={styles.previewTitle}>Issue summary</div>
          <StaticTable rows={issueSummaryRows} />
          <div style={styles.previewTitle}>Editable correction suggestions</div>
          {!filteredIssues.length ? <div style={styles.empty}>No issues detected right now.</div> : (
            <div style={styles.tableWrap}>
              <table style={styles.table}>
                <thead>
                  <tr style={styles.headerRow}>
                    <th style={styles.th}>Issue Type</th>
                    <th style={styles.th}>Column</th>
                    <th style={styles.th}>Current Value</th>
                    <th style={styles.th}>Suggested Fix</th>
                    <th style={styles.th}>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredIssues.slice(0, 200).map((issue, index) => {
                    const originalIndex = issues.findIndex((x) => x === issue);
                    return (
                      <tr key={index} style={index % 2 === 0 ? styles.altRow : undefined}>
                        <td style={styles.td}>{issue.type}</td>
                        <td style={styles.td}>{issue.column}</td>
                        <td style={styles.td}>{issue.current}</td>
                        <td style={styles.td}><input value={issueSuggestions[originalIndex] ?? issue.suggestion} onChange={(e) => updateSuggestion(originalIndex, e.target.value)} style={styles.cellInput} /></td>
                        <td style={styles.td}><button style={styles.smallOutlineButton} onClick={() => applySuggestion(issue, issueSuggestions[originalIndex] ?? issue.suggestion)}>Apply</button></td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>

        <div style={styles.card}>
          <h2 style={styles.cardTitle}>8. AI assistant</h2>
          <div style={styles.inlineWrapAssistant}>
            <button style={styles.smallButton} onClick={() => runAiAssistant("overview")}>AI Overview</button>
            <button style={styles.smallButton} onClick={() => runAiAssistant("mapping")}>Suggest Column Mapping</button>
            <button style={styles.smallButton} onClick={() => runAiAssistant("join")}>Recommend Join Key</button>
            <button style={styles.smallOutlineButton} onClick={applyAiMappings}>Apply Mapping</button>
          </div>
          <div style={styles.field}>
            <label style={styles.label}>Ask the assistant about this dataset</label>
            <div style={styles.inlineWrapWide}>
              <input value={aiQuestion} onChange={(e) => setAiQuestion(e.target.value)} style={styles.input} placeholder="Example: Which column should I use for merge?" />
              <div />
              <button style={styles.smallButton} onClick={() => runAiAssistant("question")}>Ask AI</button>
            </div>
          </div>
          <div style={styles.previewTitle}>AI mapping suggestions</div>
          {!aiSuggestedMappings.length ? <div style={styles.empty}>No AI mapping suggestions yet.</div> : <StaticTable rows={[["Source Column", "Suggested Standard", "Changed"], ...aiSuggestedMappings.map((m) => [m.source, m.standard, m.changed ? "Yes" : "No"])]} />}
          <div style={styles.previewTitle}>AI insights</div>
          {!aiInsights.length ? <div style={styles.empty}>Run one of the AI actions to get smart recommendations.</div> : (
            <div style={{ display: "grid", gap: 12 }}>
              {aiInsights.map((item, idx) => (
                <div key={idx} style={styles.aiInsightCard}>
                  <div style={styles.aiInsightTitle}>{item.title}</div>
                  <div style={styles.aiInsightBody}>{item.body}</div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function StaticTable({ rows }) {
  if (!rows.length) return <div style={styles.empty}>No preview available.</div>;
  return (
    <div style={styles.tableWrap}>
      <table style={styles.table}>
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={rowIndex} style={rowIndex === 0 ? styles.headerRow : rowIndex % 2 === 0 ? styles.altRow : undefined}>
              {row.map((cell, cellIndex) => <td key={cellIndex} style={styles.td}>{String(cell ?? "")}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function EditableTable({ headers, rows, onCellChange, onDeleteRow }) {
  return (
    <div style={styles.tableWrap}>
      <table style={styles.table}>
        <thead>
          <tr style={styles.headerRow}>
            {headers.map((header) => <th key={header} style={styles.th}>{header}</th>)}
            <th style={styles.th}>Action</th>
          </tr>
        </thead>
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={row.__rowId || rowIndex} style={rowIndex % 2 === 0 ? styles.altRow : undefined}>
              {headers.map((header) => (
                <td key={header} style={styles.td}><input value={row[header] ?? ""} onChange={(e) => onCellChange(row.__rowId, header, e.target.value)} style={styles.cellInput} /></td>
              ))}
              <td style={styles.td}><button style={styles.deleteButton} onClick={() => onDeleteRow(row.__rowId)}>Delete</button></td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

const styles = {
  page: { minHeight: "100vh", background: "#f8fafc", padding: 24, fontFamily: "Arial, sans-serif" },
  container: { maxWidth: 1400, margin: "0 auto", display: "grid", gap: 24 },
  hero: { background: "#fff", borderRadius: 24, padding: 24, display: "flex", justifyContent: "space-between", gap: 20, flexWrap: "wrap", boxShadow: "0 10px 30px rgba(15,23,42,0.08)" },
  badge: { display: "inline-block", background: "#e2e8f0", color: "#334155", padding: "6px 12px", borderRadius: 999, fontSize: 12, fontWeight: 700, marginBottom: 12 },
  title: { margin: 0, fontSize: 36, color: "#0f172a" },
  subtitle: { marginTop: 10, color: "#475569", maxWidth: 760, lineHeight: 1.6 },
  actions: { display: "flex", gap: 12, flexWrap: "wrap" },
  primaryButton: { background: "#0f172a", color: "#fff", padding: "12px 18px", borderRadius: 14, cursor: "pointer", fontWeight: 700 },
  secondaryButton: { background: "#fff", color: "#0f172a", border: "1px solid #cbd5e1", padding: "12px 18px", borderRadius: 14, cursor: "pointer", fontWeight: 700 },
  smallButton: { background: "#0f172a", color: "#fff", border: "none", padding: "10px 14px", borderRadius: 12, cursor: "pointer" },
  smallOutlineButton: { background: "#fff", border: "1px solid #cbd5e1", padding: "8px 10px", borderRadius: 10, cursor: "pointer" },
  deleteButton: { background: "#fff1f2", color: "#be123c", border: "1px solid #fecdd3", padding: "8px 10px", borderRadius: 10, cursor: "pointer" },
  grid: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 },
  card: { background: "#fff", borderRadius: 24, padding: 24, boxShadow: "0 10px 30px rgba(15,23,42,0.08)" },
  cardTitle: { marginTop: 0, marginBottom: 16, color: "#0f172a" },
  field: { display: "grid", gap: 8, marginBottom: 16 },
  inlineRow: { display: "grid", gridTemplateColumns: "1fr auto", gap: 8 },
  inlineWrapWide: { display: "grid", gridTemplateColumns: "1fr 180px auto", gap: 8, alignItems: "center" },
  inlineTriple: { display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginBottom: 16 },
  inlineWrapQuality: { display: "grid", gridTemplateColumns: "1fr 180px auto", gap: 8, alignItems: "center", marginBottom: 16 },
  inlineWrapAssistant: { display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 16 },
  label: { fontWeight: 700, color: "#334155" },
  input: { width: "100%", padding: 12, borderRadius: 12, border: "1px solid #cbd5e1", boxSizing: "border-box", background: "#fff" },
  cellInput: { width: "100%", padding: 8, borderRadius: 8, border: "1px solid #e2e8f0", boxSizing: "border-box", background: "#fff" },
  checkboxRow: { display: "flex", gap: 8, alignItems: "center", fontWeight: 700, color: "#334155", marginTop: 8 },
  checkboxRowInline: { display: "flex", gap: 8, alignItems: "center", fontWeight: 700, color: "#334155" },
  success: { background: "#ecfdf5", border: "1px solid #a7f3d0", color: "#065f46", padding: 12, borderRadius: 14, marginTop: 12 },
  empty: { background: "#f8fafc", border: "1px dashed #cbd5e1", padding: 16, borderRadius: 16, color: "#64748b" },
  fileBox: { border: "1px solid #e2e8f0", borderRadius: 16, padding: 14, marginBottom: 10 },
  fileName: { fontWeight: 700, color: "#0f172a", marginBottom: 10 },
  sheetList: { display: "flex", gap: 8, flexWrap: "wrap" },
  sheetButton: { padding: "8px 12px", borderRadius: 10, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" },
  sheetButtonActive: { background: "#0f172a", color: "#fff", borderColor: "#0f172a" },
  infoRow: { marginBottom: 12, color: "#334155" },
  previewTitle: { fontWeight: 700, color: "#334155", marginBottom: 8, marginTop: 16 },
  columnItem: { display: "flex", justifyContent: "space-between", alignItems: "center", border: "1px solid #e2e8f0", borderRadius: 14, padding: 12, gap: 10, background: "#fff" },
  dragActive: { outline: "2px dashed #0f172a", background: "#f8fafc" },
  dragHint: { fontSize: 12, color: "#64748b", padding: "6px 10px", borderRadius: 10, border: "1px solid #e2e8f0" },
  helperText: { marginTop: 10, color: "#64748b", fontSize: 13 },
  infoChip: { padding: "10px 12px", borderRadius: 12, background: "#e2e8f0", color: "#334155", fontWeight: 700, textAlign: "center" },
  aiInsightCard: { border: "1px solid #e2e8f0", borderRadius: 16, padding: 14, background: "#f8fafc" },
  aiInsightTitle: { fontWeight: 700, color: "#0f172a", marginBottom: 6 },
  aiInsightBody: { color: "#475569", lineHeight: 1.5 },
  tableWrap: { overflowX: "auto", border: "1px solid #e2e8f0", borderRadius: 16 },
  table: { width: "100%", borderCollapse: "collapse" },
  headerRow: { background: "#e2e8f0", fontWeight: 700 },
  altRow: { background: "#f8fafc" },
  th: { border: "1px solid #e2e8f0", padding: 10, minWidth: 140, color: "#334155", textAlign: "left" },
  td: { border: "1px solid #e2e8f0", padding: 10, minWidth: 140, color: "#334155", verticalAlign: "top" },
};
