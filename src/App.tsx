/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileSpreadsheet, 
  ArrowRightLeft, 
  Download, 
  AlertCircle, 
  CheckCircle2, 
  Loader2,
  Trash2,
  Table as TableIcon,
  Info
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

// --- Utility: Tailwind Class Merger ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

// --- Types ---
interface FileData {
  name: string;
  headers: string[];
  rows: any[];
}

interface DiffResult {
  added: any[];
  missing: any[];
  changed: {
    pk: string;
    field: string;
    valueA: any;
    valueB: any;
  }[];
  summary: {
    totalA: number;
    totalB: number;
    addedCount: number;
    missingCount: number;
    changedCount: number;
  };
}

// --- Constants ---
const DATE_REGEX = /^\d{4}-\d{2}-\d{2}/;

// --- Helper Functions ---
const normalizeValue = (val: any) => {
  if (val === null || val === undefined) return '';
  
  // Trim strings
  if (typeof val === 'string') {
    const trimmed = val.trim();
    // Try to detect date-like strings and normalize them
    if (DATE_REGEX.test(trimmed)) {
      try {
        const d = new Date(trimmed);
        if (!isNaN(d.getTime())) {
          return d.toISOString().split('T')[0];
        }
      } catch (e) {}
    }
    return trimmed;
  }
  
  // Round numbers to 2 decimal places
  if (typeof val === 'number') {
    return Math.round((val + Number.EPSILON) * 100) / 100;
  }
  
  return val;
};

export default function App() {
  const [fileA, setFileA] = useState<FileData | null>(null);
  const [fileB, setFileB] = useState<FileData | null>(null);
  const [primaryKey, setPrimaryKey] = useState<string>('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [diffResult, setDiffResult] = useState<DiffResult | null>(null);
  const [error, setError] = useState<string | null>(null);

  // --- File Handlers ---
  const handleFileUpload = useCallback(async (e: React.ChangeEvent<HTMLInputElement>, type: 'A' | 'B') => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    setError(null);

    try {
      const reader = new FileReader();
      reader.onload = (event) => {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });
        
        if (rows.length === 0) {
          throw new Error('文件内容为空');
        }

        const headers = Object.keys(rows[0] as object);
        const fileData: FileData = { name: file.name, headers, rows };

        if (type === 'A') setFileA(fileData);
        else setFileB(fileData);
        
        setDiffResult(null); // Reset result when files change
      };
      reader.readAsArrayBuffer(file);
    } catch (err) {
      setError(`解析文件失败: ${err instanceof Error ? err.message : '未知错误'}`);
    } finally {
      setIsProcessing(false);
    }
  }, []);

  // --- Comparison Logic ---
  const runComparison = useCallback(() => {
    if (!fileA || !fileB || !primaryKey) return;

    setIsProcessing(true);
    setDiffResult(null);

    // Use setTimeout to allow UI to show loader
    setTimeout(() => {
      try {
        const mapA = new Map();
        const mapB = new Map();

        fileA.rows.forEach(row => {
          const pkValue = String(row[primaryKey] || '');
          mapA.set(pkValue, row);
        });

        fileB.rows.forEach(row => {
          const pkValue = String(row[primaryKey] || '');
          mapB.set(pkValue, row);
        });

        const keysA = Array.from(mapA.keys());
        const keysB = Array.from(mapB.keys());

        const missing = keysA.filter(k => !mapB.has(k)).map(k => mapA.get(k));
        const added = keysB.filter(k => !mapA.has(k)).map(k => mapB.get(k));
        
        const changed: DiffResult['changed'] = [];
        const commonKeys = keysA.filter(k => mapB.has(k));

        // Compare all headers except PK
        const compareHeaders = fileA.headers;

        commonKeys.forEach(pk => {
          const rowA = mapA.get(pk);
          const rowB = mapB.get(pk);

          compareHeaders.forEach(header => {
            const valA = normalizeValue(rowA[header]);
            const valB = normalizeValue(rowB[header]);

            if (valA !== valB) {
              changed.push({
                pk,
                field: header,
                valueA: valA,
                valueB: valB
              });
            }
          });
        });

        // Unique count of changed rows (one row might have multiple field diffs)
        const uniqueChangedRows = new Set(changed.map(c => c.pk)).size;

        setDiffResult({
          added,
          missing,
          changed,
          summary: {
            totalA: fileA.rows.length,
            totalB: fileB.rows.length,
            addedCount: added.length,
            missingCount: missing.length,
            changedCount: uniqueChangedRows
          }
        });
      } catch (err) {
        setError(`比对失败: ${err instanceof Error ? err.message : '未知错误'}`);
      } finally {
        setIsProcessing(false);
      }
    }, 100);
  }, [fileA, fileB, primaryKey]);

  // --- Export Logic ---
  const downloadDiff = useCallback(() => {
    if (!diffResult || !primaryKey) return;

    const wb = XLSX.utils.book_new();

    // 1. Differences Sheet
    const diffData = diffResult.changed.map(c => ({
      [primaryKey]: c.pk,
      '差异字段': c.field,
      '基准值 (表A)': c.valueA,
      '对比值 (表B)': c.valueB
    }));
    const wsDiff = XLSX.utils.json_to_sheet(diffData);
    XLSX.utils.book_append_sheet(wb, wsDiff, "字段差异明细");

    // 2. Missing in B Sheet
    if (diffResult.missing.length > 0) {
      const wsMissing = XLSX.utils.json_to_sheet(diffResult.missing);
      XLSX.utils.book_append_sheet(wb, wsMissing, "表B缺失记录");
    }

    // 3. Added in B Sheet
    if (diffResult.added.length > 0) {
      const wsAdded = XLSX.utils.json_to_sheet(diffResult.added);
      XLSX.utils.book_append_sheet(wb, wsAdded, "表B新增记录");
    }

    XLSX.writeFile(wb, `数据比对结果_${new Date().getTime()}.xlsx`);
  }, [diffResult, primaryKey]);

  // --- UI Components ---
  const commonHeaders = useMemo(() => {
    if (!fileA || !fileB) return [];
    return fileA.headers.filter(h => fileB.headers.includes(h));
  }, [fileA, fileB]);

  return (
    <div className="min-h-screen bg-[#f5f5f5] text-[#1a1a1a] font-sans p-6 md:p-12">
      <div className="max-w-5xl mx-auto space-y-8">
        
        {/* Header */}
        <header className="space-y-2">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-black rounded-lg">
              <ArrowRightLeft className="w-6 h-6 text-white" />
            </div>
            <h1 className="text-3xl font-bold tracking-tight">智能对数助手 <span className="text-gray-400 font-light">Data Diff Tool</span></h1>
          </div>
          <p className="text-gray-500 max-w-2xl">
            快速比对两个 Excel 或 CSV 文件。自动识别新增、缺失及字段差异，支持主键对齐与结构化导出。
          </p>
        </header>

        {/* Upload Section */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <UploadCard 
            title="基准文件 (表 A)" 
            file={fileA} 
            onUpload={(e) => handleFileUpload(e, 'A')} 
            onClear={() => setFileA(null)}
          />
          <UploadCard 
            title="对比文件 (表 B)" 
            file={fileB} 
            onUpload={(e) => handleFileUpload(e, 'B')} 
            onClear={() => setFileB(null)}
          />
        </div>

        {/* Configuration & Action */}
        <AnimatePresence>
          {fileA && fileB && (
            <motion.div 
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 20 }}
              className="bg-white rounded-2xl p-8 shadow-sm border border-gray-100 space-y-6"
            >
              <div className="flex flex-col md:flex-row md:items-end gap-6">
                <div className="flex-1 space-y-3">
                  <label className="text-xs font-semibold uppercase tracking-wider text-gray-400 flex items-center gap-2">
                    <TableIcon className="w-3 h-3" /> 选择比对主键 (Primary Key)
                  </label>
                  <select 
                    value={primaryKey}
                    onChange={(e) => setPrimaryKey(e.target.value)}
                    className="w-full bg-gray-50 border border-gray-200 rounded-xl px-4 py-3 focus:outline-none focus:ring-2 focus:ring-black/5 transition-all appearance-none cursor-pointer"
                  >
                    <option value="">-- 请选择主键字段 --</option>
                    {commonHeaders.map(h => (
                      <option key={h} value={h}>{h}</option>
                    ))}
                  </select>
                </div>
                
                <button
                  onClick={runComparison}
                  disabled={!primaryKey || isProcessing}
                  className={cn(
                    "px-8 py-3 rounded-xl font-medium transition-all flex items-center justify-center gap-2 min-w-[160px]",
                    primaryKey && !isProcessing 
                      ? "bg-black text-white hover:bg-gray-800 shadow-lg shadow-black/10" 
                      : "bg-gray-100 text-gray-400 cursor-not-allowed"
                  )}
                >
                  {isProcessing ? <Loader2 className="w-4 h-4 animate-spin" /> : "开始比对"}
                </button>
              </div>

              {!primaryKey && (
                <div className="flex items-center gap-2 text-amber-600 text-sm bg-amber-50 p-3 rounded-lg">
                  <Info className="w-4 h-4" />
                  <span>请先选择一个主键字段（如 ID、工号等）以对齐两份数据。</span>
                </div>
              )}
            </motion.div>
          )}
        </AnimatePresence>

        {/* Results Dashboard */}
        <AnimatePresence>
          {diffResult && (
            <motion.div 
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              className="space-y-6"
            >
              <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                <StatCard label="表 A 总行数" value={diffResult.summary.totalA} color="gray" />
                <StatCard label="表 B 新增" value={diffResult.summary.addedCount} color="green" />
                <StatCard label="表 B 缺失" value={diffResult.summary.missingCount} color="red" />
                <StatCard label="字段差异行" value={diffResult.summary.changedCount} color="amber" />
              </div>

              <div className="bg-white rounded-2xl p-8 shadow-sm border border-gray-100 flex flex-col md:flex-row items-center justify-between gap-6">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-green-50 rounded-full">
                    <CheckCircle2 className="w-6 h-6 text-green-600" />
                  </div>
                  <div>
                    <h3 className="font-semibold text-lg">比对完成</h3>
                    <p className="text-sm text-gray-500">共发现 {diffResult.changed.length} 处具体的单元格差异。</p>
                  </div>
                </div>
                <button
                  onClick={downloadDiff}
                  className="w-full md:w-auto px-8 py-3 bg-green-600 text-white rounded-xl font-medium hover:bg-green-700 transition-all flex items-center justify-center gap-2 shadow-lg shadow-green-600/20"
                >
                  <Download className="w-4 h-4" /> 下载差异明细 Excel
                </button>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Error State */}
        <AnimatePresence>
          {error && (
            <motion.div 
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              className="bg-red-50 border border-red-100 text-red-600 p-4 rounded-xl flex items-center gap-3"
            >
              <AlertCircle className="w-5 h-5" />
              <span className="text-sm font-medium">{error}</span>
            </motion.div>
          )}
        </AnimatePresence>

      </div>
    </div>
  );
}

// --- Sub-components ---

function UploadCard({ title, file, onUpload, onClear }: { 
  title: string, 
  file: FileData | null, 
  onUpload: (e: React.ChangeEvent<HTMLInputElement>) => void,
  onClear: () => void
}) {
  return (
    <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-100 flex flex-col h-48 relative overflow-hidden group">
      <div className="flex justify-between items-start mb-4">
        <h2 className="text-sm font-semibold uppercase tracking-wider text-gray-400">{title}</h2>
        {file && (
          <button onClick={onClear} className="p-1.5 hover:bg-red-50 text-gray-400 hover:text-red-500 rounded-lg transition-colors">
            <Trash2 className="w-4 h-4" />
          </button>
        )}
      </div>

      <div className="flex-1 flex flex-col items-center justify-center border-2 border-dashed border-gray-100 rounded-xl group-hover:border-gray-200 transition-colors relative">
        {file ? (
          <div className="text-center space-y-1">
            <FileSpreadsheet className="w-8 h-8 text-black mx-auto" />
            <p className="text-sm font-medium truncate max-w-[200px]">{file.name}</p>
            <p className="text-xs text-gray-400">{file.rows.length} 行数据</p>
          </div>
        ) : (
          <>
            <Upload className="w-8 h-8 text-gray-300 mb-2" />
            <p className="text-xs text-gray-400">点击或拖拽上传</p>
            <input 
              type="file" 
              accept=".csv,.xlsx,.xls" 
              onChange={onUpload}
              className="absolute inset-0 opacity-0 cursor-pointer"
            />
          </>
        )}
      </div>
    </div>
  );
}

function StatCard({ label, value, color }: { label: string, value: number, color: 'gray' | 'green' | 'red' | 'amber' }) {
  const colors = {
    gray: "bg-gray-50 text-gray-900 border-gray-100",
    green: "bg-green-50 text-green-700 border-green-100",
    red: "bg-red-50 text-red-700 border-red-100",
    amber: "bg-amber-50 text-amber-700 border-amber-100"
  };

  return (
    <div className={cn("p-6 rounded-2xl border shadow-sm", colors[color])}>
      <p className="text-xs font-semibold uppercase tracking-wider opacity-60 mb-1">{label}</p>
      <p className="text-3xl font-light tracking-tight">{value.toLocaleString()}</p>
    </div>
  );
}
