import React, { useMemo, useRef, useState, useEffect } from "react";
import { motion } from "framer-motion";
import {
  FolderOpen,
  FileSpreadsheet,
  Save,
  Upload,
  Search,
  Download,
  Trash2,
  ListFilter,
  Sheet as SheetIcon,
  ArrowLeft,
} from "lucide-react";
import * as XLSX from "xlsx";

/**
 * Excel 表單中控台（前端原型，Vite + React）
 * 使用方式：執行 `npm install` 後 `npm run dev`；Vercel 會自動偵測 Vite 並以 `npm run build` 產出 dist。
 */

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function aoaToXlsxBlob(aoa, sheetName = "Sheet1") {
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return new Blob([wbout], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

function aoaToCsvBlob(aoa) {
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const csv = XLSX.utils.sheet_to_csv(ws);
  return new Blob([csv], { type: "text/csv;charset=utf-8;" });
}

function classNames(...arr) {
  return arr.filter(Boolean).join(" ");
}

function Cell({ value, onChange }) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(value ?? "");
  useEffect(() => setDraft(value ?? ""), [value]);
  return (
    <td
      className={classNames(
        "min-w-[120px] px-3 py-2 align-top border border-gray-200",
        editing ? "bg-white" : "bg-gray-50 hover:bg-gray-100"
      )}
      onClick={() => setEditing(true)}
    >
      {editing ? (
        <input
          className="w-full outline-none bg-transparent"
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          onBlur={() => {
            setEditing(false);
            if (draft !== value) onChange(draft);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.currentTarget.blur();
            } else if (e.key === "Escape") {
              setDraft(value ?? "");
              setEditing(false);
            }
          }}
          autoFocus
        />
      ) : (
        <div className="whitespace-pre-wrap text-sm text-gray-800">{value ?? ""}</div>
      )}
    </td>
  );
}

export default function App() {
  const inputRef = useRef(null);
  const [files, setFiles] = useState([]);
  const [query, setQuery] = useState("");
  const [activeId, setActiveId] = useState(null);
  const [unsaved, setUnsaved] = useState({});

  const filteredFiles = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return files;
    return files.filter((f) => f.name.toLowerCase().includes(q));
  }, [files, query]);

  const activeFile = useMemo(() => files.find((f) => f.id === activeId) || null, [files, activeId]);
  const sheetNames = useMemo(() => (activeFile ? Object.keys(activeFile.sheets) : []), [activeFile]);
  const [selectedSheet, setSelectedSheet] = useState("");

  useEffect(() => {
    if (activeFile) {
      const first = sheetNames[0] || "Sheet1";
      setSelectedSheet(activeFile.activeSheet || first);
    } else {
      setSelectedSheet("");
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeFile?.id]);

  const currentAOA = useMemo(() => {
    if (!activeFile || !selectedSheet) return [];
    return activeFile.sheets[selectedSheet] || [];
  }, [activeFile, selectedSheet]);

  const handleImport = async (fileList) => {
    const newItems = [];
    for (const file of Array.from(fileList)) {
      const buf = await file.arrayBuffer();
      let wb;
      try {
        if (file.name.toLowerCase().endsWith(".csv")) {
          const text = new TextDecoder("utf-8").decode(new Uint8Array(buf));
          const ws = XLSX.utils.aoa_to_sheet([]);
          const rows = text.split(/\\r?\\n/).map((line) => line.split(","));
          const wb2 = XLSX.utils.book_new();
          XLSX.utils.sheet_add_aoa(ws, rows);
          XLSX.utils.book_append_sheet(wb2, ws, "Sheet1");
          wb = wb2;
        } else {
          wb = XLSX.read(buf, { type: "array" });
        }
      } catch (e) {
        console.error("解析失敗：", file.name, e);
        continue;
      }
      const sheets = {};
      wb.SheetNames.forEach((sn) => {
        const ws = wb.Sheets[sn];
        const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: true });
        sheets[sn] = aoa;
      });
      newItems.push({
        id: crypto.randomUUID(),
        name: file.name,
        sheets,
        activeSheet: wb.SheetNames[0] || "Sheet1",
      });
    }
    setFiles((prev) => [...prev, ...newItems]);
    if (newItems[0]) setActiveId(newItems[0].id);
  };

  const handleCellChange = (row, col, nextValue) => {
    setFiles((prev) =>
      prev.map((f) => {
        if (f.id !== activeId) return f;
        const cloned = { ...f, sheets: { ...f.sheets } };
        const aoa = f.sheets[selectedSheet] ? f.sheets[selectedSheet].map((r) => [...r]) : [];
        while (aoa.length <= row) aoa.push([]);
        while ((aoa[row] || []).length <= col) aoa[row].push("");
        aoa[row][col] = nextValue;
        cloned.sheets[selectedSheet] = aoa;
        return cloned;
      })
    );
    setUnsaved((u) => ({ ...u, [activeId]: true }));
  };

  const handleExportXlsx = () => {
    if (!activeFile) return;
    const aoa = currentAOA;
    const blob = aoaToXlsxBlob(aoa, selectedSheet || "Sheet1");
    const base = activeFile.name.replace(/\\.(xlsx|xls|csv)$/i, "");
    downloadBlob(blob, `${base}_edited.xlsx`);
    setUnsaved((u) => ({ ...u, [activeId]: false }));
  };

  const handleExportCsv = () => {
    if (!activeFile) return;
    const aoa = currentAOA;
    const blob = aoaToCsvBlob(aoa);
    const base = activeFile.name.replace(/\\.(xlsx|xls|csv)$/i, "");
    downloadBlob(blob, `${base}_${selectedSheet || "Sheet1"}.csv`);
  };

  const removeFile = (id) => {
    setFiles((prev) => prev.filter((f) => f.id !== id));
    if (activeId === id) setActiveId(null);
  };

  const MAX_ROWS = 500;
  const MAX_COLS = 50;
  const displayAOA = useMemo(() => {
    const src = currentAOA || [];
    const rows = src.slice(0, MAX_ROWS).map((r) => (r || []).slice(0, MAX_COLS));
    const maxCols = Math.max(...rows.map((r) => r.length), 0);
    return rows.map((r) => (r.length < maxCols ? [...r, ...Array(maxCols - r.length).fill("")] : r));
  }, [currentAOA]);

  return (
    <div className="h-screen w-full bg-gray-50">
      <div className="flex h-16 items-center justify-between px-4 border-b bg-white">
        <div className="flex items-center gap-3">
          <motion.div initial={{ opacity: 0, y: -6 }} animate={{ opacity: 1, y: 0 }} className="flex items-center gap-2">
            <FileSpreadsheet className="w-6 h-6" />
            <h1 className="text-xl font-semibold">Excel 表單中控台</h1>
          </motion.div>
          <span className="ml-2 text-xs text-gray-500 hidden sm:inline">(原型 / Demo)</span>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-2 rounded-2xl px-3 py-2 shadow-sm bg-gray-900 text-white text-sm hover:opacity-90"
            title="匯入 Excel 或 CSV"
          >
            <Upload className="w-4 h-4" /> 匯入 Excel/CSV
          </button>
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            multiple
            className="hidden"
            onChange={(e) => e.target.files && handleImport(e.target.files)}
          />
        </div>
      </div>

      <div className="grid grid-cols-12 h-[calc(100%-4rem)]">
        <aside className="col-span-4 md:col-span-3 lg:col-span-2 h-full border-r bg-white flex flex-col">
          <div className="p-3">
            <div className="flex items-center gap-2 px-2 py-2 rounded-xl bg-gray-100">
              <Search className="w-4 h-4 text-gray-500" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="搜尋檔名…"
                className="w-full bg-transparent outline-none text-sm"
              />
              <ListFilter className="w-4 h-4 text-gray-400" />
            </div>
          </div>
          <div className="flex-1 overflow-auto">
            {filteredFiles.length === 0 ? (
              <div className="p-4 text-sm text-gray-500 flex flex-col items-center gap-2">
                <FolderOpen className="w-5 h-5" />
                尚未匯入檔案
              </div>
            ) : (
              <ul className="divide-y">
                {filteredFiles.map((f) => (
                  <li
                    key={f.id}
                    className={`px-3 py-2 hover:bg-gray-50 cursor-pointer ${activeId === f.id ? "bg-gray-100" : ""}`}
                    onClick={() => setActiveId(f.id)}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <FileSpreadsheet className="w-4 h-4 shrink-0" />
                        <span className="truncate text-sm">{f.name}</span>
                        {unsaved[f.id] && (
                          <span className="ml-1 text-[10px] text-amber-600 bg-amber-100 rounded px-1">未儲存</span>
                        )}
                      </div>
                      <button
                        title="從清單移除"
                        onClick={(e) => {
                          e.stopPropagation();
                          removeFile(f.id);
                        }}
                        className="p-1 rounded hover:bg-gray-200"
                      >
                        <Trash2 className="w-4 h-4 text-gray-500" />
                      </button>
                    </div>
                  </li>
                ))}
              </ul>
            )}
          </div>
        </aside>

        <main className="col-span-8 md:col-span-9 lg:col-span-10 h-full">
          {!activeFile ? (
            <div className="h-full flex items-center justify-center text-gray-400">
              <div className="flex flex-col items-center gap-3">
                <SheetIcon className="w-10 h-10" />
                <p>選擇左側檔案或匯入新的 Excel/CSV 開始編輯</p>
              </div>
            </div>
          ) : (
            <div className="h-full grid grid-rows-[auto_1fr]">
              <div className="flex items-center justify-between px-4 py-3 border-b bg-white">
                <div className="flex items-center gap-2 min-w-0">
                  <button className="p-2 rounded-xl hover:bg-gray-100" onClick={() => setActiveId(null)} title="返回清單">
                    <ArrowLeft className="w-4 h-4" />
                  </button>
                  <h2 className="text-base font-semibold truncate">{activeFile.name}</h2>
                </div>
                <div className="flex items-center gap-2">
                  <select
                    value={selectedSheet}
                    onChange={(e) => setSelectedSheet(e.target.value)}
                    className="border rounded-xl px-3 py-2 text-sm bg-white"
                  >
                    {sheetNames.map((sn) => (
                      <option key={sn} value={sn}>
                        {sn}
                      </option>
                    ))}
                  </select>
                  <button
                    onClick={handleExportCsv}
                    className="inline-flex items-center gap-2 rounded-xl px-3 py-2 bg-gray-200 hover:bg-gray-300 text-sm"
                  >
                    <Download className="w-4 h-4" /> 匯出 CSV
                  </button>
                  <button
                    onClick={handleExportXlsx}
                    className="inline-flex items-center gap-2 rounded-2xl px-3 py-2 shadow-sm bg-emerald-600 text-white text-sm hover:opacity-90"
                  >
                    <Save className="w-4 h-4" /> 匯出 Excel
                  </button>
                </div>
              </div>

              <div className="overflow-auto p-4 bg-gray-50">
                {displayAOA.length === 0 ? (
                  <div className="text-sm text-gray-500">此工作表目前沒有資料。</div>
                ) : (
                  <table className="border-collapse">
                    <thead>
                      <tr>
                        {displayAOA[0].map((_, ci) => (
                          <th
                            key={ci}
                            className="text-left text-xs font-medium text-gray-600 bg-gray-100 border border-gray-200 px-3 py-2 min-w-[120px]"
                          >
                            {String.fromCharCode(65 + (ci % 26))}
                            {ci >= 26 ? Math.floor(ci / 26) : ""}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {displayAOA.map((row, ri) => (
                        <tr key={ri}>
                          {row.map((val, ci) => (
                            <Cell key={`${ri}-${ci}`} value={val} onChange={(v) => handleCellChange(ri, ci, v)} />
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          )}
        </main>
      </div>
    </div>
  );
}