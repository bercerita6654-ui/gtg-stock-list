import React, { useState, useEffect, useRef } from 'react';
import { 
  Database, 
  FileSpreadsheet, 
  UploadCloud, 
  CheckCircle2, 
  XCircle, 
  Loader2, 
  RefreshCw, 
  Search, 
  Filter, 
  Settings, 
  ChevronLeft, 
  ChevronRight, 
  Download, 
  Info, 
  History, 
  AlertTriangle, 
  Check, 
  ExternalLink, 
  FileText, 
  Layers, 
  HelpCircle,
  TrendingUp,
  Sliders,
  Trash2,
  Undo
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';

// Constant Defaults
const DEFAULT_SHEET_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vRZ3rrdP_F55HFfBMy4huj46G1T_mjoY_LceVAfOBq2PDDDkYe_Dk8XnYBhx0PVkvFHUgTGGvjgOOmn/pub?gid=1878916653&single=true&output=csv";
const DEFAULT_WEB_APP_URL = "https://script.google.com/macros/s/AKfycbxk5Qhh9am-n_mVbeeV9eKYnJFSbIuHDAgYOxDNa6DdTwwt-tCVez41Mf5myLYKhzlZ/exec";

interface SyncHistoryItem {
  id: string;
  timestamp: string;
  fileName: string;
  rowsUpdated: number;
  rowsAdded: number;
  status: 'success' | 'error';
  message: string;
}

export default function App() {
  // Config States
  const [sheetUrl, setSheetUrl] = useState<string>(() => {
    const saved = localStorage.getItem('sync_sheet_url');
    if (!saved || saved === "https://docs.google.com/spreadsheets/d/1mrD9sQK_Sffa1X1fzlCDmaJXs1Yj2q-XTNdi2sRGPos/export?format=csv&gid=1564332470") {
      return DEFAULT_SHEET_URL;
    }
    return saved;
  });
  const [webAppUrl, setWebAppUrl] = useState<string>(() => {
    const saved = localStorage.getItem('sync_web_app_url');
    if (!saved || saved === "https://script.google.com/macros/s/AKfycbzjL3S52A2eg0WeziSfj9j4oB15guwFXfZccFLZ_rzttLeePr8-EiFX2hcP_l_3C22V/exec") {
      return DEFAULT_WEB_APP_URL;
    }
    return saved;
  });
  const [showSettings, setShowSettings] = useState<boolean>(false);

  // Data States
  const [originalData, setOriginalData] = useState<any[]>([]);
  const [originalHeaders, setOriginalHeaders] = useState<string[]>([]);
  const [excelData, setExcelData] = useState<any[]>([]);
  const [excelHeaders, setExcelHeaders] = useState<string[]>([]);
  const [excelFileName, setExcelFileName] = useState<string>('');
  const [excelFileSize, setExcelFileSize] = useState<string>('');
  const [updatedData, setUpdatedData] = useState<any[]>([]);
  
  // Merge Keys & Logic
  const [primaryKey, setPrimaryKey] = useState<string>('code');
  const [detectedKeys, setDetectedKeys] = useState<string[]>([]);
  const [columnsToUpdate, setColumnsToUpdate] = useState<string[]>([]);
  
  // App UI States
  const [loadingSheet, setLoadingSheet] = useState<boolean>(false);
  const [sheetStatus, setSheetStatus] = useState<'idle' | 'loading' | 'success' | 'error'>('idle');
  const [sheetErrorMsg, setSheetErrorMsg] = useState<string>('');
  const [activeTab, setActiveTab] = useState<'original' | 'excel' | 'updated'>('original');
  const [isDragActive, setIsDragActive] = useState<boolean>(false);
  const [showSuccessAlert, setShowSuccessAlert] = useState<boolean>(false);
  
  // Filtering & Pagination
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [filterType, setFilterType] = useState<'all' | 'updated' | 'new' | 'unchanged'>('all');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [rowsPerPage, setRowsPerPage] = useState<number>(50);

  // Sync Progress State
  const [syncStatus, setSyncStatus] = useState<'idle' | 'syncing' | 'success' | 'error'>('idle');
  const [syncProgress, setSyncProgress] = useState<number>(0);
  const [syncStep, setSyncStep] = useState<string>('');
  const [syncErrorMsg, setSyncErrorMsg] = useState<string>('');
  const [syncSummary, setSyncSummary] = useState<{ updated: number, added: number }>({ updated: 0, added: 0 });

  // History Log
  const [historyLog, setHistoryLog] = useState<SyncHistoryItem[]>(() => {
    const saved = localStorage.getItem('sync_history_logs');
    return saved ? JSON.parse(saved) : [];
  });

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Fetch Google Sheets Data on Load/URL Change
  useEffect(() => {
    fetchGoogleSheetsData();
  }, [sheetUrl]);

  // Save history log to localStorage whenever it changes
  useEffect(() => {
    localStorage.setItem('sync_history_logs', JSON.stringify(historyLog));
  }, [historyLog]);

  const fetchGoogleSheetsData = async () => {
    if (!sheetUrl.trim()) return;
    setLoadingSheet(true);
    setSheetStatus('loading');
    setSheetErrorMsg('');

    try {
      // Direct fetch from Google Sheet export URL
      const response = await fetch(sheetUrl);
      if (!response.ok) {
        throw new Error(`Gagal mengunduh Google Sheets (HTTP ${response.status})`);
      }
      const csvText = await response.text();

      Papa.parse(csvText, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => {
          if (results.data && results.data.length > 0) {
            setOriginalData(results.data);
            setOriginalHeaders(results.meta.fields || []);
            setSheetStatus('success');
            
            // Auto detect standard key if present
            const fields = results.meta.fields || [];
            const commonKeys = ['code', 'kode', 'id', 'no', 'nomor', 'sku', 'barcode'];
            const foundKey = fields.find(f => commonKeys.includes(f.toLowerCase().trim()));
            if (foundKey) {
              setPrimaryKey(foundKey);
            } else if (fields.length > 0) {
              setPrimaryKey(fields[0]);
            }
          } else {
            throw new Error("Spreadsheet kosong atau tidak memiliki baris data.");
          }
          setLoadingSheet(false);
        },
        error: (err) => {
          throw new Error(err.message);
        }
      });
    } catch (error: any) {
      console.error(error);
      setSheetStatus('error');
      setSheetErrorMsg(error.message || "Gagal menghubungkan ke Google Sheets. Pastikan spreadsheet diatur publik (Siapa saja yang memiliki link dapat melihat).");
      setLoadingSheet(false);
    }
  };

  const handleSaveSettings = (newSheetUrl: string, newWebAppUrl: string) => {
    const cleanSheet = newSheetUrl.trim();
    const cleanWebApp = newWebAppUrl.trim();
    setSheetUrl(cleanSheet);
    setWebAppUrl(cleanWebApp);
    localStorage.setItem('sync_sheet_url', cleanSheet);
    localStorage.setItem('sync_web_app_url', cleanWebApp);
    setShowSettings(false);
  };

  // Excel Parser Function (Client-side Dual Read)
  const parseExcelFile = (file: File) => {
    setExcelFileName(file.name);
    // Format File Size
    const sizeInMB = file.size / (1024 * 1024);
    setExcelFileSize(sizeInMB < 0.1 ? `${(file.size / 1024).toFixed(1)} KB` : `${sizeInMB.toFixed(2)} MB`);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const arrayBuffer = e.target?.result;
        if (!arrayBuffer) throw new Error("Gagal membaca array buffer file.");

        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // DUAL-READ to keep leading zeros (barcodes) and raw float values (pricing/qty)
        const rawData: any[] = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: true });
        const textData: any[] = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: false });

        if (rawData.length === 0) {
          alert("File Excel kosong.");
          return;
        }

        // Map through raw and text data to build merged clean rows
        const parsedRows = rawData.map((rawRow, i) => {
          const formattedRow: any = {};
          const textRow = textData[i] || {};

          for (const key in rawRow) {
            const valRaw = rawRow[key];
            const valText = textRow[key];

            if (typeof valRaw === 'number') {
              // If text version has leading zero, or matches pattern of barcode, keep text
              if (typeof valText === 'string' && (valText.startsWith('0') || valRaw >= 1000000000)) {
                formattedRow[key] = valText;
              } else {
                formattedRow[key] = valRaw;
              }
            } else {
              formattedRow[key] = valRaw;
            }
          }
          return formattedRow;
        });

        // Column normalization (matches original Google Sheets headers case-insensitively)
        const excelCols = Object.keys(parsedRows[0] || {});
        const normalizedRows = parsedRows.map(row => {
          const cleanRow: any = {};
          for (const key in row) {
            // Find matched header in Google Sheets
            const matchedOriginal = originalHeaders.find(oh => 
              oh.trim().toLowerCase() === key.trim().toLowerCase()
            );
            if (matchedOriginal) {
              cleanRow[matchedOriginal] = row[key];
            } else {
              cleanRow[key] = row[key];
            }
          }
          return cleanRow;
        });

        // Set Headers and Data
        const normalizedHeaders = Object.keys(normalizedRows[0] || {});
        setExcelHeaders(normalizedHeaders);
        setExcelData(normalizedRows);

        // Find common columns
        const commonHeaders = originalHeaders.filter(oh => 
          normalizedHeaders.some(nh => nh.trim().toLowerCase() === oh.trim().toLowerCase())
        );

        setDetectedKeys(commonHeaders);

        // Auto select primary key if found
        const commonKeys = ['code', 'kode', 'id', 'no', 'nomor', 'sku', 'barcode'];
        const matchedPK = commonHeaders.find(h => commonKeys.includes(h.toLowerCase().trim()));
        if (matchedPK) {
          setPrimaryKey(matchedPK);
        } else if (commonHeaders.length > 0) {
          setPrimaryKey(commonHeaders[0]);
        }

        // Default: update all common columns except the primary key itself
        setColumnsToUpdate(commonHeaders.filter(h => h !== (matchedPK || commonHeaders[0])));

        // Merge and trigger tab
        triggerDataMerge(normalizedRows, originalData, matchedPK || commonHeaders[0] || 'code', commonHeaders);
        setActiveTab('updated');
        setCurrentPage(1);

      } catch (err: any) {
        alert(`Gagal memproses file Excel: ${err.message}`);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const triggerDataMerge = (
    srcExcel: any[], 
    srcOriginal: any[], 
    keyColumn: string, 
    colsToMerge: string[]
  ) => {
    if (srcOriginal.length === 0) return;

    // Clone the original sheet data
    const mergedResult = srcOriginal.map(row => ({ ...row, _isUpdated: false, _originalValues: {} }));
    let updatedCount = 0;
    let addedCount = 0;

    // Process each Excel row
    srcExcel.forEach(excelRow => {
      const excelKeyValue = String(excelRow[keyColumn] || '').trim().toLowerCase();
      if (!excelKeyValue) return;

      // Find matching row in Google Sheets
      const matchedIndex = mergedResult.findIndex(row => 
        String(row[keyColumn] || '').trim().toLowerCase() === excelKeyValue
      );

      if (matchedIndex !== -1) {
        let isRowChanged = false;
        const originalVals: any = {};

        // Merge matching columns
        colsToMerge.forEach(col => {
          if (col !== keyColumn && excelRow[col] !== undefined && excelRow[col] !== null) {
            const originalVal = mergedResult[matchedIndex][col];
            const newVal = excelRow[col];

            // Compare as string to avoid type inequalities
            if (String(originalVal).trim() !== String(newVal).trim()) {
              originalVals[col] = originalVal; // Store old value for tooltip comparison
              mergedResult[matchedIndex][col] = newVal;
              isRowChanged = true;
            }
          }
        });

        if (isRowChanged) {
          mergedResult[matchedIndex]._isUpdated = true;
          mergedResult[matchedIndex]._originalValues = originalVals;
          updatedCount++;
        }
      } else {
        // Create new row
        const newRow: any = { _isNew: true };
        originalHeaders.forEach(header => {
          newRow[header] = excelRow[header] !== undefined ? excelRow[header] : "";
        });
        mergedResult.push(newRow);
        addedCount++;
      }
    });

    setUpdatedData(mergedResult);
    setSyncSummary({ updated: updatedCount, added: addedCount });
  };

  // Re-trigger merge when primary key or update columns list changes
  useEffect(() => {
    if (excelData.length > 0 && originalData.length > 0) {
      const common = originalHeaders.filter(oh => 
        excelHeaders.some(nh => nh.trim().toLowerCase() === oh.trim().toLowerCase())
      );
      triggerDataMerge(excelData, originalData, primaryKey, [primaryKey, ...columnsToUpdate]);
    }
  }, [primaryKey, columnsToUpdate, excelData, originalData]);

  // Drag & Drop event handlers
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragActive(true);
  };

  const handleDragLeave = () => {
    setIsDragActive(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      const file = e.dataTransfer.files[0];
      parseExcelFile(file);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      parseExcelFile(e.target.files[0]);
    }
  };

  const handleBoxClick = () => {
    fileInputRef.current?.click();
  };

  // Save changes to Google Sheets via Google Apps Script Web App
  const handleSyncToSheets = async () => {
    if (excelData.length === 0) {
      alert("Silakan unggah dan tinjau file Excel Anda terlebih dahulu.");
      return;
    }

    if (!webAppUrl || webAppUrl === "MASUKKAN_URL_WEB_APP_DISINI") {
      alert("URL Web App Google Apps Script belum dikonfigurasi. Silakan buka Pengaturan.");
      setShowSettings(true);
      return;
    }

    setSyncStatus('syncing');
    setSyncProgress(10);
    setSyncStep("Menghubungkan ke Google Apps Script...");
    setSyncErrorMsg('');

    // Simulated progress transitions
    const progressTimer = setInterval(() => {
      setSyncProgress(prev => {
        if (prev >= 90) return 90;
        return prev + Math.floor(Math.random() * 8) + 2;
      });
    }, 600);

    try {
      setSyncStep("Mempersiapkan muatan data Excel...");
      
      // We only send the raw rows parsed from Excel, as the Google Apps Script Web App
      // is written to process updates natively from the client spreadsheet payload.
      const payload = {
        data: excelData,
        primaryKey: primaryKey,
        columns: [primaryKey, ...columnsToUpdate]
      };

      const response = await fetch(webAppUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        throw new Error(`HTTP Error: ${response.status} ${response.statusText}`);
      }

      const textResponse = await response.text();
      let result;
      try {
        result = JSON.parse(textResponse);
      } catch (e) {
        throw new Error("Respons server bukan JSON valid: " + textResponse.substring(0, 150));
      }

      clearInterval(progressTimer);
      setSyncProgress(100);

      if (result.status === 'success') {
        setSyncStatus('success');
        setSyncStep("Sukses disinkronkan ke Google Sheets!");
        setShowSuccessAlert(true);
        
        // Add item to history log
        const newLog: SyncHistoryItem = {
          id: Math.random().toString(36).substring(2, 9),
          timestamp: new Date().toLocaleString('id-ID'),
          fileName: excelFileName,
          rowsUpdated: syncSummary.updated,
          rowsAdded: syncSummary.added,
          status: 'success',
          message: result.message || "Sinkronisasi berhasil diselesaikan."
        };
        setHistoryLog(prev => [newLog, ...prev]);

        // Refresh original sheets data after success
        fetchGoogleSheetsData();
      } else {
        throw new Error(result.message || "Apps Script mengembalikan status gagal.");
      }

    } catch (err: any) {
      clearInterval(progressTimer);
      setSyncStatus('error');
      setSyncErrorMsg(err.message || "Koneksi ke Web App terputus.");
      setSyncStep("Gagal menyinkronkan data.");

      // Add failure log
      const newLog: SyncHistoryItem = {
        id: Math.random().toString(36).substring(2, 9),
        timestamp: new Date().toLocaleString('id-ID'),
        fileName: excelFileName,
        rowsUpdated: 0,
        rowsAdded: 0,
        status: 'error',
        message: err.message || "Gagal menyinkronkan data."
      };
      setHistoryLog(prev => [newLog, ...prev]);
    }
  };

  // Filtering & Pagination Logic
  const getActiveDataset = () => {
    switch (activeTab) {
      case 'original':
        return { data: originalData, headers: originalHeaders };
      case 'excel':
        return { data: excelData, headers: excelHeaders };
      case 'updated':
        return { data: updatedData, headers: originalHeaders };
    }
  };

  const { data: rawDataset, headers: activeHeaders } = getActiveDataset();

  // Search filter
  const filteredData = rawDataset.filter(row => {
    // Column status filters for Tab 3 (Updated)
    if (activeTab === 'updated') {
      if (filterType === 'updated' && !row._isUpdated) return false;
      if (filterType === 'new' && !row._isNew) return false;
      if (filterType === 'unchanged' && (row._isUpdated || row._isNew)) return false;
    }

    if (!searchQuery.trim()) return true;
    const query = searchQuery.toLowerCase().trim();
    return Object.values(row).some(val => 
      String(val || '').toLowerCase().includes(query)
    );
  });

  // Pagination calculation
  const totalItems = filteredData.length;
  const totalPages = Math.ceil(totalItems / rowsPerPage);
  const startIndex = (currentPage - 1) * rowsPerPage;
  const endIndex = Math.min(startIndex + rowsPerPage, totalItems);
  const paginatedData = filteredData.slice(startIndex, endIndex);

  const handlePrevPage = () => {
    if (currentPage > 1) setCurrentPage(prev => prev - 1);
  };

  const handleNextPage = () => {
    if (currentPage < totalPages) setCurrentPage(prev => prev + 1);
  };

  // Reset Excel upload
  const handleResetExcel = () => {
    setExcelData([]);
    setExcelHeaders([]);
    setExcelFileName('');
    setExcelFileSize('');
    setUpdatedData([]);
    setActiveTab('original');
    setSyncStatus('idle');
    setShowSuccessAlert(false);
  };

  // Local helper to export merged dataset as CSV
  const handleDownloadBackup = () => {
    if (updatedData.length === 0) return;
    
    // Remove temporary visual keys starting with underscore
    const cleanRowsForExport = updatedData.map(row => {
      const cleanRow: any = {};
      originalHeaders.forEach(h => {
        cleanRow[h] = row[h];
      });
      return cleanRow;
    });

    const csvContent = Papa.unparse(cleanRowsForExport);
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', `SINKRONISASI_STOCK_${new Date().toISOString().slice(0,10)}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Clear single log item
  const handleClearLog = (id: string) => {
    setHistoryLog(prev => prev.filter(log => log.id !== id));
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans antialiased pb-12 selection:bg-blue-600 selection:text-white">
      {/* Dynamic Background Pattern */}
      <div className="absolute inset-0 bg-[radial-gradient(circle_at_top_right,rgba(59,130,246,0.03),transparent_45%)] pointer-events-none" />

      {/* Premium Header */}
      <header className="sticky top-0 z-40 backdrop-blur-md bg-white/80 border-b border-slate-200 px-4 lg:px-8 py-4 transition-all shadow-xs">
        <div className="max-w-7xl mx-auto flex flex-col sm:flex-row items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="p-2.5 bg-gradient-to-tr from-blue-600 to-indigo-500 rounded-xl shadow-md shadow-blue-500/10">
              <Database className="w-6 h-6 text-white animate-pulse" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-xl font-bold text-slate-950">
                  Sinkronisasi Data Excel
                </h1>
                <span className="text-[10px] bg-blue-50 text-blue-600 border border-blue-100 px-1.5 py-0.5 rounded-full font-semibold">
                  v2.0
                </span>
              </div>
              <p className="text-xs text-slate-500 flex items-center gap-1.5 mt-0.5">
                <span>Google Sheets & Excel Synced</span>
                <span className="w-1 h-1 rounded-full bg-slate-300" />
                <span className="text-slate-600 truncate max-w-[200px] sm:max-w-[320px]">
                  {sheetUrl === DEFAULT_SHEET_URL ? "Default Stock List Sheet" : "Custom Spreadsheet Connected"}
                </span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2.5 w-full sm:w-auto justify-end">
            <button
              onClick={() => setShowSettings(!showSettings)}
              className="flex items-center gap-2 px-3.5 py-2 text-sm bg-white hover:bg-slate-50 active:bg-slate-100 border border-slate-200 rounded-xl font-medium text-slate-700 transition-all duration-200 shadow-xs"
            >
              <Settings className={`w-4 h-4 text-slate-500 ${showSettings ? "rotate-90 text-blue-500" : ""}`} />
              <span>Pengaturan</span>
            </button>

            <button
              onClick={fetchGoogleSheetsData}
              disabled={loadingSheet}
              className="p-2 bg-white hover:bg-slate-50 border border-slate-200 rounded-xl text-slate-600 disabled:opacity-40 transition-all duration-200 shadow-xs"
              title="Refresh Data Google Sheets"
            >
              <RefreshCw className={`w-4 h-4 ${loadingSheet ? "animate-spin text-blue-500" : ""}`} />
            </button>
          </div>
        </div>
      </header>

      {/* Main Container */}
      <main className="max-w-7xl mx-auto px-4 lg:px-8 pt-8">
        <AnimatePresence>
          {showSettings && (
            <motion.div
              initial={{ opacity: 0, y: -15 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -15 }}
              className="mb-8 bg-white border border-slate-200 p-6 rounded-2xl shadow-xl relative overflow-hidden"
            >
              <div className="absolute top-0 left-0 w-full h-1.5 bg-gradient-to-r from-blue-500 to-indigo-600" />
              <div className="flex items-center gap-2 mb-4">
                <Sliders className="w-5 h-5 text-blue-500" />
                <h2 className="text-base font-semibold text-slate-950">Konfigurasi Endpoint & Konektivitas</h2>
              </div>
              
              <div className="grid grid-cols-1 md:grid-cols-2 gap-5 mb-5">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 uppercase tracking-wider mb-2">
                    URL Ekspor CSV Google Sheets (Gid Aktif)
                  </label>
                  <input
                    type="text"
                    defaultValue={sheetUrl}
                    id="setting-sheet-url"
                    placeholder="https://docs.google.com/spreadsheets/d/.../export?format=csv&gid=..."
                    className="w-full bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-2.5 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all"
                  />
                  <p className="text-[11px] text-slate-500 mt-1.5 leading-relaxed">
                    Pastikan spreadsheet Anda diatur ke "Siapa saja yang memiliki link dapat melihat". URL harus berformat ekspor CSV (memiliki <code>export?format=csv</code>).
                  </p>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-600 uppercase tracking-wider mb-2">
                    URL Google Apps Script Web App
                  </label>
                  <input
                    type="text"
                    defaultValue={webAppUrl}
                    id="setting-web-app-url"
                    placeholder="https://script.google.com/macros/s/.../exec"
                    className="w-full bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-2.5 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all"
                  />
                  <p className="text-[11px] text-slate-500 mt-1.5 leading-relaxed">
                    URL Endpoint deployment makro Google Apps Script untuk menyimpan data hasil unggah kembali ke spreadsheet asal.
                  </p>
                </div>
              </div>

              <div className="flex items-center justify-between pt-3 border-t border-slate-100">
                <button
                  onClick={() => {
                    setSheetUrl(DEFAULT_SHEET_URL);
                    setWebAppUrl(DEFAULT_WEB_APP_URL);
                    localStorage.setItem('sync_sheet_url', DEFAULT_SHEET_URL);
                    localStorage.setItem('sync_web_app_url', DEFAULT_WEB_APP_URL);
                    setShowSettings(false);
                  }}
                  className="text-xs text-slate-500 hover:text-slate-800 transition-colors underline decoration-slate-300 hover:decoration-slate-700"
                >
                  Kembalikan ke Default Pabrik
                </button>

                <div className="flex gap-2">
                  <button
                    onClick={() => setShowSettings(false)}
                    className="px-4 py-2 text-xs bg-slate-100 hover:bg-slate-200 rounded-lg text-slate-700 transition-colors"
                  >
                    Batal
                  </button>
                  <button
                    onClick={() => {
                      const newSheet = (document.getElementById('setting-sheet-url') as HTMLInputElement)?.value || '';
                      const newWebApp = (document.getElementById('setting-web-app-url') as HTMLInputElement)?.value || '';
                      handleSaveSettings(newSheet, newWebApp);
                    }}
                    className="px-4 py-2 text-xs bg-blue-600 hover:bg-blue-700 rounded-lg text-white font-medium shadow-md shadow-blue-500/10 transition-all"
                  >
                    Simpan Perubahan
                  </button>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Dashboard Grid */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* LEFT SIDEBAR: Controls & Stats */}
          <div className="lg:col-span-4 space-y-6">
            
            {/* Status Google Sheets Widget */}
            <div className="bg-white border border-slate-200 p-5 rounded-2xl relative overflow-hidden shadow-sm">
              <div className="flex items-center justify-between mb-4">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Status Google Sheets</span>
                {sheetStatus === 'loading' && (
                  <span className="px-2.5 py-1 bg-yellow-500/10 text-yellow-600 border border-yellow-500/20 text-xs font-semibold rounded-full flex items-center gap-1.5">
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    <span>Memuat</span>
                  </span>
                )}
                {sheetStatus === 'success' && (
                  <span className="px-2.5 py-1 bg-emerald-500/10 text-emerald-600 border border-emerald-500/20 text-xs font-semibold rounded-full flex items-center gap-1.5">
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>Terhubung</span>
                  </span>
                )}
                {sheetStatus === 'error' && (
                  <span className="px-2.5 py-1 bg-rose-500/10 text-rose-600 border border-rose-500/20 text-xs font-semibold rounded-full flex items-center gap-1.5">
                    <XCircle className="w-3.5 h-3.5" />
                    <span>Terputus</span>
                  </span>
                )}
                {sheetStatus === 'idle' && (
                  <span className="px-2.5 py-1 bg-slate-100 text-slate-600 text-xs font-semibold rounded-full">
                    Selesai
                  </span>
                )}
              </div>

              {sheetStatus === 'success' ? (
                <div className="space-y-3">
                  <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-xl">
                    <div className="flex items-center justify-between text-xs text-slate-500 mb-1">
                      <span>Total Baris (Barang)</span>
                      <span>Struktur Kolom</span>
                    </div>
                    <div className="flex items-center justify-between font-mono">
                      <span className="text-xl font-bold text-slate-900">{originalData.length}</span>
                      <span className="text-sm font-semibold text-blue-600">{originalHeaders.length} Kolom</span>
                    </div>
                  </div>
                  <p className="text-[11px] text-slate-600 flex items-center gap-1 leading-snug">
                    <Info className="w-3.5 h-3.5 text-blue-500 flex-shrink-0" />
                    <span>Tabel siap disinkronisasikan secara dinamis.</span>
                  </p>
                </div>
              ) : sheetStatus === 'error' ? (
                <div className="p-4 bg-rose-500/5 border border-rose-500/20 rounded-xl space-y-2">
                  <div className="flex gap-2 text-rose-600">
                    <AlertTriangle className="w-4 h-4 flex-shrink-0 mt-0.5" />
                    <span className="text-xs font-semibold">Kesalahan Sinkronisasi</span>
                  </div>
                  <p className="text-xs text-rose-700 leading-relaxed">{sheetErrorMsg}</p>
                  <button 
                    onClick={fetchGoogleSheetsData}
                    className="mt-1 w-full py-1.5 px-3 text-xs bg-rose-600 hover:bg-rose-500 active:bg-rose-600 text-white rounded-lg transition-colors font-medium flex items-center justify-center gap-1"
                  >
                    <RefreshCw className="w-3.5 h-3.5" /> Coba Lagi
                  </button>
                </div>
              ) : (
                <div className="flex items-center justify-center py-6 text-slate-400 text-xs">
                  <Loader2 className="w-4 h-4 animate-spin mr-2 text-slate-500" />
                  <span>Menginisialisasi status server...</span>
                </div>
              )}
            </div>

            {/* Excel Drag & Drop Dropper */}
            <div className="bg-white border border-slate-200 p-5 rounded-2xl shadow-sm space-y-4">
              <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Unggah File Stock</span>
              
              {excelData.length === 0 ? (
                <div
                  onDragOver={handleDragOver}
                  onDragLeave={handleDragLeave}
                  onDrop={handleDrop}
                  onClick={handleBoxClick}
                  className={`border-2 border-dashed rounded-2xl p-6 text-center cursor-pointer transition-all duration-300 ${
                    isDragActive 
                      ? "border-blue-500 bg-blue-50 scale-[0.98] shadow-inner" 
                      : "border-slate-300 hover:border-slate-400 bg-slate-50/50 hover:bg-slate-50"
                  }`}
                >
                  <input
                    type="file"
                    ref={fileInputRef}
                    onChange={handleFileChange}
                    accept=".xlsx, .xls"
                    className="hidden"
                  />
                  <div className="flex justify-center mb-4">
                    <div className="p-3 bg-blue-50 text-blue-500 rounded-2xl border border-blue-100 animate-pulse">
                      <UploadCloud className="w-8 h-8" />
                    </div>
                  </div>
                  <h4 className="text-sm font-semibold text-slate-800 mb-1">
                    Upload file "STOCK LIST.xlsx"
                  </h4>
                  <p className="text-xs text-slate-500 leading-relaxed max-w-[240px] mx-auto">
                    Seret & letakkan berkas Excel Anda ke sini, atau <span className="text-blue-600 font-medium">klik untuk menelusuri</span>
                  </p>
                  <div className="mt-4 flex justify-center gap-1.5">
                    <span className="text-[10px] bg-slate-100 px-2 py-0.5 rounded border border-slate-200 text-slate-500 font-mono">.xlsx</span>
                    <span className="text-[10px] bg-slate-100 px-2 py-0.5 rounded border border-slate-200 text-slate-500 font-mono">.xls</span>
                  </div>
                </div>
              ) : (
                <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-3">
                  <div className="flex items-start justify-between gap-3">
                    <div className="flex items-center gap-2.5 min-w-0">
                      <div className="p-2 bg-emerald-50 text-emerald-600 border border-emerald-100 rounded-lg">
                        <FileSpreadsheet className="w-5 h-5" />
                      </div>
                      <div className="min-w-0">
                        <h4 className="text-xs font-semibold text-slate-800 truncate" title={excelFileName}>
                          {excelFileName}
                        </h4>
                        <p className="text-[10px] text-slate-500 font-mono mt-0.5">
                          {excelFileSize} • {excelData.length} baris
                        </p>
                      </div>
                    </div>
                    <button
                      onClick={handleResetExcel}
                      className="text-slate-400 hover:text-rose-600 p-1 rounded-lg hover:bg-slate-200/50 transition-colors"
                      title="Batalkan File"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>

                  <div className="pt-2.5 border-t border-slate-200 flex items-center justify-between text-xs">
                    <span className="text-slate-500">Tab Aktif</span>
                    <span className="px-2 py-0.5 bg-blue-50 text-blue-600 border border-blue-100 rounded font-medium">
                      Excel Source Loaded
                    </span>
                  </div>
                </div>
              )}
            </div>            {/* Smart Matching and Merge Options */}
            {excelData.length > 0 && (
              <div className="bg-white border border-slate-200 p-5 rounded-2xl shadow-sm space-y-4">
                <div className="flex items-center gap-2">
                  <Sliders className="w-4 h-4 text-blue-500" />
                  <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Aturan Pencocokan Data</span>
                </div>

                <div className="space-y-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1.5">
                      Kolom Kunci Utama (Primary Key):
                    </label>
                    <select
                      value={primaryKey}
                      onChange={(e) => setPrimaryKey(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
                    >
                      {detectedKeys.map((k) => (
                        <option key={k} value={k}>
                          {k} (Sama di Excel & Sheet)
                        </option>
                      ))}
                      {/* Fallback to show all headers if no common found */}
                      {detectedKeys.length === 0 && originalHeaders.map((h) => (
                        <option key={h} value={h}>{h}</option>
                      ))}
                    </select>
                    <p className="text-[10px] text-slate-500 mt-1 leading-relaxed">
                      Sistem menggunakan kolom ini untuk mengidentifikasi apakah barang sudah ada di spreadsheet atau harus ditambahkan sebagai data baru.
                    </p>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-600 mb-1.5">
                      Pilih Kolom Yang Akan Diupdate:
                    </label>
                    <div className="bg-slate-50 border border-slate-200 rounded-xl p-3 max-h-[160px] overflow-y-auto space-y-1.5 table-scroll">
                      {originalHeaders.filter(h => h !== primaryKey).map((header) => {
                        const inExcel = excelHeaders.some(eh => eh.trim().toLowerCase() === header.trim().toLowerCase());
                        return (
                          <label key={header} className={`flex items-center gap-2 text-xs cursor-pointer ${inExcel ? "text-slate-800" : "text-slate-400"}`}>
                            <input
                              type="checkbox"
                              checked={columnsToUpdate.includes(header)}
                              disabled={!inExcel}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setColumnsToUpdate(prev => [...prev, header]);
                               } else {
                                  setColumnsToUpdate(prev => prev.filter(col => col !== header));
                                }
                              }}
                              className="rounded border-slate-300 text-blue-600 focus:ring-blue-500/20 bg-white"
                            />
                            <span className="truncate">{header}</span>
                            {!inExcel && (
                              <span className="text-[9px] bg-slate-200 text-slate-500 px-1 py-0.2 rounded">tidak di excel</span>
                            )}
                          </label>
                        );
                      })}
                    </div>
                  </div>
                </div>
              </div>
            )}

            {/* Sync Progress Bar & Active State */}
            {syncStatus !== 'idle' && (
              <div className="bg-white border border-slate-200 p-5 rounded-2xl shadow-sm space-y-3">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Aktivitas Sinkronisasi</span>
                
                <div className="space-y-2">
                  <div className="flex items-center justify-between text-xs">
                    <span className="text-slate-700 font-medium truncate max-w-[200px]" title={syncStep}>
                      {syncStep}
                    </span>
                    <span className={`font-mono font-bold ${syncStatus === 'success' ? "text-emerald-600" : syncStatus === 'error' ? "text-rose-600" : "text-blue-600"}`}>
                      {syncProgress}%
                    </span>
                  </div>

                  <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden border border-slate-200/60">
                    <motion.div 
                      className={`h-full rounded-full ${
                        syncStatus === 'success' 
                          ? "bg-emerald-500" 
                          : syncStatus === 'error' 
                            ? "bg-rose-500" 
                            : "bg-blue-600"
                      }`}
                      initial={{ width: 0 }}
                      animate={{ width: `${syncProgress}%` }}
                      transition={{ duration: 0.3 }}
                    />
                  </div>

                  {syncStatus === 'success' && (
                    <div className="p-3 bg-emerald-50 border border-emerald-100 rounded-xl space-y-1">
                      <span className="text-xs font-bold text-emerald-600 block">Sinkronisasi Berhasil!</span>
                      <p className="text-[11px] text-emerald-700 leading-relaxed">
                        Data berhasil disimpan kembali ke Google Sheets. Anda dapat memverifikasi lembar asli secara langsung.
                      </p>
                    </div>
                  )}

                  {syncStatus === 'error' && (
                    <div className="p-3 bg-rose-50 border border-rose-100 rounded-xl space-y-1">
                      <span className="text-xs font-bold text-rose-600 block">Gagal Sinkronisasi</span>
                      <p className="text-[11px] text-rose-700 leading-relaxed">
                        {syncErrorMsg}
                      </p>
                      <button
                        onClick={handleSyncToSheets}
                        className="mt-1.5 w-full bg-rose-600 hover:bg-rose-700 text-white text-xs py-1 px-2 rounded-lg font-medium transition-all"
                      >
                        Coba Sinkronisasi Lagi
                      </button>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* Sync History Logs */}
            <div className="bg-white border border-slate-200 p-5 rounded-2xl shadow-sm space-y-4">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <History className="w-4 h-4 text-slate-500" />
                  <span className="text-xs font-bold uppercase tracking-wider text-slate-500">Riwayat Terakhir</span>
                </div>
                {historyLog.length > 0 && (
                  <button 
                    onClick={() => {
                      if (confirm("Apakah Anda yakin ingin menghapus semua log riwayat?")) {
                        setHistoryLog([]);
                      }
                    }}
                    className="text-[10px] text-slate-400 hover:text-slate-600 transition-colors font-medium"
                  >
                    Hapus Semua
                  </button>
                )}
              </div>

              <div className="space-y-3 max-h-[220px] overflow-y-auto table-scroll pr-1">
                {historyLog.length === 0 ? (
                  <p className="text-xs text-slate-400 text-center py-4">Belum ada riwayat aktivitas sinkronisasi.</p>
                ) : (
                  historyLog.map((log) => (
                    <div 
                      key={log.id} 
                      className="p-3 bg-slate-50 border border-slate-200 rounded-xl relative hover:border-slate-300 transition-all group"
                    >
                      <button
                        onClick={() => handleClearLog(log.id)}
                        className="absolute top-2.5 right-2.5 text-slate-400 hover:text-rose-600 opacity-0 group-hover:opacity-100 transition-opacity"
                        title="Hapus Log"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>

                      <div className="flex items-start gap-2.5">
                        {log.status === 'success' ? (
                          <div className="p-1 bg-emerald-50 text-emerald-600 border border-emerald-100 rounded mt-0.5">
                            <Check className="w-3.5 h-3.5" />
                          </div>
                        ) : (
                          <div className="p-1 bg-rose-50 text-rose-600 border border-rose-100 rounded mt-0.5">
                            <XCircle className="w-3.5 h-3.5" />
                          </div>
                        )}
                        <div className="space-y-1 pr-4 min-w-0">
                          <span className="block text-xs font-bold text-slate-800 truncate" title={log.fileName}>
                            {log.fileName}
                          </span>
                          <span className="block text-[10px] text-slate-500 font-mono">
                            {log.timestamp}
                          </span>
                          {log.status === 'success' ? (
                            <span className="block text-[10px] font-semibold text-emerald-600">
                              Diupdate: {log.rowsUpdated} • Baru: {log.rowsAdded}
                            </span>
                          ) : (
                            <p className="text-[10px] text-rose-750 truncate font-mono leading-relaxed" title={log.message}>
                              {log.message}
                            </p>
                          )}
                        </div>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </div>

          </div>

          {/* RIGHT SIDE: TABLE PREVIEW AND SEARCH */}
          <div className="lg:col-span-8 flex flex-col min-w-0">
            
            {/* Control Bar */}
            <div className="bg-white border border-slate-200 p-4 rounded-t-2xl flex flex-col md:flex-row items-center justify-between gap-4 shadow-xs border-b-0">
              <div className="flex items-center gap-2 w-full md:w-auto">
                <h3 className="font-bold text-slate-800 text-sm flex items-center gap-1.5">
                  <FileSpreadsheet className="w-4 h-4 text-blue-500" />
                  Pratinjau Sinkronisasi
                </h3>
              </div>

              {/* Action Buttons */}
              <div className="flex items-center gap-2.5 w-full md:w-auto justify-end">
                {excelData.length > 0 && (
                  <>
                    <button
                      onClick={handleSyncToSheets}
                      disabled={syncStatus === 'syncing'}
                      className="px-4 py-2 text-xs bg-gradient-to-tr from-blue-600 to-indigo-500 hover:from-blue-500 hover:to-indigo-400 text-white rounded-xl font-semibold transition-all flex items-center gap-1.5 shadow-md shadow-blue-500/10 disabled:opacity-50"
                    >
                      {syncStatus === 'syncing' ? (
                        <>
                          <Loader2 className="w-3.5 h-3.5 animate-spin" />
                          <span>Menyimpan...</span>
                        </>
                      ) : (
                        <>
                          <Check className="w-3.5 h-3.5" />
                          <span>Simpan ke Google Sheets</span>
                        </>
                      )}
                    </button>
                  </>
                )}
              </div>
            </div>

            {/* Dynamic Success Alert Banner */}
            <AnimatePresence>
              {showSuccessAlert && (
                <motion.div
                  initial={{ opacity: 0, y: -10, height: 0 }}
                  animate={{ opacity: 1, y: 0, height: 'auto' }}
                  exit={{ opacity: 0, y: -10, height: 0 }}
                  className="bg-emerald-50 border-x border-b border-emerald-100 p-4 flex items-start justify-between gap-4 overflow-hidden"
                >
                  <div className="flex gap-3">
                    <div className="p-2 bg-emerald-100 text-emerald-600 border border-emerald-200 rounded-xl flex-shrink-0 mt-0.5">
                      <CheckCircle2 className="w-5 h-5 animate-pulse" />
                    </div>
                    <div>
                      <h4 className="text-sm font-bold text-emerald-700">Update Google Sheets Berhasil!</h4>
                      <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                        Sinkronisasi data ke Google Sheets telah berhasil dilakukan. 
                        Sebanyak <strong className="text-emerald-700">{syncSummary.updated}</strong> baris data diperbarui, 
                        dan <strong className="text-emerald-700">{syncSummary.added}</strong> baris data baru ditambahkan.
                      </p>
                    </div>
                  </div>
                  <button
                    onClick={() => setShowSuccessAlert(false)}
                    className="text-xs text-slate-600 hover:text-slate-800 bg-slate-100 hover:bg-slate-200 px-2.5 py-1.5 rounded-lg border border-slate-200 transition-colors flex-shrink-0 font-medium"
                  >
                    Tutup
                  </button>
                </motion.div>
              )}
            </AnimatePresence>

            {/* Custom Interactive Tabs */}
            <div className="bg-slate-50 border-x border-slate-200 px-4 pt-3 flex flex-wrap gap-2 text-xs">
              <button
                onClick={() => { setActiveTab('original'); setCurrentPage(1); }}
                className={`px-4 py-2 rounded-t-lg font-semibold transition-all flex items-center gap-1.5 ${
                  activeTab === 'original'
                    ? "bg-white text-blue-600 border-t-2 border-blue-600 shadow-xs"
                    : "text-slate-500 hover:text-slate-800"
                }`}
              >
                <Database className="w-3.5 h-3.5" />
                <span>Google Sheets ({originalData.length})</span>
              </button>

              {excelData.length > 0 && (
                <>
                  <button
                    onClick={() => { setActiveTab('excel'); setCurrentPage(1); }}
                    className={`px-4 py-2 rounded-t-lg font-semibold transition-all flex items-center gap-1.5 ${
                      activeTab === 'excel'
                        ? "bg-white text-blue-600 border-t-2 border-blue-600 shadow-xs"
                        : "text-slate-500 hover:text-slate-800"
                    }`}
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    <span>Data Excel ({excelData.length})</span>
                  </button>

                  <button
                    onClick={() => { setActiveTab('updated'); setCurrentPage(1); }}
                    className={`px-4 py-2 rounded-t-lg font-semibold transition-all flex items-center gap-1.5 ${
                      activeTab === 'updated'
                        ? "bg-white text-blue-600 border-t-2 border-blue-600 shadow-xs"
                        : "text-slate-500 hover:text-slate-800"
                    }`}
                  >
                    <Layers className="w-3.5 h-3.5" />
                    <span>Data Hasil Merge ({updatedData.length})</span>
                    <span className="bg-emerald-50 text-emerald-600 text-[10px] px-1.5 py-0.2 rounded-full font-mono border border-emerald-100">
                      +{syncSummary.added} | ~{syncSummary.updated}
                    </span>
                  </button>
                </>
              )}
            </div>

            {/* Sub-Filters Panel (Search / Highlight Filter) */}
            <div className="bg-slate-50/50 border-x border-slate-200 p-3.5 flex flex-col sm:flex-row gap-3.5 items-center justify-between">
              
              {/* Search Bar */}
              <div className="relative w-full sm:max-w-xs">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                <input
                  type="text"
                  placeholder="Cari data barang..."
                  value={searchQuery}
                  onChange={(e) => { setSearchQuery(e.target.value); setCurrentPage(1); }}
                  className="w-full bg-white border border-slate-200 rounded-xl pl-9 pr-4 py-1.5 text-xs text-slate-800 focus:outline-none focus:ring-1 focus:ring-blue-500/20 focus:border-blue-500 transition-all placeholder:text-slate-400 shadow-xs"
                />
              </div>

              {/* Advanced Filter Type (Updated Tab Only) */}
              {activeTab === 'updated' && (
                <div className="flex items-center gap-2 self-end sm:self-auto">
                  <Filter className="w-3.5 h-3.5 text-slate-400" />
                  <span className="text-xs text-slate-500">Filter Baris:</span>
                  <div className="flex bg-white border border-slate-200 p-1 rounded-lg shadow-xs">
                    <button
                      onClick={() => { setFilterType('all'); setCurrentPage(1); }}
                      className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-all ${
                        filterType === 'all' ? "bg-slate-100 text-blue-600 font-bold" : "text-slate-500 hover:text-slate-850"
                      }`}
                    >
                      Semua
                    </button>
                    <button
                      onClick={() => { setFilterType('updated'); setCurrentPage(1); }}
                      className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-all flex items-center gap-1 ${
                        filterType === 'updated' ? "bg-emerald-50 text-emerald-600 font-bold" : "text-slate-500 hover:text-slate-850"
                      }`}
                    >
                      Diupdate
                    </button>
                    <button
                      onClick={() => { setFilterType('new'); setCurrentPage(1); }}
                      className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-all flex items-center gap-1 ${
                        filterType === 'new' ? "bg-blue-50 text-blue-600 font-bold" : "text-slate-500 hover:text-slate-850"
                      }`}
                    >
                      Baru
                    </button>
                    <button
                      onClick={() => { setFilterType('unchanged'); setCurrentPage(1); }}
                      className={`px-2.5 py-1 text-[11px] font-semibold rounded-md transition-all flex items-center gap-1 ${
                        filterType === 'unchanged' ? "bg-slate-100 text-slate-600 font-bold" : "text-slate-500 hover:text-slate-850"
                      }`}
                    >
                      Tetap
                    </button>
                  </div>
                </div>
              )}

              {/* Rows Per Page */}
              <div className="flex items-center gap-2 self-end sm:self-auto text-xs text-slate-500">
                <span>Baris per halaman:</span>
                <select
                  value={rowsPerPage}
                  onChange={(e) => { setRowsPerPage(Number(e.target.value)); setCurrentPage(1); }}
                  className="bg-white border border-slate-200 text-slate-700 py-1 px-2 rounded-lg text-xs font-semibold focus:outline-none shadow-xs"
                >
                  <option value={25}>25</option>
                  <option value={50}>50</option>
                  <option value={100}>100</option>
                  <option value={200}>200</option>
                </select>
              </div>
            </div>

            {/* Table Area */}
            <div className="bg-white border-x border-slate-200 overflow-x-auto table-scroll flex-1 relative h-[50vh] min-h-[400px]">
              {loadingSheet ? (
                <div className="absolute inset-0 flex items-center justify-center bg-white/95 z-20">
                  <div className="text-center">
                    <Loader2 className="w-8 h-8 animate-spin text-blue-500 mx-auto mb-2" />
                    <p className="text-xs text-slate-500">Mengunduh data Google Sheets...</p>
                  </div>
                </div>
              ) : paginatedData.length === 0 ? (
                <div className="absolute inset-0 flex flex-col items-center justify-center text-slate-400 p-6">
                  <AlertTriangle className="w-8 h-8 text-slate-500 mb-2" />
                  <p className="text-xs font-medium">Tidak ada data untuk ditampilkan.</p>
                  <p className="text-[10px] text-slate-500 mt-1">Coba sesuaikan kata kunci pencarian atau tipe filter Anda.</p>
                </div>
              ) : null}

              <table className="w-full text-left border-collapse text-xs whitespace-nowrap">
                <thead className="bg-slate-50 border-b border-slate-200 sticky top-0 z-10">
                  <tr>
                    {/* Index column */}
                    <th className="px-4 py-3 text-slate-500 font-bold bg-slate-50 border-r border-slate-200 w-12 text-center sticky left-0 z-20">
                      #
                    </th>
                    {/* Headers */}
                    {activeHeaders.map((header) => (
                      <th 
                        key={header} 
                        className={`px-4 py-3 text-slate-600 font-semibold border-b border-r border-slate-200 last:border-r-0 ${
                          header === primaryKey ? "text-blue-600 font-bold" : ""
                        }`}
                      >
                        <div className="flex items-center gap-1.5">
                          <span>{header}</span>
                          {header === primaryKey && (
                            <span className="text-[9px] bg-blue-50 text-blue-600 border border-blue-100 px-1 rounded">Key</span>
                          )}
                        </div>
                      </th>
                    ))}
                  </tr>
                </thead>

                <tbody className="divide-y divide-slate-100">
                  {paginatedData.map((row, index) => {
                    const actualRowIndex = startIndex + index + 1;
                    
                    // Determine Row Highlight Class
                    let rowBg = "hover:bg-slate-50 transition-colors";
                    let rowHighlightText = "";
                    
                    if (row._isNew) {
                      rowBg = "bg-blue-50/40 hover:bg-blue-50/70 border-l-2 border-l-blue-500";
                      rowHighlightText = "text-blue-600 font-medium";
                    } else if (row._isUpdated) {
                      rowBg = "bg-emerald-50/40 hover:bg-emerald-50/70 border-l-2 border-l-emerald-500";
                      rowHighlightText = "text-emerald-600 font-medium";
                    }

                    return (
                      <tr key={index} className={`${rowBg} ${rowHighlightText}`}>
                        {/* Index Number column */}
                        <td className={`px-4 py-2.5 text-slate-400 border-r border-slate-200 text-center font-mono sticky left-0 z-10 bg-slate-50 font-medium`}>
                          {actualRowIndex}
                        </td>
                        
                        {/* Values cells */}
                        {activeHeaders.map((header) => {
                          const value = row[header];
                          const wasUpdated = row._isUpdated && row._originalValues && row._originalValues[header] !== undefined;
                          const originalVal = wasUpdated ? row._originalValues[header] : null;

                          return (
                            <td 
                              key={header} 
                              className={`px-4 py-2.5 border-r border-slate-200 last:border-r-0 text-slate-700 font-mono relative group/cell ${
                                wasUpdated ? "bg-emerald-50 font-semibold text-emerald-600" : ""
                              } ${
                                header === primaryKey ? "font-bold text-blue-700 bg-blue-50/30" : ""
                              }`}
                            >
                              {/* Highlight changed values and allow comparing */}
                              <div className="flex items-center justify-between gap-1.5">
                                <span className="truncate max-w-[240px]" title={String(value || '')}>
                                  {value !== undefined && value !== null ? String(value) : '-'}
                                </span>
                                
                                {wasUpdated && (
                                  <div className="opacity-0 group-hover/cell:opacity-100 absolute bottom-full left-1/2 transform -translate-x-1/2 mb-1.5 bg-slate-900 border border-slate-800 text-slate-100 text-[10px] px-2.5 py-1 rounded shadow-2xl z-30 pointer-events-none whitespace-nowrap transition-opacity flex items-center gap-1 font-sans">
                                    <span className="text-slate-400 line-through">{String(originalVal || 'Kosong')}</span>
                                    <span className="text-slate-500">➔</span>
                                    <span className="text-emerald-400 font-semibold">{String(value)}</span>
                                  </div>
                                )}
                              </div>
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Pagination Controls */}
            <div className="bg-white border border-slate-200 px-5 py-3 rounded-b-2xl flex flex-col sm:flex-row items-center justify-between gap-4 shadow-sm border-t-0">
              <div className="text-xs text-slate-500 text-center sm:text-left">
                Menampilkan <span className="font-bold text-slate-800">{totalItems > 0 ? startIndex + 1 : 0}</span> sampai <span className="font-bold text-slate-800">{endIndex}</span> dari <span className="font-bold text-blue-600">{totalItems}</span> barang ({totalPages} Halaman)
              </div>
              
              <div className="flex items-center gap-2">
                <button
                  onClick={handlePrevPage}
                  disabled={currentPage === 1 || totalPages <= 1}
                  className="px-3 py-1.5 bg-white hover:bg-slate-50 active:bg-slate-100 border border-slate-200 text-xs font-semibold rounded-lg text-slate-600 disabled:opacity-40 disabled:cursor-not-allowed transition-all flex items-center gap-1 shadow-xs"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                  <span>Sebelumnya</span>
                </button>

                <div className="text-xs font-mono text-slate-500 px-2.5">
                  Hal <span className="font-bold text-slate-800">{currentPage}</span> / <span className="text-slate-400">{totalPages || 1}</span>
                </div>

                <button
                  onClick={handleNextPage}
                  disabled={currentPage === totalPages || totalPages <= 1}
                  className="px-3 py-1.5 bg-white hover:bg-slate-50 active:bg-slate-100 border border-slate-200 text-xs font-semibold rounded-lg text-slate-600 disabled:opacity-40 disabled:cursor-not-allowed transition-all flex items-center gap-1 shadow-xs"
                >
                  <span>Berikutnya</span>
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

          </div>
          
        </div>

        {/* Informative Walkthrough */}
        <div className="mt-8 bg-white border border-slate-200 p-6 rounded-2xl shadow-xs">
          <h3 className="text-sm font-bold text-slate-900 mb-3 flex items-center gap-2">
            <Info className="w-4 h-4 text-blue-500" />
            Panduan Sinkronisasi Mandiri
          </h3>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-6 text-xs text-slate-500 leading-relaxed">
            <div className="space-y-1.5">
              <span className="font-semibold text-slate-700 block">1. Siapkan Berkas Excel</span>
              <p>Ekspor database barang Anda menjadi format Excel (.xlsx atau .xls). Pastikan memiliki baris kepala kolom (header) yang cocok secara nama dengan Google Sheets tujuan.</p>
            </div>
            <div className="space-y-1.5">
              <span className="font-semibold text-slate-700 block">2. Tinjau Perbandingan</span>
              <p>Sistem akan secara otomatis menyandingkan data berdasarkan Primary Key. Baris berwarna <span className="text-emerald-650 font-bold">Hijau</span> menandakan barang diperbarui, sedangkan <span className="text-blue-650 font-bold">Biru</span> adalah barang baru.</p>
            </div>
            <div className="space-y-1.5">
              <span className="font-semibold text-slate-700 block">3. Lakukan Sinkronisasi</span>
              <p>Klik "Simpan ke Google Sheets" untuk mengirimkan perubahan langsung ke database pusat Anda. Data akan terupdate secara real-time tanpa duplikasi.</p>
            </div>
          </div>
        </div>

      </main>
    </div>
  );
}
