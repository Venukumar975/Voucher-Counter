import React, { useState, useEffect } from 'react';
import axios from 'axios';

function App() {
  const [file, setFile] = useState(null);
  const [loading, setLoading] = useState(false);
  const [backendReady, setBackendReady] = useState(false);
  const [checkingBackend, setCheckingBackend] = useState(true);
  const [overallTotal, setOverallTotal] = useState(null);
  const [activeMode, setActiveMode] = useState('voucher'); // 'voucher' | 'hsn'
  const [hsnFile, setHsnFile] = useState(null);
  const [inspecting, setInspecting] = useState(false);
  const [sheets, setSheets] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState('');
  const [hsnColIndex, setHsnColIndex] = useState('');
  const [qtyColIndex, setQtyColIndex] = useState('');
  const [hsnLoading, setHsnLoading] = useState(false);
  const [hsnSummary, setHsnSummary] = useState(null);

  // GSTR-1 Multi-Sheet Consolidator state
  const [gstr1File, setGstr1File] = useState(null);
  const [gstr1HeaderRow, setGstr1HeaderRow] = useState(9);
  const [gstr1Inspecting, setGstr1Inspecting] = useState(false);
  const [gstr1Inspection, setGstr1Inspection] = useState(null);
  const [gstr1Loading, setGstr1Loading] = useState(false);
  const [gstr1Summary, setGstr1Summary] = useState(null);
  const [showHeaderGuide, setShowHeaderGuide] = useState(false);
  const [showMissingValuesModal, setShowMissingValuesModal] = useState(false);

  const [metrics, setMetrics] = useState({});

// Detects if you're working locally on localhost. If yes, it forces port 5000 automatically.
const API_BASE = window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1'
  ? (import.meta.env.VITE_API_URL || 'http://localhost:5000')
  : (import.meta.env.VITE_API_URL || 'http://localhost:5000');
  // Automatically pings backend on load to wake up Render's Free Tier
  useEffect(() => {
    const wakeUpBackend = async () => {
      try {
        // Base ping to clean base route to fire up the container instance
        const cleanBase = API_BASE.replace('/process-ledger', '');
        await axios.get(`${cleanBase}/`);
        setBackendReady(true);
      } catch (error) {
        console.error("Backend wake-up ping status:", error.message);
        // If we get any response or network error handshake back, the server is awake
        setBackendReady(true);
      } finally {
        setCheckingBackend(false);
      }
    };
    wakeUpBackend();
  }, [API_BASE]);

  const handleFileChange = (e) => {
    setFile(e.target.files[0]);
  };

  const handleUpload = async () => {
    if (!file) return alert("Please select an Excel or CSV file first.");
    
    const formData = new FormData();
    formData.append('file', file);
    setLoading(true);

    try {
      // Fetching payload data as an arraybuffer stream natively
      const response = await axios.post(`${API_BASE}/process-ledger`, formData, {
        responseType: 'arraybuffer',
      });

      const rawMetrics = response.headers['x-dashboard-metrics'];
      const rawOverall = response.headers['x-overall-count'];

      if (rawMetrics) setMetrics(JSON.parse(rawMetrics));
      if (rawOverall) setOverallTotal(parseInt(rawOverall, 10));

      // Native Web API Blob execution wrapper (Works 100% on iOS Safari, Android Chrome and Desktop browsers)
      const blob = new Blob([response.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const downloadUrl = window.URL.createObjectURL(blob);
      
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.setAttribute('download', `Missing_Vouchers_Report_${Date.now()}.xlsx`);
      
      // Critical for Mobile OS triggers: block append elements directly into runtime DOM before trigger execution
      document.body.appendChild(link);
      link.click();
      
      // Clean up references immediately to prevent memory leaks on mobile devices
      document.body.removeChild(link);
      window.URL.revokeObjectURL(downloadUrl);

    } catch (error) {
      console.error("Processing issue detected: ", error);
      alert("Failed processing document file structure.");
    } finally {
      setLoading(false);
    }
  };

  const autoSelectColumns = (headers = []) => {
    const hsnMatch = headers.find(h => /hsn/i.test(h.name));
    const qtyMatch =
      headers.find(h => /invoi?o?ced\s*(qty|quantity)/i.test(h.name)) ||
      headers.find(h => /\bqty\b|quantity/i.test(h.name));

    setHsnColIndex(hsnMatch ? String(hsnMatch.colIndex) : (headers[0] ? String(headers[0].colIndex) : ''));
    setQtyColIndex(qtyMatch ? String(qtyMatch.colIndex) : (headers[1] ? String(headers[1].colIndex) : ''));
  };

  const handleHsnFileChange = async (e) => {
    const chosen = e.target.files[0];
    setHsnFile(chosen || null);
    setSheets([]);
    setSelectedSheet('');
    setHsnColIndex('');
    setQtyColIndex('');
    setHsnSummary(null);

    if (!chosen) return;

    const formData = new FormData();
    formData.append('file', chosen);
    setInspecting(true);

    try {
      const res = await axios.post(`${API_BASE}/inspect-excel`, formData);
      const detectedSheets = res.data?.sheets || [];
      setSheets(detectedSheets);

      if (detectedSheets.length > 0) {
        setSelectedSheet(detectedSheets[0].name);
        autoSelectColumns(detectedSheets[0].headers);
      }
    } catch (error) {
      console.error("Inspect error:", error);
      alert("Failed to read sheets/columns from the uploaded file.");
    } finally {
      setInspecting(false);
    }
  };

  const handleSheetChange = (e) => {
    const sheetName = e.target.value;
    setSelectedSheet(sheetName);
    setHsnSummary(null);
    const sheetObj = sheets.find(s => s.name === sheetName);
    autoSelectColumns(sheetObj?.headers || []);
  };

  const handleHsnProcess = async () => {
    if (!hsnFile) return alert("Please select an Excel or CSV file first.");
    if (!selectedSheet || !hsnColIndex || !qtyColIndex) {
      return alert("Please select a sheet, HSN Code column, and Quantity column.");
    }

    const formData = new FormData();
    formData.append('file', hsnFile);
    formData.append('sheetName', selectedSheet);
    formData.append('hsnColIndex', hsnColIndex);
    formData.append('qtyColIndex', qtyColIndex);
    setHsnLoading(true);

    try {
      const response = await axios.post(`${API_BASE}/process-hsn`, formData, {
        responseType: 'arraybuffer',
      });

      const rawSummary = response.headers['x-hsn-summary'];
      if (rawSummary) setHsnSummary(JSON.parse(rawSummary));

      const blob = new Blob([response.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const downloadUrl = window.URL.createObjectURL(blob);

      const link = document.createElement('a');
      link.href = downloadUrl;
      link.setAttribute('download', `HSN_Summary_${Date.now()}.xlsx`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(downloadUrl);
    } catch (error) {
      console.error("HSN processing issue:", error);
      alert("Failed to process HSN summary.");
    } finally {
      setHsnLoading(false);
    }
  };

  const currentSheetHeaders = sheets.find(s => s.name === selectedSheet)?.headers || [];

  const inspectGstr1Workbook = async (targetFile, rowNum) => {
    if (!targetFile) return;
    const formData = new FormData();
    formData.append('file', targetFile);
    formData.append('headerRowNumber', String(rowNum));
    setGstr1Inspecting(true);
    setGstr1Summary(null);

    try {
      const res = await axios.post(`${API_BASE}/inspect-gstr1`, formData);
      setGstr1Inspection(res.data);
      if (res.data) {
        if (!res.data.allHeadersValid) {
          setShowHeaderGuide(true);
        } else if (res.data.hasMissingValues) {
          setShowMissingValuesModal(true);
        }
      }
    } catch (error) {
      console.error("GSTR-1 inspect error:", error);
      alert("Failed to inspect sheets from the uploaded Excel file.");
    } finally {
      setGstr1Inspecting(false);
    }
  };

  const handleGstr1FileChange = async (e) => {
    const chosen = e.target.files[0];
    setGstr1File(chosen || null);
    setGstr1Inspection(null);
    setGstr1Summary(null);
    if (chosen) {
      await inspectGstr1Workbook(chosen, gstr1HeaderRow);
    }
  };

  const handleGstr1Recheck = async () => {
    if (!gstr1File) return;
    const parsedRow = Math.max(1, parseInt(gstr1HeaderRow, 10) || 1);
    setGstr1HeaderRow(parsedRow);
    await inspectGstr1Workbook(gstr1File, parsedRow);
  };

  const handleGstr1Process = async () => {
    if (!gstr1File) return alert("Please upload an Excel file first.");
    if (!gstr1Inspection?.allSheetsValid) {
      return alert("Please fix the header row number or sheet headers before consolidating.");
    }

    const formData = new FormData();
    formData.append('file', gstr1File);
    formData.append('headerRowNumber', String(gstr1HeaderRow));
    setGstr1Loading(true);

    try {
      const response = await axios.post(`${API_BASE}/process-gstr1`, formData, {
        responseType: 'arraybuffer',
      });

      const rawSummary = response.headers['x-gstr1-summary'];
      if (rawSummary) setGstr1Summary(JSON.parse(rawSummary));

      const blob = new Blob([response.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const downloadUrl = window.URL.createObjectURL(blob);

      const link = document.createElement('a');
      link.href = downloadUrl;
      link.setAttribute('download', `GSTR1_HSN_Consolidated_${Date.now()}.xlsx`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(downloadUrl);
    } catch (error) {
      console.error("GSTR-1 processing error:", error);
      alert("Failed to consolidate GSTR-1 workbook.");
    } finally {
      setGstr1Loading(false);
    }
  };

  // 1. Full-screen wake-up loader for Render's Free Tier
  if (checkingBackend) {
    return (
      <div className="min-h-screen bg-gray-950 flex flex-col items-center justify-center text-gray-100 p-4">
        <div className="animate-spin rounded-full h-12 w-12 border-t-2 border-b-2 border-blue-500 mb-4"></div>
        <h2 className="text-xl font-semibold">Connecting to Server...</h2>
        <p className="text-sm text-gray-400 mt-2 text-center max-w-sm">
          The server is waking up from its standby state. This can take up to 30-40 seconds on Render's free tier. Please hold on...
        </p>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gray-950 text-gray-100 p-4 md:p-8 sync-element">
      <div className="max-w-4xl mx-auto bg-gray-900 border border-gray-800 shadow-2xl rounded-xl p-6">
        
        {/* Header Section */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-6 border-b border-gray-800 pb-6">
          <div>
            <h1 className="text-2xl font-bold text-blue-400 mb-1">Voucher Gap Analysis Dashboard</h1>
            <p className="text-sm text-gray-400">
              Upload your spares ledger sheet to locate sequential sequence breaks instantly.
            </p>
          </div>
          {/* Connection Status Badge */}
          <div className="flex items-center gap-2 self-start sm:self-center bg-gray-950 px-3 py-1.5 rounded-lg border border-gray-800">
            <span className={`h-2.5 w-2.5 rounded-full ${backendReady ? 'bg-green-500 animate-pulse' : 'bg-red-500'}`}></span>
            <span className="text-xs font-medium text-gray-300">
              {backendReady ? 'Server Online' : 'Server Offline'}
            </span>
          </div>
        </div>

        {/* Mode Switcher */}
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 p-1.5 bg-gray-950 border border-gray-800 rounded-xl mb-6">
          <button
            type="button"
            onClick={() => setActiveMode('voucher')}
            className={`py-2.5 px-4 rounded-lg text-sm font-semibold transition-all ${
              activeMode === 'voucher'
                ? 'bg-blue-600 text-white shadow-md'
                : 'text-gray-400 hover:text-gray-200 hover:bg-gray-900'
            }`}
          >
            Voucher Gap Counter
          </button>
          <button
            type="button"
            onClick={() => setActiveMode('hsn')}
            className={`py-2.5 px-4 rounded-lg text-sm font-semibold transition-all ${
              activeMode === 'hsn'
                ? 'bg-blue-600 text-white shadow-md'
                : 'text-gray-400 hover:text-gray-200 hover:bg-gray-900'
            }`}
          >
            HSN Qty Summary
          </button>
          <button
            type="button"
            onClick={() => setActiveMode('gstr1')}
            className={`py-2.5 px-4 rounded-lg text-sm font-semibold transition-all ${
              activeMode === 'gstr1'
                ? 'bg-blue-600 text-white shadow-md'
                : 'text-gray-400 hover:text-gray-200 hover:bg-gray-900'
            }`}
          >
            GSTR-1 Multi-Sheet
          </button>
        </div>

        {activeMode === 'voucher' && (
          <>
        {/* Upload Action Card */}
        <div className="flex flex-col sm:flex-row items-center gap-4 p-6 border-2 border-dashed border-gray-800 rounded-xl mb-8 bg-gray-950/50">
          <input 
            type="file" 
            accept=".xlsx, .xls, .csv" 
            onChange={handleFileChange}
            className="block w-full text-sm text-gray-400 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-blue-950 file:text-blue-400 hover:file:bg-blue-900 cursor-pointer"
          />
          <button
            onClick={handleUpload}
            disabled={loading || !backendReady}
            className={`w-full sm:w-auto px-6 py-2.5 rounded-lg font-semibold tracking-wide shadow-lg whitespace-nowrap transition-all ${
              loading || !backendReady
                ? 'bg-gray-800 text-gray-500 cursor-not-allowed' 
                : 'bg-blue-600 hover:bg-blue-50 text-white active:scale-95'
            }`}
          >
            {loading ? (
              <span className="flex items-center justify-center gap-2">
                <span className="animate-spin inline-block w-4 h-4 border-2 border-current border-t-transparent rounded-full"></span>
                Processing...
              </span>
            ) : "Find & Download"}
          </button>
        </div>

        {/* Dynamic Analytics Data Breakdown */}
        {overallTotal !== null && (
          <div className="space-y-6 animate-fadeIn">
            {/* Main Total Banner */}
            <div className="bg-red-950/30 border border-red-900/50 p-5 rounded-xl">
              <div className="flex flex-col sm:flex-row justify-between items-center gap-3">
                <span className="text-red-400 font-medium text-lg text-center sm:text-left">Total Missing Vouchers Across All Series:</span>
                <span className="text-3xl font-black text-red-400 bg-gray-950 px-5 py-1.5 rounded-lg border border-red-900/50 shadow-inner">
                  {overallTotal}
                </span>
              </div>
            </div>

            {/* Individual Series Matrix Panels */}
            <div>
              <h3 className="text-md font-bold text-gray-400 uppercase tracking-wider mb-3">Series Statistics Breakdown</h3>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                {Object.entries(metrics).map(([colName, data]) => (
                  <div key={colName} className="border border-gray-800 rounded-xl p-4 bg-gray-950/40 hover:border-gray-700 transition-all duration-150">
                    <div className="flex justify-between items-start mb-3">
                      <span className="font-semibold text-gray-200 text-base max-w-[70%] truncate">{colName}</span>
                      <span className={`text-xs px-2.5 py-1 rounded-md font-bold uppercase tracking-wide ${
                        data.totalMissing > 0 
                          ? 'bg-amber-950/50 text-amber-400 border border-amber-900/50' 
                          : 'bg-green-950/50 text-green-400 border border-green-900/50'
                      }`}>
                        {data.totalMissing} Missing
                        
                      </span>
                    </div>
                    <div className="space-y-1.5 text-xs text-gray-400 border-t border-gray-800/60 pt-2.5">
                      <p className="truncate">
                        <span className="text-gray-500 font-medium">Series Starter:</span> <code className="text-blue-400 font-mono bg-gray-950 px-1 py-0.5 rounded">{data.starterValue}</code>
                      </p>
                      <p className="text-gray-500 italic mt-1">
                        *Missing rows will append page locations directly inside the exported file.
                      </p>
                    </div>
                  </div>
                ))}
              </div>
            </div>

          </div>
        )}
          </>
        )}

        {activeMode === 'hsn' && (
          <div className="space-y-6">
            {/* HSN File Upload */}
            <div className="flex flex-col gap-4 p-6 border-2 border-dashed border-gray-800 rounded-xl bg-gray-950/50">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div>
                  <h2 className="text-lg font-semibold text-gray-200">HSN Code Grouping &amp; Qty Summation</h2>
                  <p className="text-xs text-gray-400">
                    Upload an Excel or CSV report, pick a sheet and columns, and export unique HSN totals.
                  </p>
                </div>
                {inspecting && (
                  <span className="text-xs text-blue-400 flex items-center gap-2">
                    <span className="animate-spin inline-block w-3.5 h-3.5 border-2 border-current border-t-transparent rounded-full"></span>
                    Reading sheets...
                  </span>
                )}
              </div>

              <input
                type="file"
                accept=".xlsx, .xls, .csv"
                onChange={handleHsnFileChange}
                className="block w-full text-sm text-gray-400 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-blue-950 file:text-blue-400 hover:file:bg-blue-900 cursor-pointer"
              />

              {/* Sheet & Column Selectors */}
              {sheets.length > 0 && (
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 pt-2 border-t border-gray-800/80">
                  <div>
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Select Sheet ({sheets.length} available)
                    </label>
                    <select
                      value={selectedSheet}
                      onChange={handleSheetChange}
                      className="w-full bg-gray-900 border border-gray-700 text-gray-200 text-sm rounded-lg px-3 py-2 focus:outline-none focus:border-blue-500"
                    >
                      {sheets.map((s) => (
                        <option key={s.name} value={s.name}>
                          {s.name} ({s.rowCount} rows)
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      HSN Code Column
                    </label>
                    <select
                      value={hsnColIndex}
                      onChange={(e) => setHsnColIndex(e.target.value)}
                      className="w-full bg-gray-900 border border-gray-700 text-gray-200 text-sm rounded-lg px-3 py-2 focus:outline-none focus:border-blue-500"
                    >
                      <option value="">-- Choose HSN Column --</option>
                      {currentSheetHeaders.map((h) => (
                        <option key={h.colIndex} value={h.colIndex}>
                          {h.name}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Invoiced Qty Column
                    </label>
                    <select
                      value={qtyColIndex}
                      onChange={(e) => setQtyColIndex(e.target.value)}
                      className="w-full bg-gray-900 border border-gray-700 text-gray-200 text-sm rounded-lg px-3 py-2 focus:outline-none focus:border-blue-500"
                    >
                      <option value="">-- Choose Qty Column --</option>
                      {currentSheetHeaders.map((h) => (
                        <option key={h.colIndex} value={h.colIndex}>
                          {h.name}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
              )}

              {sheets.length > 0 && (
                <div className="flex justify-end pt-2">
                  <button
                    onClick={handleHsnProcess}
                    disabled={hsnLoading || !backendReady || !hsnColIndex || !qtyColIndex}
                    className={`w-full sm:w-auto px-6 py-2.5 rounded-lg font-semibold tracking-wide shadow-lg whitespace-nowrap transition-all ${
                      hsnLoading || !backendReady || !hsnColIndex || !qtyColIndex
                        ? 'bg-gray-800 text-gray-500 cursor-not-allowed'
                        : 'bg-blue-600 hover:bg-blue-500 text-white active:scale-95'
                    }`}
                  >
                    {hsnLoading ? (
                      <span className="flex items-center justify-center gap-2">
                        <span className="animate-spin inline-block w-4 h-4 border-2 border-current border-t-transparent rounded-full"></span>
                        Generating Excel...
                      </span>
                    ) : "Group & Download Excel"}
                  </button>
                </div>
              )}
            </div>

            {/* HSN Summary Results */}
            {hsnSummary && (
              <div className="space-y-4">
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Unique HSN Codes</p>
                    <p className="text-2xl font-bold text-blue-400 mt-1">{hsnSummary.uniqueHsnCount}</p>
                  </div>
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Total Count</p>
                    <p className="text-2xl font-bold text-emerald-400 mt-1">{hsnSummary.totalRows}</p>
                  </div>
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Total Invoiced Qty</p>
                    <p className="text-2xl font-bold text-amber-400 mt-1">{hsnSummary.totalInvoicedQty}</p>
                  </div>
                </div>

                {hsnSummary.preview?.length > 0 && (
                  <div className="border border-gray-800 rounded-xl overflow-hidden bg-gray-950/40">
                    <div className="px-4 py-3 border-b border-gray-800 flex justify-between items-center">
                      <h3 className="text-sm font-semibold text-gray-300">
                        Output Preview {hsnSummary.uniqueHsnCount > 100 ? '(First 100 rows)' : ''}
                      </h3>
                    </div>
                    <div className="max-h-72 overflow-y-auto">
                      <table className="w-full text-sm text-left">
                        <thead className="bg-gray-900 text-gray-400 text-xs uppercase sticky top-0">
                          <tr>
                            <th className="px-4 py-2.5">Count</th>
                            <th className="px-4 py-2.5">HSN Code</th>
                            <th className="px-4 py-2.5 text-right">Total Invoiced Qty</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-gray-800/60">
                          {hsnSummary.preview.map((row) => (
                            <tr key={row.hsnCode} className="hover:bg-gray-900/50">
                              <td className="px-4 py-2 text-gray-300">{row.count}</td>
                              <td className="px-4 py-2 font-mono text-blue-400">{row.hsnCode}</td>
                              <td className="px-4 py-2 text-right font-semibold text-gray-200">{row.totalInvoicedQty}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {activeMode === 'gstr1' && (
          <div className="space-y-6">
            {/* GSTR-1 File Upload & Header Row Config */}
            <div className="flex flex-col gap-4 p-6 border-2 border-dashed border-gray-800 rounded-xl bg-gray-950/50">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div>
                  <h2 className="text-lg font-semibold text-gray-200">GSTR-1 Multi-Sheet HSN Consolidator</h2>
                  <p className="text-xs text-gray-400">
                    Upload a multi-sheet GSTR-1 Excel workbook. All sheets must share the same single-row header position.
                  </p>
                </div>
                {gstr1Inspecting && (
                  <span className="text-xs text-blue-400 flex items-center gap-2">
                    <span className="animate-spin inline-block w-3.5 h-3.5 border-2 border-current border-t-transparent rounded-full"></span>
                    Checking sheets...
                  </span>
                )}
              </div>

              <div className="flex flex-col sm:flex-row items-stretch sm:items-end gap-3">
                <div className="flex-1">
                  <label className="block text-xs font-medium text-gray-400 mb-1.5">
                    Upload Multi-Sheet Workbook (.xlsx / .xls)
                  </label>
                  <input
                    type="file"
                    accept=".xlsx, .xls"
                    onChange={handleGstr1FileChange}
                    className="block w-full text-sm text-gray-400 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-blue-950 file:text-blue-400 hover:file:bg-blue-900 cursor-pointer"
                  />
                </div>

                <div className="flex items-end gap-2">
                  <div>
                    <label className="block text-xs font-medium text-gray-400 mb-1.5">
                      Header Row #
                    </label>
                    <input
                      type="number"
                      min="1"
                      value={gstr1HeaderRow}
                      onChange={(e) => setGstr1HeaderRow(e.target.value)}
                      onKeyDown={(e) => e.key === 'Enter' && handleGstr1Recheck()}
                      className="w-24 bg-gray-900 border border-gray-700 text-gray-200 text-sm rounded-lg px-3 py-2 focus:outline-none focus:border-blue-500"
                    />
                  </div>
                  {gstr1File && (
                    <button
                      type="button"
                      onClick={handleGstr1Recheck}
                      disabled={gstr1Inspecting}
                      className="px-4 py-2 rounded-lg text-sm font-semibold bg-gray-800 hover:bg-gray-700 text-gray-200 border border-gray-700 transition-all"
                    >
                      Check Row
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Detected Sheets & Header Validation Status */}
            {gstr1Inspection && (
              <div className="space-y-4">
                <div className={`p-4 rounded-xl border flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
                  gstr1Inspection.allSheetsValid
                    ? 'bg-green-950/30 border-green-900/60 text-green-300'
                    : 'bg-red-950/30 border-red-900/60 text-red-300'
                }`}>
                  <div className="flex items-center gap-3">
                    <span className={`h-3 w-3 rounded-full shrink-0 ${
                      gstr1Inspection.allSheetsValid ? 'bg-green-500' : 'bg-red-500 animate-pulse'
                    }`}></span>
                    <div className="text-sm">
                      <p className="font-semibold">
                        {gstr1Inspection.allSheetsValid
                          ? `All ${gstr1Inspection.sheets.length} sheet(s) verified at Header Row ${gstr1Inspection.headerRowNumber}`
                          : !gstr1Inspection.allHeadersValid
                          ? `Header issue detected at Row ${gstr1Inspection.headerRowNumber}`
                          : `${gstr1Inspection.totalMissingValueCount} row(s) have blank or missing required values`}
                      </p>
                      {!gstr1Inspection.allSheetsValid && !gstr1Inspection.allHeadersValid && (
                        <div className="mt-1 space-y-1.5">
                          <p className="text-xs text-red-200/80">
                            Update the Header Row # above and click &quot;Check Row&quot;, or ensure every sheet has a single-row header at row {gstr1Inspection.headerRowNumber}.
                          </p>
                          <button
                            type="button"
                            onClick={() => setShowHeaderGuide(true)}
                            className="text-xs font-semibold underline text-amber-300 hover:text-amber-200"
                          >
                            View Expected Header Names &amp; Guide
                          </button>
                        </div>
                      )}
                      {!gstr1Inspection.allSheetsValid && gstr1Inspection.allHeadersValid && gstr1Inspection.hasMissingValues && (
                        <div className="mt-1 space-y-1.5">
                          <p className="text-xs text-red-200/80">
                            Required columns (Tax Rate, Total Amount, Taxable Amount, Tax Amount) cannot be blank, &quot;-&quot;, or &quot;N/A&quot;.
                          </p>
                          <button
                            type="button"
                            onClick={() => setShowMissingValuesModal(true)}
                            className="text-xs font-semibold underline text-amber-300 hover:text-amber-200"
                          >
                            View Missing Values ({gstr1Inspection.totalMissingValueCount} row{gstr1Inspection.totalMissingValueCount > 1 ? 's' : ''})
                          </button>
                        </div>
                      )}
                    </div>
                  </div>

                  <button
                    type="button"
                    onClick={handleGstr1Process}
                    disabled={!gstr1Inspection.allSheetsValid || gstr1Loading || !backendReady}
                    className={`px-5 py-2.5 rounded-lg text-sm font-semibold whitespace-nowrap transition-all ${
                      !gstr1Inspection.allSheetsValid || gstr1Loading || !backendReady
                        ? 'bg-gray-800 text-gray-500 cursor-not-allowed'
                        : 'bg-blue-600 hover:bg-blue-500 text-white active:scale-95 shadow-lg'
                    }`}
                  >
                    {gstr1Loading ? (
                      <span className="flex items-center gap-2">
                        <span className="animate-spin inline-block w-4 h-4 border-2 border-current border-t-transparent rounded-full"></span>
                        Consolidating...
                      </span>
                    ) : 'Consolidate & Download Excel'}
                  </button>
                </div>

                {/* Multi-Rate HSN Detection Box */}
                {gstr1Inspection.multiRateHsns && (
                  <div className={`p-4 rounded-xl border ${
                    gstr1Inspection.multiRateHsns.length > 0
                      ? 'bg-amber-950/30 border-amber-800/70'
                      : 'bg-gray-950/50 border-gray-800'
                  }`}>
                    <div className="flex items-center justify-between gap-2 mb-1">
                      <div className="flex items-center gap-2">
                        <span className={`h-2.5 w-2.5 rounded-full shrink-0 ${
                          gstr1Inspection.multiRateHsns.length > 0 ? 'bg-amber-400' : 'bg-gray-600'
                        }`}></span>
                        <h3 className={`text-sm font-semibold ${
                          gstr1Inspection.multiRateHsns.length > 0 ? 'text-amber-300' : 'text-gray-300'
                        }`}>
                          {gstr1Inspection.multiRateHsns.length > 0
                            ? `Multiple Tax Rates Detected (${gstr1Inspection.multiRateHsns.length} HSN code${gstr1Inspection.multiRateHsns.length > 1 ? 's' : ''})`
                            : 'Multiple Tax Rates: —'}
                        </h3>
                      </div>
                      {gstr1Inspection.multiRateHsns.length > 0 && (
                        <span className="text-[11px] px-2 py-0.5 rounded bg-amber-950/70 text-amber-300 border border-amber-800/60 font-semibold">
                          Auto-grouped by HSN + Rate
                        </span>
                      )}
                    </div>

                    {gstr1Inspection.multiRateHsns.length > 0 ? (
                      <>
                        <p className="text-xs text-amber-200/80 mb-2.5">
                          The following HSN codes appear with different tax rates and will be grouped separately per tax rate:
                        </p>
                        <div className="flex flex-wrap gap-2">
                          {gstr1Inspection.multiRateHsns.map((item) => (
                            <div
                              key={item.hsn}
                              className="flex items-center gap-2 bg-gray-950/80 border border-amber-900/60 rounded-lg px-2.5 py-1.5 text-xs"
                            >
                              <span className="font-mono font-semibold text-blue-400">{item.hsn}</span>
                              <span className="text-gray-500">→</span>
                              <span className="font-semibold text-amber-300">
                                {item.rates.map((r) => (typeof r === 'number' ? `${r}%` : r)).join(', ')}
                              </span>
                            </div>
                          ))}
                        </div>
                      </>
                    ) : (
                      <p className="text-xs text-gray-400">
                        No HSN code has multiple tax rates across the uploaded sheets.
                      </p>
                    )}
                  </div>
                )}

                {/* Detected Sheets List */}
                <div>
                  <h3 className="text-xs font-bold text-gray-400 uppercase tracking-wider mb-2.5">
                    Detected Sheets ({gstr1Inspection.sheets.length})
                  </h3>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    {gstr1Inspection.sheets.map((s) => {
                      const badgeStyles =
                        s.status === 'valid'
                          ? 'bg-green-950/50 text-green-400 border-green-900/60'
                          : s.status === 'warning'
                          ? 'bg-amber-950/50 text-amber-400 border-amber-900/60'
                          : 'bg-red-950/50 text-red-400 border-red-900/60';
                      const dotColor =
                        s.status === 'valid'
                          ? 'bg-green-500'
                          : s.status === 'warning'
                          ? 'bg-amber-400'
                          : 'bg-red-500';

                      return (
                        <div key={s.name} className="border border-gray-800 rounded-xl p-3.5 bg-gray-950/50">
                          <div className="flex items-center justify-between gap-2 mb-1.5">
                            <div className="flex items-center gap-2 min-w-0">
                              <span className={`h-2.5 w-2.5 rounded-full shrink-0 ${dotColor}`}></span>
                              <span className="font-semibold text-gray-200 text-sm truncate">{s.name}</span>
                            </div>
                            <span className={`text-[11px] px-2 py-0.5 rounded border font-semibold shrink-0 ${badgeStyles}`}>
                              {s.hsnRowCount !== null && s.hsnRowCount !== undefined
                                ? `${s.hsnRowCount} HSN rows`
                                : `${s.rowCount} total rows`}
                            </span>
                          </div>
                          <p className="text-xs text-gray-400">{s.message}</p>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            )}

            {/* GSTR-1 Grand Summary Output */}
            {gstr1Summary && (
              <div className="space-y-4">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Unique HSNs</p>
                    <p className="text-2xl font-bold text-blue-400 mt-1">{gstr1Summary.uniqueHsnCount}</p>
                  </div>
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Total Amount</p>
                    <p className="text-xl font-bold text-emerald-400 mt-1">
                      {gstr1Summary.grandTotals.totalAmount.toLocaleString('en-IN')}
                    </p>
                  </div>
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Taxable Amount</p>
                    <p className="text-xl font-bold text-gray-200 mt-1">
                      {gstr1Summary.grandTotals.taxableAmount.toLocaleString('en-IN')}
                    </p>
                  </div>
                  <div className="bg-gray-950/60 border border-gray-800 rounded-xl p-4">
                    <p className="text-xs text-gray-400 uppercase tracking-wider">Total Tax</p>
                    <p className="text-xl font-bold text-amber-400 mt-1">
                      {gstr1Summary.grandTotals.taxAmount.toLocaleString('en-IN')}
                    </p>
                  </div>
                </div>

                <div className="border border-gray-800 rounded-xl overflow-hidden bg-gray-950/40">
                  <div className="px-4 py-3 border-b border-gray-800">
                    <h3 className="text-sm font-semibold text-gray-300">Sheet-Wise Summary Breakdown</h3>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm text-left">
                      <thead className="bg-gray-900 text-gray-400 text-xs uppercase">
                        <tr>
                          <th className="px-4 py-2.5">Sheet Name</th>
                          <th className="px-4 py-2.5 text-right">Unique HSNs</th>
                          <th className="px-4 py-2.5 text-right">Taxable Amount</th>
                          <th className="px-4 py-2.5 text-right">Total Tax</th>
                          <th className="px-4 py-2.5 text-right">Total Amount</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-800/60">
                        {gstr1Summary.perSheetSummaries.map((s) => (
                          <tr key={s.sheetName} className="hover:bg-gray-900/50">
                            <td className="px-4 py-2 font-medium text-gray-200">{s.sheetName}</td>
                            <td className="px-4 py-2 text-right text-blue-400">{s.uniqueHsnCount}</td>
                            <td className="px-4 py-2 text-right text-gray-300">{s.taxableAmount.toLocaleString('en-IN')}</td>
                            <td className="px-4 py-2 text-right text-amber-400">{s.taxAmount.toLocaleString('en-IN')}</td>
                            <td className="px-4 py-2 text-right font-semibold text-emerald-400">{s.totalAmount.toLocaleString('en-IN')}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Header Naming & Alignment Pop-Up Modal */}
      {showHeaderGuide && (
        <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-gray-700 rounded-2xl max-w-2xl w-full max-h-[88vh] flex flex-col shadow-2xl overflow-hidden">
            <div className="flex items-center justify-between px-6 py-4 border-b border-gray-800 bg-gray-950/70">
              <div>
                <h3 className="text-lg font-bold text-amber-400">Header Alignment &amp; Accepted Names</h3>
                <p className="text-xs text-gray-400 mt-0.5">
                  Keep all headers on a single straight row (same row # in every sheet).
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowHeaderGuide(false)}
                className="text-gray-400 hover:text-white px-2.5 py-1 rounded-lg hover:bg-gray-800 text-sm font-semibold"
              >
                ✕
              </button>
            </div>

            <div className="p-6 overflow-y-auto space-y-5 text-sm">
              {/* Highlight current sheet issues if any */}
              {gstr1Inspection && !gstr1Inspection.allSheetsValid && (
                <div className="bg-red-950/40 border border-red-900/60 rounded-xl p-4 space-y-2">
                  <p className="text-xs font-bold uppercase tracking-wider text-red-400">
                    Issues Found at Row {gstr1Inspection.headerRowNumber}
                  </p>
                  <ul className="space-y-1.5 text-xs text-red-200">
                    {gstr1Inspection.sheets
                      .filter((s) => !s.valid)
                      .map((s) => (
                        <li key={s.name}>
                          <span className="font-semibold text-white">{s.name}:</span> {s.message}
                        </li>
                      ))}
                  </ul>
                </div>
              )}

              {/* Key Rules */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                <div className="bg-blue-950/30 border border-blue-900/50 rounded-xl p-3 text-blue-200">
                  <span className="font-bold text-blue-400 block mb-0.5">Column Order Not Needed</span>
                  Columns can be in any left-to-right order in your Excel sheet.
                </div>
                <div className="bg-emerald-950/30 border border-emerald-900/50 rounded-xl p-3 text-emerald-200">
                  <span className="font-bold text-emerald-400 block mb-0.5">Case-Insensitive Matching</span>
                  LOWERCASE, UPPERCASE, or Mixed Case are all accepted as long as the wording matches.
                </div>
              </div>

              {/* Expected Header Names Table */}
              <div>
                <h4 className="text-xs font-bold uppercase tracking-wider text-gray-400 mb-2">
                  Accepted Column Header Names
                </h4>
                <div className="border border-gray-800 rounded-xl overflow-hidden">
                  <table className="w-full text-xs text-left">
                    <thead className="bg-gray-950 text-gray-400 uppercase">
                      <tr>
                        <th className="px-3.5 py-2.5">Field</th>
                        <th className="px-3.5 py-2.5">Type</th>
                        <th className="px-3.5 py-2.5">Accepted Header Names</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-800/70 text-gray-300">
                      {[
                        ['HSN / SAC', 'Required', 'HSN/SAC, HSN, HSN Code, HSN/SAC Code'],
                        ['Total Amount', 'Required', 'Total Amount, Total Value, Total Invoice Value'],
                        ['Taxable Amount', 'Required', 'Taxable Amount, Taxable Value'],
                        ['Tax Amount', 'Required', 'Tax Amount, Total Tax, Total Tax Amount'],
                        ['Description', 'Optional', 'Description, Desc'],
                        ['Type of Supply', 'Optional', 'Type of Supply, Supply Type'],
                        ['UQC', 'Optional', 'UQC, Unit'],
                        ['Quantity', 'Optional', 'Quantity, Total Quantity, Qty, Total Qty'],
                        ['Tax Rate', 'Required', 'Tax Rate, Rate, GST Rate'],
                        ['IGST', 'Optional', 'IGST, Integrated Tax, Integrated Tax Amount, Integrated Tax GST, IGST Amount'],
                        ['CGST', 'Optional', 'CGST, Central Tax, Central Tax Amount, Central Tax GST, CGST Amount'],
                        ['SGST / UTGST', 'Optional', 'SGST/UTGST, SGST, UTGST, State Tax, State Tax Amount, State Tax GST, SGST/UTGST Amount, SGST Amount'],
                        ['Cess', 'Optional', 'Cess, Cess Amount'],
                      ].map(([field, req, aliases]) => (
                        <tr key={field} className="hover:bg-gray-800/30">
                          <td className="px-3.5 py-2 font-semibold text-gray-200 whitespace-nowrap">{field}</td>
                          <td className="px-3.5 py-2 whitespace-nowrap">
                            <span className={`px-2 py-0.5 rounded text-[10px] font-bold uppercase ${
                              req === 'Required'
                                ? 'bg-amber-950/60 text-amber-400 border border-amber-900/60'
                                : 'bg-gray-800 text-gray-400'
                            }`}>
                              {req}
                            </span>
                          </td>
                          <td className="px-3.5 py-2 font-mono text-gray-300">{aliases}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            <div className="px-6 py-3.5 border-t border-gray-800 bg-gray-950/70 flex justify-end">
              <button
                type="button"
                onClick={() => setShowHeaderGuide(false)}
                className="px-5 py-2 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-sm font-semibold transition-all"
              >
                Got It
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Missing Required Values Pop-Up Modal */}
      {showMissingValuesModal && gstr1Inspection?.missingValueIssues?.length > 0 && (
        <div className="fixed inset-0 z-50 bg-black/75 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-gray-900 border border-red-800/70 rounded-2xl max-w-2xl w-full max-h-[88vh] flex flex-col shadow-2xl overflow-hidden">
            <div className="flex items-center justify-between px-6 py-4 border-b border-gray-800 bg-red-950/30">
              <div>
                <h3 className="text-lg font-bold text-red-400">
                  Missing Required Values ({gstr1Inspection.totalMissingValueCount} Row{gstr1Inspection.totalMissingValueCount > 1 ? 's' : ''})
                </h3>
                <p className="text-xs text-gray-300 mt-0.5">
                  Tax Rate, Total Amount, Taxable Amount, and Tax Amount must always have a value (0 is allowed; blank, &quot;-&quot;, or &quot;N/A&quot; are not).
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowMissingValuesModal(false)}
                className="text-gray-400 hover:text-white px-2.5 py-1 rounded-lg hover:bg-gray-800 text-sm font-semibold"
              >
                ✕
              </button>
            </div>

            <div className="p-6 overflow-y-auto space-y-3 text-xs">
              <div className="border border-gray-800 rounded-xl overflow-hidden">
                <table className="w-full text-left">
                  <thead className="bg-gray-950 text-gray-400 uppercase">
                    <tr>
                      <th className="px-3.5 py-2.5">Sheet Name</th>
                      <th className="px-3.5 py-2.5">Excel Row #</th>
                      <th className="px-3.5 py-2.5">HSN Code</th>
                      <th className="px-3.5 py-2.5">Missing Column(s)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-800/70 text-gray-300">
                    {gstr1Inspection.missingValueIssues.map((issue, idx) => (
                      <tr key={`${issue.sheetName}-${issue.rowNumber}-${idx}`} className="hover:bg-gray-800/30">
                        <td className="px-3.5 py-2 font-semibold text-gray-200">{issue.sheetName}</td>
                        <td className="px-3.5 py-2 text-amber-300 font-mono">Row {issue.rowNumber}</td>
                        <td className="px-3.5 py-2 font-mono text-blue-400">{issue.hsn}</td>
                        <td className="px-3.5 py-2 text-red-300 font-semibold">{issue.missingColumns.join(', ')}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {gstr1Inspection.totalMissingValueCount > gstr1Inspection.missingValueIssues.length && (
                <p className="text-xs text-gray-400 italic">
                  Showing first {gstr1Inspection.missingValueIssues.length} of {gstr1Inspection.totalMissingValueCount} affected rows.
                </p>
              )}
            </div>

            <div className="px-6 py-3.5 border-t border-gray-800 bg-gray-950/70 flex justify-end">
              <button
                type="button"
                onClick={() => setShowMissingValuesModal(false)}
                className="px-5 py-2 rounded-lg bg-red-600 hover:bg-red-500 text-white text-sm font-semibold transition-all"
              >
                Got It, I&apos;ll Fix Excel
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;