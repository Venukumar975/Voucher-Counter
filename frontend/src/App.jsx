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
  const [metrics, setMetrics] = useState({});

// Detects if you're working locally on localhost. If yes, it forces port 5000 automatically.
const API_BASE = window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1'
  ? 'http://localhost:5000'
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
        <div className="grid grid-cols-2 gap-2 p-1.5 bg-gray-950 border border-gray-800 rounded-xl mb-6">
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
      </div>
    </div>
  );
}

export default App;