import React, { useState } from 'react';
import axios from 'axios';

function App() {
  const [file, setFile] = useState(null);
  const [loading, setLoading] = useState(false);
  const [overallTotal, setOverallTotal] = useState(null);
  const [metrics, setMetrics] = useState({});

  const handleFileChange = (e) => {
    setFile(e.target.files[0]);
  };

  const handleUpload = async () => {
    if (!file) return alert("Please select an Excel or CSV file first.");
    
    const formData = new FormData();
    formData.append('file', file);
    setLoading(true);

    try {
      const response = await axios.post('http://localhost:5000/process-ledger', formData, {
        responseType: 'blob', // Critical for processing down-stream Excel file output binary chunks
      });

      // Extract metadata out of response header streams safely mapped by the node controller backend
      const rawMetrics = response.headers['x-dashboard-metrics'];
      const rawOverall = response.headers['x-overall-count'];

      if (rawMetrics) setMetrics(JSON.parse(rawMetrics));
      if (rawOverall) setOverallTotal(parseInt(rawOverall, 10));

      // Trigger standard browser automatic download context block
      const blob = new Blob([response.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const downloadUrl = window.URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.setAttribute('download', `Missing_Vouchers_Report_${Date.now()}.xlsx`);
      document.body.appendChild(link);
      link.click();
      link.remove();

    } catch (error) {
      console.error("Processing issue detected: ", error);
      alert("Failed processing document file structure.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-gray-50 text-gray-800 p-8">
      <div className="max-w-4xl mx-auto bg-white shadow-md rounded-lg p-6">
        <h1 className="text-2xl font-bold text-blue-600 mb-2">Voucher Gap Analysis Dashboard</h1>
        <p className="text-sm text-gray-500 mb-6">
          Upload your spares ledger sheet. The system reads the starter values, builds numerical ranges, handles alphanumeric codes automatically, and calculates page numbers.
        </p>

        {/* Upload Action Group */}
        <div className="flex items-center gap-4 p-4 border-2 border-dashed border-gray-300 rounded-md mb-6 bg-gray-50">
          <input 
            type="file" 
            accept=".xlsx, .xls, .csv" 
            onChange={handleFileChange}
            className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100"
          />
          <button
            onClick={handleUpload}
            disabled={loading}
            className={`px-6 py-2 rounded-md text-white font-medium shadow ${loading ? 'bg-gray-400 cursor-not-allowed' : 'bg-blue-600 hover:bg-blue-700'}`}
          >
            {loading ? "Processing..." : "Find & Download"}
          </button>
        </div>

        {/* Dynamic Display Panels */}
        {overallTotal !== null && (
          <div className="animate-fadeIn">
            <div className="bg-red-50 border-l-4 border-red-500 p-4 rounded mb-6">
              <div className="flex justify-between items-center">
                <span className="text-red-700 font-semibold text-lg">Total Missing Vouchers Across All Series:</span>
                <span className="text-2xl font-black text-red-600 bg-white px-4 py-1 rounded shadow-sm">{overallTotal}</span>
              </div>
            </div>

            <h3 className="text-lg font-bold text-gray-700 mb-3">Series Statistics Breakdown</h3>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {Object.entries(metrics).map(([colName, data]) => (
                <div key={colName} className="border border-gray-200 rounded-md p-4 bg-white hover:shadow-sm transition">
                  <div className="flex justify-between items-start mb-2">
                    <span className="font-bold text-gray-700 text-base">Column Group: {colName}</span>
                    <span className={`text-xs px-2.5 py-1 rounded-full font-bold ${data.totalMissing > 0 ? 'bg-amber-100 text-amber-800' : 'bg-green-100 text-green-800'}`}>
                      {data.totalMissing} Missing
                    </span>
                  </div>
                  <div className="text-xs text-gray-500">
                    <p><span className="font-semibold text-gray-600">Base Prefix Sequence Starter:</span> {data.starterValue}</p>
                    <p className="mt-1 text-gray-400 italic">*Missing codes align cleanly beneath this series column header within your file download.</p>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

export default App;