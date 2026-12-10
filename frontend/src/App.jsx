import React, { useState, useRef, useEffect } from 'react';
import axios from 'axios';
import { 
  Upload, 
  FileText, 
  CheckCircle2, 
  Download, 
  Loader2, 
  AlertCircle, 
  Award,
  FileCheck,
  RotateCcw
} from 'lucide-react';

const API_BASE_URL = 'http://localhost:8000';

export default function App() {
  const [passportFile, setPassportFile] = useState(null);
  const [jobOfferFile, setJobOfferFile] = useState(null);
  const [isDraggingPassport, setIsDraggingPassport] = useState(false);
  const [isDraggingJobOffer, setIsDraggingJobOffer] = useState(false);
  const [loading, setLoading] = useState(false);
  const [statusMessage, setStatusMessage] = useState('');
  const [error, setError] = useState(null);
  const [resultData, setResultData] = useState(null);

  const timersRef = useRef([]);

  const clearTimers = () => {
    timersRef.current.forEach(clearTimeout);
    timersRef.current = [];
  };

  useEffect(() => {
    return () => {
      clearTimers();
      if (resultData?.downloadUrl) {
        window.URL.revokeObjectURL(resultData.downloadUrl);
      }
    };
  }, [resultData]);

  const handleReset = () => {
    if (resultData?.downloadUrl) {
      window.URL.revokeObjectURL(resultData.downloadUrl);
    }
    setPassportFile(null);
    setJobOfferFile(null);
    setError(null);
    setResultData(null);
    setStatusMessage('');
  };

  const handleFileDrop = (e, setFile, setDragState, allowedTypes) => {
    e.preventDefault();
    setDragState(false);
    const file = e.dataTransfer.files[0];
    if (!file) return;

    const extension = `.${file.name.split('.').pop().toLowerCase()}`;
    if (allowedTypes.includes(extension) || allowedTypes.includes(file.type)) {
      setFile(file);
      setError(null);
    } else {
      setError(`Invalid file type for ${file.name}. Allowed: ${allowedTypes.join(', ')}`);
    }
  };

  const handleGenerate = async (e) => {
    e.preventDefault();
    if (!passportFile || !jobOfferFile) {
      setError('Please upload both the Candidate Passport and the NMDC Job Offer letter.');
      return;
    }

    if (resultData?.downloadUrl) {
      window.URL.revokeObjectURL(resultData.downloadUrl);
    }

    setError(null);
    setLoading(true);
    setResultData(null);
    setStatusMessage('Reading Candidate Passport & Job Offer via Gemini AI...');

    const formData = new FormData();
    formData.append('passport', passportFile);
    formData.append('job_offer', jobOfferFile);

    clearTimers();
    timersRef.current.push(
      setTimeout(() => setStatusMessage('Evaluating Housing Allowance against Corporate Grading Structure...'), 1200),
      setTimeout(() => setStatusMessage('Populating 23-Page NMDC Contract Template...'), 2400)
    );

    try {
      const response = await axios.post(`${API_BASE_URL}/api/generate-contract`, formData, {
        headers: { 'Content-Type': 'multipart/form-data' },
        responseType: 'blob',
      });

      clearTimers();

      const headers = response.headers || {};
      const empName = headers['x-employee-name'] || headers['X-Employee-Name'] || 'Candidate';
      const empGrade = headers['x-employee-grade'] || headers['X-Employee-Grade'] || 'A4';
      const empCat = headers['x-employee-category'] || headers['X-Employee-Category'] || 'Skilled Technicians/Jr Officers/ Sr Admin Support';

      // Save as valid Word Document (.docx)
      const blob = new Blob([response.data], { 
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' 
      });
      const downloadUrl = window.URL.createObjectURL(blob);
      const safeName = empName.replace(/[^a-zA-Z0-9]/g, '_');
      const filename = `NMDC_Employment_Contract_${safeName}.docx`;

      setResultData({
        name: empName,
        grade: empGrade,
        category: empCat,
        downloadUrl: downloadUrl,
        filename: filename
      });

      // Auto-trigger Word file download
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.setAttribute('download', filename);
      document.body.appendChild(link);
      link.click();
      link.parentNode.removeChild(link);

      setStatusMessage('Contract generated and downloaded successfully.');
    } catch (err) {
      clearTimers();
      console.error(err);

      if (err.response?.data instanceof Blob) {
        try {
          const errorText = await err.response.data.text();
          const parsed = JSON.parse(errorText);
          setError(parsed.detail || parsed.message || 'Server processed the request with an error.');
        } catch {
          setError('An error occurred during contract generation. Please verify uploaded documents.');
        }
      } else {
        setError(err.response?.data?.detail || 'An error occurred during contract generation. Ensure backend server is online at port 8000.');
      }
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col font-sans text-slate-800 antialiased">
      {/* Corporate Top Navigation */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-50 shadow-sm">
        <div className="max-w-5xl mx-auto px-6 h-20 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="flex items-center tracking-tight select-none">
              <span className="text-2xl font-black text-[#00283D] tracking-tighter">N</span>
              <span className="text-2xl font-black text-[#00A850] tracking-tighter">M</span>
              <span className="text-2xl font-black text-[#00283D] tracking-tighter">DC</span>
              <div className="ml-3 pl-3 border-l border-slate-300 flex flex-col">
                <span className="text-xs font-black tracking-widest text-[#00283D] uppercase leading-tight">ENERGY</span>
                <span className="text-[10px] font-semibold text-slate-400 tracking-wider">HR DOCUMENT ENGINE</span>
              </div>
            </div>
          </div>
          <div className="flex items-center space-x-3">
            <span className="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-emerald-50 text-[#00A850] border border-emerald-200">
              <span className="w-2 h-2 rounded-full bg-[#00A850] animate-pulse mr-1.5"></span> Engine Online
            </span>
          </div>
        </div>
      </header>

      {/* Main Workspace */}
      <main className="flex-1 max-w-4xl w-full mx-auto p-6 md:p-10">
        <div className="mb-8">
          <h1 className="text-2xl font-extrabold text-[#00283D]">Automated Contract Generator</h1>
          <p className="text-sm text-slate-500 mt-1">
            Upload the candidate's Passport and NMDC Job Offer. The engine extracts candidate parameters, resolves the corporate pay grade, and compiles the standardized 23-page contract.
          </p>
        </div>

        {error && (
          <div className="mb-6 p-4 rounded-xl bg-red-50 border border-red-200 flex items-start space-x-3 text-red-800 text-sm">
            <AlertCircle className="w-5 h-5 flex-shrink-0 text-red-600 mt-0.5" />
            <span className="leading-relaxed">{error}</span>
          </div>
        )}

        {/* Upload Form Card */}
        <form onSubmit={handleGenerate} className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 md:p-8">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
            
            {/* Input 1: Candidate Passport */}
            <div className="flex flex-col">
              <label className="text-xs font-bold uppercase tracking-wider text-[#00283D] mb-2 flex items-center justify-between">
                <span>1. Candidate Passport</span>
                <span className="text-[#00A850] font-normal text-[11px]">* Required</span>
              </label>
              <div 
                onDragOver={(e) => { e.preventDefault(); setIsDraggingPassport(true); }}
                onDragLeave={() => setIsDraggingPassport(false)}
                onDrop={(e) => handleFileDrop(e, setPassportFile, setIsDraggingPassport, ['.pdf', '.png', '.jpg', '.jpeg'])}
                className={`flex-1 min-h-[190px] border-2 border-dashed rounded-xl p-6 flex flex-col items-center justify-center text-center transition-all ${
                  isDraggingPassport
                    ? 'border-[#00A850] bg-emerald-50/50 scale-[0.99]'
                    : passportFile 
                      ? 'border-[#00A850] bg-emerald-50/20' 
                      : 'border-slate-300 hover:border-[#00283D] bg-slate-50/60 hover:bg-white'
                }`}
              >
                <input 
                  type="file" 
                  id="passportInput" 
                  accept=".pdf,.png,.jpg,.jpeg" 
                  className="hidden" 
                  onChange={(e) => {
                    if (e.target.files?.[0]) setPassportFile(e.target.files[0]);
                  }}
                />
                {passportFile ? (
                  <div className="flex flex-col items-center">
                    <FileCheck className="w-10 h-10 text-[#00A850] mb-2" />
                    <p className="text-sm font-bold text-[#00283D] truncate max-w-[220px]">{passportFile.name}</p>
                    <p className="text-xs text-slate-400 mt-0.5">{(passportFile.size / 1024).toFixed(1)} KB</p>
                    <button 
                      type="button" 
                      onClick={() => setPassportFile(null)}
                      className="mt-3 text-xs text-red-600 font-semibold hover:underline"
                    >
                      Change file
                    </button>
                  </div>
                ) : (
                  <label htmlFor="passportInput" className="cursor-pointer flex flex-col items-center w-full h-full justify-center">
                    <Upload className="w-9 h-9 text-slate-400 mb-2" />
                    <span className="text-sm font-bold text-[#00283D]">Upload Passport</span>
                    <span className="text-xs text-slate-400 mt-1">PDF, JPG, or PNG Scan (Drag & Drop)</span>
                  </label>
                )}
              </div>
            </div>

            {/* Input 2: NMDC Job Offer */}
            <div className="flex flex-col">
              <label className="text-xs font-bold uppercase tracking-wider text-[#00283D] mb-2 flex items-center justify-between">
                <span>2. NMDC Job Offer</span>
                <span className="text-[#00A850] font-normal text-[11px]">* Required</span>
              </label>
              <div 
                onDragOver={(e) => { e.preventDefault(); setIsDraggingJobOffer(true); }}
                onDragLeave={() => setIsDraggingJobOffer(false)}
                onDrop={(e) => handleFileDrop(e, setJobOfferFile, setIsDraggingJobOffer, ['.pdf'])}
                className={`flex-1 min-h-[190px] border-2 border-dashed rounded-xl p-6 flex flex-col items-center justify-center text-center transition-all ${
                  isDraggingJobOffer
                    ? 'border-[#00A850] bg-emerald-50/50 scale-[0.99]'
                    : jobOfferFile 
                      ? 'border-[#00A850] bg-emerald-50/20' 
                      : 'border-slate-300 hover:border-[#00283D] bg-slate-50/60 hover:bg-white'
                }`}
              >
                <input 
                  type="file" 
                  id="jobOfferInput" 
                  accept=".pdf" 
                  className="hidden" 
                  onChange={(e) => {
                    if (e.target.files?.[0]) setJobOfferFile(e.target.files[0]);
                  }}
                />
                {jobOfferFile ? (
                  <div className="flex flex-col items-center">
                    <FileCheck className="w-10 h-10 text-[#00A850] mb-2" />
                    <p className="text-sm font-bold text-[#00283D] truncate max-w-[220px]">{jobOfferFile.name}</p>
                    <p className="text-xs text-slate-400 mt-0.5">{(jobOfferFile.size / 1024).toFixed(1)} KB</p>
                    <button 
                      type="button" 
                      onClick={() => setJobOfferFile(null)}
                      className="mt-3 text-xs text-red-600 font-semibold hover:underline"
                    >
                      Change file
                    </button>
                  </div>
                ) : (
                  <label htmlFor="jobOfferInput" className="cursor-pointer flex flex-col items-center w-full h-full justify-center">
                    <FileText className="w-9 h-9 text-slate-400 mb-2" />
                    <span className="text-sm font-bold text-[#00283D]">Upload Job Offer</span>
                    <span className="text-xs text-slate-400 mt-1">Signed Offer PDF with Addendum</span>
                  </label>
                )}
              </div>
            </div>
          </div>

          {/* Action Row */}
          <div className="border-t border-slate-100 pt-6 flex flex-col md:flex-row items-center justify-between gap-4">
            <div className="text-xs text-slate-500">
              {loading ? (
                <div className="flex items-center space-x-2 text-[#00283D] font-semibold">
                  <Loader2 className="w-4 h-4 animate-spin text-[#00A850]" />
                  <span>{statusMessage}</span>
                </div>
              ) : (
                <span>Auto-maps compensation structure to the Corporate Grading Matrix.</span>
              )}
            </div>

            <div className="flex items-center space-x-3 w-full md:w-auto">
              {(passportFile || jobOfferFile || resultData) && !loading && (
                <button
                  type="button"
                  onClick={handleReset}
                  className="px-4 py-3.5 rounded-xl text-xs font-semibold text-slate-600 hover:bg-slate-100 transition-colors flex items-center justify-center space-x-1"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Clear</span>
                </button>
              )}

              <button
                type="submit"
                disabled={loading || !passportFile || !jobOfferFile}
                className={`flex-1 md:flex-none px-8 py-3.5 rounded-xl text-sm font-bold text-white transition-all shadow-sm flex items-center justify-center space-x-2 ${
                  loading || !passportFile || !jobOfferFile
                    ? 'bg-slate-300 cursor-not-allowed'
                    : 'bg-[#00283D] hover:bg-[#003855] active:bg-[#00A850]'
                }`}
              >
                {loading ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    <span>Processing Documents...</span>
                  </>
                ) : (
                  <span>Generate 23-Page Contract</span>
                )}
              </button>
            </div>
          </div>
        </form>

        {/* Verification Summary Card */}
        {resultData && (
          <div className="mt-8 bg-white border-2 border-[#00A850] rounded-2xl p-6 shadow-sm">
            <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-4 border-b border-slate-100 pb-5">
              <div className="flex items-center space-x-3">
                <div className="w-10 h-10 rounded-full bg-emerald-50 flex items-center justify-center border border-emerald-200">
                  <Award className="w-6 h-6 text-[#00A850]" />
                </div>
                <div>
                  <div className="flex items-center space-x-2">
                    <h3 className="text-base font-extrabold text-[#00283D]">
                      {resultData.name} — Grade {resultData.grade}
                    </h3>
                    <span className="px-2 py-0.5 rounded text-[11px] font-bold bg-emerald-100 text-[#00A850]">
                      Verified
                    </span>
                  </div>
                  <p className="text-xs text-slate-500 font-medium mt-0.5">
                    Job Category: <span className="text-slate-800 font-semibold">{resultData.category}</span>
                  </p>
                </div>
              </div>

              <a
                href={resultData.downloadUrl}
                download={resultData.filename}
                className="inline-flex items-center px-4 py-2.5 rounded-xl bg-[#00A850] hover:bg-[#009146] text-white text-xs font-bold shadow-sm space-x-2 transition-colors"
              >
                <Download className="w-4 h-4" />
                <span>Download Contract (.docx)</span>
              </a>
            </div>

            <div className="mt-4 flex items-center space-x-2 text-xs text-slate-500">
              <CheckCircle2 className="w-4 h-4 text-[#00A850]" />
              <span>The bilingual employment contract has been compiled with all extracted fields.</span>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}