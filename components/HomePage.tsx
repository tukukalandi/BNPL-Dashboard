
import React, { useRef, useState } from 'react';
import { FileUp, Link, Loader2, AlertCircle, Sparkles, Globe, Cloud, Zap } from 'lucide-react';
import * as XLSX from 'xlsx';
import { mapExcelToRecord } from '../utils/helpers';
import { ContractRecord } from '../types';

interface HomePageProps {
  onDataLoaded: (data: ContractRecord[]) => void;
}

const HomePage: React.FC<HomePageProps> = ({ onDataLoaded }) => {
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  // Box starts blank as requested
  const [gsLink, setGsLink] = useState('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const OFFICIAL_SHEET_LINK = 'https://docs.google.com/spreadsheets/d/1vn6sGUOy2STwsFihUUjmdcww0IRZBpXiUMy_9JRgY-A/edit?gid=1533312281#gid=1533312281';

  const processFile = (file: File) => {
    setLoading(true);
    setError(null);
    
    const reader = new FileReader();
    
    reader.onload = (e) => {
      try {
        const arrayBuffer = e.target?.result;
        if (!arrayBuffer) throw new Error("Could not read file contents.");

        const data = new Uint8Array(arrayBuffer as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const jsonData: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

        if (!jsonData || jsonData.length < 2) {
          throw new Error("The file appears to be empty or missing data rows.");
        }

        const records = jsonData
          .slice(1) 
          .filter(row => row && row.length > 0 && (row[0] || row[1])) 
          .map(mapExcelToRecord);

        if (records.length === 0) {
          throw new Error("No valid contract records found in the file.");
        }

        onDataLoaded(records);
      } catch (err: any) {
        console.error("Excel Parsing Error:", err);
        setError(err.message || "Failed to parse file. Please ensure it follows the correct format.");
      } finally {
        setLoading(false);
      }
    };

    reader.onerror = () => {
      setError("File reading failed. Please try again.");
      setLoading(false);
    };

    reader.readAsArrayBuffer(file);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      processFile(file);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleGoogleSheetLoad = async () => {
    if (!gsLink) return;
    setLoading(true);
    setError(null);
    try {
      const sheetIdMatch = gsLink.match(/\/d\/([a-zA-Z0-9-_]+)/);
      if (!sheetIdMatch) throw new Error("Invalid Google Sheet link. Please provide a full 'Edit' or 'Share' link.");
      
      const sheetId = sheetIdMatch[1];
      const gidMatch = gsLink.match(/[#&?]gid=([0-9]+)/);
      const gid = gidMatch ? gidMatch[1] : '0';
      
      const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=csv&gid=${gid}`;
      
      const response = await fetch(csvUrl);
      if (!response.ok) throw new Error("Failed to fetch Google Sheet. Ensure it is set to 'Anyone with the link can view'.");
      
      const csvText = await response.text();
      
      const workbook = XLSX.read(csvText, { type: 'string', cellDates: true });
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
      
      const records = jsonData
        .slice(1)
        .filter(row => row && row.length > 0 && (row[0] || row[1]))
        .map(mapExcelToRecord);

      if (records.length === 0) {
        throw new Error("No valid contract records found in this sheet.");
      }

      onDataLoaded(records);
    } catch (err: any) {
      setError(err.message || "Could not fetch data. Ensure the Google Sheet is public and the link is correct.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="relative flex flex-col items-center justify-center min-h-[85vh] px-4 py-12 overflow-hidden">
      {/* Decorative background elements */}
      <div className="absolute top-0 -left-20 w-96 h-96 bg-red-100 rounded-full mix-blend-multiply filter blur-3xl opacity-30 animate-blob"></div>
      <div className="absolute -bottom-20 -right-20 w-96 h-96 bg-indigo-100 rounded-full mix-blend-multiply filter blur-3xl opacity-30 animate-blob animation-delay-2000"></div>

      <div className="relative z-10 text-center mb-16 space-y-4">
        <div className="inline-flex items-center gap-2 px-6 py-2 bg-gradient-to-r from-red-600 to-red-800 text-white text-xs font-black uppercase tracking-[0.4em] rounded-full shadow-xl shadow-red-200 border-2 border-white animate-in slide-in-from-top-4 duration-500">
          <Sparkles className="w-4 h-4" />
          India Post Official
        </div>
        <h1 className="text-6xl md:text-7xl font-black text-gray-900 tracking-tighter leading-none animate-in fade-in zoom-in-95 duration-700">
          BNPL <span className="text-[#d41b2c]">DASH</span>BOARD
        </h1>
        <p className="text-xl text-gray-500 max-w-2xl mx-auto font-medium leading-relaxed italic">
          High-performance analytics for modern postal contract management.
        </p>
      </div>

      <div className="relative z-10 grid grid-cols-1 md:grid-cols-2 gap-10 w-full max-w-6xl">
        {/* Local Upload Card - RED THEME */}
        <div 
          onClick={() => fileInputRef.current?.click()}
          className="group relative bg-white border-2 border-red-600 rounded-[3rem] p-12 flex flex-col items-center gap-8 cursor-pointer hover:-translate-y-4 transition-all duration-500 shadow-2xl hover:shadow-red-200/50"
        >
          <div className="absolute top-4 right-8 text-red-50 opacity-20 group-hover:opacity-40 transition-opacity">
            <FileUp className="w-32 h-32" />
          </div>
          
          <div className="relative p-8 bg-gradient-to-br from-red-500 to-red-700 rounded-[2.5rem] shadow-2xl shadow-red-200 border-4 border-white group-hover:scale-110 transition-transform duration-500">
            <FileUp className="w-14 h-14 text-white" />
          </div>
          
          <div className="text-center">
            <h3 className="text-3xl font-black text-gray-900 mb-2">Local Data</h3>
            <p className="text-red-600 font-bold uppercase text-[10px] tracking-[0.2em] mb-4">Offline Excel Processor</p>
            <p className="text-gray-500 font-medium text-sm leading-relaxed max-w-[240px]">
              Drag and drop your .xlsx files for instant validation and analysis.
            </p>
          </div>

          <div className="w-full mt-4">
            <div className="py-4 bg-red-50 text-red-700 rounded-2xl font-black text-sm text-center border-2 border-red-200 group-hover:bg-red-600 group-hover:border-red-600 group-hover:text-white transition-all duration-300">
              UPLOAD SPREADSHEET
            </div>
          </div>

          <input 
            type="file" 
            ref={fileInputRef} 
            onChange={handleFileUpload} 
            accept=".xlsx,.xls,.csv" 
            className="hidden" 
          />
        </div>

        {/* Cloud Sync Card - INDIGO/BLUE THEME */}
        <div className="group relative bg-white border-2 border-indigo-600 rounded-[3rem] p-12 flex flex-col items-center gap-8 hover:-translate-y-4 transition-all duration-500 shadow-2xl hover:shadow-indigo-200/50">
          <div className="absolute top-4 right-8 text-indigo-50 opacity-20 group-hover:opacity-40 transition-opacity">
            <Globe className="w-32 h-32" />
          </div>

          <div className="relative p-8 bg-gradient-to-br from-indigo-500 to-indigo-700 rounded-[2.5rem] shadow-2xl shadow-indigo-200 border-4 border-white group-hover:scale-110 transition-transform duration-500">
            <Cloud className="w-14 h-14 text-white" />
          </div>

          <div className="text-center w-full">
            <h3 className="text-3xl font-black text-gray-900 mb-2">Cloud Sync</h3>
            <p className="text-indigo-600 font-bold uppercase text-[10px] tracking-[0.2em] mb-4">Live Google Sheets Link</p>
            
            <div className="space-y-4 w-full">
              <div className="relative">
                <Link className="absolute left-4 top-1/2 -translate-y-1/2 w-5 h-5 text-indigo-600" />
                <input 
                  type="text" 
                  placeholder="Paste public sheet URL..."
                  value={gsLink}
                  autoComplete="off"
                  onClick={(e) => e.stopPropagation()}
                  onChange={(e) => setGsLink(e.target.value)}
                  className="w-full pl-12 pr-6 py-4 rounded-2xl border-2 border-indigo-200 bg-white focus:border-indigo-600 focus:ring-4 focus:ring-indigo-100 outline-none transition-all font-bold text-sm text-gray-900 placeholder:text-gray-300"
                />
              </div>

              {/* Quick Helper Button to 'attach' the specific link */}
              <button 
                onClick={(e) => { e.stopPropagation(); setGsLink(OFFICIAL_SHEET_LINK); }}
                className="flex items-center gap-2 px-4 py-2 bg-indigo-50 border-2 border-indigo-100 text-indigo-700 text-[10px] font-black uppercase tracking-widest rounded-xl hover:bg-indigo-600 hover:text-white hover:border-indigo-600 transition-all mx-auto shadow-sm"
              >
                <Zap className="w-3 h-3" /> Use Official Postal Sheet
              </button>

              <button 
                onClick={(e) => { e.stopPropagation(); handleGoogleSheetLoad(); }}
                disabled={!gsLink || loading}
                className="w-full py-4 bg-indigo-600 text-white font-black rounded-2xl border-2 border-indigo-700 hover:bg-indigo-900 disabled:opacity-50 transition-all duration-300 flex items-center justify-center gap-3 shadow-lg shadow-indigo-100 active:scale-95"
              >
                {loading ? <Loader2 className="w-6 h-6 animate-spin" /> : 'FETCH FROM CLOUD'}
              </button>
            </div>
          </div>
        </div>
      </div>

      {loading && (
        <div className="mt-16 flex flex-col items-center gap-6 p-8 bg-white border-2 border-gray-100 rounded-[2rem] shadow-lg animate-in zoom-in-95">
          <div className="flex gap-2">
            <div className="w-3 h-3 bg-red-600 rounded-full animate-bounce"></div>
            <div className="w-3 h-3 bg-indigo-600 rounded-full animate-bounce [animation-delay:0.2s]"></div>
            <div className="w-3 h-3 bg-amber-500 rounded-full animate-bounce [animation-delay:0.4s]"></div>
          </div>
          <div className="text-gray-900 font-black tracking-[0.3em] text-xs uppercase text-center">
            Synchronizing Secure Database...
          </div>
        </div>
      )}

      {error && (
        <div className="mt-12 flex items-center gap-4 text-red-700 bg-red-50 px-10 py-5 rounded-[2rem] border-2 border-red-600 shadow-xl animate-in zoom-in-95">
          <AlertCircle className="w-6 h-6 shrink-0" />
          <span className="font-black text-xs uppercase tracking-wider">{error}</span>
        </div>
      )}
    </div>
  );
};

export default HomePage;
