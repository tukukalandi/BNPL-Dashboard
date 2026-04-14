
import React, { useState, useMemo } from 'react';
import { 
  Package, 
  UserCheck, 
  Timer, 
  AlertCircle, 
  X, 
  Calendar, 
  ArrowLeft, 
  Hash, 
  User, 
  Download, 
  Printer, 
  Building2, 
  CheckCircle2, 
  Briefcase, 
  Users,
  FileText,
  Filter,
  ChevronDown,
  Search
} from 'lucide-react';
import { ContractRecord } from '../types';
import { isExpired } from '../utils/helpers';
import { format, isValid } from 'date-fns';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

interface AnalysisProps {
  data: ContractRecord[];
}

interface ExtendedSummary {
  uniqueCustomers: number;
  totalContracts: number;
  active: number;
  expired: number;
}

type StatusFilter = 'active' | 'expired' | null;

const Analysis: React.FC<AnalysisProps> = ({ data }) => {
  const [filterMode, setFilterMode] = useState<string | null>(null);
  const [filterStatus, setFilterStatus] = useState<StatusFilter>(null);
  const [selectedService, setSelectedService] = useState<string>('');

  const dynamicServiceTypes = useMemo(() => {
    const services = new Set<string>();
    data.forEach(r => {
      if (r.contract_service_name && r.contract_service_name.trim()) {
        services.add(r.contract_service_name.trim());
      }
    });
    return Array.from(services).sort((a, b) => a.localeCompare(b));
  }, [data]);

  const formatDateSafe = (date: any) => {
    if (!date) return 'N/A';
    const d = date instanceof Date ? date : new Date(date);
    if (!isValid(d)) {
       if (typeof date === 'string') return date.substring(0, 10);
       return 'N/A';
    }
    return format(d, 'dd MMM yyyy');
  };

  const getSummary = (modeKey: string): ExtendedSummary => {
    const subset = data.filter(r => {
      const m = (r.contract_mode || '').toUpperCase();
      return m.includes(modeKey.toUpperCase());
    });
    
    const customerIds = new Set(subset.map(r => (r.customer_id || '').trim()).filter(Boolean));
    const contractIds = new Set(subset.map(r => (r.contract_id || '').trim()).filter(Boolean));
    const expiredCount = subset.filter(r => isExpired(r.contract_valid_to)).length;
    
    return {
      uniqueCustomers: customerIds.size,
      totalContracts: contractIds.size,
      active: subset.length - expiredCount,
      expired: expiredCount
    };
  };

  const bnplSummary = useMemo(() => getSummary('BNPL'), [data]);
  const advanceSummary = useMemo(() => getSummary('ADVANCE'), [data]);

  const filteredSubset = useMemo(() => {
    if (!filterMode) return [];
    const searchKey = filterMode.toUpperCase();
    let subset = data.filter(r => (r.contract_mode || '').toUpperCase().includes(searchKey));
    
    if (filterStatus === 'active') {
      subset = subset.filter(r => !isExpired(r.contract_valid_to));
    } else if (filterStatus === 'expired') {
      subset = subset.filter(r => isExpired(r.contract_valid_to));
    }

    if (selectedService) {
      subset = subset.filter(r => 
        (r.contract_service_name || '').toLowerCase() === selectedService.toLowerCase() ||
        (r.contract_service_name || '').toLowerCase().includes(selectedService.toLowerCase())
      );
    }
    
    return subset;
  }, [data, filterMode, filterStatus, selectedService]);

  const handleExportExcel = () => {
    if (!filterMode) return;
    const exportData = filteredSubset.map(r => ({
      'Customer ID': r.customer_id,
      'Contract ID': r.contract_id,
      'Firm Name': r.customer_firm_name,
      'Service Name': r.contract_service_name,
      'Valid From': formatDateSafe(r.contract_valid_from),
      'Valid To': formatDateSafe(r.contract_valid_to),
      'Status': isExpired(r.contract_valid_to) ? 'Expired' : 'Active'
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Details");
    XLSX.writeFile(workbook, `${filterMode.replace(/\s+/g, '_')}_${filterStatus || 'All'}_Details_${format(new Date(), 'yyyyMMdd')}.xlsx`);
  };

  const handleExportPDF = () => {
    if (!filterMode) return;
    const doc = new jsPDF('l', 'mm', 'a4');
    
    // Colorful Header
    doc.setFillColor(212, 27, 44); // #d41b2c
    doc.rect(0, 0, 297, 25, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(22);
    doc.setFont('helvetica', 'bold');
    doc.text('INDIA POST - CONTRACT ANALYSIS REPORT', 14, 16);
    
    doc.setFontSize(10);
    doc.setFont('helvetica', 'normal');
    doc.text(`Report Date: ${format(new Date(), 'dd MMM yyyy')}`, 240, 16);

    // Analysis Info
    doc.setTextColor(50, 50, 50);
    doc.setFontSize(14);
    doc.text(`Analysis Mode: ${filterMode}`, 14, 35);
    doc.setFontSize(11);
    doc.text(`Status Filter: ${filterStatus || 'All'}`, 14, 42);
    doc.text(`Service Filter: ${selectedService || 'All'}`, 14, 48);
    doc.text(`Total Records: ${filteredSubset.length}`, 14, 54);

    const tableRows = filteredSubset.map(r => [
      r.customer_id,
      r.contract_id,
      r.customer_firm_name,
      r.contract_service_name,
      formatDateSafe(r.contract_valid_from),
      formatDateSafe(r.contract_valid_to),
      isExpired(r.contract_valid_to) ? 'EXPIRED' : 'ACTIVE'
    ]);

    autoTable(doc, {
      startY: 60,
      head: [['Customer ID', 'Contract ID', 'Firm Name', 'Service Name', 'Valid From', 'Valid To', 'Status']],
      body: tableRows,
      theme: 'grid',
      headStyles: { fillColor: [212, 27, 44], textColor: 255, fontStyle: 'bold' },
      styles: { fontSize: 9, cellPadding: 4 },
      columnStyles: {
        2: { cellWidth: 50 }, // Firm Name
        3: { cellWidth: 50 }, // Service Name
        6: { halign: 'center', fontStyle: 'bold' }
      },
      didParseCell: (data) => {
        if (data.section === 'body' && data.column.index === 6) {
          if (data.cell.text[0] === 'EXPIRED') {
            data.cell.styles.textColor = [212, 27, 44];
          } else {
            data.cell.styles.textColor = [0, 128, 0];
          }
        }
      }
    });

    doc.save(`${filterMode}_Analysis_Report_${format(new Date(), 'yyyyMMdd')}.pdf`);
  };

  const clearFilters = () => {
    setFilterMode(null);
    setFilterStatus(null);
    setSelectedService('');
  };

  const handleModeClick = (mode: string) => {
    setFilterMode(mode);
    setFilterStatus(null); 
    setSelectedService('');
  };

  const handleStatusClick = (e: React.MouseEvent, mode: string, status: StatusFilter) => {
    e.stopPropagation();
    setFilterMode(mode);
    setFilterStatus(status);
  };

  return (
    <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500">
      <div className="grid grid-cols-1 md:grid-cols-2 gap-8 no-print">
        {/* BNPL Card */}
        <div 
          onClick={() => handleModeClick('BNPL')}
          className={`relative group cursor-pointer rounded-[2.5rem] p-8 border-4 transition-all duration-300 overflow-hidden ${
            filterMode === 'BNPL' 
              ? 'border-[#d41b2c] bg-red-50 ring-8 ring-red-100/50 shadow-red-100' 
              : 'border-red-200 bg-white shadow-xl hover:shadow-2xl hover:-translate-y-2'
          }`}
        >
          <div className="absolute top-0 right-0 w-40 h-40 bg-[#d41b2c]/5 rounded-bl-full transform translate-x-12 -translate-y-12 group-hover:scale-125 transition-transform duration-500"></div>
          
          <div className="flex items-center gap-5 mb-8">
            <div className={`p-5 rounded-3xl transition-all duration-300 border-2 ${filterMode === 'BNPL' ? 'bg-[#d41b2c] text-white border-white shadow-lg shadow-red-200' : 'bg-red-100 text-[#d41b2c] border-red-200'}`}>
              <Package className="w-10 h-10" />
            </div>
            <div>
              <h3 className="text-3xl font-black text-gray-900 tracking-tight">BNPL</h3>
              <p className="text-red-600/70 font-bold text-xs uppercase tracking-widest">Post-Paid Contracts</p>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-5 relative z-10 mb-6">
            <div className="flex flex-col items-center justify-center p-5 bg-white rounded-3xl shadow-sm border-2 border-red-100">
              <Users className="w-6 h-6 text-red-500 mb-2" />
              <div className="text-4xl font-black text-gray-900 leading-none">{bnplSummary.uniqueCustomers}</div>
              <div className="text-[10px] font-black text-gray-400 uppercase tracking-[0.2em] mt-2">Unique Customers</div>
            </div>
            <div className="flex flex-col items-center justify-center p-5 bg-white rounded-3xl shadow-sm border-2 border-red-100">
              <FileText className="w-6 h-6 text-red-500 mb-2" />
              <div className="text-4xl font-black text-gray-900 leading-none">{bnplSummary.totalContracts}</div>
              <div className="text-[10px] font-black text-gray-400 uppercase tracking-[0.2em] mt-2">Total Contracts</div>
            </div>
          </div>

          <div className="flex items-center gap-4 relative z-10">
            <div 
              onClick={(e) => handleStatusClick(e, 'BNPL', 'active')}
              className={`flex-1 flex items-center justify-between px-6 py-3 rounded-2xl border-2 transition-all hover:scale-105 active:scale-95 ${
                filterMode === 'BNPL' && filterStatus === 'active'
                  ? 'bg-green-600 text-white border-green-800 shadow-lg'
                  : 'bg-green-50 text-green-700 border-green-300'
              }`}
            >
              <span className="text-[10px] font-bold uppercase tracking-widest">Active</span>
              <span className={`text-xl font-black ${filterMode === 'BNPL' && filterStatus === 'active' ? 'text-white' : 'text-green-600'}`}>{bnplSummary.active}</span>
            </div>
            <div 
              onClick={(e) => handleStatusClick(e, 'BNPL', 'expired')}
              className={`flex-1 flex items-center justify-between px-6 py-3 rounded-2xl border-2 transition-all hover:scale-105 active:scale-95 ${
                filterMode === 'BNPL' && filterStatus === 'expired'
                  ? 'bg-red-600 text-white border-red-800 shadow-lg'
                  : 'bg-red-50 text-red-700 border-red-300'
              }`}
            >
              <span className="text-[10px] font-bold uppercase tracking-widest">Expired</span>
              <span className={`text-xl font-black ${filterMode === 'BNPL' && filterStatus === 'expired' ? 'text-white' : 'text-red-600'}`}>{bnplSummary.expired}</span>
            </div>
          </div>
        </div>

        {/* Advance Card */}
        <div 
          onClick={() => handleModeClick('Advance Customer')}
          className={`relative group cursor-pointer rounded-[2.5rem] p-8 border-4 transition-all duration-300 overflow-hidden ${
            filterMode === 'Advance Customer' 
              ? 'border-indigo-600 bg-indigo-50 ring-8 ring-indigo-100/50 shadow-indigo-100' 
              : 'border-indigo-200 bg-white shadow-xl hover:shadow-2xl hover:-translate-y-2'
          }`}
        >
          <div className="absolute top-0 right-0 w-40 h-40 bg-indigo-600/5 rounded-bl-full transform translate-x-12 -translate-y-12 group-hover:scale-125 transition-transform duration-500"></div>

          <div className="flex items-center gap-5 mb-8">
            <div className={`p-5 rounded-3xl transition-all duration-300 border-2 ${filterMode === 'Advance Customer' ? 'bg-indigo-600 text-white border-white shadow-lg shadow-indigo-200' : 'bg-indigo-100 text-indigo-600 border-indigo-200'}`}>
              <UserCheck className="w-10 h-10" />
            </div>
            <div>
              <h3 className="text-3xl font-black text-gray-900 tracking-tight">Advance</h3>
              <p className="text-indigo-600/70 font-bold text-xs uppercase tracking-widest">Pre-Paid Contracts</p>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-5 relative z-10 mb-6">
            <div className="flex flex-col items-center justify-center p-5 bg-white rounded-3xl shadow-sm border-2 border-indigo-100">
              <Users className="w-6 h-6 text-indigo-500 mb-2" />
              <div className="text-4xl font-black text-gray-900 leading-none">{advanceSummary.uniqueCustomers}</div>
              <div className="text-[10px] font-black text-gray-400 uppercase tracking-[0.2em] mt-2">Unique Customers</div>
            </div>
            <div className="flex flex-col items-center justify-center p-5 bg-white rounded-3xl shadow-sm border-2 border-indigo-100">
              <FileText className="w-6 h-6 text-indigo-500 mb-2" />
              <div className="text-4xl font-black text-gray-900 leading-none">{advanceSummary.totalContracts}</div>
              <div className="text-[10px] font-black text-gray-400 uppercase tracking-[0.2em] mt-2">Total Contracts</div>
            </div>
          </div>

          <div className="flex items-center gap-4 relative z-10">
            <div 
              onClick={(e) => handleStatusClick(e, 'Advance Customer', 'active')}
              className={`flex-1 flex items-center justify-between px-6 py-3 rounded-2xl border-2 transition-all hover:scale-105 active:scale-95 ${
                filterMode === 'Advance Customer' && filterStatus === 'active'
                  ? 'bg-green-600 text-white border-green-800 shadow-lg'
                  : 'bg-green-50 text-green-700 border-green-300'
              }`}
            >
              <span className="text-[10px] font-bold uppercase tracking-widest">Active</span>
              <span className={`text-xl font-black ${filterMode === 'Advance Customer' && filterStatus === 'active' ? 'text-white' : 'text-green-600'}`}>{advanceSummary.active}</span>
            </div>
            <div 
              onClick={(e) => handleStatusClick(e, 'Advance Customer', 'expired')}
              className={`flex-1 flex items-center justify-between px-6 py-3 rounded-2xl border-2 transition-all hover:scale-105 active:scale-95 ${
                filterMode === 'Advance Customer' && filterStatus === 'expired'
                  ? 'bg-red-600 text-white border-red-800 shadow-lg'
                  : 'bg-red-50 text-red-700 border-red-300'
              }`}
            >
              <span className="text-[10px] font-bold uppercase tracking-widest">Expired</span>
              <span className={`text-xl font-black ${filterMode === 'Advance Customer' && filterStatus === 'expired' ? 'text-white' : 'text-red-600'}`}>{advanceSummary.expired}</span>
            </div>
          </div>
        </div>
      </div>

      {filterMode && (
        <div className="bg-white rounded-[2.5rem] shadow-2xl border-4 border-gray-200 overflow-hidden animate-in fade-in zoom-in-95 duration-300 print:shadow-none print:border-0">
          <div className="bg-gray-50/50 px-8 py-8 flex flex-col xl:flex-row xl:items-center justify-between gap-6 border-b-4 border-gray-200 no-print">
            <div className="flex items-center gap-4">
              <button 
                onClick={clearFilters}
                className="p-3 hover:bg-white hover:shadow-md rounded-2xl border-2 border-gray-300 transition-all group"
              >
                <ArrowLeft className="w-6 h-6 text-gray-600 group-hover:-translate-x-1 transition-transform" />
              </button>
              <div>
                <h4 className="text-2xl font-black text-gray-900 flex items-center gap-3">
                  {filterMode} Analysis
                  {filterStatus && (
                    <span className={`px-4 py-1 rounded-full text-xs font-black uppercase tracking-widest border-2 ${
                      filterStatus === 'active' ? 'bg-green-100 text-green-700 border-green-200' : 'bg-red-100 text-red-700 border-red-200'
                    }`}>
                      {filterStatus} Only
                    </span>
                  )}
                </h4>
                <p className="text-sm text-gray-500 font-medium">Monitoring {filteredSubset.length} individual contracts</p>
              </div>
            </div>

            <div className="flex flex-col sm:flex-row items-center gap-4">
              <div className="relative w-full sm:w-80 group">
                <div className="absolute left-4 top-1/2 -translate-y-1/2 text-indigo-500 z-10">
                  <Search className="w-4 h-4" />
                </div>
                <input 
                  type="text"
                  list="services-list"
                  placeholder="Search Service (e.g. Speed Post)"
                  value={selectedService}
                  onChange={(e) => setSelectedService(e.target.value)}
                  className="w-full pl-11 pr-10 py-3.5 bg-white border-2 border-indigo-200 rounded-2xl focus:border-indigo-600 focus:ring-4 focus:ring-indigo-50 outline-none transition-all font-bold text-sm text-gray-900 shadow-sm placeholder:text-gray-300"
                />
                <datalist id="services-list">
                  {dynamicServiceTypes.map(service => (
                    <option key={service} value={service} />
                  ))}
                </datalist>
                <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-indigo-300 pointer-events-none group-hover:text-indigo-500 transition-colors" />
                {selectedService && (
                  <button 
                    onClick={() => setSelectedService('')}
                    className="absolute right-10 top-1/2 -translate-y-1/2 p-1 hover:bg-indigo-50 text-indigo-400 rounded-lg"
                  >
                    <X className="w-4 h-4" />
                  </button>
                )}
              </div>

              <div className="flex items-center gap-3">
                <button 
                  onClick={handleExportExcel}
                  className="flex items-center gap-2 px-6 py-3.5 bg-green-600 text-white rounded-2xl hover:bg-green-700 active:scale-95 transition-all font-bold text-sm shadow-lg shadow-green-100 border-2 border-green-800"
                >
                  <Download className="w-4 h-4" /> Export
                </button>
                <button 
                  onClick={handleExportPDF}
                  className="flex items-center gap-2 px-6 py-3.5 bg-gray-900 text-white rounded-2xl hover:bg-black active:scale-95 transition-all font-bold text-sm shadow-lg shadow-gray-100 border-2 border-black"
                >
                  <FileText className="w-4 h-4" /> PDF
                </button>
              </div>
            </div>
          </div>
          
          <div className="max-h-[calc(100vh-420px)] overflow-auto">
            <table className="w-full text-left">
              <thead className="sticky top-0 z-10 shadow-sm">
                <tr className="border-b-2 border-gray-200 bg-gray-100 text-gray-600 font-black text-[10px] uppercase tracking-[0.2em]">
                  <th className="px-8 py-5 bg-blue-100/40 text-blue-800 border-r-2 border-white whitespace-nowrap">Customer ID</th>
                  <th className="px-8 py-5 bg-indigo-100/40 text-indigo-800 border-r-2 border-white whitespace-nowrap">Contract ID</th>
                  <th className="px-8 py-5 bg-amber-100/40 text-amber-800 border-r-2 border-white whitespace-nowrap">Firm Name</th>
                  <th className="px-8 py-5 bg-fuchsia-100/40 text-fuchsia-800 border-r-2 border-white whitespace-nowrap">Service</th>
                  <th className="px-8 py-5 bg-teal-100/40 text-teal-800 border-r-2 border-white whitespace-nowrap">Valid From</th>
                  <th className="px-8 py-5 bg-slate-100/40 whitespace-nowrap">Status / Valid To</th>
                </tr>
              </thead>
              <tbody className="divide-y-2 divide-gray-100">
                {filteredSubset.map((r, i) => {
                  const expired = isExpired(r.contract_valid_to);
                  return (
                    <tr key={`${r.contract_id}-${i}`} className="hover:bg-gray-50/80 transition-all group">
                      <td className="px-8 py-5 text-sm font-bold text-blue-700 bg-blue-50/10 group-hover:bg-blue-50/30 transition-colors">
                        <div className="flex items-center gap-2">
                          <User className="w-4 h-4 text-blue-400 no-print" />
                          {r.customer_id || 'N/A'}
                        </div>
                      </td>
                      <td className="px-8 py-5 text-sm font-bold text-indigo-700 bg-indigo-50/10 group-hover:bg-indigo-50/30 transition-colors">
                        <div className="flex items-center gap-2">
                          <Hash className="w-4 h-4 text-indigo-400 no-print" />
                          {r.contract_id || 'N/A'}
                        </div>
                      </td>
                      <td className="px-8 py-5 text-sm text-amber-900 font-extrabold italic bg-amber-50/10 group-hover:bg-amber-50/30 transition-colors">
                        <div className="flex items-start gap-2 min-w-[200px]">
                          <Building2 className="w-4 h-4 text-amber-500 no-print shrink-0 mt-0.5" />
                          <span>{r.customer_firm_name || 'N/A'}</span>
                        </div>
                      </td>
                      <td className="px-8 py-5 text-sm text-fuchsia-900 font-bold bg-fuchsia-50/10 group-hover:bg-fuchsia-50/30 transition-colors">
                        <div className="flex items-start gap-2 min-w-[150px]">
                          <Briefcase className="w-4 h-4 text-fuchsia-500 no-print shrink-0 mt-0.5" />
                          <span>{r.contract_service_name || 'N/A'}</span>
                        </div>
                      </td>
                      <td className="px-8 py-5 text-sm text-teal-800 bg-teal-50/10 group-hover:bg-teal-50/30 transition-colors font-semibold">
                        <div className="flex items-center gap-2">
                          <Calendar className="w-4 h-4 text-teal-500 no-print" />
                          {formatDateSafe(r.contract_valid_from)}
                        </div>
                      </td>
                      <td className="px-8 py-5">
                        <div className={`inline-flex items-center gap-3 px-5 py-2.5 rounded-2xl text-[11px] font-black shadow-sm uppercase tracking-tighter border-2 ${
                          expired 
                            ? 'bg-red-600 text-white border-red-800 ring-4 ring-red-100' 
                            : 'bg-green-600 text-white border-green-800 ring-4 ring-green-100'
                        }`}>
                          {expired ? <Timer className="w-4 h-4" /> : <CheckCircle2 className="w-4 h-4" />}
                          <div className="flex flex-col leading-none">
                            <span className="text-[8px] opacity-75 mb-0.5">{expired ? 'Expired On' : 'Valid Until'}</span>
                            <span className="text-xs">{formatDateSafe(r.contract_valid_to)}</span>
                          </div>
                        </div>
                      </td>
                    </tr>
                  );
                })}
                {filteredSubset.length === 0 && (
                  <tr>
                    <td colSpan={6} className="px-8 py-20 text-center">
                      <div className="flex flex-col items-center gap-4 text-gray-400">
                        <Filter className="w-12 h-12 opacity-20" />
                        <p className="font-bold uppercase tracking-[0.2em] text-xs">No records found matching "{selectedService || 'filters'}"</p>
                        <button 
                          onClick={() => setSelectedService('')}
                          className="mt-2 text-indigo-600 font-black text-[10px] uppercase underline hover:text-indigo-900"
                        >
                          Show all services
                        </button>
                      </div>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};

export default Analysis;
