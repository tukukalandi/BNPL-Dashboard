
import React, { useState, useMemo } from 'react';
import { Search, ArrowUpDown, Calendar, AlertTriangle, Briefcase, Hash, User, Download, Printer, Building2, CheckCircle2, Wallet, Info, FileText } from 'lucide-react';
import { ContractRecord } from '../types';
import { format, isValid } from 'date-fns';
import { isExpired } from '../utils/helpers';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

interface DataSheetProps {
  data: ContractRecord[];
}

const DataSheet: React.FC<DataSheetProps> = ({ data }) => {
  const [search, setSearch] = useState('');
  const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>('asc');

  const formatDateSafe = (date: any) => {
    if (!date) return 'N/A';
    const d = date instanceof Date ? date : new Date(date);
    if (!isValid(d)) {
       if (typeof date === 'string') return date.substring(0, 10);
       return 'N/A';
    }
    return format(d, 'dd-MM-yyyy');
  };

  const filteredData = useMemo(() => {
    let result = data.filter(record => 
      record.customer_id.toLowerCase().includes(search.toLowerCase()) ||
      record.contract_id.toLowerCase().includes(search.toLowerCase()) ||
      record.customer_firm_name.toLowerCase().includes(search.toLowerCase()) ||
      record.contract_service_name.toLowerCase().includes(search.toLowerCase()) ||
      record.contract_mode.toLowerCase().includes(search.toLowerCase())
    );

    result.sort((a, b) => {
      const dateA = a.contract_valid_to?.getTime() || 0;
      const dateB = b.contract_valid_to?.getTime() || 0;
      return sortOrder === 'asc' ? dateA - dateB : dateB - dateA;
    });

    return result;
  }, [data, search, sortOrder]);

  const toggleSort = () => setSortOrder(prev => prev === 'asc' ? 'desc' : 'asc');

  const handleExportExcel = () => {
    const exportData = filteredData.map(r => ({
      'Contract ID': r.contract_id,
      'Customer ID': r.customer_id,
      'Firm Name': r.customer_firm_name,
      'Mode': r.contract_mode,
      'Service Name': r.contract_service_name,
      'Status': isExpired(r.contract_valid_to) ? 'Expired' : 'Active',
      'Valid From': formatDateSafe(r.contract_valid_from),
      'Valid To': formatDateSafe(r.contract_valid_to),
      'Balance': r.contract_balance
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Contracts");
    XLSX.writeFile(workbook, `Dhenkanal_Postal_Division_Contract_Report_${format(new Date(), 'yyyyMMdd')}.xlsx`);
  };

  const handleExportPDF = () => {
    const doc = new jsPDF('l', 'mm', 'a4');
    
    // Header styling
    doc.setFillColor(212, 27, 44); // Official Red
    doc.rect(0, 0, 297, 25, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(22);
    doc.setFont('helvetica', 'bold');
    doc.text('Dhenkanal Postal Division Contract Report', 14, 16);
    
    doc.setFontSize(10);
    doc.setFont('helvetica', 'normal');
    doc.text(`Generated on: ${format(new Date(), 'dd MMM yyyy HH:mm')}`, 240, 16);

    // Meta section
    doc.setTextColor(50, 50, 50);
    doc.setFontSize(12);
    doc.text(`Search Query: ${search || 'None'}`, 14, 35);
    doc.text(`Total Records: ${filteredData.length}`, 14, 42);

    const tableRows = filteredData.map(r => [
      r.contract_id,
      r.customer_id,
      r.customer_firm_name,
      r.contract_mode,
      r.contract_service_name,
      isExpired(r.contract_valid_to) ? 'EXPIRED' : 'ACTIVE',
      formatDateSafe(r.contract_valid_from),
      formatDateSafe(r.contract_valid_to),
      `Rs. ${r.contract_balance.toLocaleString('en-IN')}`
    ]);

    autoTable(doc, {
      startY: 50,
      head: [['Contract ID', 'Customer ID', 'Firm Name', 'Mode', 'Service', 'Status', 'From', 'To', 'Balance']],
      body: tableRows,
      theme: 'grid',
      headStyles: { fillColor: [212, 27, 44], textColor: 255, fontStyle: 'bold', halign: 'center' },
      styles: { fontSize: 8, cellPadding: 3 },
      columnStyles: {
        2: { cellWidth: 40 }, // Firm Name
        4: { cellWidth: 40 }, // Service
        8: { halign: 'right' } // Balance
      },
      didParseCell: (data) => {
        if (data.section === 'body' && data.column.index === 5) {
          if (data.cell.text[0] === 'EXPIRED') {
            data.cell.styles.textColor = [212, 27, 44];
            data.cell.styles.fontStyle = 'bold';
          } else {
            data.cell.styles.textColor = [0, 128, 0];
            data.cell.styles.fontStyle = 'bold';
          }
        }
      }
    });

    doc.save(`Dhenkanal_Postal_Division_Contract_Report_${format(new Date(), 'yyyyMMdd')}.pdf`);
  };

  return (
    <div className="space-y-6 animate-in fade-in duration-700 flex flex-col">
      <div className="bg-white p-8 rounded-3xl shadow-xl border-2 border-gray-200 flex flex-col lg:flex-row lg:items-center justify-between gap-6 no-print shrink-0">
        <div className="flex items-center gap-4">
          <div className="p-3 bg-[#d41b2c] rounded-2xl shadow-lg shadow-red-100 border-2 border-red-700">
             <Hash className="w-8 h-8 text-white" />
          </div>
          <div>
            <h2 className="text-3xl font-black text-gray-900 tracking-tight">Dhenkanal Postal Division Contract Report</h2>
            <p className="text-gray-500 font-medium flex items-center gap-1.5">
              <Info className="w-4 h-4" />
              Showing <span className="text-[#d41b2c] font-bold">{filteredData.length}</span> curated records
            </p>
          </div>
        </div>
        
        <div className="flex flex-col sm:flex-row items-center gap-4">
          <div className="relative w-full sm:w-72">
            <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400 w-5 h-5" />
            <input 
              type="text"
              placeholder="Search anything..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              className="w-full pl-12 pr-4 py-3.5 rounded-2xl border-2 border-gray-200 focus:ring-4 focus:ring-red-50 focus:border-[#d41b2c] outline-none transition-all shadow-sm font-medium"
            />
          </div>
          <div className="flex items-center gap-3 w-full sm:w-auto">
            <button 
              onClick={handleExportExcel}
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-6 py-3.5 bg-green-600 text-white rounded-2xl hover:bg-green-700 active:scale-95 transition-all font-bold text-sm shadow-lg shadow-green-100 border-2 border-green-800"
            >
              <Download className="w-4 h-4" /> Excel
            </button>
            <button 
              onClick={handleExportPDF}
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-6 py-3.5 bg-gray-900 text-white rounded-2xl hover:bg-black active:scale-95 transition-all font-bold text-sm shadow-lg shadow-gray-100 border-2 border-black"
            >
              <FileText className="w-4 h-4" /> PDF
            </button>
          </div>
        </div>
      </div>

      <div className="bg-white rounded-[2rem] shadow-2xl border-2 border-gray-200 overflow-hidden print:border-0 print:shadow-none">
        <div className="max-h-[calc(100vh-350px)] overflow-auto relative">
          <table className="w-full text-left border-collapse table-auto">
            <thead className="sticky top-0 z-20 shadow-sm">
              <tr className="bg-gray-100 text-gray-600 font-black text-[10px] uppercase tracking-[0.15em] border-b-2 border-white">
                <th className="px-5 py-5 bg-blue-100/90 text-blue-800 border-r-2 border-white whitespace-nowrap">Contract ID</th>
                <th className="px-5 py-5 bg-indigo-100/90 text-indigo-800 border-r-2 border-white whitespace-nowrap">Customer ID</th>
                <th className="px-5 py-5 bg-amber-100/90 text-amber-800 border-r-2 border-white whitespace-nowrap">Firm Name</th>
                <th className="px-5 py-5 bg-violet-100/90 text-violet-800 border-r-2 border-white whitespace-nowrap">Mode</th>
                <th className="px-5 py-5 bg-fuchsia-100/90 text-fuchsia-800 border-r-2 border-white whitespace-nowrap">Service</th>
                <th className="px-5 py-5 bg-gray-200/90 text-gray-700 border-r-2 border-white no-print">Status</th>
                <th className="px-5 py-5 bg-teal-100/90 text-teal-800 border-r-2 border-white whitespace-nowrap">Valid From</th>
                <th className="px-5 py-5 bg-slate-100/90 text-slate-800 border-r-2 border-white whitespace-nowrap">
                  <button onClick={toggleSort} className="flex items-center gap-2 hover:text-[#d41b2c] no-print transition-colors">
                    Valid To <ArrowUpDown className="w-3.5 h-3.5" />
                  </button>
                  <span className="hidden print:inline">Valid To</span>
                </th>
                <th className="px-5 py-5 bg-emerald-100/90 text-emerald-800 text-right">Balance</th>
              </tr>
            </thead>
            <tbody className="divide-y-2 divide-gray-100 font-medium bg-white">
              {filteredData.map((record, idx) => {
                const isRecExpired = isExpired(record.contract_valid_to);
                return (
                  <tr key={`${record.contract_id}-${idx}`} className="group hover:bg-gray-50/50 transition-all duration-200">
                    <td className="px-5 py-4 text-sm font-bold text-blue-700 bg-blue-50/20 group-hover:bg-blue-50/40 transition-colors">
                      <div className="flex items-center gap-2">
                        <Hash className="w-3.5 h-3.5 text-blue-400 no-print" />
                        {record.contract_id || 'N/A'}
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm font-bold text-indigo-700 bg-indigo-50/20 group-hover:bg-indigo-50/40 transition-colors">
                      <div className="flex items-center gap-2">
                        <User className="w-3.5 h-3.5 text-indigo-400 no-print" />
                        {record.customer_id || 'N/A'}
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm text-amber-900 font-extrabold italic bg-amber-50/20 group-hover:bg-amber-50/40 transition-colors">
                      <div className="flex items-start gap-2 min-w-[200px]">
                        <Building2 className="w-3.5 h-3.5 text-amber-500 no-print shrink-0 mt-0.5" />
                        <span>{record.customer_firm_name || 'Unknown'}</span>
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm bg-violet-50/20 group-hover:bg-violet-50/40 transition-colors">
                      <span className={`px-2.5 py-1 rounded-lg text-[10px] font-black uppercase tracking-tighter border-2 ${
                        record.contract_mode?.toUpperCase().includes('BNPL') 
                          ? 'bg-blue-600 text-white border-blue-800 ring-2 ring-blue-100' 
                          : 'bg-indigo-600 text-white border-indigo-800 ring-2 ring-indigo-100'
                      }`}>
                        {record.contract_mode || 'N/A'}
                      </span>
                    </td>
                    <td className="px-5 py-4 text-sm text-fuchsia-800 font-bold bg-fuchsia-50/20 group-hover:bg-fuchsia-50/40 transition-colors">
                      <div className="flex items-start gap-2 min-w-[150px]">
                        <Briefcase className="w-3.5 h-3.5 text-fuchsia-400 shrink-0 no-print mt-0.5" />
                        <span>{record.contract_service_name || '-'}</span>
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm no-print bg-gray-50/10 group-hover:bg-gray-50/30">
                      {isRecExpired ? (
                        <span className="inline-flex items-center gap-1.5 px-3 py-1 bg-red-100 text-red-700 rounded-full text-xs font-bold ring-2 ring-red-200 border-2 border-red-300">
                           <AlertTriangle className="w-3.5 h-3.5" /> Expired
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1.5 px-3 py-1 bg-green-100 text-green-700 rounded-full text-xs font-bold ring-2 ring-green-200 border-2 border-green-300">
                           <CheckCircle2 className="w-3.5 h-3.5" /> Active
                        </span>
                      )}
                    </td>
                    <td className="px-5 py-4 text-sm text-teal-800 font-semibold bg-teal-50/20 group-hover:bg-teal-50/40 transition-colors whitespace-nowrap">
                      <div className="flex items-center gap-2">
                        <Calendar className="w-3.5 h-3.5 text-teal-400 no-print" />
                        {formatDateSafe(record.contract_valid_from)}
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm bg-slate-50/20 group-hover:bg-slate-50/40 transition-colors whitespace-nowrap">
                      <div className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-xl font-black text-[11px] shadow-sm tracking-tight border-2 ${
                        isRecExpired 
                          ? 'bg-red-600 text-white border-red-800 ring-2 ring-red-100' 
                          : 'bg-slate-700 text-white border-slate-900'
                      }`}>
                        <Calendar className="w-3 h-3 no-print" />
                        {formatDateSafe(record.contract_valid_to)}
                      </div>
                    </td>
                    <td className="px-5 py-4 text-sm font-black text-right whitespace-nowrap bg-emerald-50/20 group-hover:bg-emerald-50/40 transition-colors text-emerald-900">
                      <div className="flex items-center justify-end gap-1.5">
                        <Wallet className="w-3.5 h-3.5 text-emerald-500 no-print" />
                        ₹{(record.contract_balance || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

export default DataSheet;
