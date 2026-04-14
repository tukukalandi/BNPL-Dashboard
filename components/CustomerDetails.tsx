
import React, { useState, useMemo, useEffect, useCallback } from 'react';
import { RefreshCw, Search, UsersRound, Phone, Mail, MapPin, Building2, Hash, User, Download, FileText, Loader2, AlertCircle, Info, ListOrdered, Calendar, ShieldCheck, ShieldAlert, Briefcase, Map as MapIcon, Landmark, Printer, ChevronDown, X, ExternalLink } from 'lucide-react';
import { CustomerDetail, ContractRecord } from '../types';
import * as XLSX from 'xlsx';
import { format, isValid } from 'date-fns';
import { isExpired } from '../utils/helpers';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

interface CustomerDetailsProps {
  customers: CustomerDetail[];
  data: ContractRecord[];
  onCustomersLoaded: (data: CustomerDetail[]) => void;
  pageTitle: string;
  masterDataUrl: string;
  sheetUrl: string;
  sheetLabel: string;
}

const CustomerDetails: React.FC<CustomerDetailsProps> = ({ 
  customers, 
  data, 
  onCustomersLoaded, 
  pageTitle, 
  masterDataUrl,
  sheetUrl,
  sheetLabel
}) => {
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [search, setSearch] = useState('');
  const [searchDistrict, setSearchDistrict] = useState('');
  const [searchOffice, setSearchOffice] = useState('');

  const handleSync = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const response = await fetch(masterDataUrl);
      if (!response.ok) throw new Error("Failed to sync with master database. Please check connection.");
      
      const csvText = await response.text();
      const workbook = XLSX.read(csvText, { type: 'string' });
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

      if (!jsonData || jsonData.length < 2) {
        throw new Error("Master database returned empty or invalid data.");
      }

      const mapped: CustomerDetail[] = jsonData.slice(1)
        .filter(row => row && row.length >= 4 && (row[1] || row[3])) 
        .map(row => ({
          sl_no: String(row[0] || '').trim(),
          customer_id: String(row[1] || '').trim(),
          contract_id: String(row[2] || '').trim(),
          name: String(row[3] || '').trim(),
          address: String(row[5] || '').trim(),
          booking_office: String(row[4] || '').trim(),
          district: String(row[8] || '').trim(),
          contact_no: String(row[10] || '').trim(),
          email: String(row[11] || '').trim(),
        }));

      onCustomersLoaded(mapped);
    } catch (err: any) {
      setError(err.message || "An error occurred during synchronization.");
    } finally {
      setLoading(false);
    }
  }, [masterDataUrl, onCustomersLoaded]);

  // Auto-sync on mount or when masterDataUrl changes
  useEffect(() => {
    handleSync();
  }, [handleSync]);

  const formatDateSafe = (date: any) => {
    if (!date) return 'N/A';
    const d = date instanceof Date ? date : new Date(date);
    if (!isValid(d)) return 'N/A';
    return format(d, 'dd-MM-yyyy');
  };

  const contractLookup = useMemo(() => {
    const mapLookup = new Map<string, ContractRecord>();
    data.forEach(record => {
      if (record.contract_id) {
        mapLookup.set(record.contract_id.trim().toUpperCase(), record);
      }
    });
    return mapLookup;
  }, [data]);

  // Extract unique booking offices for the dropdown
  const uniqueOffices = useMemo(() => {
    const offices = new Set<string>();
    customers.forEach(c => {
      if (c.booking_office && c.booking_office.trim()) {
        offices.add(c.booking_office.trim().toUpperCase());
      }
    });
    return Array.from(offices).sort();
  }, [customers]);

  const enrichedAndFilteredCustomers = useMemo(() => {
    return customers
      .map(cust => {
        const match = contractLookup.get(cust.contract_id.trim().toUpperCase());
        return {
          ...cust,
          service_type: match?.contract_service_name || 'N/A',
          valid_from: match?.contract_valid_from || null,
          valid_to: match?.contract_valid_to || null,
          status: match ? (isExpired(match.contract_valid_to) ? 'Expired' : 'Active') : 'N/A'
        };
      })
      .filter(c => {
        const matchesGeneral = 
          c.customer_id.toLowerCase().includes(search.toLowerCase()) ||
          c.contract_id.toLowerCase().includes(search.toLowerCase()) ||
          c.name.toLowerCase().includes(search.toLowerCase()) ||
          c.sl_no.toLowerCase().includes(search.toLowerCase()) ||
          (c.service_type || '').toLowerCase().includes(search.toLowerCase());

        const matchesDistrict = searchDistrict === '' || c.district.toUpperCase() === searchDistrict;
        const matchesOffice = searchOffice === '' || c.booking_office.toUpperCase() === searchOffice;

        return matchesGeneral && matchesDistrict && matchesOffice;
      });
  }, [customers, contractLookup, search, searchDistrict, searchOffice]);

  const handleExportExcel = () => {
    const exportData = enrichedAndFilteredCustomers.map(r => ({
      'Sl No': r.sl_no,
      'Customer ID': r.customer_id,
      'Contract ID': r.contract_id,
      'Customer Name': r.name,
      'District': r.district,
      'Booking Office': r.booking_office,
      'Service Type': r.service_type,
      'Status': r.status,
      'Valid From': formatDateSafe(r.valid_from),
      'Valid To': formatDateSafe(r.valid_to),
      'Contact No': r.contact_no,
      'Email': r.email,
      'Address': r.address
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Customers");
    XLSX.writeFile(workbook, `${pageTitle.replace(/\s+/g, '_')}_Report_${format(new Date(), 'yyyyMMdd')}.xlsx`);
  };

  const handleExportPDF = () => {
    const doc = new jsPDF('l', 'mm', 'a3');
    
    doc.setFillColor(212, 27, 44);
    doc.rect(0, 0, 420, 25, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(24);
    doc.setFont('helvetica', 'bold');
    doc.text(`India Post - ${pageTitle} Report`, 14, 16);
    
    doc.setFontSize(10);
    doc.setFont('helvetica', 'normal');
    doc.text(`Generated: ${format(new Date(), 'dd-MM-yyyy HH:mm')}`, 370, 16);

    const tableRows = enrichedAndFilteredCustomers.map(r => [
      r.sl_no,
      r.customer_id,
      r.name,
      r.district,
      r.booking_office,
      r.service_type || 'N/A',
      r.status || 'N/A',
      formatDateSafe(r.valid_from),
      formatDateSafe(r.valid_to),
      r.contact_no
    ]);

    autoTable(doc, {
      startY: 35,
      head: [['Sl', 'Cust ID', 'Name', 'District', 'Office', 'Service', 'Status', 'From', 'To', 'Contact']],
      body: tableRows,
      theme: 'grid',
      headStyles: { fillColor: [212, 27, 44], textColor: 255, fontStyle: 'bold' },
      styles: { fontSize: 9, cellPadding: 3 },
      columnStyles: {
        2: { cellWidth: 50 }, 
        5: { cellWidth: 40 }, 
      }
    });

    doc.save(`${pageTitle.replace(/\s+/g, '_')}_Report.pdf`);
  };

  const handleBrowserPrint = () => {
    window.print();
  };

  const resetFilters = () => {
    setSearch('');
    setSearchDistrict('');
    setSearchOffice('');
  };

  return (
    <div className="flex flex-col animate-in fade-in duration-700">
      {/* Header & Controls Section */}
      <div className="bg-white p-6 rounded-t-3xl shadow-xl border-x-2 border-t-2 border-gray-200 flex flex-col gap-6 no-print shrink-0 z-10">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-6">
          <div className="flex items-center gap-4">
            <div className="p-3 bg-[#d41b2c] rounded-2xl shadow-lg shadow-red-100 border-2 border-red-700">
               <UsersRound className="w-8 h-8 text-white" />
            </div>
            <div>
              <h2 className="text-3xl font-black text-gray-900 tracking-tight">{pageTitle}</h2>
              <div className="flex items-center gap-3">
                <p className="text-gray-500 font-medium flex items-center gap-1.5">
                  <Info className="w-4 h-4" />
                  Found <span className="text-[#d41b2c] font-bold">{enrichedAndFilteredCustomers.length}</span> matching accounts
                </p>
                {(search || searchDistrict || searchOffice) && (
                  <button 
                    onClick={resetFilters}
                    className="flex items-center gap-1 px-2 py-0.5 bg-gray-100 hover:bg-gray-200 text-gray-600 rounded-md text-[10px] font-bold transition-all"
                  >
                    <X className="w-3 h-3" /> Reset Filters
                  </button>
                )}
              </div>
            </div>
          </div>
          
          <div className="flex flex-wrap items-center gap-3">
            <button 
              onClick={handleExportExcel}
              title="Download as Excel"
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-5 py-3 bg-green-600 text-white rounded-2xl hover:bg-green-700 active:scale-95 transition-all font-bold text-sm shadow-md border-2 border-green-800"
            >
              <Download className="w-4 h-4" /> Excel
            </button>
            <button 
              onClick={handleExportPDF}
              title="Download as PDF"
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-5 py-3 bg-gray-900 text-white rounded-2xl hover:bg-black active:scale-95 transition-all font-bold text-sm shadow-md border-2 border-black"
            >
              <FileText className="w-4 h-4" /> PDF
            </button>
            <button 
              onClick={handleBrowserPrint}
              title="Print Page"
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-5 py-3 bg-blue-600 text-white rounded-2xl hover:bg-blue-700 active:scale-95 transition-all font-bold text-sm shadow-md border-2 border-blue-800"
            >
              <Printer className="w-4 h-4" /> Print
            </button>
            <button 
              onClick={handleSync}
              disabled={loading}
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-6 py-3 bg-indigo-600 text-white rounded-2xl hover:bg-indigo-700 active:scale-95 transition-all font-black text-sm shadow-md border-2 border-indigo-800 disabled:opacity-50"
            >
              {loading ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCw className="w-4 h-4" />}
              SYNC MASTER
            </button>
            <a 
              href={sheetUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="flex-1 sm:flex-none flex items-center justify-center gap-2 px-6 py-3 bg-amber-500 text-white rounded-2xl hover:bg-amber-600 active:scale-95 transition-all font-black text-sm shadow-md border-2 border-amber-700"
            >
              <ExternalLink className="w-4 h-4" />
              {sheetLabel}
            </a>
          </div>
        </div>

        {/* Search Matrix with Clearly Visible Dropdowns */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div className="relative">
            <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400 w-4 h-4" />
            <input 
              type="text"
              placeholder="Search ID, Name, Service..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              className="w-full pl-11 pr-4 py-3.5 rounded-xl border-2 border-gray-100 focus:ring-4 focus:ring-red-50 focus:border-[#d41b2c] outline-none transition-all shadow-sm font-medium text-sm"
            />
          </div>
          
          <div className="relative group">
            <MapIcon className="absolute left-4 top-1/2 -translate-y-1/2 text-teal-600 w-4 h-4 z-10" />
            <select 
              value={searchDistrict}
              onChange={(e) => setSearchDistrict(e.target.value)}
              className="w-full pl-11 pr-10 py-3.5 rounded-xl border-2 border-teal-200 focus:ring-4 focus:ring-teal-50 focus:border-teal-500 outline-none transition-all shadow-sm font-bold text-sm appearance-none bg-white cursor-pointer text-teal-900"
            >
              <option value="" className="text-gray-400">--- Select District ---</option>
              <option value="ANGUL">Angul</option>
              <option value="DHENKANAL">Dhenkanal</option>
            </select>
            <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-teal-400 pointer-events-none group-hover:text-teal-600 transition-colors" />
          </div>

          <div className="relative group">
            <Landmark className="absolute left-4 top-1/2 -translate-y-1/2 text-violet-600 w-4 h-4 z-10" />
            <select 
              value={searchOffice}
              onChange={(e) => setSearchOffice(e.target.value)}
              className="w-full pl-11 pr-10 py-3.5 rounded-xl border-2 border-violet-200 focus:ring-4 focus:ring-violet-50 focus:border-violet-500 outline-none transition-all shadow-sm font-bold text-sm appearance-none bg-white cursor-pointer text-violet-900"
            >
              <option value="" className="text-gray-400">--- Select Booking Office ---</option>
              {uniqueOffices.map(office => (
                <option key={office} value={office}>{office}</option>
              ))}
            </select>
            <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-violet-400 pointer-events-none group-hover:text-violet-600 transition-colors" />
          </div>
        </div>
      </div>

      {/* Main Table Container with Fixed Scrollbars Always Accessible */}
      <div className="bg-white rounded-b-3xl shadow-2xl border-x-2 border-b-2 border-gray-200 flex flex-col min-h-0 relative">
        <div className="max-h-[calc(100vh-380px)] overflow-auto scrollbar-thin scrollbar-thumb-gray-300 scrollbar-track-gray-50">
          <table className="w-full text-left border-collapse table-auto min-w-[1600px]">
            <thead className="sticky top-0 z-20 shadow-sm">
              <tr className="bg-gray-100 text-gray-600 font-black text-[9px] uppercase tracking-[0.1em] border-b-2 border-white">
                <th className="px-4 py-5 bg-slate-200/95 text-slate-800 border-r-2 border-white sticky left-0 z-30">Sl No</th>
                <th className="px-4 py-5 bg-blue-100/95 text-blue-800 border-r-2 border-white whitespace-nowrap">Customer ID</th>
                <th className="px-4 py-5 bg-indigo-100/95 text-indigo-800 border-r-2 border-white whitespace-nowrap">Contract ID</th>
                <th className="px-4 py-5 bg-amber-100/95 text-amber-800 border-r-2 border-white whitespace-nowrap">Customer Name</th>
                <th className="px-4 py-5 bg-slate-100/95 text-slate-800 border-r-2 border-white whitespace-nowrap">Address</th>
                <th className="px-4 py-5 bg-violet-100/95 text-violet-800 border-r-2 border-white whitespace-nowrap">Office</th>
                <th className="px-4 py-5 bg-teal-100/95 text-teal-800 border-r-2 border-white whitespace-nowrap">District</th>
                <th className="px-4 py-5 bg-rose-100/95 text-rose-800 border-r-2 border-white whitespace-nowrap">Contact</th>
                <th className="px-4 py-5 bg-emerald-100/95 text-emerald-800 border-r-2 border-white whitespace-nowrap">eMail</th>
                <th className="px-4 py-5 bg-fuchsia-100/95 text-fuchsia-800 border-r-2 border-white whitespace-nowrap">Service Type</th>
                <th className="px-4 py-5 bg-cyan-100/95 text-cyan-800 border-r-2 border-white whitespace-nowrap">Valid From</th>
                <th className="px-4 py-5 bg-sky-100/95 text-sky-800 border-r-2 border-white whitespace-nowrap">Valid To</th>
                <th className="px-4 py-5 bg-zinc-200/95 text-zinc-800 whitespace-nowrap">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y-2 divide-gray-100 font-medium bg-white">
              {enrichedAndFilteredCustomers.map((cust, idx) => (
                <tr key={`${cust.customer_id}-${idx}`} className="group hover:bg-gray-50/80 transition-all">
                  <td className="px-4 py-4 text-xs font-black text-slate-500 bg-slate-50 group-hover:bg-slate-100 text-center sticky left-0 z-10 border-r border-gray-100 shadow-[2px_0_5px_rgba(0,0,0,0.05)]">
                    {cust.sl_no}
                  </td>
                  <td className="px-4 py-4 text-xs font-bold text-blue-700 bg-blue-50/5 group-hover:bg-blue-50/20">
                    {cust.customer_id}
                  </td>
                  <td className="px-4 py-4 text-xs font-bold text-indigo-700 bg-indigo-50/5 group-hover:bg-indigo-50/20">
                    {cust.contract_id}
                  </td>
                  <td className="px-4 py-4 text-xs text-amber-900 font-extrabold italic bg-amber-50/5 group-hover:bg-amber-50/20 whitespace-nowrap">
                    {cust.name}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-slate-600 max-w-[200px]">
                    <span className="line-clamp-1" title={cust.address}>{cust.address}</span>
                  </td>
                  <td className="px-4 py-4 text-[10px] font-bold text-violet-800 whitespace-nowrap">
                    {cust.booking_office}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-teal-800 font-semibold whitespace-nowrap">
                    {cust.district}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-rose-800 font-bold whitespace-nowrap">
                    {cust.contact_no}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-emerald-800 font-medium truncate max-w-[150px]" title={cust.email}>
                    {cust.email}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-fuchsia-900 font-black bg-fuchsia-50/10 group-hover:bg-fuchsia-50/30">
                    <div className="flex items-center gap-1.5 whitespace-nowrap">
                      {cust.service_type !== 'N/A' && <Briefcase className="w-3 h-3 text-fuchsia-400" />}
                      {cust.service_type}
                    </div>
                  </td>
                  <td className="px-4 py-4 text-[10px] text-cyan-800 font-semibold bg-cyan-50/10 group-hover:bg-cyan-50/30 whitespace-nowrap">
                    {formatDateSafe(cust.valid_from)}
                  </td>
                  <td className="px-4 py-4 text-[10px] text-sky-800 font-black bg-sky-50/10 group-hover:bg-sky-50/30 whitespace-nowrap">
                    {formatDateSafe(cust.valid_to)}
                  </td>
                  <td className="px-4 py-4">
                    {cust.status === 'Active' ? (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 bg-green-100 text-green-700 rounded-full text-[9px] font-black border border-green-300">
                        <ShieldCheck className="w-2.5 h-2.5" /> ACTIVE
                      </span>
                    ) : cust.status === 'Expired' ? (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 bg-red-100 text-red-700 rounded-full text-[9px] font-black border border-red-300">
                        <ShieldAlert className="w-2.5 h-2.5" /> EXPIRED
                      </span>
                    ) : (
                      <span className="text-gray-400 text-[9px] font-bold uppercase">Unlinked</span>
                    )}
                  </td>
                </tr>
              ))}
              {loading && (
                <tr>
                  <td colSpan={13} className="px-8 py-32 text-center bg-gray-50/10">
                    <div className="flex flex-col items-center gap-4 text-indigo-600">
                      <Loader2 className="w-12 h-12 animate-spin opacity-50" />
                      <p className="font-black text-xs uppercase tracking-[0.3em] animate-pulse">Synchronizing Master Data...</p>
                    </div>
                  </td>
                </tr>
              )}
              {enrichedAndFilteredCustomers.length === 0 && !loading && (
                <tr>
                  <td colSpan={13} className="px-8 py-32 text-center bg-gray-50/30">
                    <div className="flex flex-col items-center gap-4 text-gray-300">
                      <Search className="w-16 h-16 opacity-30" />
                      <p className="font-black text-xl tracking-widest uppercase">No Matching Records Found</p>
                      <p className="text-sm font-medium">Try adjusting your filters or sync with the master database.</p>
                    </div>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Contract link hint - Only visible if data is missing */}
      {data.length === 0 && (
        <div className="mt-4 flex items-center gap-3 bg-amber-50 text-amber-800 p-3 rounded-xl border-2 border-amber-200 animate-in slide-in-from-top-2 no-print shrink-0">
          <AlertCircle className="w-4 h-4 shrink-0" />
          <p className="font-bold text-[10px] uppercase tracking-tight">
            Note: Service, Validity, and Status details require you to upload the main contract sheet on the Home page.
          </p>
        </div>
      )}
    </div>
  );
};

export default CustomerDetails;
