
import React, { useState, useEffect, useCallback } from 'react';
import Navigation from './components/Navigation';
import HomePage from './components/HomePage';
import DataSheet from './components/DataSheet';
import Analysis from './components/Analysis';
import CustomerDetails from './components/CustomerDetails';
import { ViewMode, ContractRecord, CustomerDetail } from './types';

const STORAGE_KEY = 'bnpl_dashboard_data';
const BNPL_CUSTOMER_STORAGE_KEY = 'bnpl_customer_details';
const ADVANCE_CUSTOMER_STORAGE_KEY = 'advance_customer_details';

const BNPL_MASTER_URL = 'https://docs.google.com/spreadsheets/d/1vn6sGUOy2STwsFihUUjmdcww0IRZBpXiUMy_9JRgY-A/export?format=csv&gid=352483311';
const ADVANCE_MASTER_URL = 'https://docs.google.com/spreadsheets/d/1vn6sGUOy2STwsFihUUjmdcww0IRZBpXiUMy_9JRgY-A/export?format=csv&gid=1288268905';

const BNPL_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1vn6sGUOy2STwsFihUUjmdcww0IRZBpXiUMy_9JRgY-A/edit?gid=352483311#gid=352483311';
const ADVANCE_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1vn6sGUOy2STwsFihUUjmdcww0IRZBpXiUMy_9JRgY-A/edit?gid=1288268905#gid=1288268905';

const App: React.FC = () => {
  const [data, setData] = useState<ContractRecord[]>([]);
  const [bnplCustomers, setBnplCustomers] = useState<CustomerDetail[]>([]);
  const [advanceCustomers, setAdvanceCustomers] = useState<CustomerDetail[]>([]);
  const [view, setView] = useState<ViewMode>(ViewMode.HOME);

  // Load from localStorage on mount
  useEffect(() => {
    // Load Contracts
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      try {
        const parsed = JSON.parse(saved);
        const hydrated = parsed.map((item: any) => ({
          ...item,
          created_date: item.created_date ? new Date(item.created_date) : null,
          contract_valid_from: item.contract_valid_from ? new Date(item.contract_valid_from) : null,
          contract_valid_to: item.contract_valid_to ? new Date(item.contract_valid_to) : null,
        }));
        setData(hydrated);
        setView(ViewMode.DATA_SHEET);
      } catch (e) {
        console.error("Error loading cached contract data", e);
      }
    }

    // Load BNPL Customers
    const savedBnpl = localStorage.getItem(BNPL_CUSTOMER_STORAGE_KEY);
    if (savedBnpl) {
      try {
        setBnplCustomers(JSON.parse(savedBnpl));
      } catch (e) {
        console.error("Error loading cached BNPL customer data", e);
      }
    }

    // Load Advance Customers
    const savedAdvance = localStorage.getItem(ADVANCE_CUSTOMER_STORAGE_KEY);
    if (savedAdvance) {
      try {
        setAdvanceCustomers(JSON.parse(savedAdvance));
      } catch (e) {
        console.error("Error loading cached advance customer data", e);
      }
    }
  }, []);

  const handleDataLoaded = (newData: ContractRecord[]) => {
    setData(newData);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(newData));
    setView(ViewMode.DATA_SHEET);
  };

  const handleBnplCustomersLoaded = useCallback((newCustomers: CustomerDetail[]) => {
    setBnplCustomers(newCustomers);
    localStorage.setItem(BNPL_CUSTOMER_STORAGE_KEY, JSON.stringify(newCustomers));
  }, []);

  const handleAdvanceCustomersLoaded = useCallback((newCustomers: CustomerDetail[]) => {
    setAdvanceCustomers(newCustomers);
    localStorage.setItem(ADVANCE_CUSTOMER_STORAGE_KEY, JSON.stringify(newCustomers));
  }, []);

  const handleReset = () => {
    setData([]);
    setBnplCustomers([]);
    setAdvanceCustomers([]);
    localStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(BNPL_CUSTOMER_STORAGE_KEY);
    localStorage.removeItem(ADVANCE_CUSTOMER_STORAGE_KEY);
    setView(ViewMode.HOME);
  };

  const renderContent = () => {
    if (view === ViewMode.HOME && data.length === 0) {
      return <HomePage onDataLoaded={handleDataLoaded} />;
    }

    switch (view) {
      case ViewMode.DATA_SHEET:
        return data.length > 0 ? <DataSheet data={data} /> : <HomePage onDataLoaded={handleDataLoaded} />;
      case ViewMode.ANALYSIS:
        return data.length > 0 ? <Analysis data={data} /> : <HomePage onDataLoaded={handleDataLoaded} />;
      case ViewMode.CUSTOMER_DETAILS:
        return (
          <CustomerDetails 
            customers={bnplCustomers} 
            data={data} 
            onCustomersLoaded={handleBnplCustomersLoaded}
            pageTitle="BNPL Customers"
            masterDataUrl={BNPL_MASTER_URL}
            sheetUrl={BNPL_SHEET_URL}
            sheetLabel="BNPL Sheet"
          />
        );
      case ViewMode.ADVANCE_CUSTOMER_DETAILS:
        return (
          <CustomerDetails 
            customers={advanceCustomers} 
            data={data} 
            onCustomersLoaded={handleAdvanceCustomersLoaded}
            pageTitle="Advance Customer"
            masterDataUrl={ADVANCE_MASTER_URL}
            sheetUrl={ADVANCE_SHEET_URL}
            sheetLabel="Advance Customer Sheet"
          />
        );
      case ViewMode.HOME:
      default:
        return <HomePage onDataLoaded={handleDataLoaded} />;
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col">
      <Navigation 
        currentView={view} 
        onViewChange={setView} 
        onReset={handleReset}
      />
      
      <main className="flex-grow max-w-[1600px] mx-auto w-full px-4 sm:px-6 lg:px-8 py-6">
        {renderContent()}
      </main>

      <footer className="bg-white border-t border-gray-200 py-4 text-center text-[10px] text-gray-500 no-print shrink-0">
        <div className="max-w-7xl mx-auto px-4">
          <p className="font-bold text-gray-700 mb-1">Prepared by Kalandi Charan Sahoo, OA, DO, Dhenkanal Postal Division.</p>
          <p>© {new Date().getFullYear()} India Post Contract Management System. Professional Monitoring Dashboard.</p>
        </div>
      </footer>
    </div>
  );
};

export default App;
