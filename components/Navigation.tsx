
import React from 'react';
import { LayoutDashboard, Table, BarChart3, Home, UsersRound, UserCheck } from 'lucide-react';
import { ViewMode } from '../types';

interface NavigationProps {
  currentView: ViewMode;
  onViewChange: (view: ViewMode) => void;
  onReset: () => void;
}

const Navigation: React.FC<NavigationProps> = ({ currentView, onViewChange, onReset }) => {
  return (
    <header className="sticky top-0 z-50 shadow-xl no-print">
      {/* 1st Bar: Branding/Identity Bar */}
      <div className="bg-white border-b border-gray-200 py-2 sm:py-3">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 flex items-center justify-between">
          {/* Left: Emblem */}
          <div className="flex items-center gap-3 sm:gap-4">
            <img 
              src="https://upload.wikimedia.org/wikipedia/commons/5/55/Emblem_of_India.svg" 
              alt="Emblem of India" 
              className="h-10 sm:h-14 w-auto"
              referrerPolicy="no-referrer"
            />
            <div className="hidden sm:block h-10 w-px bg-gray-200 mx-2"></div>
            <div 
              className="flex flex-col cursor-pointer group" 
              onClick={onReset}
            >
              <h1 className="font-black text-lg sm:text-2xl text-[#d41b2c] leading-tight tracking-tighter">
                BNPL DASHBOARD
              </h1>
              <p className="text-[8px] sm:text-[10px] font-bold text-gray-500 uppercase tracking-[0.2em]">
                Dhenkanal Postal Division
              </p>
            </div>
          </div>

          {/* Right: India Post Logo */}
          <div className="flex items-center gap-4">
            <img 
              src="https://upload.wikimedia.org/wikipedia/en/3/32/India_Post.svg" 
              alt="India Post Logo" 
              className="h-8 sm:h-12 w-auto"
              referrerPolicy="no-referrer"
            />
          </div>
        </div>
      </div>

      {/* 2nd Bar: Navigation Bar */}
      <nav className="bg-[#d41b2c] border-b-4 border-[#b01624]">
        <div className="max-w-7xl mx-auto px-2 sm:px-6 lg:px-8">
          <div className="flex items-center justify-start sm:justify-center overflow-x-auto no-scrollbar py-2 sm:py-3 gap-1 sm:gap-2">
            {[
              { mode: ViewMode.HOME, label: 'Home', icon: Home },
              { mode: ViewMode.DATA_SHEET, label: 'Data Sheet', icon: Table },
              { mode: ViewMode.ANALYSIS, label: 'Analysis', icon: BarChart3 },
              { mode: ViewMode.CUSTOMER_DETAILS, label: 'BNPL Customers', icon: UsersRound },
              { mode: ViewMode.ADVANCE_CUSTOMER_DETAILS, label: 'Advance Customer', icon: UserCheck },
            ].map((item) => (
              <button
                key={item.mode}
                onClick={() => onViewChange(item.mode)}
                className={`flex items-center gap-1.5 sm:gap-2 px-3 sm:px-5 py-2 sm:py-2.5 rounded-xl text-[9px] sm:text-xs font-black uppercase tracking-wider transition-all whitespace-nowrap border-2 ${
                  currentView === item.mode 
                    ? 'bg-white text-[#d41b2c] border-white shadow-lg scale-105' 
                    : 'bg-transparent text-white border-white/20 hover:bg-white/10 hover:border-white/40'
                }`}
              >
                <item.icon className="w-3.5 h-3.5 sm:w-4 h-4" />
                <span>{item.label}</span>
              </button>
            ))}
          </div>
        </div>
      </nav>
      
      {/* Decorative Accent */}
      <div className="h-1 bg-[#fbd914]"></div>
    </header>
  );
};

export default Navigation;
