
import { format, isBefore, differenceInDays, parse, isValid } from 'date-fns';
import * as XLSX from 'xlsx';
import { ContractRecord } from '../types';

export const parseDate = (dateStr: any): Date | null => {
  if (dateStr === null || dateStr === undefined || String(dateStr).trim() === '') return null;
  
  // 1. If it's already a Date object
  if (dateStr instanceof Date) return isValid(dateStr) ? dateStr : null;
  
  // 2. Handle numeric dates from Excel (Date Codes)
  if (typeof dateStr === 'number') {
    try {
      const excelDate = XLSX.SSF.parse_date_code(dateStr);
      const d = new Date(excelDate.y, excelDate.m - 1, excelDate.d);
      return isValid(d) ? d : null;
    } catch (e) {
      return null;
    }
  }

  const rawStr = String(dateStr).trim();

  // 3. Check for ISO 8601 strings (e.g., 2025-12-31T17:34:17.485024Z)
  const isoAttempt = new Date(rawStr);
  if (isValid(isoAttempt)) return isoAttempt;

  // 4. Try parsing common local formats
  const cleaned = rawStr.replace(/\./g, '-').replace(/\//g, '-');
  const formats = [
    'dd-MM-yyyy', 
    'yyyy-MM-dd', 
    'MM-dd-yyyy', 
    'dd-MM-yy', 
    'yy-MM-dd',
    'd-M-yyyy',
    'M-d-yyyy'
  ];
  
  for (const f of formats) {
    try {
      const parsed = parse(cleaned, f, new Date());
      if (isValid(parsed)) return parsed;
    } catch (e) {
      continue;
    }
  }
  
  return null;
};

export const getStatusColor = (validTo: Date | null): string => {
  if (!validTo || !isValid(validTo)) return '';
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  if (isBefore(validTo, today)) return 'bg-red-50 text-red-700 font-medium';
  const daysDiff = differenceInDays(validTo, today);
  if (daysDiff >= 0 && daysDiff <= 30) return 'text-red-600 font-bold bg-yellow-50';
  return '';
};

export const isExpired = (validTo: Date | null): boolean => {
  if (!validTo || !isValid(validTo)) return false;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return isBefore(validTo, today);
};

export const cleanNumeric = (val: any): number => {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val || String(val).trim() === '') return 0;
  const cleaned = String(val).replace(/[^0-9.-]+/g, '');
  const parsed = parseFloat(cleaned);
  return isNaN(parsed) ? 0 : parsed;
};

/**
 * Normalizes strings by removing non-breaking spaces, trimming, 
 * and collapsing multiple internal spaces into one.
 */
export const normalizeString = (str: any): string => {
  if (!str) return '';
  return String(str)
    .replace(/\u00A0/g, ' ') // Replace non-breaking spaces
    .replace(/\s+/g, ' ')    // Collapse multiple spaces
    .trim();
};

export const mapExcelToRecord = (row: any[]): ContractRecord => {
  // Normalize Mode string for consistency
  let rawMode = String(row[4] || '').trim().toUpperCase();
  let normalizedMode = String(row[4] || '').trim();
  
  if (rawMode.includes('BNPL')) {
    normalizedMode = 'BNPL';
  } else if (rawMode.includes('ADVANCE')) {
    normalizedMode = 'Advance Customer';
  }

  return {
    contract_id: normalizeString(row[0]),
    customer_id: normalizeString(row[1]),
    customer_firm_name: normalizeString(row[2]),
    contract_balance: cleanNumeric(row[3]),
    contract_mode: normalizedMode,
    contract_service_name: normalizeString(row[5]),
    contract_creation_stage: normalizeString(row[6]),
    created_date: parseDate(row[7]),
    contract_status: normalizeString(row[8]),
    contract_valid_from: parseDate(row[9]),
    contract_valid_to: parseDate(row[10]),
    remarks: normalizeString(row[11]),
    gstin_number: normalizeString(row[12]),
    is_naf: normalizeString(row[13]),
    circle_office_id: normalizeString(row[14])
  };
};
