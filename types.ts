
export interface ContractRecord {
  contract_id: string; // Col A
  customer_id: string; // Col B
  customer_firm_name: string; // Col C
  contract_balance: number; // Col D
  contract_mode: 'BNPL' | 'Advance Customer' | string; // Col E
  contract_service_name: string; // Col F
  contract_creation_stage: string; // Col G
  created_date: Date | null; // Col H
  contract_status: string; // Col I
  contract_valid_from: Date | null; // Col J
  contract_valid_to: Date | null; // Col K
  remarks: string; // Col L
  gstin_number: string; // Col M
  is_naf: string; // Col N
  circle_office_id: string; // Col O
}

export interface CustomerDetail {
  sl_no: string;            // Col 0
  customer_id: string;      // Col 1
  contract_id: string;      // Col 2
  name: string;             // Col 3
  address: string;          // Col 5
  booking_office: string;   // Col 4
  district: string;         // Col 8
  contact_no: string;       // Col 10
  email: string;            // Col 11
  // Joined fields from main data
  service_type?: string;
  valid_from?: Date | null;
  valid_to?: Date | null;
  status?: string;
}

export enum ViewMode {
  HOME = 'home',
  DATA_SHEET = 'data_sheet',
  ANALYSIS = 'analysis',
  CUSTOMER_DETAILS = 'customer_details',
  ADVANCE_CUSTOMER_DETAILS = 'advance_customer_details'
}

export interface SummaryData {
  total: number;
  active: number;
  expired: number;
}
