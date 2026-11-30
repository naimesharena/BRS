export interface BankTx {
  id: string
  source_file: string
  row_num: number
  date: string
  timestamp: string
  value_date: string
  description: string
  party_hint: string
  amount: number
  dc: 'C' | 'D'
  ref_no: string
  branch_info: string
  running_balance: number | null
}

export interface BookDetailLine {
  particulars: string
  debit: number
  credit: number
}

export interface BookTx {
  id: string
  branch: string
  source_file: string
  row_num: number
  date: string
  particulars: string
  vch_type: string
  vch_no: string
  debit: number
  credit: number
  amount: number
  dc: 'C' | 'D'
  book_drcr: 'Dr' | 'Cr'
  details: BookDetailLine[]
}

export interface MatchedPair {
  id: string
  match_type: string
  confidence: string
  date_diff_days: number
  bank_ids: string[]
  book_ids: string[]
  bank_total: number
  book_total: number
  variance: number
  note: string
  created_by: 'auto' | 'manual'
  banks: BankTx[]
  books: BookTx[]
}

export interface Counts {
  total_bank: number
  matched_bank: number
  unmatched_bank: number
  total_book: number
  matched_book: number
  unmatched_book: number
  match_groups: number
  bank_match_pct: number
  book_match_pct: number
}

export interface BrsSummary {
  period: string
  is_all_branches: boolean
  active_branches: string[]
  bank: {
    opening_balance: number
    total_credits: number
    total_debits: number
    closing_balance: number
    tx_count: number
    matched_count: number
    unmatched_count: number
    unmatched_credits: number
    unmatched_debits: number
  }
  book: {
    opening_balance: number
    total_debits: number
    total_credits: number
    closing_balance: number
    tx_count: number
    matched_count: number
    unmatched_count: number
    unmatched_debits: number
    unmatched_credits: number
  }
  bridge: {
    balance_as_per_bank: number
    add_unmatched_book_receipts: number
    less_unmatched_book_payments: number
    less_unmatched_bank_credits: number
    add_unmatched_bank_debits: number
    opening_balance_diff: number
    cross_period_timing_adj: number
    reconciled_book_balance: number
    actual_book_balance: number
    residual_diff: number
  }
  branch_breakdown: Array<{
    branch: string
    file: string
    opening_signed: number
    total_debit: number
    total_credit: number
    closing_signed: number
    tx_count: number
    matched_count: number
    unmatched_count: number
    unmatched_debit: number
    unmatched_credit: number
  }>
  monthly_breakdown: Array<{
    month: string
    bank_count: number
    bank_matched: number
    bank_unmatched: number
    bank_credits: number
    bank_debits: number
    book_count: number
    book_matched: number
    book_unmatched: number
    book_debits: number
    book_credits: number
  }>
}

export interface OverviewResponse {
  counts: Counts
  config: {
    date_window_days: number
    enable_group_matching: boolean
    group_date_window_days: number
  }
  available_months: string[]
  available_branches: string[]
  bank_files: Array<Record<string, any>>
  book_files: Array<Record<string, any>>
  brs: BrsSummary
}

export interface UnmatchedResponse {
  bank: BankTx[]
  book: BookTx[]
  bank_total_c: number
  bank_total_d: number
  book_total_dr: number
  book_total_cr: number
}

export interface MatchedResponse {
  total: number
  offset: number
  limit: number
  items: MatchedPair[]
}
