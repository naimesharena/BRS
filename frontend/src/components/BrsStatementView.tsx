import React from 'react'
import { CheckCircle2, AlertTriangle, Building2, Landmark, ArrowRight } from 'lucide-react'
import type { BrsSummary } from '../types'
import { formatINR, formatMonthLabel, formatSignedDrCr } from '../utils/format'

interface Props {
  brs: BrsSummary
  onSelectMonth: (month: string) => void
}

export const BrsStatementView: React.FC<Props> = ({ brs, onSelectMonth }) => {
  const { bank, book, bridge, branch_breakdown, monthly_breakdown } = brs
  const isBalanced = Math.abs(bridge.residual_diff) < 0.01

  return (
    <div className="space-y-6">
      {/* Side-by-Side Bank vs Book Ledger Summary Cards */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
        {/* AS PER BANK */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between">
            <div className="flex items-center gap-2.5">
              <Landmark className="w-4 h-4 text-sky-400" />
              <span className="font-semibold text-sm tracking-wide">AS PER BANK STATEMENT</span>
            </div>
            <span className="text-xs text-slate-300">{bank.tx_count.toLocaleString('en-IN')} entries</span>
          </div>
          <div className="p-5 space-y-3 text-sm">
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">Opening Balance</span>
              <span className="font-semibold tabular-nums text-slate-900">{formatINR(bank.opening_balance)}</span>
            </div>
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">(+) Total Credits / Deposits (C)</span>
              <span className="font-medium tabular-nums text-emerald-700">{formatINR(bank.total_credits)}</span>
            </div>
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">(-) Total Debits / Withdrawals (D)</span>
              <span className="font-medium tabular-nums text-rose-700">{formatINR(bank.total_debits)}</span>
            </div>
            <div className="flex justify-between pt-2">
              <span className="font-semibold text-slate-900">Closing Balance (As per Bank)</span>
              <span className="font-bold text-base tabular-nums text-slate-900">{formatINR(bank.closing_balance)}</span>
            </div>
            <div className="mt-3 pt-3 border-t border-slate-100 grid grid-cols-2 gap-3 text-xs">
              <div className="bg-amber-50 border border-amber-200/70 rounded-lg px-3 py-2">
                <div className="text-amber-700 font-medium">Unmatched Bank Credits</div>
                <div className="font-bold text-amber-950 tabular-nums mt-0.5">{formatINR(bank.unmatched_credits)}</div>
              </div>
              <div className="bg-amber-50 border border-amber-200/70 rounded-lg px-3 py-2">
                <div className="text-amber-700 font-medium">Unmatched Bank Debits</div>
                <div className="font-bold text-amber-950 tabular-nums mt-0.5">{formatINR(bank.unmatched_debits)}</div>
              </div>
            </div>
          </div>
        </div>

        {/* AS PER BOOK */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 bg-indigo-950 text-white flex items-center justify-between">
            <div className="flex items-center gap-2.5">
              <Building2 className="w-4 h-4 text-indigo-300" />
              <span className="font-semibold text-sm tracking-wide">
                AS PER BOOK ({brs.active_branches.join(' + ')})
              </span>
            </div>
            <span className="text-xs text-indigo-200">{book.tx_count.toLocaleString('en-IN')} vouchers</span>
          </div>
          <div className="p-5 space-y-3 text-sm">
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">Opening Balance (Combined Net)</span>
              <span className="font-semibold tabular-nums text-slate-900">{formatSignedDrCr(book.opening_balance)}</span>
            </div>
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">(+) Total Receipts / Debits (Dr)</span>
              <span className="font-medium tabular-nums text-emerald-700">{formatINR(book.total_debits)}</span>
            </div>
            <div className="flex justify-between py-1 border-b border-slate-100">
              <span className="text-slate-600">(-) Total Payments / Credits (Cr)</span>
              <span className="font-medium tabular-nums text-rose-700">{formatINR(book.total_credits)}</span>
            </div>
            <div className="flex justify-between pt-2">
              <span className="font-semibold text-slate-900">Closing Balance (As per Book)</span>
              <span className="font-bold text-base tabular-nums text-slate-900">{formatSignedDrCr(book.closing_balance)}</span>
            </div>
            <div className="mt-3 pt-3 border-t border-slate-100 grid grid-cols-2 gap-3 text-xs">
              <div className="bg-indigo-50 border border-indigo-200/70 rounded-lg px-3 py-2">
                <div className="text-indigo-700 font-medium">Unmatched Book Receipts (Dr)</div>
                <div className="font-bold text-indigo-950 tabular-nums mt-0.5">{formatINR(book.unmatched_debits)}</div>
              </div>
              <div className="bg-indigo-50 border border-indigo-200/70 rounded-lg px-3 py-2">
                <div className="text-indigo-700 font-medium">Unmatched Book Payments (Cr)</div>
                <div className="font-bold text-indigo-950 tabular-nums mt-0.5">{formatINR(book.unmatched_credits)}</div>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Classic BRS Bridge Statement */}
      <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="font-semibold text-slate-900 text-sm">
              Bank Reconciliation Bridge Statement — {formatMonthLabel(brs.period)}
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Reconciles Closing Balance as per Bank Statement to Combined Closing Balance as per Book
            </p>
          </div>
          {isBalanced ? (
            <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
              <CheckCircle2 className="w-3.5 h-3.5" />
              Reconciled to ₹0.00
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-semibold bg-amber-50 text-amber-800 border border-amber-200">
              <AlertTriangle className="w-3.5 h-3.5" />
              Variance: {formatINR(bridge.residual_diff)}
            </span>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50/70 text-xs uppercase tracking-wider text-slate-500">
                <th className="text-left px-5 py-2.5 font-semibold">Reconciliation Particulars</th>
                <th className="text-left px-4 py-2.5 font-semibold">Source / Side</th>
                <th className="text-right px-5 py-2.5 font-semibold">Amount (INR)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              <tr className="bg-slate-50/40 font-semibold">
                <td className="px-5 py-3 text-slate-900">Balance as per Bank Statement (Closing)</td>
                <td className="px-4 py-3 text-xs text-slate-500">Bank Closing</td>
                <td className="px-5 py-3 text-right tabular-nums text-slate-900">{formatINR(bridge.balance_as_per_bank)}</td>
              </tr>
              <tr>
                <td className="px-5 py-2.5 text-slate-700">
                  <span className="inline-block w-14 font-semibold text-emerald-700">Add:</span>
                  Deposits / Receipts recorded in Book but not yet credited in Bank
                </td>
                <td className="px-4 py-2.5 text-xs text-indigo-600 font-medium">Unmatched Book Dr</td>
                <td className="px-5 py-2.5 text-right tabular-nums text-emerald-700">
                  {formatINR(bridge.add_unmatched_book_receipts, true)}
                </td>
              </tr>
              <tr>
                <td className="px-5 py-2.5 text-slate-700">
                  <span className="inline-block w-14 font-semibold text-rose-700">Less:</span>
                  Payments recorded in Book but not yet debited in Bank
                </td>
                <td className="px-4 py-2.5 text-xs text-indigo-600 font-medium">Unmatched Book Cr</td>
                <td className="px-5 py-2.5 text-right tabular-nums text-rose-700">
                  {formatINR(-bridge.less_unmatched_book_payments)}
                </td>
              </tr>
              <tr>
                <td className="px-5 py-2.5 text-slate-700">
                  <span className="inline-block w-14 font-semibold text-rose-700">Less:</span>
                  Credits appearing in Bank but not yet recorded in Book
                </td>
                <td className="px-4 py-2.5 text-xs text-slate-600 font-medium">Unmatched Bank Cr</td>
                <td className="px-5 py-2.5 text-right tabular-nums text-rose-700">
                  {formatINR(-bridge.less_unmatched_bank_credits)}
                </td>
              </tr>
              <tr>
                <td className="px-5 py-2.5 text-slate-700">
                  <span className="inline-block w-14 font-semibold text-emerald-700">Add:</span>
                  Debits appearing in Bank but not yet recorded in Book
                </td>
                <td className="px-4 py-2.5 text-xs text-slate-600 font-medium">Unmatched Bank Dr</td>
                <td className="px-5 py-2.5 text-right tabular-nums text-emerald-700">
                  {formatINR(bridge.add_unmatched_bank_debits, true)}
                </td>
              </tr>
              <tr>
                <td className="px-5 py-2.5 text-slate-700">
                  <span className="inline-block w-14 font-semibold text-slate-600">Adj:</span>
                  Opening Balance Reconciliation Difference (Book Opening − Bank Opening)
                </td>
                <td className="px-4 py-2.5 text-xs text-slate-500">Prior Period Carry-over</td>
                <td className="px-5 py-2.5 text-right tabular-nums text-slate-700">
                  {formatINR(bridge.opening_balance_diff, true)}
                </td>
              </tr>
              {Math.abs(bridge.cross_period_timing_adj) >= 0.01 && (
                <tr>
                  <td className="px-5 py-2.5 text-slate-700">
                    <span className="inline-block w-14 font-semibold text-slate-600">Adj:</span>
                    Cross-Month Timing / Manual Match Variance
                  </td>
                  <td className="px-4 py-2.5 text-xs text-slate-500">Matched Timing Diff</td>
                  <td className="px-5 py-2.5 text-right tabular-nums text-slate-700">
                    {formatINR(bridge.cross_period_timing_adj, true)}
                  </td>
                </tr>
              )}
              <tr className="bg-indigo-50/60 font-semibold border-t-2 border-slate-300">
                <td className="px-5 py-3 text-slate-900">Derived Reconciled Balance as per Book</td>
                <td className="px-4 py-3 text-xs text-indigo-700">Calculated</td>
                <td className="px-5 py-3 text-right tabular-nums text-indigo-950">
                  {formatSignedDrCr(bridge.reconciled_book_balance)}
                </td>
              </tr>
              <tr className="bg-slate-900 text-white font-semibold">
                <td className="px-5 py-3">Actual Combined Balance as per Book ({brs.active_branches.join(' + ')})</td>
                <td className="px-4 py-3 text-xs text-slate-300">Book Closing</td>
                <td className="px-5 py-3 text-right tabular-nums">
                  {formatSignedDrCr(bridge.actual_book_balance)}
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* Branch-Wise Breakdown & Monthly Breakdown */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-5">
        {/* Branch Breakdown */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50">
            <h3 className="font-semibold text-slate-900 text-sm">Branch-Wise Book Ledgers</h3>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-slate-500 uppercase tracking-wider bg-slate-50/50">
                  <th className="text-left px-4 py-2.5">Branch</th>
                  <th className="text-right px-3 py-2.5">Opening</th>
                  <th className="text-right px-3 py-2.5">Receipts (Dr)</th>
                  <th className="text-right px-3 py-2.5">Payments (Cr)</th>
                  <th className="text-right px-3 py-2.5">Closing</th>
                  <th className="text-right px-4 py-2.5">Matched</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {branch_breakdown.map((b) => {
                  const pct = b.tx_count ? Math.round((b.matched_count / b.tx_count) * 100) : 0
                  return (
                    <tr key={b.branch} className="hover:bg-slate-50">
                      <td className="px-4 py-2.5 font-semibold text-slate-900">
                        <div>{b.branch}</div>
                        <div className="text-[11px] font-normal text-slate-400">{b.file}</div>
                      </td>
                      <td className="px-3 py-2.5 text-right tabular-nums text-slate-600">{formatSignedDrCr(b.opening_signed)}</td>
                      <td className="px-3 py-2.5 text-right tabular-nums text-emerald-700">{formatINR(b.total_debit)}</td>
                      <td className="px-3 py-2.5 text-right tabular-nums text-rose-700">{formatINR(b.total_credit)}</td>
                      <td className="px-3 py-2.5 text-right tabular-nums font-semibold text-slate-900">{formatSignedDrCr(b.closing_signed)}</td>
                      <td className="px-4 py-2.5 text-right tabular-nums">
                        <span className="font-semibold text-slate-800">{b.matched_count}/{b.tx_count}</span>
                        <span className="ml-1 text-slate-400">({pct}%)</span>
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        </div>

        {/* Monthly Progress */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
            <h3 className="font-semibold text-slate-900 text-sm">Month-by-Month Reconciliation</h3>
            <span className="text-xs text-slate-400">Click row to filter</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-slate-500 uppercase tracking-wider bg-slate-50/50">
                  <th className="text-left px-4 py-2.5">Month</th>
                  <th className="text-right px-3 py-2.5">Bank Matched</th>
                  <th className="text-right px-3 py-2.5">Bank Unm.</th>
                  <th className="text-right px-3 py-2.5">Book Matched</th>
                  <th className="text-right px-4 py-2.5">Book Unm.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {monthly_breakdown.map((m) => (
                  <tr
                    key={m.month}
                    onClick={() => onSelectMonth(m.month)}
                    className={`cursor-pointer hover:bg-indigo-50/60 transition-colors ${
                      brs.period === m.month ? 'bg-indigo-50 font-semibold' : ''
                    }`}
                  >
                    <td className="px-4 py-2.5 text-slate-900 flex items-center gap-1.5">
                      <span>{formatMonthLabel(m.month)}</span>
                      <ArrowRight className="w-3 h-3 text-slate-300" />
                    </td>
                    <td className="px-3 py-2.5 text-right tabular-nums text-emerald-700">
                      {m.bank_matched} / {m.bank_count}
                    </td>
                    <td className="px-3 py-2.5 text-right tabular-nums">
                      <span className={m.bank_unmatched > 0 ? 'text-amber-700 font-semibold' : 'text-slate-400'}>
                        {m.bank_unmatched}
                      </span>
                    </td>
                    <td className="px-3 py-2.5 text-right tabular-nums text-emerald-700">
                      {m.book_matched} / {m.book_count}
                    </td>
                    <td className="px-4 py-2.5 text-right tabular-nums">
                      <span className={m.book_unmatched > 0 ? 'text-amber-700 font-semibold' : 'text-slate-400'}>
                        {m.book_unmatched}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  )
}
