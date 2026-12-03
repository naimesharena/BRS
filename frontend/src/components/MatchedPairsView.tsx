import React from 'react'
import { Unlink, ChevronLeft, ChevronRight, ArrowLeftRight } from 'lucide-react'
import type { MatchedResponse } from '../types'
import { formatDateShort, formatINR } from '../utils/format'

interface Props {
  data: MatchedResponse | null
  loading: boolean
  matchTypeFilter: string
  onMatchTypeChange: (val: string) => void
  offset: number
  onPageChange: (newOffset: number) => void
  onUnmatch: (matchId: string) => void
}

const BRANCH_COLORS: Record<string, string> = {
  HAZIRA: 'bg-sky-50 text-sky-700 border-sky-200',
  PALSANA: 'bg-violet-50 text-violet-700 border-violet-200',
  VALSAD: 'bg-teal-50 text-teal-700 border-teal-200',
}

export const MatchedPairsView: React.FC<Props> = ({
  data,
  loading,
  matchTypeFilter,
  onMatchTypeChange,
  offset,
  onPageChange,
  onUnmatch,
}) => {
  const total = data?.total ?? 0
  const limit = data?.limit ?? 100
  const items = data?.items ?? []

  return (
    <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
      {/* Sub-toolbar */}
      <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5">
          {[
            { id: 'ALL', label: 'All Matches' },
            { id: 'EXACT', label: 'Exact 1:1' },
            { id: 'DATE_LAG', label: 'Date Lag (±d)' },
            { id: 'GROUP', label: 'Group / Multi-Branch' },
            { id: 'MANUAL', label: 'Manual' },
          ].map((opt) => (
            <button
              key={opt.id}
              onClick={() => onMatchTypeChange(opt.id)}
              className={`px-3 py-1 rounded-lg text-xs font-medium transition-colors cursor-pointer ${
                matchTypeFilter === opt.id
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>

        <div className="flex items-center gap-3 text-xs text-slate-600">
          <span className="tabular-nums">
            Showing {total === 0 ? 0 : offset + 1}–{Math.min(offset + limit, total)} of{' '}
            <strong className="text-slate-900">{total.toLocaleString('en-IN')}</strong> matched pairs
          </span>
          <div className="flex items-center gap-1">
            <button
              disabled={offset === 0 || loading}
              onClick={() => onPageChange(Math.max(0, offset - limit))}
              className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
            <button
              disabled={offset + limit >= total || loading}
              onClick={() => onPageChange(offset + limit)}
              className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
            >
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      </div>

      {/* Side-by-Side Table */}
      <div className="overflow-x-auto max-h-[68vh]">
        <table className="w-full text-xs border-collapse">
          <thead className="sticky top-0 z-10 bg-slate-100 border-b border-slate-200 text-slate-600 uppercase tracking-wider">
            <tr>
              <th className="text-left px-3 py-2.5 w-[38%] bg-slate-900 text-white">
                As Per Bank Statement
              </th>
              <th className="text-center px-2 py-2.5 w-[14%] bg-slate-800 text-slate-200">
                Match Bridge
              </th>
              <th className="text-left px-3 py-2.5 w-[40%] bg-indigo-950 text-white">
                As Per Book Ledger
              </th>
              <th className="text-center px-2 py-2.5 w-[8%] bg-slate-800 text-slate-200">
                Action
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {items.length === 0 && (
              <tr>
                <td colSpan={4} className="text-center py-12 text-slate-400">
                  {loading ? 'Loading matched pairs...' : 'No matched entries match your filters.'}
                </td>
              </tr>
            )}
            {items.map((m) => {
              const isGroup = m.books.length > 1 || m.banks.length > 1
              return (
                <tr key={m.id} className="hover:bg-slate-50/80 align-top">
                  {/* BANK SIDE */}
                  <td className="px-3 py-2.5 border-r border-slate-200">
                    <div className="space-y-1.5">
                      {m.banks.map((b) => (
                        <div key={b.id} className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5">
                              <span className="font-semibold text-slate-700 tabular-nums">
                                {formatDateShort(b.date)}
                              </span>
                              <span
                                className={`px-1.5 py-0.2 rounded text-[10px] font-bold ${
                                  b.dc === 'C'
                                    ? 'bg-emerald-100 text-emerald-800'
                                    : 'bg-rose-100 text-rose-800'
                                }`}
                              >
                                {b.dc === 'C' ? 'CR' : 'DR'}
                              </span>
                              <span className="font-semibold text-slate-900 truncate">
                                {b.party_hint}
                              </span>
                            </div>
                            <div
                              className="text-[11px] text-slate-500 truncate max-w-md"
                              title={b.description}
                            >
                              {b.description}
                            </div>
                            {b.ref_no && (
                              <div className="text-[10px] text-slate-400 font-mono">Ref: {b.ref_no}</div>
                            )}
                          </div>
                          <div className="text-right font-bold tabular-nums text-slate-900 whitespace-nowrap">
                            {formatINR(b.amount)}
                          </div>
                        </div>
                      ))}
                      {m.banks.length > 1 && (
                        <div className="pt-1 border-t border-dashed border-slate-200 flex justify-between text-[11px] font-bold text-slate-700">
                          <span>Bank Group Total ({m.banks.length})</span>
                          <span className="tabular-nums">{formatINR(m.bank_total)}</span>
                        </div>
                      )}
                    </div>
                  </td>

                  {/* MATCH BRIDGE */}
                  <td className="px-2 py-2.5 text-center border-r border-slate-200 bg-slate-50/50">
                    <div className="inline-flex flex-col items-center gap-1">
                      <span
                        className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold border ${
                          m.created_by === 'manual'
                            ? 'bg-indigo-50 text-indigo-700 border-indigo-200'
                            : isGroup
                            ? 'bg-purple-50 text-purple-700 border-purple-200'
                            : m.date_diff_days > 0
                            ? 'bg-amber-50 text-amber-700 border-amber-200'
                            : 'bg-emerald-50 text-emerald-700 border-emerald-200'
                        }`}
                      >
                        <ArrowLeftRight className="w-2.5 h-2.5" />
                        {m.match_type}
                      </span>
                      <span className="text-[10px] text-slate-400">
                        {m.date_diff_days === 0 ? 'Same Day' : `${m.date_diff_days}d diff`} · {m.confidence}
                      </span>
                      {Math.abs(m.variance) >= 0.01 && (
                        <span className="text-[10px] font-semibold text-amber-700">
                          Var: {formatINR(m.variance)}
                        </span>
                      )}
                      {m.note && (
                        <span className="text-[10px] italic text-slate-500 max-w-[120px] truncate" title={m.note}>
                          "{m.note}"
                        </span>
                      )}
                    </div>
                  </td>

                  {/* BOOK SIDE */}
                  <td className="px-3 py-2.5 border-r border-slate-200">
                    <div className="space-y-1.5">
                      {m.books.map((bo) => (
                        <div key={bo.id} className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <span
                                className={`px-1.5 py-0.2 rounded border text-[10px] font-bold ${
                                  BRANCH_COLORS[bo.branch] ?? 'bg-slate-100 text-slate-700 border-slate-200'
                                }`}
                              >
                                {bo.branch}
                              </span>
                              <span className="font-semibold text-slate-700 tabular-nums">
                                {formatDateShort(bo.date)}
                              </span>
                              <span
                                className={`px-1.5 py-0.2 rounded text-[10px] font-bold ${
                                  bo.book_drcr === 'Dr'
                                    ? 'bg-emerald-100 text-emerald-800'
                                    : 'bg-rose-100 text-rose-800'
                                }`}
                              >
                                {bo.book_drcr}
                              </span>
                              <span className="font-semibold text-slate-900 truncate max-w-[240px]">
                                {bo.particulars}
                              </span>
                            </div>
                            <div className="text-[10px] text-slate-400">
                              {bo.vch_type} {bo.vch_no ? `· ${bo.vch_no}` : ''}
                            </div>
                          </div>
                          <div className="text-right font-bold tabular-nums text-slate-900 whitespace-nowrap">
                            {formatINR(bo.amount)}
                          </div>
                        </div>
                      ))}
                      {m.books.length > 1 && (
                        <div className="pt-1 border-t border-dashed border-slate-200 flex justify-between text-[11px] font-bold text-indigo-900">
                          <span>Book Group Total ({m.books.length})</span>
                          <span className="tabular-nums">{formatINR(m.book_total)}</span>
                        </div>
                      )}
                    </div>
                  </td>

                  {/* ACTION */}
                  <td className="px-2 py-2.5 text-center">
                    <button
                      onClick={() => onUnmatch(m.id)}
                      title="Unmatch and return to unmatched workspace"
                      className="inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-medium text-rose-600 hover:bg-rose-50 border border-transparent hover:border-rose-200 transition-colors cursor-pointer"
                    >
                      <Unlink className="w-3 h-3" />
                      Unmatch
                    </button>
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </div>
    </div>
  )
}
