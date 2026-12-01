import React, { useMemo, useState } from 'react'
import {
  Sparkles,
  Link2,
  X,
  ChevronDown,
  ChevronRight,
  Landmark,
  Building2,
  Check,
  AlertCircle,
} from 'lucide-react'
import type { BankTx, BookTx, UnmatchedResponse } from '../types'
import { formatDateShort, formatINR } from '../utils/format'

interface Props {
  data: UnmatchedResponse | null
  loading: boolean
  selectedBankIds: string[]
  selectedBookIds: string[]
  suggestedBankIds: string[]
  suggestedBookIds: string[]
  onToggleBank: (id: string) => void
  onToggleBook: (id: string) => void
  onClearSelection: () => void
  onManualMatch: (note: string, allowVariance: boolean) => Promise<void>
}

const BRANCH_COLORS: Record<string, string> = {
  HAZIRA: 'bg-sky-50 text-sky-700 border-sky-200',
  PALSANA: 'bg-violet-50 text-violet-700 border-violet-200',
  VALSAD: 'bg-teal-50 text-teal-700 border-teal-200',
}

export const UnmatchedWorkspace: React.FC<Props> = ({
  data,
  loading,
  selectedBankIds,
  selectedBookIds,
  suggestedBankIds,
  suggestedBookIds,
  onToggleBank,
  onToggleBook,
  onClearSelection,
  onManualMatch,
}) => {
  const [onlySuggested, setOnlySuggested] = useState(false)
  const [expandedDetails, setExpandedDetails] = useState<Record<string, boolean>>({})
  const [matchNote, setMatchNote] = useState('')
  const [allowVariance, setAllowVariance] = useState(false)
  const [matching, setMatching] = useState(false)
  const [errorMsg, setErrorMsg] = useState<string | null>(null)

  const bankSet = useMemo(() => new Set(selectedBankIds), [selectedBankIds])
  const bookSet = useMemo(() => new Set(selectedBookIds), [selectedBookIds])
  const sugBankSet = useMemo(() => new Set(suggestedBankIds), [suggestedBankIds])
  const sugBookSet = useMemo(() => new Set(suggestedBookIds), [suggestedBookIds])

  const banks = data?.bank ?? []
  const books = data?.book ?? []

  // Sort suggested items to the top if suggestions exist
  const orderedBanks = useMemo(() => {
    let list = banks
    if (onlySuggested && suggestedBankIds.length > 0 && selectedBookIds.length > 0) {
      list = banks.filter((b) => sugBankSet.has(b.id) || bankSet.has(b.id))
    }
    if (suggestedBankIds.length === 0) return list
    const rank = new Map(suggestedBankIds.map((id, idx) => [id, idx]))
    return [...list].sort((a, b) => {
      const ra = bankSet.has(a.id) ? -2 : rank.has(a.id) ? rank.get(a.id)! : 99999
      const rb = bankSet.has(b.id) ? -2 : rank.has(b.id) ? rank.get(b.id)! : 99999
      return ra - rb
    })
  }, [banks, onlySuggested, suggestedBankIds, selectedBookIds.length, sugBankSet, bankSet])

  const orderedBooks = useMemo(() => {
    let list = books
    if (onlySuggested && suggestedBookIds.length > 0 && selectedBankIds.length > 0) {
      list = books.filter((b) => sugBookSet.has(b.id) || bookSet.has(b.id))
    }
    if (suggestedBookIds.length === 0) return list
    const rank = new Map(suggestedBookIds.map((id, idx) => [id, idx]))
    return [...list].sort((a, b) => {
      const ra = bookSet.has(a.id) ? -2 : rank.has(a.id) ? rank.get(a.id)! : 99999
      const rb = bookSet.has(b.id) ? -2 : rank.has(b.id) ? rank.get(b.id)! : 99999
      return ra - rb
    })
  }, [books, onlySuggested, suggestedBookIds, selectedBankIds.length, sugBookSet, bookSet])

  const selectedBankSum = useMemo(
    () =>
      banks
        .filter((b) => bankSet.has(b.id))
        .reduce((acc, b) => acc + (b.dc === 'C' ? b.amount : -b.amount), 0),
    [banks, bankSet],
  )
  const selectedBookSum = useMemo(
    () =>
      books
        .filter((b) => bookSet.has(b.id))
        .reduce((acc, b) => acc + (b.debit - b.credit), 0),
    [books, bookSet],
  )
  const diff = Math.round((selectedBankSum - selectedBookSum) * 100) / 100
  const isBalanced = selectedBankIds.length > 0 && selectedBookIds.length > 0 && Math.abs(diff) < 0.01
  const canMatch =
    selectedBankIds.length > 0 && selectedBookIds.length > 0 && (isBalanced || allowVariance)

  const handleMatchClick = async () => {
    setErrorMsg(null)
    setMatching(true)
    try {
      await onManualMatch(matchNote, allowVariance)
      setMatchNote('')
      setAllowVariance(false)
    } catch (e: any) {
      setErrorMsg(e?.message || 'Failed to match selection')
    } finally {
      setMatching(false)
    }
  }

  return (
    <div className="space-y-3">
      {/* Assist Banner when user selects items */}
      {(selectedBankIds.length > 0 || selectedBookIds.length > 0) && (
        <div className="bg-indigo-950 text-white rounded-xl px-4 py-3 shadow-md flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-4 text-xs">
            <div className="flex items-center gap-2">
              <span className="px-2 py-0.5 rounded bg-sky-500/20 text-sky-200 font-semibold">
                Bank ({selectedBankIds.length})
              </span>
              <span className="text-sm font-bold tabular-nums">{formatINR(selectedBankSum)}</span>
            </div>
            <span className="text-indigo-400">vs</span>
            <div className="flex items-center gap-2">
              <span className="px-2 py-0.5 rounded bg-indigo-500/30 text-indigo-200 font-semibold">
                Book ({selectedBookIds.length})
              </span>
              <span className="text-sm font-bold tabular-nums">{formatINR(selectedBookSum)}</span>
            </div>
            <div className="h-4 w-px bg-indigo-800 hidden sm:block" />
            <div className="flex items-center gap-1.5">
              <span className="text-indigo-300">Difference:</span>
              <span
                className={`text-sm font-bold tabular-nums px-2 py-0.5 rounded ${
                  isBalanced
                    ? 'bg-emerald-500/20 text-emerald-300'
                    : 'bg-amber-500/20 text-amber-300'
                }`}
              >
                {formatINR(diff, true)}
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {(suggestedBankIds.length > 0 || suggestedBookIds.length > 0) && (
              <button
                onClick={() => setOnlySuggested((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-medium cursor-pointer transition-colors ${
                  onlySuggested
                    ? 'bg-amber-400 text-slate-950'
                    : 'bg-indigo-900 text-indigo-100 hover:bg-indigo-800'
                }`}
              >
                <Sparkles className="w-3.5 h-3.5" />
                {onlySuggested ? 'Showing Suggested Only' : 'Filter Suggested'}
              </button>
            )}

            <input
              type="text"
              value={matchNote}
              onChange={(e) => setMatchNote(e.target.value)}
              placeholder="Optional note / reason..."
              className="bg-indigo-900/70 border border-indigo-700 rounded-lg px-2.5 py-1.5 text-xs text-white placeholder-indigo-300 focus:outline-none focus:border-sky-400 w-44"
            />

            {!isBalanced && selectedBankIds.length > 0 && selectedBookIds.length > 0 && (
              <label className="inline-flex items-center gap-1.5 text-xs text-amber-200 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={allowVariance}
                  onChange={(e) => setAllowVariance(e.target.checked)}
                  className="rounded accent-amber-400"
                />
                Allow diff
              </label>
            )}

            <button
              disabled={!canMatch || matching}
              onClick={handleMatchClick}
              className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg text-xs font-semibold transition-all cursor-pointer ${
                canMatch
                  ? 'bg-emerald-500 hover:bg-emerald-400 text-slate-950 shadow-sm'
                  : 'bg-indigo-900 text-indigo-400 cursor-not-allowed'
              }`}
            >
              <Link2 className="w-3.5 h-3.5" />
              {matching ? 'Matching...' : 'Match Selected'}
            </button>

            <button
              onClick={() => {
                onClearSelection()
                setOnlySuggested(false)
                setErrorMsg(null)
              }}
              className="p-1.5 rounded-lg text-indigo-300 hover:text-white hover:bg-indigo-900 cursor-pointer"
              title="Clear selection"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      {errorMsg && (
        <div className="bg-rose-50 border border-rose-200 text-rose-800 rounded-lg px-4 py-2 text-xs flex items-center gap-2">
          <AlertCircle className="w-4 h-4 shrink-0" />
          <span>{errorMsg}</span>
        </div>
      )}

      {/* SIDE-BY-SIDE 50/50 PANES */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {/* LEFT PANE: AS PER BANK */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden flex flex-col">
          <div className="px-4 py-3 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Landmark className="w-4 h-4 text-sky-400" />
              <span className="font-semibold text-sm">As Per Bank (Unmatched)</span>
              <span className="px-2 py-0.5 rounded-full bg-slate-800 text-slate-200 text-xs tabular-nums">
                {orderedBanks.length}
              </span>
            </div>
            <div className="flex items-center gap-3 text-[11px]">
              <span className="text-emerald-300 tabular-nums">
                Cr: {formatINR(data?.bank_total_c ?? 0)}
              </span>
              <span className="text-rose-300 tabular-nums">
                Dr: {formatINR(data?.bank_total_d ?? 0)}
              </span>
            </div>
          </div>

          <div className="overflow-y-auto max-h-[64vh] divide-y divide-slate-100">
            {orderedBanks.length === 0 && (
              <div className="py-12 text-center text-xs text-slate-400">
                {loading ? 'Loading unmatched bank rows...' : 'All bank entries in this view are matched!'}
              </div>
            )}
            {orderedBanks.map((b: BankTx) => {
              const selected = bankSet.has(b.id)
              const suggested = sugBankSet.has(b.id)
              return (
                <div
                  key={b.id}
                  onClick={() => onToggleBank(b.id)}
                  className={`px-3.5 py-2.5 cursor-pointer transition-colors flex items-start gap-3 ${
                    selected
                      ? 'bg-sky-50 border-l-4 border-l-sky-600'
                      : suggested
                      ? 'bg-amber-50/70 border-l-4 border-l-amber-400 hover:bg-amber-50'
                      : 'hover:bg-slate-50 border-l-4 border-l-transparent'
                  }`}
                >
                  <div className="pt-0.5">
                    <div
                      className={`w-4 h-4 rounded border flex items-center justify-center ${
                        selected
                          ? 'bg-sky-600 border-sky-600 text-white'
                          : 'border-slate-300 bg-white'
                      }`}
                    >
                      {selected && <Check className="w-3 h-3" />}
                    </div>
                  </div>
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-1.5 flex-wrap">
                      <span className="text-xs font-semibold text-slate-700 tabular-nums">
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
                      <span className="text-xs font-semibold text-slate-900 truncate max-w-[240px]">
                        {b.party_hint}
                      </span>
                      {suggested && !selected && (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.2 rounded bg-amber-100 text-amber-800 text-[10px] font-semibold">
                          <Sparkles className="w-2.5 h-2.5" />
                          Candidate
                        </span>
                      )}
                    </div>
                    <div className="text-[11px] text-slate-500 break-all line-clamp-2 mt-0.5" title={b.description}>
                      {b.description}
                    </div>
                    {b.ref_no && (
                      <div className="text-[10px] text-slate-400 font-mono mt-0.5">
                        Ref: {b.ref_no} · {b.source_file.replace('HDFC BANK ', '').replace('.XLS', '')}
                      </div>
                    )}
                  </div>
                  <div className="text-right shrink-0">
                    <div
                      className={`text-xs font-bold tabular-nums ${
                        b.dc === 'C' ? 'text-emerald-700' : 'text-rose-700'
                      }`}
                    >
                      {formatINR(b.amount)}
                    </div>
                    <div className="text-[10px] text-slate-400 mt-0.5">
                      {b.dc === 'C' ? 'Deposit' : 'Withdrawal'}
                    </div>
                  </div>
                </div>
              )
            })}
          </div>
        </div>

        {/* RIGHT PANE: AS PER BOOK */}
        <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden flex flex-col">
          <div className="px-4 py-3 bg-indigo-950 text-white flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Building2 className="w-4 h-4 text-indigo-300" />
              <span className="font-semibold text-sm">As Per Book (Unmatched)</span>
              <span className="px-2 py-0.5 rounded-full bg-indigo-900 text-indigo-200 text-xs tabular-nums">
                {orderedBooks.length}
              </span>
            </div>
            <div className="flex items-center gap-3 text-[11px]">
              <span className="text-emerald-300 tabular-nums">
                Dr (Rec): {formatINR(data?.book_total_dr ?? 0)}
              </span>
              <span className="text-rose-300 tabular-nums">
                Cr (Pay): {formatINR(data?.book_total_cr ?? 0)}
              </span>
            </div>
          </div>

          <div className="overflow-y-auto max-h-[64vh] divide-y divide-slate-100">
            {orderedBooks.length === 0 && (
              <div className="py-12 text-center text-xs text-slate-400">
                {loading ? 'Loading unmatched book vouchers...' : 'All book entries in this view are matched!'}
              </div>
            )}
            {orderedBooks.map((bo: BookTx) => {
              const selected = bookSet.has(bo.id)
              const suggested = sugBookSet.has(bo.id)
              const hasDetails = bo.details && bo.details.length > 0
              const isExpanded = !!expandedDetails[bo.id]
              return (
                <div
                  key={bo.id}
                  onClick={() => onToggleBook(bo.id)}
                  className={`px-3.5 py-2.5 cursor-pointer transition-colors flex items-start gap-3 ${
                    selected
                      ? 'bg-indigo-50 border-l-4 border-l-indigo-600'
                      : suggested
                      ? 'bg-amber-50/70 border-l-4 border-l-amber-400 hover:bg-amber-50'
                      : 'hover:bg-slate-50 border-l-4 border-l-transparent'
                  }`}
                >
                  <div className="pt-0.5">
                    <div
                      className={`w-4 h-4 rounded border flex items-center justify-center ${
                        selected
                          ? 'bg-indigo-600 border-indigo-600 text-white'
                          : 'border-slate-300 bg-white'
                      }`}
                    >
                      {selected && <Check className="w-3 h-3" />}
                    </div>
                  </div>
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center gap-1.5 flex-wrap">
                      <span
                        className={`px-1.5 py-0.2 rounded border text-[10px] font-bold ${
                          BRANCH_COLORS[bo.branch] ?? 'bg-slate-100 text-slate-700 border-slate-200'
                        }`}
                      >
                        {bo.branch}
                      </span>
                      <span className="text-xs font-semibold text-slate-700 tabular-nums">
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
                      <span className="text-xs font-semibold text-slate-900 truncate max-w-[230px]" title={bo.particulars}>
                        {bo.particulars}
                      </span>
                      {suggested && !selected && (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.2 rounded bg-amber-100 text-amber-800 text-[10px] font-semibold">
                          <Sparkles className="w-2.5 h-2.5" />
                          Candidate
                        </span>
                      )}
                    </div>
                    <div className="flex items-center gap-2 text-[11px] text-slate-500 mt-0.5">
                      <span>{bo.vch_type}</span>
                      {bo.vch_no && <span className="font-mono text-slate-400">#{bo.vch_no}</span>}
                      {hasDetails && (
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation()
                            setExpandedDetails((prev) => ({ ...prev, [bo.id]: !prev[bo.id] }))
                          }}
                          className="inline-flex items-center gap-0.5 text-indigo-600 hover:text-indigo-800 font-medium cursor-pointer"
                        >
                          {isExpanded ? (
                            <ChevronDown className="w-3 h-3" />
                          ) : (
                            <ChevronRight className="w-3 h-3" />
                          )}
                          {bo.details.length} split lines
                        </button>
                      )}
                    </div>
                    {hasDetails && isExpanded && (
                      <div className="mt-1.5 pl-2.5 border-l-2 border-indigo-200 space-y-0.5 text-[11px] text-slate-600">
                        {bo.details.map((d, idx) => (
                          <div key={idx} className="flex justify-between gap-2">
                            <span className="truncate">{d.particulars}</span>
                            <span className="tabular-nums font-medium shrink-0">
                              {formatINR(d.debit || d.credit)}
                            </span>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                  <div className="text-right shrink-0">
                    <div
                      className={`text-xs font-bold tabular-nums ${
                        bo.book_drcr === 'Dr' ? 'text-emerald-700' : 'text-rose-700'
                      }`}
                    >
                      {formatINR(bo.amount)}
                    </div>
                    <div className="text-[10px] text-slate-400 mt-0.5">
                      {bo.book_drcr === 'Dr' ? 'Receipt' : 'Payment'}
                    </div>
                  </div>
                </div>
              )
            })}
          </div>
        </div>
      </div>
    </div>
  )
}
