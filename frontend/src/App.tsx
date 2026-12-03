import React, { useCallback, useEffect, useState } from 'react'
import {
  ArrowLeftRight,
  Download,
  FileSpreadsheet,
  Search,
  Sliders,
  Upload,
  CheckCircle2,
  Scale,
  FolderOpen,
  Landmark,
  Building2,
} from 'lucide-react'
import {
  fetchCandidates,
  fetchMatched,
  fetchOverview,
  fetchUnmatched,
  reloadWorkspaceFiles,
  runAutoReconcile,
  submitManualMatch,
  submitUnmatch,
  uploadFiles,
} from './api'
import { BrsStatementView } from './components/BrsStatementView'
import { MatchedPairsView } from './components/MatchedPairsView'
import { UnmatchedWorkspace } from './components/UnmatchedWorkspace'
import { SettingsModal, UploadModal } from './components/UploadAndSettingsModals'
import type { MatchedResponse, OverviewResponse, UnmatchedResponse } from './types'
import { formatINR, formatMonthLabel, formatSignedDrCr } from './utils/format'

type TabId = 'unmatched' | 'matched' | 'brs' | 'files'

export function App() {
  const [tab, setTab] = useState<TabId>('unmatched')
  const [month, setMonth] = useState<string>('ALL')
  const [selectedBranches, setSelectedBranches] = useState<string[]>([])
  const [side, setSide] = useState<string>('ALL')
  const [search, setSearch] = useState<string>('')
  const [debouncedSearch, setDebouncedSearch] = useState<string>('')
  const [sortBy, setSortBy] = useState<string>('date_desc')

  const [overview, setOverview] = useState<OverviewResponse | null>(null)
  const [unmatched, setUnmatched] = useState<UnmatchedResponse | null>(null)
  const [matched, setMatched] = useState<MatchedResponse | null>(null)
  const [matchTypeFilter, setMatchTypeFilter] = useState<string>('ALL')
  const [matchedOffset, setMatchedOffset] = useState<number>(0)

  const [loading, setLoading] = useState<boolean>(true)
  const [selectedBankIds, setSelectedBankIds] = useState<string[]>([])
  const [selectedBookIds, setSelectedBookIds] = useState<string[]>([])
  const [suggestedBankIds, setSuggestedBankIds] = useState<string[]>([])
  const [suggestedBookIds, setSuggestedBookIds] = useState<string[]>([])

  const [uploadOpen, setUploadOpen] = useState(false)
  const [settingsOpen, setSettingsOpen] = useState(false)

  // Debounce search
  useEffect(() => {
    const t = setTimeout(() => setDebouncedSearch(search), 220)
    return () => clearTimeout(t)
  }, [search])

  const loadOverview = useCallback(async () => {
    const ov = await fetchOverview(month, selectedBranches)
    setOverview(ov)
  }, [month, selectedBranches])

  const loadUnmatched = useCallback(async () => {
    const res = await fetchUnmatched(month, selectedBranches, side, debouncedSearch, sortBy)
    setUnmatched(res)
  }, [month, selectedBranches, side, debouncedSearch, sortBy])

  const loadMatched = useCallback(async () => {
    const res = await fetchMatched(
      month,
      selectedBranches,
      side,
      matchTypeFilter,
      debouncedSearch,
      matchedOffset,
      100,
    )
    setMatched(res)
  }, [month, selectedBranches, side, matchTypeFilter, debouncedSearch, matchedOffset])

  const refreshAll = useCallback(async () => {
    setLoading(true)
    try {
      await Promise.all([loadOverview(), loadUnmatched(), loadMatched()])
    } finally {
      setLoading(false)
    }
  }, [loadOverview, loadUnmatched, loadMatched])

  useEffect(() => {
    refreshAll()
  }, [refreshAll])

  // Fetch smart opposite-side candidates whenever selection changes
  useEffect(() => {
    if (selectedBankIds.length === 0 && selectedBookIds.length === 0) {
      setSuggestedBankIds([])
      setSuggestedBookIds([])
      return
    }
    let cancelled = false
    fetchCandidates(selectedBankIds, selectedBookIds)
      .then((res) => {
        if (!cancelled) {
          setSuggestedBankIds(res.suggested_bank_ids)
          setSuggestedBookIds(res.suggested_book_ids)
        }
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
  }, [selectedBankIds, selectedBookIds])

  const toggleBankId = (id: string) => {
    setSelectedBankIds((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id],
    )
  }

  const toggleBookId = (id: string) => {
    setSelectedBookIds((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id],
    )
  }

  const toggleBranch = (br: string) => {
    setMatchedOffset(0)
    setSelectedBranches((prev) =>
      prev.includes(br) ? prev.filter((x) => x !== br) : [...prev, br],
    )
  }

  const handleManualMatch = async (note: string, allowVariance: boolean) => {
    await submitManualMatch({
      bank_ids: selectedBankIds,
      book_ids: selectedBookIds,
      note,
      allow_variance: allowVariance,
    })
    setSelectedBankIds([])
    setSelectedBookIds([])
    await refreshAll()
  }

  const handleUnmatch = async (matchId: string) => {
    await submitUnmatch(matchId)
    await refreshAll()
  }

  const handleRunReconcile = async (params: {
    date_window_days: number
    enable_group_matching: boolean
    group_date_window_days: number
    preserve_manual: boolean
  }) => {
    await runAutoReconcile(params)
    setSelectedBankIds([])
    setSelectedBookIds([])
    setMatchedOffset(0)
    await refreshAll()
  }

  const handleUpload = async (bankFiles: File[], bookFiles: File[]) => {
    await uploadFiles(bankFiles, bookFiles)
    setSelectedBranches([])
    setMonth('ALL')
    setSelectedBankIds([])
    setSelectedBookIds([])
    setMatchedOffset(0)
    await refreshAll()
  }

  const handleReloadWorkspace = async () => {
    await reloadWorkspaceFiles()
    setSelectedBranches([])
    setMonth('ALL')
    setSelectedBankIds([])
    setSelectedBookIds([])
    setMatchedOffset(0)
    await refreshAll()
  }

  const exportUrl = `/api/export?month=${encodeURIComponent(month)}&branches=${encodeURIComponent(
    selectedBranches.join(','),
  )}`

  const counts = overview?.counts
  const accountNo = overview?.bank_files?.[0]?.account_no || '—'
  const customerName = overview?.bank_files?.[0]?.customer_name || 'Bank Reconciliation'

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* TOP BAR */}
      <header className="bg-slate-950 text-white border-b border-slate-800 sticky top-0 z-30">
        <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-9 h-9 rounded-xl bg-indigo-600 flex items-center justify-center shadow-sm">
              <Scale className="w-5 h-5 text-white" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="font-bold text-base tracking-tight">BRS Studio</h1>
                <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-800 text-slate-300 border border-slate-700">
                  A/C {accountNo}
                </span>
              </div>
              <p className="text-xs text-slate-400 truncate max-w-md">{customerName}</p>
            </div>
          </div>

          {/* Action Buttons */}
          <div className="flex flex-wrap items-center gap-2">
            <button
              onClick={() => setSettingsOpen(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer transition-colors"
            >
              <Sliders className="w-3.5 h-3.5 text-sky-400" />
              Auto-Match Rules
            </button>
            <button
              onClick={() => setUploadOpen(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer transition-colors"
            >
              <Upload className="w-3.5 h-3.5 text-indigo-400" />
              Upload / Reset
            </button>
            <a
              href={exportUrl}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg text-xs font-semibold bg-emerald-500 hover:bg-emerald-400 text-slate-950 transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              Export BRS (.xlsx)
            </a>
          </div>
        </div>
      </header>

      <main className="max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-5 space-y-4 flex-1">
        {/* KPI STRIP */}
        {counts && overview && (
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 shadow-xs">
              <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wider">
                Bank Statement Match Rate
              </div>
              <div className="flex items-baseline justify-between mt-1">
                <span className="text-xl font-bold tabular-nums text-slate-900">
                  {counts.bank_match_pct}%
                </span>
                <span className="text-xs text-slate-500 tabular-nums">
                  {counts.matched_bank.toLocaleString('en-IN')} /{' '}
                  {counts.total_bank.toLocaleString('en-IN')}
                </span>
              </div>
              <div className="w-full h-1.5 bg-slate-100 rounded-full mt-2 overflow-hidden">
                <div
                  className="h-full bg-emerald-500 rounded-full transition-all"
                  style={{ width: `${counts.bank_match_pct}%` }}
                />
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 shadow-xs">
              <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wider">
                Book Ledger Match Rate
              </div>
              <div className="flex items-baseline justify-between mt-1">
                <span className="text-xl font-bold tabular-nums text-slate-900">
                  {counts.book_match_pct}%
                </span>
                <span className="text-xs text-slate-500 tabular-nums">
                  {counts.matched_book.toLocaleString('en-IN')} /{' '}
                  {counts.total_book.toLocaleString('en-IN')}
                </span>
              </div>
              <div className="w-full h-1.5 bg-slate-100 rounded-full mt-2 overflow-hidden">
                <div
                  className="h-full bg-indigo-600 rounded-full transition-all"
                  style={{ width: `${counts.book_match_pct}%` }}
                />
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 shadow-xs">
              <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wider">
                Unmatched Items (Period View)
              </div>
              <div className="flex items-baseline justify-between mt-1">
                <span className="text-sm font-bold text-amber-700 tabular-nums">
                  Bank: {overview.brs.bank.unmatched_count}
                </span>
                <span className="text-sm font-bold text-indigo-700 tabular-nums">
                  Book: {overview.brs.book.unmatched_count}
                </span>
              </div>
              <div className="text-[11px] text-slate-500 mt-1.5 flex justify-between tabular-nums">
                <span>Bk Net: {formatINR(overview.brs.bank.unmatched_credits - overview.brs.bank.unmatched_debits)}</span>
                <span>Bo Net: {formatINR(overview.brs.book.unmatched_debits - overview.brs.book.unmatched_credits)}</span>
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 shadow-xs">
              <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wider flex items-center justify-between">
                <span>Closing Balances</span>
                {Math.abs(overview.brs.bridge.residual_diff) < 0.01 && (
                  <span className="inline-flex items-center gap-0.5 text-emerald-700 font-semibold">
                    <CheckCircle2 className="w-3 h-3" /> Balanced
                  </span>
                )}
              </div>
              <div className="mt-1 space-y-0.5 text-xs">
                <div className="flex justify-between">
                  <span className="text-slate-500">As per Bank:</span>
                  <span className="font-bold tabular-nums text-slate-900">
                    {formatINR(overview.brs.bank.closing_balance)}
                  </span>
                </div>
                <div className="flex justify-between">
                  <span className="text-slate-500">As per Book:</span>
                  <span className="font-bold tabular-nums text-indigo-900">
                    {formatSignedDrCr(overview.brs.book.closing_balance)}
                  </span>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* FILTER & NAVIGATION BAR */}
        <div className="bg-white rounded-xl border border-slate-200 p-3 shadow-xs space-y-3">
          {/* Tabs + Search */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-1 bg-slate-100 p-1 rounded-xl">
              {[
                {
                  id: 'unmatched' as TabId,
                  label: 'Side-by-Side Unmatched',
                  badge: overview
                    ? overview.brs.bank.unmatched_count + overview.brs.book.unmatched_count
                    : undefined,
                },
                {
                  id: 'matched' as TabId,
                  label: 'Matched Side-by-Side',
                  badge: counts?.match_groups,
                },
                { id: 'brs' as TabId, label: 'BRS Statement' },
                { id: 'files' as TabId, label: 'Loaded Files' },
              ].map((t) => (
                <button
                  key={t.id}
                  onClick={() => setTab(t.id)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-all cursor-pointer ${
                    tab === t.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <span>{t.label}</span>
                  {t.badge !== undefined && (
                    <span
                      className={`px-1.5 py-0.2 rounded-full text-[10px] tabular-nums ${
                        tab === t.id
                          ? 'bg-slate-900 text-white'
                          : 'bg-slate-200 text-slate-700'
                      }`}
                    >
                      {t.badge.toLocaleString('en-IN')}
                    </span>
                  )}
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={search}
                  onChange={(e) => {
                    setSearch(e.target.value)
                    setMatchedOffset(0)
                  }}
                  placeholder="Search party, narration, ref, amount..."
                  className="pl-8 pr-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-slate-50 focus:bg-white focus:outline-none focus:border-indigo-500 w-64"
                />
              </div>

              {tab === 'unmatched' && (
                <select
                  value={sortBy}
                  onChange={(e) => setSortBy(e.target.value)}
                  className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-slate-50 text-slate-700 focus:outline-none"
                >
                  <option value="date_desc">Sort: Newest First</option>
                  <option value="date_asc">Sort: Oldest First</option>
                  <option value="amt_desc">Sort: Highest Amount</option>
                </select>
              )}
            </div>
          </div>

          {/* Period + Branch + Side Filters */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 text-xs">
            {/* Month pills */}
            <div className="flex flex-wrap items-center gap-1">
              <span className="text-[11px] font-semibold text-slate-400 mr-1 uppercase">Period:</span>
              <button
                onClick={() => {
                  setMonth('ALL')
                  setMatchedOffset(0)
                }}
                className={`px-2.5 py-1 rounded-md font-medium cursor-pointer transition-colors ${
                  month === 'ALL'
                    ? 'bg-slate-900 text-white'
                    : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                }`}
              >
                All
              </button>
              {(overview?.available_months ?? []).map((m) => (
                <button
                  key={m}
                  onClick={() => {
                    setMonth(m)
                    setMatchedOffset(0)
                  }}
                  className={`px-2.5 py-1 rounded-md font-medium cursor-pointer transition-colors ${
                    month === m
                      ? 'bg-slate-900 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  {formatMonthLabel(m)}
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-3">
              {/* Branches */}
              <div className="flex items-center gap-1">
                <span className="text-[11px] font-semibold text-slate-400 mr-1 uppercase">Branches:</span>
                <button
                  onClick={() => {
                    setSelectedBranches([])
                    setMatchedOffset(0)
                  }}
                  className={`px-2 py-1 rounded-md font-medium cursor-pointer ${
                    selectedBranches.length === 0
                      ? 'bg-indigo-600 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  All Combined
                </button>
                {(overview?.available_branches ?? []).map((br) => {
                  const active = selectedBranches.includes(br)
                  return (
                    <button
                      key={br}
                      onClick={() => toggleBranch(br)}
                      className={`px-2 py-1 rounded-md font-medium cursor-pointer ${
                        active
                          ? 'bg-indigo-600 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      {br}
                    </button>
                  )
                })}
              </div>

              {/* Direction / Side */}
              {tab !== 'brs' && tab !== 'files' && (
                <div className="flex items-center gap-1">
                  <span className="text-[11px] font-semibold text-slate-400 mr-1 uppercase">Side:</span>
                  {[
                    { id: 'ALL', label: 'All' },
                    { id: 'C', label: 'Receipts (Bk Cr / Bo Dr)' },
                    { id: 'D', label: 'Payments (Bk Dr / Bo Cr)' },
                  ].map((s) => (
                    <button
                      key={s.id}
                      onClick={() => {
                        setSide(s.id)
                        setMatchedOffset(0)
                      }}
                      className={`px-2 py-1 rounded-md font-medium cursor-pointer ${
                        side === s.id
                          ? 'bg-slate-800 text-white'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                      }`}
                    >
                      {s.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>

        {/* ACTIVE TAB CONTENT */}
        {tab === 'unmatched' && (
          <UnmatchedWorkspace
            data={unmatched}
            loading={loading}
            selectedBankIds={selectedBankIds}
            selectedBookIds={selectedBookIds}
            suggestedBankIds={suggestedBankIds}
            suggestedBookIds={suggestedBookIds}
            onToggleBank={toggleBankId}
            onToggleBook={toggleBookId}
            onClearSelection={() => {
              setSelectedBankIds([])
              setSelectedBookIds([])
            }}
            onManualMatch={handleManualMatch}
          />
        )}

        {tab === 'matched' && (
          <MatchedPairsView
            data={matched}
            loading={loading}
            matchTypeFilter={matchTypeFilter}
            onMatchTypeChange={(v) => {
              setMatchTypeFilter(v)
              setMatchedOffset(0)
            }}
            offset={matchedOffset}
            onPageChange={setMatchedOffset}
            onUnmatch={handleUnmatch}
          />
        )}

        {tab === 'brs' && overview && (
          <BrsStatementView
            brs={overview.brs}
            onSelectMonth={(m) => {
              setMonth(m)
              setTab('unmatched')
            }}
          />
        )}

        {tab === 'files' && overview && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
            <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="px-4 py-3 bg-slate-900 text-white flex items-center gap-2 text-sm font-semibold">
                <Landmark className="w-4 h-4 text-sky-400" />
                Loaded Bank Statements ({overview.bank_files.length})
              </div>
              <div className="divide-y divide-slate-100">
                {overview.bank_files.map((bf, i) => (
                  <div key={i} className="px-4 py-3 text-xs flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                        {bf.file}
                      </div>
                      <div className="text-slate-500 mt-0.5">
                        {bf.from_date} to {bf.to_date} · A/C {bf.account_no}
                      </div>
                    </div>
                    <div className="text-right tabular-nums">
                      <div className="text-slate-600">Open: {formatINR(bf.opening_balance)}</div>
                      <div className="font-semibold text-slate-900">Close: {formatINR(bf.closing_balance)}</div>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
              <div className="px-4 py-3 bg-indigo-950 text-white flex items-center gap-2 text-sm font-semibold">
                <Building2 className="w-4 h-4 text-indigo-300" />
                Loaded Book Ledgers ({overview.book_files.length})
              </div>
              <div className="divide-y divide-slate-100">
                {overview.book_files.map((bo, i) => (
                  <div key={i} className="px-4 py-3 text-xs flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                        <FolderOpen className="w-3.5 h-3.5 text-indigo-600" />
                        {bo.branch} ({bo.file})
                      </div>
                      <div className="text-slate-500 mt-0.5">
                        {bo.period || 'Ledger'} · {bo.tx_count?.toLocaleString('en-IN')} vouchers
                      </div>
                    </div>
                    <div className="text-right tabular-nums">
                      <div className="text-slate-600">Open: {formatSignedDrCr(bo.opening_balance_signed)}</div>
                      <div className="font-semibold text-slate-900">
                        Close: {formatSignedDrCr(bo.closing_balance_signed)}
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}
      </main>

      {/* MODALS */}
      <UploadModal
        open={uploadOpen}
        onClose={() => setUploadOpen(false)}
        onUpload={handleUpload}
        onReloadWorkspace={handleReloadWorkspace}
      />
      {overview && (
        <SettingsModal
          open={settingsOpen}
          onClose={() => setSettingsOpen(false)}
          config={overview.config}
          onRunReconcile={handleRunReconcile}
        />
      )}
    </div>
  )
}

export default App
