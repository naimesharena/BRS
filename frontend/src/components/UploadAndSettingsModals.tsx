import React, { useState } from 'react'
import { X, Upload, RefreshCw, Sliders, FileSpreadsheet, AlertCircle } from 'lucide-react'

interface UploadModalProps {
  open: boolean
  onClose: () => void
  onUpload: (bankFiles: File[], bookFiles: File[]) => Promise<void>
  onReloadWorkspace: () => Promise<void>
}

export const UploadModal: React.FC<UploadModalProps> = ({
  open,
  onClose,
  onUpload,
  onReloadWorkspace,
}) => {
  const [bankFiles, setBankFiles] = useState<File[]>([])
  const [bookFiles, setBookFiles] = useState<File[]>([])
  const [busy, setBusy] = useState(false)
  const [err, setErr] = useState<string | null>(null)

  if (!open) return null

  const handleUpload = async () => {
    setErr(null)
    setBusy(true)
    try {
      await onUpload(bankFiles, bookFiles)
      setBankFiles([])
      setBookFiles([])
      onClose()
    } catch (e: any) {
      setErr(e?.message || 'Upload failed')
    } finally {
      setBusy(false)
    }
  }

  const handleReload = async () => {
    setErr(null)
    setBusy(true)
    try {
      await onReloadWorkspace()
      onClose()
    } catch (e: any) {
      setErr(e?.message || 'Reload failed')
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="bg-white rounded-2xl shadow-xl border border-slate-200 max-w-lg w-full overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <div className="flex items-center gap-2 font-semibold text-slate-900">
            <Upload className="w-4 h-4 text-indigo-600" />
            Upload Bank Statements & Book Ledgers
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-slate-600 cursor-pointer">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-sm">
          <p className="text-xs text-slate-500">
            Supports HDFC Bank <code>.xls</code>/<code>.xlsx</code>, Tally Bank Ledger exports (including multi-branch books), and generic CSV/Excel statements.
          </p>

          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1.5">
              Bank Statement Files (.xls, .xlsx, .csv)
            </label>
            <input
              type="file"
              multiple
              accept=".xls,.xlsx,.csv"
              onChange={(e) => setBankFiles(Array.from(e.target.files ?? []))}
              className="block w-full text-xs text-slate-600 file:mr-3 file:py-2 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-semibold file:bg-slate-900 file:text-white hover:file:bg-slate-800 cursor-pointer border border-slate-200 rounded-lg p-1.5"
            />
            {bankFiles.length > 0 && (
              <div className="mt-1 text-[11px] text-slate-500">
                Selected: {bankFiles.map((f) => f.name).join(', ')}
              </div>
            )}
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1.5">
              Book Ledger Files — Single or Multi-Branch (.xls, .xlsx, .csv)
            </label>
            <input
              type="file"
              multiple
              accept=".xls,.xlsx,.csv"
              onChange={(e) => setBookFiles(Array.from(e.target.files ?? []))}
              className="block w-full text-xs text-slate-600 file:mr-3 file:py-2 file:px-3 file:rounded-lg file:border-0 file:text-xs file:font-semibold file:bg-indigo-600 file:text-white hover:file:bg-indigo-500 cursor-pointer border border-slate-200 rounded-lg p-1.5"
            />
            {bookFiles.length > 0 && (
              <div className="mt-1 text-[11px] text-slate-500">
                Selected: {bookFiles.map((f) => f.name).join(', ')}
              </div>
            )}
          </div>

          {err && (
            <div className="bg-rose-50 border border-rose-200 text-rose-800 rounded-lg p-2.5 text-xs flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{err}</span>
            </div>
          )}
        </div>

        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <button
            disabled={busy}
            onClick={handleReload}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 cursor-pointer disabled:opacity-50"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            Reset to Workspace Files
          </button>

          <div className="flex items-center gap-2">
            <button
              onClick={onClose}
              className="px-3 py-1.5 rounded-lg text-xs font-medium text-slate-600 hover:bg-slate-200 cursor-pointer"
            >
              Cancel
            </button>
            <button
              disabled={busy || (bankFiles.length === 0 && bookFiles.length === 0)}
              onClick={handleUpload}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 text-white hover:bg-indigo-500 disabled:opacity-40 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {busy ? 'Processing...' : 'Upload & Reconcile'}
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}

interface SettingsModalProps {
  open: boolean
  onClose: () => void
  config: {
    date_window_days: number
    enable_group_matching: boolean
    group_date_window_days: number
  }
  onRunReconcile: (params: {
    date_window_days: number
    enable_group_matching: boolean
    group_date_window_days: number
    preserve_manual: boolean
  }) => Promise<void>
}

export const SettingsModal: React.FC<SettingsModalProps> = ({
  open,
  onClose,
  config,
  onRunReconcile,
}) => {
  const [dateWindow, setDateWindow] = useState(config.date_window_days)
  const [enableGroup, setEnableGroup] = useState(config.enable_group_matching)
  const [groupWindow, setGroupWindow] = useState(config.group_date_window_days)
  const [preserveManual, setPreserveManual] = useState(true)
  const [busy, setBusy] = useState(false)

  if (!open) return null

  const handleRun = async () => {
    setBusy(true)
    try {
      await onRunReconcile({
        date_window_days: dateWindow,
        enable_group_matching: enableGroup,
        group_date_window_days: groupWindow,
        preserve_manual: preserveManual,
      })
      onClose()
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="bg-white rounded-2xl shadow-xl border border-slate-200 max-w-md w-full overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <div className="flex items-center gap-2 font-semibold text-slate-900">
            <Sliders className="w-4 h-4 text-indigo-600" />
            Auto-Reconciliation Engine Rules
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-slate-600 cursor-pointer">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs">
          <div>
            <label className="block font-semibold text-slate-800 mb-1">
              1:1 Date Clearing Window (± Days): <span className="text-indigo-600">{dateWindow} days</span>
            </label>
            <input
              type="range"
              min={0}
              max={15}
              value={dateWindow}
              onChange={(e) => setDateWindow(Number(e.target.value))}
              className="w-full accent-indigo-600"
            />
            <p className="text-slate-500 mt-0.5">
              Matches identical amounts across Bank & Book within ±{dateWindow} days (e.g. cheque clearing or settlement lag).
            </p>
          </div>

          <label className="flex items-start gap-2.5 p-3 rounded-xl border border-slate-200 bg-slate-50 cursor-pointer">
            <input
              type="checkbox"
              checked={enableGroup}
              onChange={(e) => setEnableGroup(e.target.checked)}
              className="mt-0.5 accent-indigo-600"
            />
            <div>
              <div className="font-semibold text-slate-800">
                Enable Multi-Branch / Group Subset Matching (N:1 & 1:N)
              </div>
              <div className="text-slate-500 mt-0.5">
                Automatically reconciles consolidated NEFT/UPI settlements (e.g. Daimler/Kataria split across Hazira + Palsana + Valsad) summing to one bank line.
              </div>
            </div>
          </label>

          {enableGroup && (
            <div>
              <label className="block font-semibold text-slate-800 mb-1">
                Group Match Date Window (± Days): <span className="text-indigo-600">{groupWindow} days</span>
              </label>
              <input
                type="range"
                min={0}
                max={5}
                value={groupWindow}
                onChange={(e) => setGroupWindow(Number(e.target.value))}
                className="w-full accent-indigo-600"
              />
            </div>
          )}

          <label className="flex items-center gap-2 text-slate-700 cursor-pointer">
            <input
              type="checkbox"
              checked={preserveManual}
              onChange={(e) => setPreserveManual(e.target.checked)}
              className="accent-indigo-600"
            />
            <span>Preserve existing manual matches</span>
          </label>
        </div>

        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex justify-end gap-2">
          <button
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg text-xs font-medium text-slate-600 hover:bg-slate-200 cursor-pointer"
          >
            Cancel
          </button>
          <button
            disabled={busy}
            onClick={handleRun}
            className="px-4 py-1.5 rounded-lg text-xs font-semibold bg-slate-900 text-white hover:bg-slate-800 cursor-pointer disabled:opacity-50"
          >
            {busy ? 'Running Engine...' : 'Re-Run Auto Match'}
          </button>
        </div>
      </div>
    </div>
  )
}
