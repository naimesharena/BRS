import type { MatchedResponse, OverviewResponse, UnmatchedResponse } from './types'

async function req<T>(url: string, init?: RequestInit): Promise<T> {
  const res = await fetch(url, init)
  if (!res.ok) {
    let msg = `HTTP ${res.status}`
    try {
      const body = await res.json()
      if (body?.detail) msg = body.detail
    } catch {
      // ignore
    }
    throw new Error(msg)
  }
  return res.json() as Promise<T>
}

export function fetchOverview(month: string, branches: string[]): Promise<OverviewResponse> {
  const qs = new URLSearchParams({ month, branches: branches.join(',') })
  return req(`/api/overview?${qs.toString()}`)
}

export function fetchUnmatched(
  month: string,
  branches: string[],
  side: string,
  search: string,
  sortBy: string,
): Promise<UnmatchedResponse> {
  const qs = new URLSearchParams({
    month,
    branches: branches.join(','),
    side,
    search,
    sort_by: sortBy,
  })
  return req(`/api/unmatched?${qs.toString()}`)
}

export function fetchMatched(
  month: string,
  branches: string[],
  side: string,
  matchType: string,
  search: string,
  offset: number,
  limit = 100,
): Promise<MatchedResponse> {
  const qs = new URLSearchParams({
    month,
    branches: branches.join(','),
    side,
    match_type: matchType,
    search,
    offset: String(offset),
    limit: String(limit),
  })
  return req(`/api/matched?${qs.toString()}`)
}

export function runAutoReconcile(params: {
  date_window_days: number
  enable_group_matching: boolean
  group_date_window_days: number
  preserve_manual: boolean
}) {
  return req('/api/reconcile/run', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  })
}

export function submitManualMatch(params: {
  bank_ids: string[]
  book_ids: string[]
  note: string
  allow_variance: boolean
}) {
  return req('/api/reconcile/manual-match', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  })
}

export function submitUnmatch(matchId: string) {
  return req('/api/reconcile/unmatch', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ match_id: matchId }),
  })
}

export function fetchCandidates(bankIds: string[], bookIds: string[]) {
  return req<{ suggested_bank_ids: string[]; suggested_book_ids: string[] }>(
    '/api/reconcile/candidates',
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ bank_ids: bankIds, book_ids: bookIds, limit: 30 }),
    },
  )
}

export function reloadWorkspaceFiles() {
  return req('/api/workspace/load', { method: 'POST' })
}

export async function uploadFiles(bankFiles: File[], bookFiles: File[]) {
  const fd = new FormData()
  bankFiles.forEach((f) => fd.append('bank_files', f))
  bookFiles.forEach((f) => fd.append('book_files', f))
  return req('/api/upload', { method: 'POST', body: fd })
}
