export function formatINR(value: number | null | undefined, showSign = false): string {
  if (value === null || value === undefined || Number.isNaN(value)) return '—'
  const abs = Math.abs(value)
  const formatted = abs.toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })
  if (value < -0.005) return `-₹${formatted}`
  if (showSign && value > 0.005) return `+₹${formatted}`
  return `₹${formatted}`
}

export function formatSignedDrCr(value: number): string {
  const abs = Math.abs(value).toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })
  return `₹${abs} ${value >= 0 ? 'Dr' : 'Cr'}`
}

export function formatMonthLabel(ym: string): string {
  if (ym === 'ALL') return 'All Months (Apr–Sep 2026)'
  const [y, m] = ym.split('-')
  const names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
  const idx = Number(m) - 1
  return `${names[idx] ?? m} ${y}`
}

export function formatDateShort(iso: string): string {
  if (!iso || iso.length < 10) return iso
  const [y, m, d] = iso.split('-')
  const names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
  return `${d} ${names[Number(m) - 1] ?? m} ${y.slice(2)}`
}
