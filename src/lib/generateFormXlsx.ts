import * as XLSX from 'xlsx'

type FormData = {
  fullName?: string
  email?: string
  category?: string
  interests?: string[]
  profileImage?: { filename?: string } | null
  appointmentDate?: string
  appointmentTime?: string
}

const CATEGORY_LABELS: Record<string, string> = {
  general: 'General Inquiry',
  support: 'Support',
  sales: 'Sales',
  feedback: 'Feedback',
}

const INTEREST_LABELS: Record<string, string> = {
  technology: 'Technology',
  design: 'Design',
  marketing: 'Marketing',
  finance: 'Finance',
  healthcare: 'Healthcare',
}

export function generateFormXlsx(data: FormData): Buffer {
  const interests =
    data.interests && data.interests.length > 0
      ? data.interests.map((i) => INTEREST_LABELS[i] ?? i).join(', ')
      : '—'

  const appointmentDate = data.appointmentDate
    ? new Date(data.appointmentDate).toLocaleDateString('en-US', {
        year: 'numeric',
        month: 'long',
        day: 'numeric',
      })
    : '—'

  const appointmentTime = data.appointmentTime
    ? new Date(data.appointmentTime).toLocaleTimeString('en-US', {
        hour: '2-digit',
        minute: '2-digit',
      })
    : '—'

  const profileImageName =
    typeof data.profileImage === 'object' && data.profileImage?.filename
      ? data.profileImage.filename
      : '—'

  const rows = [
    ['Field', 'Value'],
    ['Full Name', data.fullName ?? '—'],
    ['Email Address', data.email ?? '—'],
    ['Category', CATEGORY_LABELS[data.category ?? ''] ?? data.category ?? '—'],
    ['Interests', interests],
    ['Profile Image', profileImageName],
    ['Appointment Date', appointmentDate],
    ['Appointment Time', appointmentTime],
  ]

  const ws = XLSX.utils.aoa_to_sheet(rows)

  // Column widths
  ws['!cols'] = [{ wch: 20 }, { wch: 40 }]

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, 'Form Submission')

  return Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }))
}
