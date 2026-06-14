import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  HeadingLevel,
  AlignmentType,
  BorderStyle,
  Table,
  TableRow,
  TableCell,
  WidthType,
  ShadingType,
} from 'docx'
import { readFile } from 'fs/promises'
import { join, extname } from 'path'
import sharp from 'sharp'

type FormData = {
  fullName?: string
  email?: string
  category?: string
  interests?: string[]
  profileImage?: { filename?: string; width?: number; height?: number } | null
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

// docx only supports these image types natively
const SUPPORTED_TYPES = new Set(['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.svg', '.tiff'])

async function loadImageData(
  filename: string,
  srcWidth: number,
  srcHeight: number,
): Promise<{ data: Buffer; type: 'png' | 'jpg'; width: number; height: number } | null> {
  try {
    const filePath = join(process.cwd(), 'media', filename)
    const ext = extname(filename).toLowerCase()

    const raw = await readFile(filePath)

    // Convert unsupported formats (e.g. webp) to PNG via sharp
    const data = SUPPORTED_TYPES.has(ext) ? raw : Buffer.from(await sharp(raw).png().toBuffer())
    const type = ext === '.jpg' || ext === '.jpeg' ? 'jpg' : 'png'

    // Scale down to max 400px wide while keeping aspect ratio
    const MAX_WIDTH = 400
    const ratio = srcWidth > 0 && srcHeight > 0 ? srcHeight / srcWidth : 1
    const width = Math.min(srcWidth || MAX_WIDTH, MAX_WIDTH)
    const height = Math.round(width * ratio)

    return { data, type, width, height }
  } catch {
    return null
  }
}

function labelRow(label: string, value: string): TableRow {
  return new TableRow({
    children: [
      new TableCell({
        width: { size: 35, type: WidthType.PERCENTAGE },
        shading: { type: ShadingType.CLEAR, fill: 'F2F2F2' },
        children: [
          new Paragraph({
            children: [new TextRun({ text: label, bold: true, size: 22 })],
          }),
        ],
      }),
      new TableCell({
        width: { size: 65, type: WidthType.PERCENTAGE },
        children: [
          new Paragraph({
            children: [new TextRun({ text: value || '—', size: 22 })],
          }),
        ],
      }),
    ],
  })
}

export async function generateFormDocx(data: FormData): Promise<Buffer> {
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

  const imageMedia =
    data.profileImage?.filename
      ? await loadImageData(
          data.profileImage.filename,
          data.profileImage.width ?? 0,
          data.profileImage.height ?? 0,
        )
      : null

  const imageSection = imageMedia
    ? [
        new Paragraph({
          text: 'Profile Image',
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 400, after: 200 },
        }),
        new Paragraph({
          children: [
            new ImageRun({
              data: imageMedia.data,
              transformation: { width: imageMedia.width, height: imageMedia.height },
              type: imageMedia.type,
            }),
          ],
        }),
      ]
    : []

  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({
            text: 'Form Submission',
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 },
          }),

          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
              bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
              left: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
              right: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
              insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
              insideVertical: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
            },
            rows: [
              labelRow('Full Name', data.fullName ?? '—'),
              labelRow('Email Address', data.email ?? '—'),
              labelRow('Category', CATEGORY_LABELS[data.category ?? ''] ?? data.category ?? '—'),
              labelRow('Interests', interests),
              labelRow('Appointment Date', appointmentDate),
              labelRow('Appointment Time', appointmentTime),
            ],
          }),

          ...imageSection,
        ],
      },
    ],
  })

  return Buffer.from(await Packer.toBuffer(doc))
}
