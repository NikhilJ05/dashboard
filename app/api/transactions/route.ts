import { NextResponse } from "next/server"
import ExcelJS from "exceljs"
import path from "path"
import fs from "fs"
import { getStorage } from "@/lib/storage"

export const runtime = "nodejs"
export const dynamic = "force-dynamic"

type TransactionInput = {
  date?: string
  product?: string
  jn?: string // "J" or "N"
  weight?: number
}

const DATA_DIR = path.join(process.cwd(), "data")
function resolveFilePath(searchParams: URLSearchParams): string {
  const fileParam = searchParams.get("file")
  const safe = fileParam && !fileParam.includes("..") ? fileParam : "transactions.xlsx"
  return path.join(DATA_DIR, safe!)
}

async function ensureWorkbookBlobAware(fileName: string): Promise<{ workbook: ExcelJS.Workbook; name: string }> {
  const storage = getStorage()
  const safeName = path.basename(fileName)
  const workbook = new ExcelJS.Workbook()
  const existing = await storage.getFileBuffer(safeName)
  if (existing) {
    await workbook.xlsx.load(existing)
  } else {
    const sheet = workbook.addWorksheet("Transactions")
    sheet.getRow(1).values = [
      "Date",
      "Product",
      "Type",
      "Weight",
      "Purity",
      "Fine",
      "Labour",
      "Amount",
      "PaymentMode",
      "Balance",
      "CustomerName",
      "CustomerPhone",
      "",
      "Rate",
    ]
    sheet.getCell("N2").value = 7000
    const widths = [12, 18, 12, 10, 10, 12, 10, 14, 14, 14, 18, 16, 4, 8]
    widths.forEach((w, idx) => {
      const col = sheet.getColumn(idx + 1)
      col.width = w
    })
  }
  return { workbook, name: safeName }
}

export async function POST(req: Request) {
  try {
    const body = (await req.json()) as TransactionInput

    const url = new URL(req.url)
    const storage = getStorage()
    const fileParam = url.searchParams.get("file")
    const fileName = fileParam && !fileParam.includes("..") ? fileParam : "transactions.xlsx"
    const { workbook, name } = await ensureWorkbookBlobAware(fileName)
    const sheet = workbook.worksheets[0]

    // Try to detect header row and column indices by labels
    const normalize = (s: string) => s.toLowerCase().replace(/[^a-z]/g, "")
    let headerRowIdx = 0
    let colIndex: Record<string, number> = {}
    for (let r = 1; r <= Math.min(50, sheet.rowCount || 50); r++) {
      const a = normalize(sheet.getCell(`A${r}`).text || "")
      const b = normalize(sheet.getCell(`B${r}`).text || "")
      if (a === "date" && b === "product") {
        headerRowIdx = r
        // Map columns dynamically
        const headers = sheet.getRow(r)
        headers.eachCell((cell, col) => {
          const key = normalize(cell.text || "")
          if (key) colIndex[key] = col
        })
        break
      }
    }

    if (!headerRowIdx) {
      return NextResponse.json(
        { ok: false, error: "Could not locate header row with 'Date' and 'Product'" },
        { status: 500 },
      )
    }

    const idx = (name: string, fallback: number) => {
      const k = normalize(name)
      return colIndex[k] ?? fallback
    }

    const DATE = idx("date", 1)
    const PRODUCT = idx("product", 2)
    const JN = idx("jn", 3)
    const GWEIGH = idx("gweigh", 4)
    const TONCH = idx("tonch", 5)
    const PURITY = idx("purity", 6)
    const FINE = idx("fine", 7)
    // optional columns that may have formulas we should preserve
    const CLOSBAL = colIndex[normalize("closbal")] || 8
    const LABOUR = colIndex[normalize("labour")] || 9

    // Find last data row: scan down from header+1 until empty Date
    let last = headerRowIdx
    for (let r = headerRowIdx + 1; r <= sheet.rowCount + 5; r++) {
      const dateText = sheet.getCell(r, DATE).text
      const productText = sheet.getCell(r, PRODUCT).text
      if (!dateText && !productText) break
      last = r
    }
    const rowIndex = last + 1

    // Copy formulas from the previous row for computed columns
    const prevRow = sheet.getRow(last)
    const newRow = sheet.getRow(rowIndex)
    const replacer = (formula?: string) =>
      formula ? formula.replace(new RegExp(`${last}`, "g"), String(rowIndex)) : undefined

    ;[FINE, CLOSBAL, LABOUR].forEach((col) => {
      const src = prevRow.getCell(col)
      // If previous cell has a formula, carry it to the new row adjusting row number
      const model: any = src as any
      const f = model._value && model._value.formula ? String(model._value.formula) : (src as any).formula
      const newFormula = replacer(f)
      if (newFormula) {
        newRow.getCell(col).value = { formula: newFormula }
      }
    })

    // Assign user-entered values
    newRow.getCell(DATE).value = body.date || new Date().toISOString().slice(0, 10)
    if (body.product) newRow.getCell(PRODUCT).value = body.product
    if (body.jn) newRow.getCell(JN).value = body.jn
    if (typeof body.weight === "number") newRow.getCell(GWEIGH).value = body.weight
    newRow.getCell(TONCH).value = 92.5
    newRow.getCell(PURITY).value = 98.5
    // Do not set FINE/CLOS.BAL/LABOUR explicitly — formulas will calculate

    // Commit row
    newRow.commit()

    try {
      // Write using storage abstraction (works locally and on Vercel Blob)
      const buffer = await workbook.xlsx.writeBuffer()
      await storage.putFileBuffer(name, Buffer.from(buffer))
    } catch (e) {
      const err = e as NodeJS.ErrnoException
      const code = err.code || "UNKNOWN"
      const msg = err.message
      // Common on Windows if the file is open in Excel
      if (code === "EBUSY" || code === "EPERM" || code === "EACCES") {
        return NextResponse.json(
          {
            ok: false,
            error: `Cannot write to Excel file. If using local file, please close it and try again.`,
            code,
          },
          { status: 423 },
        )
      }
      // Read-only filesystem (e.g., Vercel) without Blob configured
      if (code === "EROFS") {
        return NextResponse.json(
          {
            ok: false,
            error:
              "Read-only filesystem. Configure Vercel Blob: set BLOB_READ_WRITE_URL in Vercel environment variables and redeploy.",
            code,
          },
          { status: 500 },
        )
      }
      return NextResponse.json({ ok: false, error: msg, code }, { status: 500 })
    }

    return NextResponse.json({ ok: true, row: rowIndex, file: name })
  } catch (err) {
    return NextResponse.json({ ok: false, error: (err as Error).message }, { status: 500 })
  }
}

export async function GET(req: Request) {
  try {
    const url = new URL(req.url)
    const fileParam = url.searchParams.get("file")
    const fileName = fileParam && !fileParam.includes("..") ? fileParam : "transactions.xlsx"
    const { workbook } = await ensureWorkbookBlobAware(fileName)
    const sheet = workbook.getWorksheet("Transactions") || workbook.worksheets[0]

    // Extract rate from N2 if present
    const rateCell = sheet.getCell("N2")
    const rate = typeof rateCell.value === "number" ? rateCell.value : 7000

    // Rows start from 3 (row 1 header, row 2 metadata like rate)
    const rows = [] as Array<{
      id: string
      date: string
      product: string
      type: "purchase" | "sale" | "payment"
      weight?: number
      purity?: number
      fine?: number
      labour?: number
      amount: number
      paymentMode: "cash" | "online" | "rtgs" | "cheque"
      balance: number
      customerName?: string
      customerPhone?: string
    }>

    const last = sheet.lastRow?.number ?? 2
    for (let r = 3; r <= last; r++) {
      const date = sheet.getCell(`A${r}`).text
      const product = sheet.getCell(`B${r}`).text
      const typeText = sheet.getCell(`C${r}`).text as "purchase" | "sale" | "payment"
      const weightVal = sheet.getCell(`D${r}`).value
      const purityVal = sheet.getCell(`E${r}`).value
      const fineText = sheet.getCell(`F${r}`).text
      const labourVal = sheet.getCell(`G${r}`).value
      const amountText = sheet.getCell(`H${r}`).text
      const paymentModeText = sheet.getCell(`I${r}`).text as "cash" | "online" | "rtgs" | "cheque"
      const balanceText = sheet.getCell(`J${r}`).text
      const customerName = sheet.getCell(`K${r}`).text
      const customerPhone = sheet.getCell(`L${r}`).text

      if (!date && !product && !typeText) continue

      const weight = typeof weightVal === "number" ? weightVal : Number.parseFloat(String(weightVal ?? "")) || undefined
      const purity = typeof purityVal === "number" ? purityVal : Number.parseFloat(String(purityVal ?? "")) || undefined
      const labour = typeof labourVal === "number" ? labourVal : Number.parseFloat(String(labourVal ?? "")) || undefined
      const fine = fineText ? Number.parseFloat(fineText) : undefined
      const amount = amountText ? Number.parseFloat(amountText) : 0
      const balance = balanceText ? Number.parseFloat(balanceText) : 0

      rows.push({
        id: `${r}`,
        date,
        product,
        type: typeText,
        weight,
        purity,
        fine,
        labour,
        amount,
        paymentMode: paymentModeText,
        balance,
        customerName: customerName || undefined,
        customerPhone: customerPhone || undefined,
      })
    }

    return NextResponse.json({ ok: true, rate, transactions: rows })
  } catch (err) {
    return NextResponse.json({ ok: false, error: (err as Error).message }, { status: 500 })
  }
}


