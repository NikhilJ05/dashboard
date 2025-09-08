import { NextResponse } from "next/server"
import path from "path"
import fs from "fs"

export const runtime = "nodejs"
export const dynamic = "force-dynamic"

const DATA_DIR = path.join(process.cwd(), "data")

export async function GET() {
  try {
    if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true })
    const files = fs
      .readdirSync(DATA_DIR)
      .filter((f) => f.toLowerCase().endsWith(".xlsx") && !f.startsWith("~$"))
      .sort()
    return NextResponse.json({ ok: true, files })
  } catch (e) {
    return NextResponse.json({ ok: false, error: (e as Error).message }, { status: 500 })
  }
}

export async function POST(req: Request) {
  try {
    if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true })
    const form = await req.formData()
    const file = form.get("file") as File | null
    if (!file) return NextResponse.json({ ok: false, error: "No file" }, { status: 400 })
    const name = (form.get("name") as string | null) || file.name
    if (!name.toLowerCase().endsWith(".xlsx")) {
      return NextResponse.json({ ok: false, error: "Only .xlsx files are allowed" }, { status: 400 })
    }
    const array = await file.arrayBuffer()
    const buffer = Buffer.from(array)
    const target = path.join(DATA_DIR, path.basename(name))
    fs.writeFileSync(target, buffer)
    return NextResponse.json({ ok: true, file: path.basename(target) })
  } catch (e) {
    return NextResponse.json({ ok: false, error: (e as Error).message }, { status: 500 })
  }
}


