import { NextResponse } from "next/server"
import path from "path"
import fs from "fs"
import { getStorage } from "@/lib/storage"

export const runtime = "nodejs"
export const dynamic = "force-dynamic"

const DATA_DIR = path.join(process.cwd(), "data")

export async function GET() {
  try {
    const storage = getStorage()
    const files = await storage.listFiles()
    return NextResponse.json({ ok: true, files })
  } catch (e) {
    return NextResponse.json({ ok: false, error: (e as Error).message }, { status: 500 })
  }
}

export async function POST(req: Request) {
  try {
    const form = await req.formData()
    const file = form.get("file") as File | null
    if (!file) return NextResponse.json({ ok: false, error: "No file" }, { status: 400 })
    const name = (form.get("name") as string | null) || file.name
    if (!name.toLowerCase().endsWith(".xlsx")) {
      return NextResponse.json({ ok: false, error: "Only .xlsx files are allowed" }, { status: 400 })
    }
    const array = await file.arrayBuffer()
    const buffer = Buffer.from(array)
    const storage = getStorage()
    const safe = path.basename(name)
    await storage.putFileBuffer(safe, buffer)
    return NextResponse.json({ ok: true, file: safe })
  } catch (e) {
    return NextResponse.json({ ok: false, error: (e as Error).message }, { status: 500 })
  }
}


