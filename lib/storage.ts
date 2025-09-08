import path from "path"
import fs from "fs"

let blobAvailable = false
try {
	// Use eval to avoid Next.js static resolution when the package isn't installed
	// eslint-disable-next-line no-eval
	const req: any = eval("require")
	if (req) {
		try {
			// If resolve works, the package exists
			req.resolve && req.resolve("@vercel/blob")
			blobAvailable = true
		} catch {
			blobAvailable = false
		}
	}
} catch {}

// Lazy imports to avoid ESM interop issues and static analysis
async function getBlobClient() {
	// eslint-disable-next-line no-new-func
	const dynamicImport = new Function("m", "return import(m)") as (m: string) => Promise<any>
	return dynamicImport("@vercel/blob")
}

const DATA_DIR = path.join(process.cwd(), "data")
const BLOB_TOKEN = process.env.BLOB_READ_WRITE_TOKEN
const BLOB_URL = process.env.BLOB_READ_WRITE_URL

export type StorageDriver = {
	listFiles: () => Promise<string[]>
	getFileBuffer: (name: string) => Promise<Buffer | null>
	putFileBuffer: (name: string, buffer: Buffer) => Promise<void>
}

function isBlobMode(): boolean {
	return !!(BLOB_TOKEN || BLOB_URL)
}

// Local filesystem implementation
const fsDriver: StorageDriver = {
	async listFiles() {
		if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true })
		return fs
			.readdirSync(DATA_DIR)
			.filter((f) => f.toLowerCase().endsWith(".xlsx") && !f.startsWith("~$"))
			.sort()
	},
	async getFileBuffer(name: string) {
		if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true })
		const filePath = path.join(DATA_DIR, path.basename(name))
		if (!fs.existsSync(filePath)) return null
		return fs.readFileSync(filePath)
	},
	async putFileBuffer(name: string, buffer: Buffer) {
		if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true })
		const filePath = path.join(DATA_DIR, path.basename(name))
		fs.writeFileSync(filePath, buffer)
	},
}

// Vercel Blob implementation
const blobDriver: StorageDriver = {
	async listFiles() {
		const { list } = await getBlobClient()
		const { blobs } = await list({ token: BLOB_TOKEN })
		return blobs
			.filter((b) => b.pathname.toLowerCase().endsWith(".xlsx") && !path.basename(b.pathname).startsWith("~$"))
			.map((b) => path.basename(b.pathname))
			.sort()
	},
	async getFileBuffer(name: string) {
		const { get } = await getBlobClient()
		try {
			const res = await get(name, { token: BLOB_TOKEN })
			const arrayBuffer = await res.arrayBuffer()
			return Buffer.from(arrayBuffer)
		} catch {
			return null
		}
	},
	async putFileBuffer(name: string, buffer: Buffer) {
		const { put } = await getBlobClient()
		await put(name, buffer, { access: "public", token: BLOB_TOKEN })
	},
}

export function getStorage(): StorageDriver {
	return isBlobMode() ? blobDriver : fsDriver
}
