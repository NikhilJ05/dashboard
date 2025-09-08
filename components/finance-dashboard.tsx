"use client"

import { useEffect, useMemo, useState } from "react"
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card"
import { Button } from "@/components/ui/button"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select"
import { Badge } from "@/components/ui/badge"
// Dialog removed; Quick Add is always visible
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table"
import { TrendingUp, DollarSign, Package, Search, Filter, FileText, Calculator, Download } from "lucide-react"
// Charts removed as per request
import type { Transaction } from "@/types/transaction"

const initialTransactions: Transaction[] = [
  {
    id: "1",
    date: "2024-01-08",
    product: "Fine Jama",
    type: "sale",
    weight: 418,
    purity: 80,
    fine: 334.4, // weight * purity / 100
    labour: 543.4,
    amount: 35958.5,
    paymentMode: "cash",
    balance: 35958.5,
    customerName: "Rajesh Kumar",
    customerPhone: "+91 9876543210",
  },
  {
    id: "2",
    date: "2024-01-08",
    product: "Cover",
    type: "sale",
    weight: 50,
    purity: 92.5,
    fine: 46.25, // weight * purity / 100
    labour: 65,
    amount: 5417.5,
    paymentMode: "online",
    balance: 41376,
    customerName: "Priya Sharma",
    customerPhone: "+91 9876543211",
  },
  {
    id: "3",
    date: "2024-01-08",
    product: "Purse",
    type: "purchase",
    weight: 100.5,
    purity: 92.5,
    fine: 92.96, // weight * purity / 100
    labour: 440.5,
    amount: -14732,
    paymentMode: "cash",
    balance: 26644,
  },
]

const paymentModeData = [
  { mode: "Cash", amount: 89500, count: 15, color: "#059669" },
  { mode: "Online", amount: 49000, count: 8, color: "#10b981" },
  { mode: "RTGS", amount: 50000, count: 3, color: "#34d399" },
  { mode: "Cheque", amount: 31623, count: 5, color: "#6ee7b7" },
]

const balanceData = [
  { date: "Jan 1", balance: 0 },
  { date: "Jan 8", balance: 26644 },
  { date: "Jan 15", balance: 45230 },
  { date: "Jan 22", balance: 52100 },
  { date: "Jan 29", balance: 48750 },
]

export function FinanceDashboard() {
  const [transactions, setTransactions] = useState<Transaction[]>(initialTransactions)
  // Removed dialog states; Quick Add is inline
  const [searchTerm, setSearchTerm] = useState("")
  const [filterType, setFilterType] = useState<string>("all")
  const [newTransaction, setNewTransaction] = useState({
    date: "",
    product: "",
    type: "sale" as "purchase" | "sale" | "payment",
    weight: "",
    purity: "",
    labour: "",
    amount: "",
    paymentMode: "cash" as "cash" | "online" | "rtgs" | "cheque",
    customerName: "",
    customerPhone: "",
  })

  const totalBalance = useMemo(() => transactions.reduce((sum, t) => sum + t.amount, 0), [transactions])
  const totalSales = useMemo(
    () => transactions.filter((t) => t.type === "sale").reduce((sum, t) => sum + t.amount, 0),
    [transactions],
  )
  const totalPurchases = useMemo(
    () => Math.abs(transactions.filter((t) => t.type === "purchase").reduce((sum, t) => sum + t.amount, 0)),
    [transactions],
  )

  const filteredTransactions = useMemo(() => {
    const term = searchTerm.toLowerCase().trim()
    return transactions.filter((transaction) => {
      const matchesSearch = !term || transaction.product.toLowerCase().includes(term)
      const matchesFilter = filterType === "all" || transaction.type === filterType
      return matchesSearch && matchesFilter
    })
  }, [transactions, searchTerm, filterType])

  const calculateFine = (weight: number, purity: number) => {
    return (weight * purity) / 100
  }

  const calculateAmount = (weight: number, purity: number, labour: number, rate = 7000) => {
    const fine = calculateFine(weight, purity)
    return fine * rate + labour
  }

  const handleAddTransaction = async () => {

    const weight = newTransaction.weight ? Number.parseFloat(newTransaction.weight) : 0
    const purity = newTransaction.purity ? Number.parseFloat(newTransaction.purity) : 0
    const labour = newTransaction.labour ? Number.parseFloat(newTransaction.labour) : 0
    try {
      const file = (typeof window !== "undefined" && localStorage.getItem("workbook")) || "transactions.xlsx"
      const resp = await fetch(`/api/transactions?file=${encodeURIComponent(file)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          date: newTransaction.date || new Date().toISOString().slice(0, 10),
          product: newTransaction.product || "Item",
          jn: (newTransaction as any).jn || "N",
      weight: weight || undefined,
        }),
      })
      const data = await resp.json()
      if (!resp.ok || !data.ok) {
        alert(data.error || "Failed to save. If deployed, ensure BLOB_READ_WRITE_URL is set in Vercel.")
        throw new Error(data.error || "Failed to save")
      }

      // Reload from backend to reflect true Excel formulas and balance
      const listResp = await fetch(`/api/transactions?file=${encodeURIComponent(file)}`, { cache: "no-store" })
      const listData = await listResp.json()
      if (listResp.ok && listData.ok) {
        const rows: Transaction[] = (listData.transactions || []).map((r: any) => ({
          id: r.id,
          date: r.date,
          product: r.product,
          type: r.type,
          weight: r.weight,
          purity: r.purity,
          fine: r.fine,
          labour: r.labour,
          amount: r.amount,
          paymentMode: r.paymentMode,
          balance: r.balance,
          customerName: r.customerName,
          customerPhone: r.customerPhone,
        }))
        setTransactions(rows.sort((a, b) => (a.id < b.id ? 1 : -1)))
      } else {
        alert("Failed to reload transactions after save.")
      }
    } catch (e) {
      console.error(e)
      return
    }
    setNewTransaction({
      date: "",
      product: "",
      type: "sale",
      weight: "",
      purity: "",
      labour: "",
      amount: "",
      paymentMode: "cash",
      customerName: "",
      customerPhone: "",
    })
  }

  useEffect(() => {
    const load = async () => {
      try {
        const file = (typeof window !== "undefined" && localStorage.getItem("workbook")) || "transactions.xlsx"
        const resp = await fetch(`/api/transactions?file=${encodeURIComponent(file)}`, { cache: "no-store" })
        const data = await resp.json()
        if (resp.ok && data.ok) {
          const rows: Transaction[] = (data.transactions || []).map((r: any) => ({
            id: r.id,
            date: r.date,
            product: r.product,
            type: r.type,
            weight: r.weight,
            purity: r.purity,
            fine: r.fine,
            labour: r.labour,
            amount: r.amount,
            paymentMode: r.paymentMode,
            balance: r.balance,
            customerName: r.customerName,
            customerPhone: r.customerPhone,
          }))
          setTransactions(rows.sort((a, b) => (a.id < b.id ? 1 : -1)))
        }
      } catch (e) {
        console.error(e)
      }
    }
    load()
  }, [])

  const generateInvoice = (transaction: Transaction) => {
    const invoiceContent = `
CHAMAN JI - JEWELRY INVOICE
================================

Invoice #: INV-${transaction.id}
Date: ${new Date(transaction.date).toLocaleDateString()}

Customer Details:
Name: ${transaction.customerName || "N/A"}
Phone: ${transaction.customerPhone || "N/A"}

Product Details:
Product: ${transaction.product}
Weight: ${transaction.weight || "N/A"}g
Purity: ${transaction.purity || "N/A"}%
Fine Gold: ${transaction.fine?.toFixed(2) || "N/A"}g
Labour: ₹${transaction.labour || 0}

Payment Details:
Amount: ₹${Math.abs(transaction.amount).toLocaleString()}
Payment Mode: ${transaction.paymentMode.toUpperCase()}
Balance: ₹${transaction.balance.toLocaleString()}

Thank you for your business!
    `

    const blob = new Blob([invoiceContent], { type: "text/plain" })
    const url = URL.createObjectURL(blob)
    const a = document.createElement("a")
    a.href = url
    a.download = `invoice-${transaction.id}.txt`
    document.body.appendChild(a)
    a.click()
    document.body.removeChild(a)
    URL.revokeObjectURL(url)
  }

  const generatePDFInvoice = async (transaction: Transaction) => {
    // Dynamic import to avoid SSR issues
    const jsPDF = (await import("jspdf")).default

    const doc = new jsPDF()
    const pageWidth = doc.internal.pageSize.width
    const pageHeight = doc.internal.pageSize.height

    const primaryColor: [number, number, number] = [5, 150, 105]
    const secondaryColor: [number, number, number] = [16, 185, 129]
    const textColor: [number, number, number] = [31, 41, 55]
    const lightGray: [number, number, number] = [249, 250, 251]
    const borderColor: [number, number, number] = [209, 213, 219]
    const setFill = (rgb: [number, number, number]) => doc.setFillColor(rgb[0], rgb[1], rgb[2])
    const setText = (rgb: [number, number, number]) => doc.setTextColor(rgb[0], rgb[1], rgb[2])
    const setDraw = (rgb: [number, number, number]) => doc.setDrawColor(rgb[0], rgb[1], rgb[2])

    // Store details (editable via header edit or programmatically)
    const storeName = (typeof window !== "undefined" && localStorage.getItem("storeName")) || "Your Store"
    const storePhone = (typeof window !== "undefined" && localStorage.getItem("storePhone")) || ""
    const storeEmail = (typeof window !== "undefined" && localStorage.getItem("storeEmail")) || ""
    const storeAddress = (typeof window !== "undefined" && localStorage.getItem("storeAddress")) || ""
    const storeGST = (typeof window !== "undefined" && localStorage.getItem("storeGST")) || ""
    const storePAN = (typeof window !== "undefined" && localStorage.getItem("storePAN")) || ""

    setFill(primaryColor)
    doc.rect(0, 0, pageWidth, 50, "F")

    // Subtle overlay skipped to avoid jsPDF type issues

    doc.setTextColor(255, 255, 255)
    doc.setFontSize(32)
    doc.setFont("helvetica", "bold")
    doc.text(storeName, 20, 25)

    doc.setFontSize(11)
    doc.setFont("helvetica", "normal")
    if (storeAddress) {
      doc.setFontSize(10)
      doc.text(storeAddress, 20, 37)
    }
    if (storePhone || storeEmail) {
      doc.setFontSize(10)
      const contact = [storePhone ? `📞 ${storePhone}` : "", storeEmail ? `📧 ${storeEmail}` : ""].filter(Boolean).join("   ")
      if (contact) doc.text(contact, 20, 44)
    }

    doc.setFillColor(255, 255, 255)
    doc.roundedRect(pageWidth - 85, 10, 75, 30, 3, 3, "F")
    setDraw(primaryColor)
    doc.setLineWidth(1.5)
    doc.roundedRect(pageWidth - 85, 10, 75, 30, 3, 3, "S")

    setText(primaryColor)
    doc.setFontSize(16)
    doc.setFont("helvetica", "bold")
    doc.text("INVOICE", pageWidth - 47.5, 20, { align: "center" })

    doc.setFontSize(9)
    doc.setFont("helvetica", "normal")
    doc.text(`#INV-${transaction.id}`, pageWidth - 47.5, 27, { align: "center" })
    doc.text(`${new Date(transaction.date).toLocaleDateString("en-IN")}`, pageWidth - 47.5, 33, { align: "center" })

    let yPos = 65
    setFill(primaryColor)
    doc.rect(20, yPos, pageWidth - 40, 12, "F")
    doc.setTextColor(255, 255, 255)
    doc.setFontSize(14)
    doc.setFont("helvetica", "bold")
    doc.text("BILL TO", 25, yPos + 8)

    yPos += 20
    setText(textColor)
    doc.setFontSize(12)
    doc.setFont("helvetica", "bold")
    doc.text(`${transaction.customerName || "Walk-in Customer"}`, 25, yPos)

    doc.setFontSize(10)
    doc.setFont("helvetica", "normal")
    if (transaction.customerPhone) {
      doc.text(`📞 ${transaction.customerPhone}`, 25, yPos + 8)
    }
    doc.text(`📧 customer@email.com`, 25, yPos + 16)

    doc.setFontSize(10)
    doc.setFont("helvetica", "normal")
    if (storeGST) doc.text(`GST: ${storeGST}`, pageWidth - 85, yPos)
    if (storePAN) doc.text(`PAN: ${storePAN}`, pageWidth - 85, yPos + 8)
    if (storePhone) doc.text(`📞 ${storePhone}`, pageWidth - 85, yPos + 16)

    yPos += 35
    doc.setFillColor(...primaryColor)
    doc.rect(20, yPos, pageWidth - 40, 12, "F")
    doc.setTextColor(255, 255, 255)
    doc.setFontSize(14)
    doc.setFont("helvetica", "bold")
    doc.text("ITEM DETAILS", 25, yPos + 8)

    yPos += 20
    doc.setTextColor(...textColor)
    doc.setFontSize(10)
    doc.setFont("helvetica", "bold")

    const headers = ["Description", "Weight", "Purity", "Fine Gold", "Rate/g", "Labour", "Amount"]
    const colWidths = [45, 20, 20, 22, 22, 22, 24]
    let xPos = 25

    setFill(lightGray)
    doc.rect(20, yPos - 2, pageWidth - 40, 12, "F")
    setDraw(borderColor)
    doc.setLineWidth(0.5)
    doc.rect(20, yPos - 2, pageWidth - 40, 12, "S")

    headers.forEach((header, i) => {
      doc.text(header, xPos + 2, yPos + 6)
      xPos += colWidths[i]
    })

    yPos += 15
    doc.setFont("helvetica", "normal")
    xPos = 25

    const rate = 7000
    const productData = [
      transaction.product,
      transaction.weight ? `${transaction.weight}g` : "N/A",
      transaction.purity ? `${transaction.purity}%` : "N/A",
      transaction.fine ? `${transaction.fine.toFixed(2)}g` : "N/A",
      `₹${rate.toLocaleString()}`,
      transaction.labour ? `₹${transaction.labour.toLocaleString()}` : "₹0",
      `₹${Math.abs(transaction.amount).toLocaleString()}`,
    ]

    productData.forEach((data, i) => {
      const textWidth = doc.getTextWidth(data)
      const cellWidth = colWidths[i]

      if (i >= 4) {
        // Amount columns
        doc.text(data, xPos + cellWidth - 2, yPos + 6, { align: "right" })
      } else {
        doc.text(data, xPos + 2, yPos + 6)
      }
      xPos += cellWidth
    })

    setDraw(borderColor)
    doc.setLineWidth(0.5)

    // Vertical lines
    xPos = 20
    for (let i = 0; i <= headers.length; i++) {
      doc.line(xPos, yPos - 17, xPos, yPos + 12)
      if (i < headers.length) xPos += colWidths[i]
    }

    // Horizontal lines
    doc.line(20, yPos - 17, pageWidth - 20, yPos - 17) // Top
    doc.line(20, yPos - 5, pageWidth - 20, yPos - 5) // Header separator
    doc.line(20, yPos + 12, pageWidth - 20, yPos + 12) // Bottom

    yPos += 30
    const summaryX = pageWidth - 110
    const summaryWidth = 90

    setFill(lightGray)
    doc.roundedRect(summaryX, yPos, summaryWidth, 50, 2, 2, "F")
    setDraw(borderColor)
    doc.setLineWidth(0.5)
    doc.roundedRect(summaryX, yPos, summaryWidth, 50, 2, 2, "S")

    setText(textColor)
    doc.setFont("helvetica", "normal")
    doc.setFontSize(10)

    const goldValue = (transaction.fine || 0) * rate
    const labourCost = transaction.labour || 0
    const subtotal = goldValue + labourCost
    const gst = subtotal * 0.03
    const total = subtotal + gst

    const calcY = yPos + 8
    doc.text("Gold Value:", summaryX + 5, calcY)
    doc.text(`₹${goldValue.toLocaleString()}`, summaryX + summaryWidth - 5, calcY, { align: "right" })

    doc.text("Labour Charges:", summaryX + 5, calcY + 8)
    doc.text(`₹${labourCost.toLocaleString()}`, summaryX + summaryWidth - 5, calcY + 8, { align: "right" })

    doc.text("Subtotal:", summaryX + 5, calcY + 16)
    doc.text(`₹${subtotal.toLocaleString()}`, summaryX + summaryWidth - 5, calcY + 16, { align: "right" })

    doc.text("GST (3%):", summaryX + 5, calcY + 24)
    doc.text(`₹${gst.toFixed(2)}`, summaryX + summaryWidth - 5, calcY + 24, { align: "right" })

    setDraw(primaryColor)
    doc.setLineWidth(1)
    doc.line(summaryX + 5, calcY + 28, summaryX + summaryWidth - 5, calcY + 28)

    doc.setFont("helvetica", "bold")
    doc.setFontSize(12)
    setText(primaryColor)
    doc.text("TOTAL:", summaryX + 5, calcY + 36)
    doc.text(`₹${Math.abs(transaction.amount).toLocaleString()}`, summaryX + summaryWidth - 5, calcY + 36, {
      align: "right",
    })

    yPos += 70
    setFill(secondaryColor)
    doc.rect(20, yPos, pageWidth - 40, 12, "F")
    doc.setTextColor(255, 255, 255)
    doc.setFontSize(14)
    doc.setFont("helvetica", "bold")
    doc.text("PAYMENT DETAILS", 25, yPos + 8)

    yPos += 20
    setText(textColor)
    doc.setFontSize(11)
    doc.setFont("helvetica", "normal")

    doc.text(`Payment Mode: ${transaction.paymentMode.toUpperCase()}`, 25, yPos)
    doc.text(`Payment Status: ✅ PAID`, 25, yPos + 10)
    doc.text(`Transaction Date: ${new Date(transaction.date).toLocaleDateString("en-IN")}`, 25, yPos + 20)

    doc.text(`Running Balance: ₹${transaction.balance.toLocaleString()}`, pageWidth - 85, yPos, { align: "right" })
    doc.text(`Invoice Generated: ${new Date().toLocaleString("en-IN")}`, pageWidth - 85, yPos + 10, { align: "right" })

    yPos += 40
    setFill(lightGray)
    doc.rect(20, yPos, pageWidth - 40, 35, "F")
    setDraw(borderColor)
    doc.rect(20, yPos, pageWidth - 40, 35, "S")

    doc.setTextColor(...textColor)
    doc.setFontSize(9)
    doc.setFont("helvetica", "bold")
    doc.text("TERMS & CONDITIONS:", 25, yPos + 8)

    doc.setFont("helvetica", "normal")
    doc.text("• All sales are final. No returns or exchanges without prior approval.", 25, yPos + 15)
    doc.text("• Gold rates are subject to market fluctuations at the time of transaction.", 25, yPos + 22)
    doc.text("• Please verify all items before leaving the premises.", 25, yPos + 29)

    yPos = pageHeight - 35
    setDraw(primaryColor)
    doc.setLineWidth(2)
    doc.line(20, yPos, pageWidth - 20, yPos)

    yPos += 8
    doc.setTextColor(...primaryColor)
    doc.setFontSize(12)
    doc.setFont("helvetica", "bold")
    doc.text(`Thank you for choosing ${storeName}!`, pageWidth / 2, yPos, { align: "center" })

    yPos += 10
    doc.setFontSize(8)
    doc.setFont("helvetica", "normal")
    doc.setTextColor(...textColor)
    if (storePhone || storeEmail) {
      const footer = [storePhone ? `📞 ${storePhone}` : "", storeEmail ? `📧 ${storeEmail}` : ""].filter(Boolean).join("  |  ")
      if (footer) doc.text(footer, pageWidth / 2, yPos, { align: "center" })
    }

    yPos += 8
    // Optional footer line could go here

    const fileName = `${storeName.replace(/[^a-z0-9\-]+/gi, "_")}-Invoice-${transaction.id}-${new Date().toISOString().split("T")[0]}.pdf`
    doc.save(fileName)
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-emerald-50 to-teal-50 p-4 md:p-6">
      <div className="mx-auto max-w-7xl space-y-6">
        {/* Header */}
        <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
          <div>
            <div className="flex items-center gap-2">
            <h1 className="text-4xl font-bold text-balance bg-gradient-to-r from-emerald-600 to-teal-600 bg-clip-text text-transparent">
                {(typeof window !== "undefined" && localStorage.getItem("storeName")) || "Your Store"}
            </h1>
              <Button
                variant="outline"
                size="sm"
                onClick={() => {
                  const name = prompt("Enter store name", (typeof window !== "undefined" && localStorage.getItem("storeName")) || "")
                  if (name !== null && typeof window !== "undefined") localStorage.setItem("storeName", name)
                }}
              >
                Edit
              </Button>
            </div>
            <p className="text-lg text-emerald-700 font-medium">Finance Dashboard</p>
          </div>
          <div className="flex gap-2">
            <Button variant="outline" className="gap-2 bg-transparent">
              <Calculator className="h-4 w-4" />
              Calculator
            </Button>
          </div>
        </div>

        {/* Overview Cards */}
        <div className="grid gap-4 md:grid-cols-3">
          <Card className="border-emerald-200 bg-white/80 backdrop-blur-sm">
            <CardHeader className="flex flex-row items-center justify-between space-y-0 pb-2">
              <CardTitle className="text-sm font-medium text-emerald-700">Current Balance</CardTitle>
              <DollarSign className="h-4 w-4 text-emerald-600" />
            </CardHeader>
            <CardContent>
              <div className="text-3xl font-bold text-emerald-800">₹{totalBalance.toLocaleString()}</div>
              <p className="text-xs text-emerald-600 flex items-center gap-1">
                <TrendingUp className="h-3 w-3" /> +12% from last month
              </p>
            </CardContent>
          </Card>
          <Card className="border-blue-200 bg-white/80 backdrop-blur-sm">
            <CardHeader className="flex flex-row items-center justify-between space-y-0 pb-2">
              <CardTitle className="text-sm font-medium text-blue-700">Total Sales</CardTitle>
              <TrendingUp className="h-4 w-4 text-blue-600" />
            </CardHeader>
            <CardContent>
              <div className="text-3xl font-bold text-blue-800">₹{totalSales.toLocaleString()}</div>
              <p className="text-xs text-blue-600">
                {transactions.filter((t) => t.type === "sale").length} transactions
              </p>
            </CardContent>
          </Card>
          <Card className="border-orange-200 bg-white/80 backdrop-blur-sm">
            <CardHeader className="flex flex-row items-center justify-between space-y-0 pb-2">
              <CardTitle className="text-sm font-medium text-orange-700">Total Purchases</CardTitle>
              <Package className="h-4 w-4 text-orange-600" />
            </CardHeader>
            <CardContent>
              <div className="text-3xl font-bold text-orange-800">₹{totalPurchases.toLocaleString()}</div>
              <p className="text-xs text-orange-600">
                {transactions.filter((t) => t.type === "purchase").length} transactions
              </p>
            </CardContent>
          </Card>
        </div>

        {/* Workbook chooser and upload */}
        <Card className="border-emerald-200 bg-white/90">
            <CardHeader>
            <CardTitle>Workbook</CardTitle>
            <CardDescription>Upload/select an Excel file per customer</CardDescription>
            </CardHeader>
            <CardContent>
            <div className="flex flex-col md:flex-row gap-3 md:items-end">
              <div className="grid gap-2 w-full md:w-1/2">
                <Label>Current File</Label>
                <Input
                  readOnly
                  value={(typeof window !== "undefined" && localStorage.getItem("workbook")) || "transactions.xlsx"}
                />
                <div className="text-xs text-muted-foreground">Stored in /data</div>
              </div>
              <form
                className="flex gap-2"
                onSubmit={async (e) => {
                  e.preventDefault()
                  const input = document.getElementById("fileUpload") as HTMLInputElement
                  if (!input.files || !input.files[0]) return
                  const fd = new FormData()
                  fd.append("file", input.files[0])
                  const resp = await fetch("/api/files", { method: "POST", body: fd })
                  const data = await resp.json()
                  if (data.ok) {
                    if (typeof window !== "undefined") localStorage.setItem("workbook", data.file)
                    alert(`Uploaded: ${data.file}`)
                  } else {
                    alert(data.error || "Upload failed")
                  }
                }}
              >
                <input id="fileUpload" type="file" accept=".xlsx" />
                <Button type="submit" variant="outline">Upload</Button>
              </form>
            </div>
            </CardContent>
          </Card>

        {/* Quick Add Transaction */}
        <Card className="border-emerald-200 bg-white/90">
            <CardHeader>
            <CardTitle>Quick Add Transaction</CardTitle>
            <CardDescription>Fill the fields and click Add Transaction</CardDescription>
            </CardHeader>
            <CardContent>
            <div className="grid gap-4">
              <div className="grid grid-cols-3 gap-2">
                <div className="grid gap-2">
                  <Label htmlFor="qa-date">Date</Label>
                  <Input
                    id="qa-date"
                    type="date"
                    value={newTransaction.date}
                    onChange={(e) => setNewTransaction({ ...newTransaction, date: e.target.value })}
                  />
                </div>
                <div className="grid gap-2">
                  <Label htmlFor="qa-product">Product</Label>
                  <Input
                    id="qa-product"
                    placeholder="Item"
                    value={newTransaction.product}
                    onChange={(e) => setNewTransaction({ ...newTransaction, product: e.target.value })}
                  />
                </div>
                <div className="grid gap-2">
                  <Label htmlFor="qa-jn">J/N</Label>
                  <Input
                    id="qa-jn"
                    placeholder="J or N"
                    value={(newTransaction as any).jn || ""}
                    onChange={(e) => setNewTransaction({ ...(newTransaction as any), jn: e.target.value })}
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div className="grid gap-2">
                  <Label htmlFor="qa-weight">G.WEIGH (g)</Label>
                  <Input
                    id="qa-weight"
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={newTransaction.weight}
                    onChange={(e) => setNewTransaction({ ...newTransaction, weight: e.target.value })}
                  />
                </div>
                <div className="grid gap-2">
                  <Label>TONCH (fixed)</Label>
                  <Input disabled value="92.5" />
                </div>
                <div className="grid gap-2">
                  <Label>PURITY (fixed)</Label>
                  <Input disabled value="98.5" />
                </div>
              </div>
              <div className="grid gap-2">
                <Label>Note</Label>
                <p className="text-sm text-muted-foreground">Fine, T.FINE JAMA and T.BALANCE will update from your Excel formulas.</p>
              </div>
              <Button onClick={handleAddTransaction} className="w-full bg-emerald-600 hover:bg-emerald-700">
                Add Transaction
              </Button>
            </div>
            </CardContent>
          </Card>

        {/* Transactions Table */}
        <Card className="bg-white/90 backdrop-blur-sm border-gray-200">
          <CardHeader>
            <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
              <div>
                <CardTitle className="text-emerald-800">Transaction History</CardTitle>
                <CardDescription>View and manage your jewelry business transactions</CardDescription>
              </div>
              <div className="flex gap-2">
                <div className="relative">
                  <Search className="absolute left-2 top-2.5 h-4 w-4 text-muted-foreground" />
                  <Input
                    placeholder="Search products..."
                    defaultValue={searchTerm}
                    onChange={(e) => {
                      const value = e.target.value
                      // Debounce to reduce re-renders while typing
                      ;(window as any).__searchTimer && clearTimeout((window as any).__searchTimer)
                      ;(window as any).__searchTimer = setTimeout(() => setSearchTerm(value), 150)
                    }}
                    className="pl-8"
                  />
                </div>
                <Select value={filterType} onValueChange={setFilterType}>
                  <SelectTrigger className="w-32">
                    <Filter className="h-4 w-4" />
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    <SelectItem value="all">All</SelectItem>
                    <SelectItem value="sale">Sales</SelectItem>
                    <SelectItem value="purchase">Purchases</SelectItem>
                    <SelectItem value="payment">Payments</SelectItem>
                  </SelectContent>
                </Select>
              </div>
            </div>
          </CardHeader>
          <CardContent>
            <div className="overflow-x-auto">
              <Table>
                <TableHeader>
                  <TableRow>
                    <TableHead>Date</TableHead>
                    <TableHead>Product</TableHead>
                    <TableHead>Customer</TableHead>
                    <TableHead>Type</TableHead>
                    <TableHead>Weight</TableHead>
                    <TableHead>Purity</TableHead>
                    <TableHead>Fine</TableHead>
                    <TableHead>Labour</TableHead>
                    <TableHead>Payment</TableHead>
                    <TableHead className="text-right">Amount</TableHead>
                    <TableHead className="text-right">Balance</TableHead>
                    <TableHead>Actions</TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {filteredTransactions.map((transaction) => (
                    <TableRow key={transaction.id} className="hover:bg-emerald-50/50">
                      <TableCell className="font-medium">{new Date(transaction.date).toLocaleDateString()}</TableCell>
                      <TableCell className="font-medium">{transaction.product}</TableCell>
                      <TableCell className="text-sm">
                        {transaction.customerName ? (
                          <div>
                            <div className="font-medium">{transaction.customerName}</div>
                            <div className="text-xs text-muted-foreground">{transaction.customerPhone}</div>
                          </div>
                        ) : (
                          "-"
                        )}
                      </TableCell>
                      <TableCell>
                        <Badge
                          variant={
                            transaction.type === "sale"
                              ? "default"
                              : transaction.type === "purchase"
                                ? "secondary"
                                : "outline"
                          }
                          className={
                            transaction.type === "sale" ? "bg-emerald-100 text-emerald-800 hover:bg-emerald-200" : ""
                          }
                        >
                          {transaction.type}
                        </Badge>
                      </TableCell>
                      <TableCell>{transaction.weight ? `${transaction.weight}g` : "-"}</TableCell>
                      <TableCell>{transaction.purity ? `${transaction.purity}%` : "-"}</TableCell>
                      <TableCell>{transaction.fine ? `${transaction.fine.toFixed(2)}g` : "-"}</TableCell>
                      <TableCell>{transaction.labour ? `₹${transaction.labour}` : "-"}</TableCell>
                      <TableCell>
                        <Badge variant="outline" className="capitalize">
                          {transaction.paymentMode}
                        </Badge>
                      </TableCell>
                      <TableCell
                        className={`text-right font-bold ${transaction.amount >= 0 ? "text-emerald-700" : "text-red-600"}`}
                      >
                        ₹{Math.abs(transaction.amount).toLocaleString()}
                      </TableCell>
                      <TableCell className="text-right font-bold text-emerald-800">
                        ₹{transaction.balance.toLocaleString()}
                      </TableCell>
                      <TableCell>
                        {transaction.type === "sale" && (
                          <div className="flex gap-2">
                            <Button
                              variant="outline"
                              size="sm"
                              onClick={() => generateInvoice(transaction)}
                              className="gap-1 text-xs bg-emerald-50 hover:bg-emerald-100 border-emerald-200"
                            >
                              <FileText className="h-3 w-3" />
                              Invoice
                            </Button>
                            <Button
                              variant="outline"
                              size="sm"
                              onClick={() => generatePDFInvoice(transaction)}
                              className="gap-1 text-xs bg-emerald-50 hover:bg-emerald-100 border-emerald-200"
                            >
                              <Download className="h-3 w-3" />
                              PDF Invoice
                            </Button>
                          </div>
                        )}
                      </TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            </div>
          </CardContent>
        </Card>
      </div>
    </div>
  )
}
