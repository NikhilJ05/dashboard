export interface Transaction {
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
}

export type TransactionType = "purchase" | "sale" | "payment"
export type PaymentMode = "cash" | "online" | "rtgs" | "cheque"
