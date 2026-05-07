"use server"
import { revalidatePath } from "next/cache"
import { prisma } from "@/lib/db"
import { verifySession } from "@/lib/dal"

export type TransactionState =
  | { errors?: { amount?: string[]; date?: string[]; type?: string[] }; message?: string }
  | undefined

export async function createTransaction(state: TransactionState, formData: FormData): Promise<TransactionState> {
  const session = await verifySession()
  const amount = Number(formData.get("amount"))
  const type = formData.get("type") as "INCOME" | "EXPENSE"
  const description = formData.get("description") as string
  const date = formData.get("date") as string
  const categoryId = formData.get("categoryId") as string

  if (!amount || amount <= 0) {
    return { errors: { amount: ["金額は1円以上で入力してください"] } }
  }
  if (!date) {
    return { errors: { date: ["日付を入力してください"] } }
  }
  if (!type) {
    return { errors: { type: ["収入/支出を選択してください"] } }
  }

  await prisma.transaction.create({
    data: {
      amount,
      type,
      description: description || null,
      date: new Date(date),
      categoryId: categoryId || null,
      userId: session.userId,
    },
  })

  revalidatePath("/dashboard")
  revalidatePath("/transactions")
}

export async function deleteTransaction(id: string) {
  const session = await verifySession()
  await prisma.transaction.deleteMany({
    where: { id, userId: session.userId },
  })
  revalidatePath("/dashboard")
  revalidatePath("/transactions")
}

export async function updateTransaction(id: string, formData: FormData) {
  const session = await verifySession()
  const amount = Number(formData.get("amount"))
  const type = formData.get("type") as "INCOME" | "EXPENSE"
  const description = formData.get("description") as string
  const date = formData.get("date") as string
  const categoryId = formData.get("categoryId") as string

  await prisma.transaction.updateMany({
    where: { id, userId: session.userId },
    data: {
      amount,
      type,
      description: description || null,
      date: new Date(date),
      categoryId: categoryId || null,
    },
  })

  revalidatePath("/dashboard")
  revalidatePath("/transactions")
}
