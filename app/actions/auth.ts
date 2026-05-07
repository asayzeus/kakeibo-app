"use server"
import { redirect } from "next/navigation"
import { prisma } from "@/lib/db"
import { createSession, deleteSession } from "@/lib/session"
import bcrypt from "bcryptjs"

export type AuthState =
  | { errors?: { email?: string[]; password?: string[]; name?: string[] }; message?: string }
  | undefined

export async function login(state: AuthState, formData: FormData) {
  const email = formData.get("email") as string
  const password = formData.get("password") as string

  if (!email || !password) {
    return { message: "メールアドレスとパスワードを入力してください" }
  }

  const user = await prisma.user.findUnique({ where: { email } })
  if (!user || !user.password) {
    return { message: "メールアドレスまたはパスワードが正しくありません" }
  }

  const isValid = await bcrypt.compare(password, user.password)
  if (!isValid) {
    return { message: "メールアドレスまたはパスワードが正しくありません" }
  }

  await createSession(user.id, user.email, user.name ?? null)
  redirect("/dashboard")
}

export async function register(state: AuthState, formData: FormData) {
  const name = formData.get("name") as string
  const email = formData.get("email") as string
  const password = formData.get("password") as string

  if (!email || !password) {
    return { message: "必須項目を入力してください" }
  }
  if (password.length < 8) {
    return { errors: { password: ["パスワードは8文字以上にしてください"] } }
  }

  const existing = await prisma.user.findUnique({ where: { email } })
  if (existing) {
    return { message: "このメールアドレスは既に登録されています" }
  }

  const hashed = await bcrypt.hash(password, 10)
  const user = await prisma.user.create({
    data: { name: name || null, email, password: hashed },
  })

  const defaultCategories = [
    { name: "給与", type: "INCOME" as const, color: "#10b981" },
    { name: "副収入", type: "INCOME" as const, color: "#3b82f6" },
    { name: "食費", type: "EXPENSE" as const, color: "#ef4444" },
    { name: "交通費", type: "EXPENSE" as const, color: "#f97316" },
    { name: "住居費", type: "EXPENSE" as const, color: "#8b5cf6" },
    { name: "光熱費", type: "EXPENSE" as const, color: "#06b6d4" },
    { name: "娯楽", type: "EXPENSE" as const, color: "#ec4899" },
    { name: "その他", type: "EXPENSE" as const, color: "#6b7280" },
  ]
  await prisma.category.createMany({
    data: defaultCategories.map((c) => ({ ...c, userId: user.id })),
  })

  await createSession(user.id, user.email, user.name ?? null)
  redirect("/dashboard")
}

export async function logout() {
  await deleteSession()
  redirect("/login")
}
