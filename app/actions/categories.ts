"use server"
import { revalidatePath } from "next/cache"
import { prisma } from "@/lib/db"
import { verifySession } from "@/lib/dal"

export async function createCategory(formData: FormData) {
  const session = await verifySession()
  const name = formData.get("name") as string
  const type = formData.get("type") as "INCOME" | "EXPENSE"
  const color = formData.get("color") as string

  if (!name || !type) return

  await prisma.category.create({
    data: { name, type, color: color || "#6366f1", userId: session.userId },
  })
  revalidatePath("/categories")
  revalidatePath("/transactions")
}

export async function deleteCategory(id: string) {
  const session = await verifySession()
  await prisma.category.deleteMany({ where: { id, userId: session.userId } })
  revalidatePath("/categories")
}

export async function updateCategory(id: string, formData: FormData) {
  const session = await verifySession()
  const name = formData.get("name") as string
  const color = formData.get("color") as string

  await prisma.category.updateMany({
    where: { id, userId: session.userId },
    data: { name, color },
  })
  revalidatePath("/categories")
}
