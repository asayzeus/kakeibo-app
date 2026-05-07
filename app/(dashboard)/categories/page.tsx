import { verifySession } from "@/lib/dal"
import { prisma } from "@/lib/db"
import CategoryForm from "@/components/categories/CategoryForm"
import DeleteCategoryButton from "@/components/categories/DeleteCategoryButton"

export default async function CategoriesPage() {
  const session = await verifySession()
  const categories = await prisma.category.findMany({
    where: { userId: session.userId },
    include: { _count: { select: { transactions: true } } },
    orderBy: [{ type: "asc" }, { name: "asc" }],
  })

  const income = categories.filter((c) => c.type === "INCOME")
  const expense = categories.filter((c) => c.type === "EXPENSE")

  return (
    <div className="p-6 space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-xl font-bold text-gray-800">カテゴリ管理</h2>
        <CategoryForm />
      </div>

      <CategorySection title="収入カテゴリ" categories={income} />
      <CategorySection title="支出カテゴリ" categories={expense} />
    </div>
  )
}

type CategoryWithCount = {
  id: string
  name: string
  color: string
  _count: { transactions: number }
}

function CategorySection({
  title,
  categories,
}: {
  title: string
  categories: CategoryWithCount[]
}) {
  return (
    <div className="bg-white rounded-2xl shadow-sm p-5">
      <h3 className="text-sm font-semibold text-gray-600 mb-4">{title}</h3>
      {categories.length === 0 ? (
        <p className="text-sm text-gray-400">カテゴリがありません</p>
      ) : (
        <ul className="space-y-2">
          {categories.map((c) => (
            <li
              key={c.id}
              className="flex items-center justify-between rounded-lg border border-gray-100 px-4 py-3"
            >
              <div className="flex items-center gap-3">
                <span
                  className="inline-block w-3 h-3 rounded-full"
                  style={{ backgroundColor: c.color }}
                />
                <span className="text-sm font-medium text-gray-800">{c.name}</span>
                <span className="text-xs text-gray-400">{c._count.transactions}件</span>
              </div>
              <DeleteCategoryButton id={c.id} count={c._count.transactions} />
            </li>
          ))}
        </ul>
      )}
    </div>
  )
}
