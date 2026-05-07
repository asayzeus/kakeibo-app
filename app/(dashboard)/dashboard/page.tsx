import { verifySession } from "@/lib/dal"
import { prisma } from "@/lib/db"
import { format, startOfMonth, endOfMonth } from "date-fns"
import { ja } from "date-fns/locale"
import MonthlyChart from "@/components/dashboard/MonthlyChart"
import CategoryChart from "@/components/dashboard/CategoryChart"

export default async function DashboardPage() {
  const session = await verifySession()
  const now = new Date()
  const monthStart = startOfMonth(now)
  const monthEnd = endOfMonth(now)

  const [transactions, allTransactions] = await Promise.all([
    prisma.transaction.findMany({
      where: {
        userId: session.userId,
        date: { gte: monthStart, lte: monthEnd },
      },
      include: { category: true },
      orderBy: { date: "desc" },
    }),
    prisma.transaction.findMany({
      where: { userId: session.userId },
      include: { category: true },
      orderBy: { date: "asc" },
    }),
  ])

  const income = transactions
    .filter((t) => t.type === "INCOME")
    .reduce((s, t) => s + t.amount, 0)
  const expense = transactions
    .filter((t) => t.type === "EXPENSE")
    .reduce((s, t) => s + t.amount, 0)
  const balance = income - expense

  const expenseByCategory = transactions
    .filter((t) => t.type === "EXPENSE")
    .reduce<Record<string, { name: string; amount: number; color: string }>>(
      (acc, t) => {
        const key = t.categoryId ?? "uncategorized"
        const name = t.category?.name ?? "未分類"
        const color = t.category?.color ?? "#6b7280"
        if (!acc[key]) acc[key] = { name, amount: 0, color }
        acc[key].amount += t.amount
        return acc
      },
      {}
    )
  const categoryData = Object.values(expenseByCategory)

  const monthlyData = buildMonthlyData(allTransactions)

  return (
    <div className="p-6 space-y-6">
      <h2 className="text-xl font-bold text-gray-800">
        {format(now, "yyyy年M月", { locale: ja })} の収支
      </h2>

      <div className="grid grid-cols-3 gap-4">
        <SummaryCard label="収入" amount={income} color="text-emerald-600" bg="bg-emerald-50" />
        <SummaryCard label="支出" amount={expense} color="text-red-600" bg="bg-red-50" />
        <SummaryCard
          label="残高"
          amount={balance}
          color={balance >= 0 ? "text-indigo-600" : "text-red-600"}
          bg="bg-indigo-50"
        />
      </div>

      <div className="grid grid-cols-2 gap-4">
        <div className="bg-white rounded-2xl shadow-sm p-5">
          <h3 className="text-sm font-semibold text-gray-600 mb-4">月別収支推移</h3>
          <MonthlyChart data={monthlyData} />
        </div>
        <div className="bg-white rounded-2xl shadow-sm p-5">
          <h3 className="text-sm font-semibold text-gray-600 mb-4">今月の支出内訳</h3>
          <CategoryChart data={categoryData} />
        </div>
      </div>

      <div className="bg-white rounded-2xl shadow-sm p-5">
        <h3 className="text-sm font-semibold text-gray-600 mb-4">今月の最近の取引</h3>
        {transactions.length === 0 ? (
          <p className="text-gray-400 text-sm">今月の取引はありません</p>
        ) : (
          <ul className="divide-y divide-gray-100">
            {transactions.slice(0, 5).map((t) => (
              <li key={t.id} className="flex items-center justify-between py-3">
                <div>
                  <p className="text-sm font-medium text-gray-800">
                    {t.description ?? t.category?.name ?? "未分類"}
                  </p>
                  <p className="text-xs text-gray-400">
                    {format(new Date(t.date), "M/d", { locale: ja })} ·{" "}
                    {t.category?.name ?? "未分類"}
                  </p>
                </div>
                <span
                  className={`text-sm font-semibold ${
                    t.type === "INCOME" ? "text-emerald-600" : "text-red-600"
                  }`}
                >
                  {t.type === "INCOME" ? "+" : "-"}¥{t.amount.toLocaleString()}
                </span>
              </li>
            ))}
          </ul>
        )}
      </div>
    </div>
  )
}

function SummaryCard({
  label,
  amount,
  color,
  bg,
}: {
  label: string
  amount: number
  color: string
  bg: string
}) {
  return (
    <div className={`${bg} rounded-2xl p-5`}>
      <p className="text-xs font-medium text-gray-500">{label}</p>
      <p className={`text-2xl font-bold ${color} mt-1`}>
        ¥{amount.toLocaleString()}
      </p>
    </div>
  )
}

type Transaction = {
  type: string
  amount: number
  date: Date
}

function buildMonthlyData(transactions: Transaction[]) {
  const map: Record<string, { month: string; income: number; expense: number }> = {}
  for (const t of transactions) {
    const key = format(new Date(t.date), "yyyy-MM")
    const label = format(new Date(t.date), "M月")
    if (!map[key]) map[key] = { month: label, income: 0, expense: 0 }
    if (t.type === "INCOME") map[key].income += t.amount
    else map[key].expense += t.amount
  }
  return Object.entries(map)
    .sort(([a], [b]) => a.localeCompare(b))
    .slice(-6)
    .map(([, v]) => v)
}
