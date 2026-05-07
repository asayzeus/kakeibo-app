import { verifySession } from "@/lib/dal"
import { prisma } from "@/lib/db"
import { format } from "date-fns"
import { ja } from "date-fns/locale"
import TransactionForm from "@/components/transactions/TransactionForm"
import DeleteTransactionButton from "@/components/transactions/DeleteTransactionButton"

export default async function TransactionsPage() {
  const session = await verifySession()

  const [transactions, categories] = await Promise.all([
    prisma.transaction.findMany({
      where: { userId: session.userId },
      include: { category: true },
      orderBy: { date: "desc" },
    }),
    prisma.category.findMany({
      where: { userId: session.userId },
      orderBy: { name: "asc" },
    }),
  ])

  return (
    <div className="p-6 space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-xl font-bold text-gray-800">収支一覧</h2>
        <TransactionForm categories={categories} />
      </div>

      <div className="bg-white rounded-2xl shadow-sm overflow-hidden">
        {transactions.length === 0 ? (
          <div className="p-8 text-center text-gray-400">
            <p>取引がありません。右上のボタンから追加してください。</p>
          </div>
        ) : (
          <table className="w-full text-sm">
            <thead className="bg-gray-50 border-b border-gray-100">
              <tr>
                <th className="px-5 py-3 text-left text-xs font-semibold text-gray-500">日付</th>
                <th className="px-5 py-3 text-left text-xs font-semibold text-gray-500">種別</th>
                <th className="px-5 py-3 text-left text-xs font-semibold text-gray-500">カテゴリ</th>
                <th className="px-5 py-3 text-left text-xs font-semibold text-gray-500">メモ</th>
                <th className="px-5 py-3 text-right text-xs font-semibold text-gray-500">金額</th>
                <th className="px-5 py-3"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-gray-50">
              {transactions.map((t) => (
                <tr key={t.id} className="hover:bg-gray-50 transition-colors">
                  <td className="px-5 py-3 text-gray-600">
                    {format(new Date(t.date), "yyyy/M/d", { locale: ja })}
                  </td>
                  <td className="px-5 py-3">
                    <span
                      className={`inline-flex items-center rounded-full px-2 py-0.5 text-xs font-medium ${
                        t.type === "INCOME"
                          ? "bg-emerald-100 text-emerald-700"
                          : "bg-red-100 text-red-700"
                      }`}
                    >
                      {t.type === "INCOME" ? "収入" : "支出"}
                    </span>
                  </td>
                  <td className="px-5 py-3 text-gray-600">
                    {t.category ? (
                      <span className="flex items-center gap-1.5">
                        <span
                          className="inline-block w-2 h-2 rounded-full"
                          style={{ backgroundColor: t.category.color }}
                        />
                        {t.category.name}
                      </span>
                    ) : (
                      <span className="text-gray-400">未分類</span>
                    )}
                  </td>
                  <td className="px-5 py-3 text-gray-600 max-w-[200px] truncate">
                    {t.description ?? "-"}
                  </td>
                  <td
                    className={`px-5 py-3 text-right font-semibold ${
                      t.type === "INCOME" ? "text-emerald-600" : "text-red-600"
                    }`}
                  >
                    {t.type === "INCOME" ? "+" : "-"}¥{t.amount.toLocaleString()}
                  </td>
                  <td className="px-5 py-3">
                    <DeleteTransactionButton id={t.id} />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  )
}
