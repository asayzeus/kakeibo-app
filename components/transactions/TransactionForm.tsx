"use client"
import { useState, useActionState } from "react"
import { createTransaction } from "@/app/actions/transactions"

type Category = { id: string; name: string; type: string; color: string }

export default function TransactionForm({ categories }: { categories: Category[] }) {
  const [open, setOpen] = useState(false)
  const [type, setType] = useState<"INCOME" | "EXPENSE">("EXPENSE")
  const [state, action, pending] = useActionState(
    async (prev: unknown, formData: FormData) => {
      const result = await createTransaction(prev as never, formData)
      if (!result) setOpen(false)
      return result
    },
    undefined
  )

  const filtered = categories.filter((c) => c.type === type)

  return (
    <>
      <button
        onClick={() => setOpen(true)}
        className="rounded-lg bg-indigo-600 px-4 py-2 text-sm font-semibold text-white hover:bg-indigo-700 transition-colors"
      >
        + 取引を追加
      </button>

      {open && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40">
          <div className="w-full max-w-md bg-white rounded-2xl shadow-xl p-6">
            <h3 className="text-lg font-bold text-gray-800 mb-5">取引を追加</h3>

            {state?.message && (
              <div className="mb-4 rounded-lg bg-red-50 border border-red-200 px-3 py-2 text-sm text-red-700">
                {state.message}
              </div>
            )}

            <form action={action} className="space-y-4">
              <div className="flex gap-2">
                {(["EXPENSE", "INCOME"] as const).map((t) => (
                  <button
                    key={t}
                    type="button"
                    onClick={() => setType(t)}
                    className={`flex-1 rounded-lg py-2 text-sm font-semibold transition-colors ${
                      type === t
                        ? t === "INCOME"
                          ? "bg-emerald-100 text-emerald-700"
                          : "bg-red-100 text-red-700"
                        : "bg-gray-100 text-gray-500"
                    }`}
                  >
                    {t === "INCOME" ? "収入" : "支出"}
                  </button>
                ))}
                <input type="hidden" name="type" value={type} />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">金額（円）</label>
                <input
                  type="number"
                  name="amount"
                  min={1}
                  required
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none focus:ring-2 focus:ring-indigo-200"
                  placeholder="10000"
                />
                {state?.errors?.amount && (
                  <p className="mt-1 text-xs text-red-600">{state.errors.amount[0]}</p>
                )}
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">日付</label>
                <input
                  type="date"
                  name="date"
                  defaultValue={new Date().toISOString().slice(0, 10)}
                  required
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none focus:ring-2 focus:ring-indigo-200"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">カテゴリ</label>
                <select
                  name="categoryId"
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none focus:ring-2 focus:ring-indigo-200"
                >
                  <option value="">未分類</option>
                  {filtered.map((c) => (
                    <option key={c.id} value={c.id}>
                      {c.name}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">メモ（任意）</label>
                <input
                  type="text"
                  name="description"
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm focus:border-indigo-500 focus:outline-none focus:ring-2 focus:ring-indigo-200"
                  placeholder="例：スーパーで買い物"
                />
              </div>

              <div className="flex gap-3 pt-2">
                <button
                  type="button"
                  onClick={() => setOpen(false)}
                  className="flex-1 rounded-lg border border-gray-300 py-2 text-sm font-medium text-gray-700 hover:bg-gray-50 transition-colors"
                >
                  キャンセル
                </button>
                <button
                  type="submit"
                  disabled={pending}
                  className="flex-1 rounded-lg bg-indigo-600 py-2 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-50 transition-colors"
                >
                  {pending ? "保存中..." : "保存"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </>
  )
}
