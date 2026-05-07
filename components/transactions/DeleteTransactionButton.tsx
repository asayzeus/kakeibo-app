"use client"
import { deleteTransaction } from "@/app/actions/transactions"

export default function DeleteTransactionButton({ id }: { id: string }) {
  return (
    <button
      onClick={() => {
        if (confirm("この取引を削除しますか？")) {
          deleteTransaction(id)
        }
      }}
      className="text-xs text-gray-400 hover:text-red-500 transition-colors"
    >
      削除
    </button>
  )
}
