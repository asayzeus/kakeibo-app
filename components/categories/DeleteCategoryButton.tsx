"use client"
import { deleteCategory } from "@/app/actions/categories"

export default function DeleteCategoryButton({
  id,
  count,
}: {
  id: string
  count: number
}) {
  return (
    <button
      onClick={() => {
        const msg =
          count > 0
            ? `このカテゴリには${count}件の取引が紐付いています。削除すると取引のカテゴリが未分類になります。削除しますか？`
            : "このカテゴリを削除しますか？"
        if (confirm(msg)) deleteCategory(id)
      }}
      className="text-xs text-gray-400 hover:text-red-500 transition-colors"
    >
      削除
    </button>
  )
}
