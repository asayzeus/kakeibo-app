import Link from "next/link"
import { verifySession } from "@/lib/dal"
import { logout } from "@/app/actions/auth"

export default async function DashboardLayout({ children }: { children: React.ReactNode }) {
  const session = await verifySession()

  return (
    <div className="flex h-full">
      <aside className="w-60 shrink-0 bg-indigo-900 text-white flex flex-col">
        <div className="px-6 py-5 border-b border-indigo-800">
          <h1 className="text-lg font-bold">家計簿アプリ</h1>
          <p className="text-indigo-300 text-xs mt-1 truncate">{session.name ?? session.email}</p>
        </div>
        <nav className="flex-1 px-3 py-4 space-y-1">
          <NavItem href="/dashboard" label="ダッシュボード" icon="📊" />
          <NavItem href="/transactions" label="収支一覧" icon="💰" />
          <NavItem href="/categories" label="カテゴリ管理" icon="🏷️" />
        </nav>
        <div className="px-3 py-4 border-t border-indigo-800">
          <form action={logout}>
            <button
              type="submit"
              className="w-full text-left px-3 py-2 rounded-lg text-sm text-indigo-300 hover:bg-indigo-800 hover:text-white transition-colors"
            >
              ログアウト
            </button>
          </form>
        </div>
      </aside>
      <main className="flex-1 overflow-auto">{children}</main>
    </div>
  )
}

function NavItem({ href, label, icon }: { href: string; label: string; icon: string }) {
  return (
    <Link
      href={href}
      className="flex items-center gap-3 px-3 py-2 rounded-lg text-sm text-indigo-200 hover:bg-indigo-800 hover:text-white transition-colors"
    >
      <span>{icon}</span>
      <span>{label}</span>
    </Link>
  )
}
