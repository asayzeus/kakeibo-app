import ExcelJS from "exceljs"
import path from "path"
import { fileURLToPath } from "url"

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const OUTPUT = path.join(__dirname, "..", "..", "家計簿アプリ_作成手順書.xlsx")

const workbook = new ExcelJS.Workbook()
workbook.creator = "Claude Code"
workbook.created = new Date()

// ===== カラーパレット =====
const C = {
  indigo: "FF4F46E5",
  indigoDark: "FF3730A3",
  indigoLight: "FFE0E7FF",
  emerald: "FF10B981",
  emeraldLight: "FFD1FAE5",
  amber: "FFF59E0B",
  amberLight: "FFFEF3C7",
  red: "FFEF4444",
  redLight: "FFFEE2E2",
  sky: "FF0EA5E9",
  skyLight: "FFE0F2FE",
  gray100: "FFF3F4F6",
  gray200: "FFE5E7EB",
  gray500: "FF6B7280",
  gray700: "FF374151",
  gray800: "FF1F2937",
  white: "FFFFFFFF",
  black: "FF000000",
}

function hd(colorHex) {
  return { argb: colorHex }
}

function applyTitleStyle(cell, bgColor = C.indigo) {
  cell.font = { bold: true, color: hd(C.white), size: 11 }
  cell.fill = { type: "pattern", pattern: "solid", fgColor: hd(bgColor) }
  cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true }
  cell.border = {
    top: { style: "thin", color: hd(C.gray200) },
    bottom: { style: "thin", color: hd(C.gray200) },
    left: { style: "thin", color: hd(C.gray200) },
    right: { style: "thin", color: hd(C.gray200) },
  }
}

function applyHeaderStyle(cell, bgColor = C.indigoLight) {
  cell.font = { bold: true, color: hd(C.gray800), size: 10 }
  cell.fill = { type: "pattern", pattern: "solid", fgColor: hd(bgColor) }
  cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true }
  cell.border = {
    top: { style: "thin", color: hd(C.gray200) },
    bottom: { style: "thin", color: hd(C.gray200) },
    left: { style: "thin", color: hd(C.gray200) },
    right: { style: "thin", color: hd(C.gray200) },
  }
}

function applyDataStyle(cell, bgColor = C.white, align = "left") {
  cell.font = { color: hd(C.gray700), size: 10 }
  cell.fill = { type: "pattern", pattern: "solid", fgColor: hd(bgColor) }
  cell.alignment = { vertical: "middle", horizontal: align, wrapText: true }
  cell.border = {
    top: { style: "thin", color: hd(C.gray200) },
    bottom: { style: "thin", color: hd(C.gray200) },
    left: { style: "thin", color: hd(C.gray200) },
    right: { style: "thin", color: hd(C.gray200) },
  }
}

// =============================================
// シート1: 概要・構成図
// =============================================
const sheet1 = workbook.addWorksheet("① 概要と全体構成", {
  pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true },
  views: [{ showGridLines: false }],
})

sheet1.columns = [
  { width: 4 },
  { width: 22 },
  { width: 18 },
  { width: 30 },
  { width: 30 },
  { width: 28 },
]

// タイトル
sheet1.mergeCells("A1:F1")
const t1 = sheet1.getCell("A1")
t1.value = "家計簿アプリ 作成手順書"
t1.font = { bold: true, size: 18, color: hd(C.white) }
t1.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t1.alignment = { vertical: "middle", horizontal: "center" }
sheet1.getRow(1).height = 42

sheet1.mergeCells("A2:F2")
const sub1 = sheet1.getCell("A2")
sub1.value = "Next.js 16 + Prisma 7 + PostgreSQL によるフルスタック家計簿アプリの構築手順"
sub1.font = { size: 11, color: hd(C.gray500) }
sub1.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sub1.alignment = { vertical: "middle", horizontal: "center" }
sheet1.getRow(2).height = 24

sheet1.addRow([])

// アプリ概要
sheet1.mergeCells("B4:F4")
const ov = sheet1.getCell("B4")
ov.value = "■ アプリ概要"
ov.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet1.getRow(4).height = 22

const overviews = [
  ["アプリ名", "家計簿アプリ（kakeibo-app）"],
  ["目的", "個人の収入・支出を記録・可視化して家計管理を行うWebアプリ"],
  ["ログイン機能", "あり（メールアドレス＋パスワードで認証）"],
  ["データ保存先", "PostgreSQL（ローカルDBサーバー）"],
  ["動作環境", "Windows 11 / Node.js v24 / ブラウザでhttp://localhost:3000にアクセス"],
]
for (const [i, [k, v]] of overviews.entries()) {
  const row = sheet1.getRow(5 + i)
  row.height = 22
  sheet1.mergeCells(`B${5 + i}:B${5 + i}`)
  const kCell = row.getCell(2)
  kCell.value = k
  applyHeaderStyle(kCell, C.gray100)
  kCell.alignment = { vertical: "middle", horizontal: "left" }
  sheet1.mergeCells(`C${5 + i}:F${5 + i}`)
  const vCell = row.getCell(3)
  vCell.value = v
  applyDataStyle(vCell)
}

sheet1.addRow([])

// 技術スタック
sheet1.mergeCells("B11:F11")
const stackTitle = sheet1.getCell("B11")
stackTitle.value = "■ 使用技術スタック（技術の組み合わせ）"
stackTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet1.getRow(11).height = 22

const stackHeaders = ["カテゴリ", "技術名・バージョン", "役割・説明", "なぜこれを選んだか"]
const shRow12 = sheet1.getRow(12)
shRow12.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(shRow12.getCell(col), C.gray700)
  shRow12.getCell(col).value = stackHeaders[i]
})

const stacks = [
  ["フロントエンド\n（画面側）", "Next.js 16\n（React）", "ユーザーが見る画面を構築。ボタン・フォーム・グラフなどを表示する", "ReactベースでUIが作りやすく、サーバー側の処理も同じプロジェクトに書けるため。フロントとバックエンドを一緒に管理できて効率的"],
  ["言語", "TypeScript 5", "JavaScriptに「型」を追加した言語。タイプミスやバグを事前に検出できる", "型があることでコードの誤りをエディタが即座に教えてくれ、開発効率と品質が上がるため"],
  ["スタイリング\n（デザイン）", "Tailwind CSS v4", "CSSをクラス名で書くフレームワーク。例：bg-blue-500で青背景になる", "毎回CSSファイルを書く手間が省け、素早くデザインを整えられるため"],
  ["データベース\n接続ツール", "Prisma 7", "TypeScriptからデータベースを操作するためのライブラリ（ORM）", "SQLを直接書かずにTypeScriptのコードでDBを操作でき、型安全で間違いが起きにくいため"],
  ["データベース", "PostgreSQL", "データを永続的に保存するデータベースサーバー", "無料で高機能。大量のデータでも安定して動作するため。ユーザーが既にローカルに用意済みだったため"],
  ["認証\n（ログイン）", "Jose（JWT）\n+ bcryptjs", "Joseはログイン情報をCookieに安全に暗号化して保存するライブラリ。bcryptjsはパスワードをハッシュ化（変換）する", "Next.js 16の最新仕様に対応したシンプルな実装ができるため。NextAuth v5はNext.js 16との互換性が不確実だったため独自実装を選択"],
  ["グラフ表示", "Recharts 3", "ReactでグラフやチャートをSVGで描画するライブラリ", "Reactとの相性が良く、棒グラフ・円グラフを簡単に実装できるため"],
  ["DBアダプター", "@prisma/adapter-pg", "Prisma 7がPostgreSQLと通信するための接続アダプター", "Prisma 7ではドライバーアダプターが必須仕様になったため。なしではPrismaClientを起動できない"],
]

for (const [i, row] of stacks.entries()) {
  const r = sheet1.getRow(13 + i)
  r.height = 50
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

sheet1.addRow([])

// ページ構成
const pageRow = 22
sheet1.mergeCells(`B${pageRow}:F${pageRow}`)
const pageTitle = sheet1.getCell(`B${pageRow}`)
pageTitle.value = "■ アプリのページ構成"
pageTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet1.getRow(pageRow).height = 22

const pageHeaders = ["URL", "ページ名", "主な機能"]
const pageHRow = sheet1.getRow(pageRow + 1)
pageHRow.height = 22
;["B", "C", "D"].forEach((col, i) => {
  applyTitleStyle(pageHRow.getCell(col), C.emerald)
  pageHRow.getCell(col).value = pageHeaders[i]
})

const pages = [
  ["/login", "ログインページ", "メールアドレスとパスワードを入力してログインする"],
  ["/register", "新規登録ページ", "名前・メール・パスワードを入力してアカウントを作成する。登録時にデフォルトカテゴリが自動で追加される"],
  ["/dashboard", "ダッシュボード", "今月の収入・支出・残高サマリー、月別棒グラフ、今月の支出カテゴリ円グラフ、最近の取引一覧を表示"],
  ["/transactions", "収支一覧", "全取引の一覧表示。「取引を追加」ボタンからモーダルで新規登録、削除ボタンで削除"],
  ["/categories", "カテゴリ管理", "収入・支出カテゴリの一覧表示と追加・削除。カテゴリに色を設定できる"],
]
for (const [i, row] of pages.entries()) {
  const r = sheet1.getRow(pageRow + 2 + i)
  r.height = 36
  const bg = i % 2 === 0 ? C.white : C.emeraldLight
  ;["B", "C", "D"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

// =============================================
// シート2: 事前準備
// =============================================
const sheet2 = workbook.addWorksheet("② 事前準備", {
  views: [{ showGridLines: false }],
})
sheet2.columns = [{ width: 4 }, { width: 8 }, { width: 28 }, { width: 45 }, { width: 40 }]

sheet2.mergeCells("A1:E1")
const t2 = sheet2.getCell("A1")
t2.value = "② 事前準備（開発環境のセットアップ）"
t2.font = { bold: true, size: 14, color: hd(C.white) }
t2.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t2.alignment = { vertical: "middle", horizontal: "center" }
sheet2.getRow(1).height = 36

sheet2.mergeCells("A2:E2")
const sub2 = sheet2.getCell("A2")
sub2.value = "アプリを作る前に必要なソフトウェアとツールが揃っているか確認します"
sub2.font = { size: 10, color: hd(C.gray500) }
sub2.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sub2.alignment = { vertical: "middle", horizontal: "center" }
sheet2.getRow(2).height = 20

sheet2.addRow([])

const prepHeaders = ["No.", "確認コマンド（ターミナルで実行）", "期待される結果・説明", "なぜ必要か"]
const prepHRow = sheet2.getRow(4)
prepHRow.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(prepHRow.getCell(col))
  prepHRow.getCell(col).value = prepHeaders[i]
})

const preps = [
  ["1", "node --version", "v20.0.0 以上が表示されること（例: v24.15.0）\n※表示されない場合はNode.jsをインストール", "Next.jsはNode.js上で動くため必須。Node.jsはJavaScriptをサーバーで実行するための環境"],
  ["2", "npm --version", "9.0.0 以上が表示されること（例: 11.12.1）\n※Node.jsと一緒にインストールされる", "npmはNode.jsのパッケージ管理ツール。外部ライブラリのインストールに使用"],
  ["3", "PostgreSQLが起動していること", "pgAdmin等でkakeiboデータベースが存在し、接続できること", "アプリのデータを保存するデータベース。起動していないとデータの読み書きができない"],
  ["4", "VSCode（推奨）", "コードエディタとして使用。拡張機能「ES7 React/Redux/GraphQL/React-Native」「Prisma」「Tailwind CSS IntelliSense」を入れると便利", "コードを書くためのエディタ。補完機能でミスを減らせる"],
]
for (const [i, row] of preps.entries()) {
  const r = sheet2.getRow(5 + i)
  r.height = 60
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

// =============================================
// シート3: プロジェクト作成
// =============================================
const sheet3 = workbook.addWorksheet("③ プロジェクト作成", {
  views: [{ showGridLines: false }],
})
sheet3.columns = [{ width: 4 }, { width: 6 }, { width: 24 }, { width: 46 }, { width: 42 }]

sheet3.mergeCells("A1:E1")
const t3 = sheet3.getCell("A1")
t3.value = "③ プロジェクト作成とパッケージインストール"
t3.font = { bold: true, size: 14, color: hd(C.white) }
t3.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t3.alignment = { vertical: "middle", horizontal: "center" }
sheet3.getRow(1).height = 36

sheet3.mergeCells("A2:E2")
sheet3.getCell("A2").value = "ターミナル（コマンドプロンプト）を開き、デスクトップフォルダに移動してから実行します"
sheet3.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet3.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet3.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet3.getRow(2).height = 20

sheet3.addRow([])

const ph3 = ["手順", "操作・コマンド", "詳細説明", "なぜ必要か・補足"]
const h3Row = sheet3.getRow(4)
h3Row.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(h3Row.getCell(col))
  h3Row.getCell(col).value = ph3[i]
})

const steps3 = [
  ["1", "デスクトップに移動\n（PowerShell / ターミナル）\n\ncd 'C:\\Users\\[ユーザー名]\\OneDrive\\Desktop'",
    "ターミナルの現在地（カレントディレクトリ）をデスクトップフォルダに変更する",
    "プロジェクトフォルダをデスクトップに作りたいため、まずデスクトップに移動する"],
  ["2", "Next.jsプロジェクト作成\n\nnpx create-next-app@latest kakeibo-app --typescript --tailwind --app --no-src-dir --import-alias '@/*' --eslint --yes",
    "「kakeibo-app」という名前のNext.jsプロジェクトを作成する\n\nオプション説明:\n  --typescript → TypeScript有効\n  --tailwind → Tailwind CSS有効\n  --app → App Router使用（最新の方式）\n  --no-src-dir → srcフォルダを作らない\n  --import-alias '@/*' → @/でルートからインポートできる\n  --eslint → コード品質チェックツールを有効に",
    "create-next-appはNext.jsの公式プロジェクト生成ツール。一からファイルを作る代わりに、必要な設定済みのプロジェクトを自動生成してくれる。npxはインストールせずにツールを一時実行できるコマンド"],
  ["3", "必要パッケージのインストール\n\ncd kakeibo-app\nnpm install prisma @prisma/client next-auth@beta @auth/prisma-adapter bcryptjs recharts date-fns",
    "アプリに必要な外部ライブラリをまとめてインストールする\n\n各パッケージ:\n  prisma → DB操作ツール\n  @prisma/client → PrismaのDBクライアント\n  next-auth → 認証ライブラリ（後でJoseに変更）\n  bcryptjs → パスワードのハッシュ化\n  recharts → グラフ描画\n  date-fns → 日付操作（ja: 日本語ロケール）",
    "外部ライブラリとは他の開発者が作った便利な機能セット。ゼロから全部作る代わりに、実証済みの信頼性の高いコードを再利用できる"],
  ["4", "型定義ファイルのインストール\n\nnpm install -D @types/bcryptjs",
    "bcryptjsのTypeScript型定義をインストールする\n（-D は開発環境のみで使うという意味）",
    "TypeScriptはライブラリの型情報がないとエラーになる。@types/xxx というパッケージが型情報を提供してくれる"],
  ["5", "PostgreSQLアダプターのインストール\n\nnpm install @prisma/adapter-pg pg @types/pg",
    "Prisma 7がPostgreSQLと直接通信するために必要なアダプター（橋渡し役）をインストールする",
    "Prisma 7（最新版）は従来と異なり、データベース接続にドライバーアダプターが必要になった。これがないとPrismaClientが起動しない"],
  ["6", "グラフ作成ライブラリのインストール\n\nnpm install jose",
    "Joseライブラリ（JWTによる認証トークン管理）をインストールする",
    "ログイン情報をCookieに安全に保存・検証するために使用。NextAuth v5がNext.js 16と互換性問題があったため、独自のセッション管理として採用"],
]

for (const [i, row] of steps3.entries()) {
  const r = sheet3.getRow(5 + i)
  r.height = 80
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
    if (j === 0) cell.alignment.horizontal = "center"
  })
}

// =============================================
// シート4: DB設計・Prisma設定
// =============================================
const sheet4 = workbook.addWorksheet("④ DB設計・Prisma設定", {
  views: [{ showGridLines: false }],
})
sheet4.columns = [{ width: 4 }, { width: 6 }, { width: 24 }, { width: 46 }, { width: 42 }]

sheet4.mergeCells("A1:E1")
const t4 = sheet4.getCell("A1")
t4.value = "④ データベース設計・Prisma設定"
t4.font = { bold: true, size: 14, color: hd(C.white) }
t4.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t4.alignment = { vertical: "middle", horizontal: "center" }
sheet4.getRow(1).height = 36

sheet4.mergeCells("A2:E2")
sheet4.getCell("A2").value = "データの構造を設計し、PrismaでPostgreSQLと連携できるようにします"
sheet4.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet4.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet4.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet4.getRow(2).height = 20

sheet4.addRow([])

// DBテーブル説明
sheet4.mergeCells("B4:E4")
const dbTitle = sheet4.getCell("B4")
dbTitle.value = "■ データベーステーブル設計"
dbTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet4.getRow(4).height = 22

const dbH = sheet4.getRow(5)
dbH.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(dbH.getCell(col))
  dbH.getCell(col).value = ["テーブル名", "日本語名", "主なカラム（列）", "説明"][i]
})

const tables = [
  ["User", "ユーザー", "id, name, email, password, createdAt", "アプリのユーザー情報。メールとパスワードでログインするため、パスワードはbcryptjsでハッシュ化して保存（生のパスワードは絶対に保存しない）"],
  ["Category", "カテゴリ", "id, name, type(INCOME/EXPENSE), color, userId", "収入・支出カテゴリ（食費・給与など）。userIdで「誰のカテゴリか」を紐付け。typeでINCOME（収入）かEXPENSE（支出）かを区別"],
  ["Transaction", "取引", "id, amount, type, description, date, categoryId, userId", "実際の収入・支出記録。categoryIdでカテゴリと紐付け、userIdでユーザーと紐付け。amountは整数（円単位）で保存"],
]

for (const [i, row] of tables.entries()) {
  const r = sheet4.getRow(6 + i)
  r.height = 54
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

sheet4.addRow([])

// Prisma設定手順
sheet4.mergeCells("B10:E10")
const prismaTitle = sheet4.getCell("B10")
prismaTitle.value = "■ Prisma設定手順"
prismaTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet4.getRow(10).height = 22

const ph4 = ["手順", "作業内容", "詳細説明", "なぜ必要か・補足"]
const h4Row = sheet4.getRow(11)
h4Row.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(h4Row.getCell(col))
  h4Row.getCell(col).value = ph4[i]
})

const steps4 = [
  ["1", "Prisma初期化\n\nnpx prisma init --datasource-provider postgresql",
    "prismaフォルダとschema.prismaファイル、.envファイルが自動生成される\n\n生成されるファイル:\n  prisma/schema.prisma → テーブル構造を定義するファイル\n  prisma.config.ts → DB接続設定\n  .env → 環境変数（機密情報）を保存するファイル",
    "Prismaを使い始めるための初期設定。このコマンドでPrismaに必要なファイルが揃う"],
  ["2", ".envファイルの編集\n\n.envに以下を記載:\nDATABASE_URL=\"postgresql://postgres:@Eisei0213@localhost:5432/kakeibo?schema=public\"\nAUTH_SECRET=\"（ランダムな文字列）\"\nAUTH_URL=\"http://localhost:3000\"",
    "データベースへの接続情報とセッション暗号化キーを設定する\n\nDATABASE_URLの書式:\npostgresql://[ユーザー名]:[パスワード]@[ホスト]:[ポート]/[DB名]?schema=public\n\n.envはGitに含めない（.gitignoreに追加済み）",
    "DBへの接続情報は機密情報のため、コードに直書きせず.envファイルに分離する。AUTH_SECRETはJWT署名に使う秘密鍵"],
  ["3", "prisma/schema.prismaの編集",
    "データベースのテーブル構造（モデル）をPrismaの記法で定義する\n\n例:\nmodel User {\n  id       String @id @default(cuid())\n  email    String @unique\n  password String?\n  ...\n}\n\nリレーション（テーブル間の紐付け）:\n  Categoryのuserというフィールド → UserテーブルのidとuserIdで紐付け\n  onDelete: Cascade → ユーザー削除時に関連データも削除",
    "Prismaはこのスキーマ定義を読んでDBのテーブルを作成する。TypeScriptの型も自動で生成されるため、DBの構造とコードの型が常に一致する"],
  ["4", "DBマイグレーション実行\n\nnpx prisma migrate dev --name init",
    "schema.prismaに定義した内容を実際のPostgreSQLデータベースに反映させる\n\n実行結果:\n  prisma/migrations/フォルダにSQLファイルが生成される\n  PostgreSQLに実際にテーブルが作成される",
    "マイグレーションとは「DBのテーブルを変更する作業の履歴管理」のこと。このコマンドで実際のDBにテーブルが作られる"],
  ["5", "Prisma Client生成\n\nnpx prisma generate",
    "app/generated/prisma/フォルダにTypeScript用のクライアントコードが自動生成される\n\nこれにより:\n  prisma.user.findMany() でユーザー一覧取得\n  prisma.transaction.create() で取引作成\n  などのコードが型安全に書ける",
    "Prismaが自動生成したこのクライアントを通じてDBを操作する。直接SQLを書く必要がなく、TypeScriptの補完が効く"],
  ["6", "lib/db.tsの作成",
    "PrismaClientのシングルトンパターン（一つのインスタンスを使い回す設計）を実装\n\nPrismaPg（PostgreSQLアダプター）を使って接続:\n  const adapter = new PrismaPg({ connectionString: process.env.DATABASE_URL! })\n  const prisma = new PrismaClient({ adapter })\n\nグローバル変数に保存して開発時のホットリロードで接続が増えすぎるのを防ぐ",
    "Next.jsの開発サーバーはホットリロード（コード変更を即時反映）する際に何度もモジュールを再読み込みする。毎回新しいDB接続を作ると上限に達するため、一つの接続を使い回す"],
]

for (const [i, row] of steps4.entries()) {
  const r = sheet4.getRow(12 + i)
  r.height = 90
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
    if (j === 0) cell.alignment.horizontal = "center"
  })
}

// =============================================
// シート5: 認証・セッション実装
// =============================================
const sheet5 = workbook.addWorksheet("⑤ 認証・セッション実装", {
  views: [{ showGridLines: false }],
})
sheet5.columns = [{ width: 4 }, { width: 6 }, { width: 26 }, { width: 44 }, { width: 42 }]

sheet5.mergeCells("A1:E1")
const t5 = sheet5.getCell("A1")
t5.value = "⑤ 認証・セッション管理の実装"
t5.font = { bold: true, size: 14, color: hd(C.white) }
t5.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t5.alignment = { vertical: "middle", horizontal: "center" }
sheet5.getRow(1).height = 36

sheet5.mergeCells("A2:E2")
sheet5.getCell("A2").value = "「誰がログインしているか」を安全に管理するための仕組みを実装します"
sheet5.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet5.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet5.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet5.getRow(2).height = 20

sheet5.addRow([])

// 認証フロー
sheet5.mergeCells("B4:E4")
const authTitle = sheet5.getCell("B4")
authTitle.value = "■ 認証の全体フロー（ログインの仕組み）"
authTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet5.getRow(4).height = 22

const flowH = sheet5.getRow(5)
flowH.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(flowH.getCell(col), C.amber)
  flowH.getCell(col).value = ["手順", "誰が処理するか", "何が起きるか", "技術的な詳細"][i]
})

const authFlow = [
  ["①", "ブラウザ（ユーザー）", "ログインフォームにメール・パスワードを入力して送信ボタンを押す", "Reactの useActionState フックでフォーム送信を管理。Server Actionを呼び出す"],
  ["②", "サーバー（login関数）", "app/actions/auth.tsのlogin関数が実行される", "Server ActionはサーバーでのみThisが実行されるため、DB接続情報などが外部に漏れない"],
  ["③", "サーバー（DB確認）", "入力されたメールアドレスでUserテーブルを検索する", "prisma.user.findUnique({ where: { email } }) でユーザーを取得"],
  ["④", "サーバー（パスワード照合）", "bcryptjs.compareで入力パスワードとDB保存のハッシュパスワードを照合する", "ハッシュ化とは元に戻せない一方向変換。「Password123」→「$2b$10$xxx...」のような文字列に変換して保存してある"],
  ["⑤", "サーバー（セッション作成）", "ログイン成功後、JoseでJWTトークンを作成してCookieに保存する", "JWT（JSON Web Token）はユーザーIDなどの情報を暗号化した文字列。7日間有効に設定"],
  ["⑥", "ブラウザ（リダイレクト）", "ダッシュボード（/dashboard）へ自動的に移動する", "redirect('/dashboard') でサーバーサイドリダイレクト"],
  ["⑦", "サーバー（以降の認証確認）", "各ページアクセス時にCookieのJWTを検証してログイン済みかチェック", "lib/dal.tsのverifySession()でセッションを確認。未ログインなら/loginにリダイレクト"],
]

for (const [i, row] of authFlow.entries()) {
  const r = sheet5.getRow(6 + i)
  r.height = 52
  const bg = i % 2 === 0 ? C.white : C.amberLight
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
    if (j === 0) cell.alignment.horizontal = "center"
  })
}

sheet5.addRow([])

// ファイル説明
const fileRow = 14
sheet5.mergeCells(`B${fileRow}:E${fileRow}`)
const fileTitle = sheet5.getCell(`B${fileRow}`)
fileTitle.value = "■ 認証関連ファイルの役割"
fileTitle.font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet5.getRow(fileRow).height = 22

const fileH = sheet5.getRow(fileRow + 1)
fileH.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(fileH.getCell(col), C.red)
  fileH.getCell(col).value = ["ファイル", "配置場所", "役割", "主な処理内容"][i]
})

const authFiles = [
  ["lib/session.ts", "プロジェクトルート/lib/", "JWTセッションの作成・読取・削除", "encrypt()でトークン作成、decrypt()で検証、createSession()でCookie保存、deleteSession()でログアウト処理"],
  ["lib/dal.ts", "プロジェクトルート/lib/", "Data Access Layer（データアクセス層）\n認証チェックの共通処理", "verifySession()でCookieのJWTを検証し未ログインなら/loginへリダイレクト。React.cache()でリクエスト中に1回だけ実行されるよう最適化"],
  ["app/actions/auth.ts", "app/actions/", "ログイン・登録・ログアウトのServer Action", "login()でDB照合&セッション作成、register()でユーザー作成+デフォルトカテゴリ生成、logout()でセッション削除"],
  ["proxy.ts", "プロジェクトルート/", "アクセス制御（保護ルート設定）\n※Next.js 16でmiddleware.tsが廃止されproxy.tsに変更", "/dashboard等の保護ルートに未ログインでアクセスした場合に/loginへリダイレクト。ログイン済みで/loginを開こうとした場合は/dashboardへリダイレクト"],
]

for (const [i, row] of authFiles.entries()) {
  const r = sheet5.getRow(fileRow + 2 + i)
  r.height = 68
  const bg = i % 2 === 0 ? C.white : C.redLight
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

// =============================================
// シート6: ページ・コンポーネント実装
// =============================================
const sheet6 = workbook.addWorksheet("⑥ ページ・コンポーネント実装", {
  views: [{ showGridLines: false }],
})
sheet6.columns = [{ width: 4 }, { width: 6 }, { width: 26 }, { width: 44 }, { width: 42 }]

sheet6.mergeCells("A1:E1")
const t6 = sheet6.getCell("A1")
t6.value = "⑥ ページ・コンポーネントの実装"
t6.font = { bold: true, size: 14, color: hd(C.white) }
t6.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t6.alignment = { vertical: "middle", horizontal: "center" }
sheet6.getRow(1).height = 36

sheet6.mergeCells("A2:E2")
sheet6.getCell("A2").value = "ユーザーが実際に操作する画面（ページ）とその部品（コンポーネント）を実装します"
sheet6.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet6.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet6.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet6.getRow(2).height = 20

sheet6.addRow([])

// ファイル一覧
sheet6.mergeCells("B4:E4")
sheet6.getCell("B4").value = "■ 作成したファイル一覧と役割"
sheet6.getCell("B4").font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet6.getRow(4).height = 22

const fh6 = sheet6.getRow(5)
fh6.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(fh6.getCell(col), C.emerald)
  fh6.getCell(col).value = ["分類", "ファイルパス", "役割", "実装ポイント・説明"][i]
})

const files6 = [
  ["レイアウト", "app/layout.tsx", "全ページ共通のHTMLルート（html・bodyタグ）\nページタイトル・フォント・背景色を設定", "Next.jsのApp Routerでは、layout.tsxが全ページに適用される共通レイアウト。メタデータ（タイトル等）もここで設定"],
  ["トップページ", "app/page.tsx", "「/」にアクセスした時の処理\nログイン済みなら/dashboard、未ログインなら/loginへリダイレクト", "サーバーコンポーネントとして実装。セッションを確認して適切な画面へ誘導するだけのシンプルなページ"],
  ["ログインページ", "app/(auth)/login/page.tsx", "ログインフォームを表示するページ\n(auth)はRoute Group（URLには影響しない）", "useActionStateでServer Actionとフォームを接続。pendingで「ログイン中...」の表示切替。エラーメッセージ表示"],
  ["登録ページ", "app/(auth)/register/page.tsx", "新規ユーザー登録フォームを表示するページ", "ログインページと同じ構造。登録成功時にデフォルトカテゴリ（給与・食費など）を自動追加してダッシュボードへ"],
  ["ダッシュボード\nレイアウト", "app/(dashboard)/layout.tsx", "ダッシュボード全体の共通レイアウト\nサイドバー（ナビゲーション）とメインエリアを構成", "verifySession()でサーバーコンポーネント内で認証確認。サイドバーにログインユーザー名とナビゲーションリンクを表示"],
  ["ダッシュボード", "app/(dashboard)/dashboard/page.tsx", "今月の収支サマリー・グラフ・最近の取引を表示", "Promise.all()で収支データと全データを並列取得して高速化。reduce()でカテゴリ別集計を実施"],
  ["収支一覧", "app/(dashboard)/transactions/page.tsx", "全取引をテーブルで表示\n取引追加モーダル・削除ボタンを含む", "サーバーコンポーネントでデータ取得。インタラクション部分はClient Componentに分離"],
  ["カテゴリ管理", "app/(dashboard)/categories/page.tsx", "収入・支出カテゴリを管理\nカテゴリの追加・削除", "_count: { select: { transactions: true } } でカテゴリの取引件数を取得。取引があるカテゴリを削除する場合は警告を表示"],
  ["月別グラフ", "components/dashboard/MonthlyChart.tsx", "直近6ヶ月の収入・支出を棒グラフで表示", "'use client'でClient Component。RechartsのBarChartを使用。ResponsiveContainerで横幅に自動フィット"],
  ["カテゴリ円グラフ", "components/dashboard/CategoryChart.tsx", "今月の支出をカテゴリ別に円グラフで表示", "Rechartsの PieChartを使用。カテゴリの色（hex値）をCell fillに適用"],
  ["取引追加フォーム", "components/transactions/TransactionForm.tsx", "取引を追加するモーダルフォーム\n収入/支出の切替、カテゴリ選択など", "useStateでモーダル開閉・選択タイプを管理。フィルターで収入/支出に対応したカテゴリのみ表示"],
  ["取引削除ボタン", "components/transactions/DeleteTransactionButton.tsx", "取引削除ボタン\nconfirmで確認ダイアログを表示", "Server Actionを呼び出すだけのシンプルなClient Component。revalidatePath()でページデータを再取得"],
  ["カテゴリ追加フォーム", "components/categories/CategoryForm.tsx", "カテゴリ追加モーダル\n名前・種別・カラー選択", "カラーパレットをボタンで選択。選択中の色はリング（ring）で視覚的にハイライト"],
  ["カテゴリ削除ボタン", "components/categories/DeleteCategoryButton.tsx", "カテゴリ削除ボタン\n紐付き取引がある場合は件数を含む警告を表示", "取引件数（count）をpropsで受け取り、ゼロより大きい場合は詳細な警告メッセージを表示"],
  ["Server Actions\n（取引）", "app/actions/transactions.ts", "取引の作成・更新・削除のサーバー処理", "verifySession()で認証確認後にDB操作。revalidatePath()で操作後のキャッシュ更新。ユーザーのデータのみ操作できるようuserIdで絞り込み"],
  ["Server Actions\n（カテゴリ）", "app/actions/categories.ts", "カテゴリの作成・削除・更新のサーバー処理", "同上。@@unique([name, userId])の制約でユーザーごとに同名カテゴリの重複を防止"],
]

for (const [i, row] of files6.entries()) {
  const r = sheet6.getRow(6 + i)
  r.height = 65
  const bg = i % 2 === 0 ? C.white : C.gray100
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

// =============================================
// シート7: Next.js 16特有の変更点
// =============================================
const sheet7 = workbook.addWorksheet("⑦ Next.js16の注意点", {
  views: [{ showGridLines: false }],
})
sheet7.columns = [{ width: 4 }, { width: 6 }, { width: 26 }, { width: 40 }, { width: 40 }]

sheet7.mergeCells("A1:E1")
const t7 = sheet7.getCell("A1")
t7.value = "⑦ Next.js 16特有の変更点・注意点"
t7.font = { bold: true, size: 14, color: hd(C.white) }
t7.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t7.alignment = { vertical: "middle", horizontal: "center" }
sheet7.getRow(1).height = 36

sheet7.mergeCells("A2:E2")
sheet7.getCell("A2").value = "ネット上の古い情報と異なる部分。ハマりやすいポイントをまとめました"
sheet7.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet7.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet7.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet7.getRow(2).height = 20

sheet7.addRow([])

const h7 = sheet7.getRow(4)
h7.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(h7.getCell(col), C.red)
  h7.getCell(col).value = ["No.", "変更点・注意点", "古い書き方（Next.js 15以前）", "新しい書き方（Next.js 16）"][i]
})

const changes = [
  ["1", "Middleware（ミドルウェア）の名前変更\n⚠ middleware.tsは廃止",
    "// middleware.ts\nexport function middleware(req) { ... }\nexport const config = { matcher: [...] }",
    "// proxy.ts（ファイル名を変更）\nexport function proxy(req) { ... }\nexport const config = { matcher: [...] }\n\n機能は同じ。ファイル名だけproxy.tsに変更"],
  ["2", "Prisma 7のドライバーアダプター必須化\n⚠ new PrismaClient()だけでは動かない",
    "// Prisma 5/6まではこれでOKだった\nimport { PrismaClient } from '@prisma/client'\nconst prisma = new PrismaClient()",
    "// Prisma 7はアダプターが必要\nimport { PrismaClient } from '@/app/generated/prisma/client'\nimport { PrismaPg } from '@prisma/adapter-pg'\nconst adapter = new PrismaPg({ connectionString: process.env.DATABASE_URL! })\nconst prisma = new PrismaClient({ adapter })"],
  ["3", "Prisma ClientのインポートパスとOutput先の変更\n⚠ @prisma/clientではなく生成パスから",
    "// 従来の書き方\nimport { PrismaClient } from '@prisma/client'",
    "// Prisma 7の書き方\nimport { PrismaClient } from '@/app/generated/prisma/client'\n\nschema.prismaのgenerator設定:\noutput = '../app/generated/prisma'\nとなっているため、生成先パスからインポートする"],
  ["4", "NextAuth v5 betaとNext.js 16の互換性問題\n⚠ NextAuth v5は使用しない",
    "// 以前（Next.js 14/15時代）の主流な実装\nimport NextAuth from 'next-auth'\nimport Credentials from 'next-auth/providers/credentials'",
    "// Next.js 16ではJoseを使った独自実装を採用\nimport { SignJWT, jwtVerify } from 'jose'\n\n理由: NextAuth v5 betaがNext.js 16と互換性が不確実なため\nJose + cookies APIで自前のJWTセッション管理を実装した"],
  ["5", "cookies()がPromiseを返す（非同期）\n⚠ awaitが必要",
    "// Next.js 14以前\nimport { cookies } from 'next/headers'\nconst cookieStore = cookies()\ncookieStore.get('session')",
    "// Next.js 15以降（16も同様）\nimport { cookies } from 'next/headers'\nconst cookieStore = await cookies()  // awaitが必要\ncookieStore.get('session')"],
  ["6", "Tailwind CSS v4の変更\n⚠ postcss設定が変わった",
    "// tailwind.config.jsが必要だった\n// postcss.config.jsにtailwindcssプラグイン",
    "// v4ではpostcss設定が変わり\n// @tailwindcss/postcssパッケージを使用\n// globals.cssに@import 'tailwindcss'を記述\n// tailwind.config.jsは不要になった"],
]

for (const [i, row] of changes.entries()) {
  const r = sheet7.getRow(5 + i)
  r.height = 90
  const bg = i % 2 === 0 ? C.white : C.redLight
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
    if (j === 0) cell.alignment.horizontal = "center"
    if (j === 2 || j === 3) {
      cell.font = { ...cell.font, name: "Consolas", size: 9 }
    }
  })
}

// =============================================
// シート8: 起動・動作確認
// =============================================
const sheet8 = workbook.addWorksheet("⑧ 起動・動作確認", {
  views: [{ showGridLines: false }],
})
sheet8.columns = [{ width: 4 }, { width: 6 }, { width: 26 }, { width: 44 }, { width: 38 }]

sheet8.mergeCells("A1:E1")
const t8 = sheet8.getCell("A1")
t8.value = "⑧ 起動・動作確認・トラブルシューティング"
t8.font = { bold: true, size: 14, color: hd(C.white) }
t8.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t8.alignment = { vertical: "middle", horizontal: "center" }
sheet8.getRow(1).height = 36

sheet8.mergeCells("A2:E2")
sheet8.getCell("A2").value = "アプリを起動してブラウザで動作確認する手順と、よくあるエラーの対処法"
sheet8.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet8.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet8.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet8.getRow(2).height = 20

sheet8.addRow([])

// 起動手順
sheet8.mergeCells("B4:E4")
sheet8.getCell("B4").value = "■ 開発サーバーの起動手順"
sheet8.getCell("B4").font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet8.getRow(4).height = 22

const sh8 = sheet8.getRow(5)
sh8.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(sh8.getCell(col), C.sky)
  sh8.getCell(col).value = ["手順", "操作", "期待される結果", "補足"][i]
})

const startSteps = [
  ["①", "PostgreSQLの起動を確認\npgAdmin等でkakeiboDBが存在することを確認",
    "DBが起動していてkakeiboデータベースが存在する",
    "アプリはDBに接続してデータを読み書きするため、DBが起動していないと起動時にエラーになる"],
  ["②", "ターミナルでプロジェクトへ移動\ncd 'C:\\Users\\eisei\\OneDrive\\Desktop\\kakeibo-app'",
    "プロジェクトのフォルダにいる状態になる",
    "npm run devはプロジェクトのフォルダ内で実行する必要がある"],
  ["③", "開発サーバー起動\nnpm run dev",
    "ターミナルに以下が表示される:\n▲ Next.js 16.2.4\n- Local: http://localhost:3000\n✓ Ready in xxxx ms",
    "Ctrl+Cで停止できる。開発中はこのターミナルを閉じない"],
  ["④", "ブラウザでアクセス\nhttp://localhost:3000 を開く",
    "自動的に /login にリダイレクトされてログインフォームが表示される",
    "ブラウザのアドレスバーにURLを入力してEnterキーを押す"],
  ["⑤", "新規登録のテスト\n/register でアカウントを作成する",
    "フォーム入力→送信→ダッシュボードに移動\nDBにUserとデフォルトカテゴリが作成される",
    "最初はアカウントがないため、登録から始める。登録後は自動ログインしてダッシュボードへ"],
  ["⑥", "取引の追加テスト\n/transactions で「取引を追加」ボタンを押す",
    "モーダルが開き、金額・日付・カテゴリ・メモを入力して保存できる\nテーブルに新しい取引が追加される",
    "保存後にrevalidatePath()でページが自動更新されるため、手動でリロードは不要"],
  ["⑦", "ダッシュボードの確認\n/dashboard を確認する",
    "入力した取引が収支サマリー・グラフ・最近の取引に反映されている",
    "グラフはRechartsで描画されており、SVG形式のため高品質に表示される"],
]

for (const [i, row] of startSteps.entries()) {
  const r = sheet8.getRow(6 + i)
  r.height = 65
  const bg = i % 2 === 0 ? C.white : C.skyLight
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
    if (j === 0) cell.alignment.horizontal = "center"
  })
}

sheet8.addRow([])

// トラブルシューティング
const tsRow = 14
sheet8.mergeCells(`B${tsRow}:E${tsRow}`)
sheet8.getCell(`B${tsRow}`).value = "■ よくあるエラーと対処法"
sheet8.getCell(`B${tsRow}`).font = { bold: true, size: 12, color: hd(C.indigoDark) }
sheet8.getRow(tsRow).height = 22

const tsh = sheet8.getRow(tsRow + 1)
tsh.height = 22
;["B", "C", "D", "E"].forEach((col, i) => {
  applyTitleStyle(tsh.getCell(col), C.red)
  tsh.getCell(col).value = ["エラーの症状", "考えられる原因", "対処法", "予防策"][i]
})

const troubles = [
  ["Cannot connect to database", "PostgreSQLが起動していない、またはDB接続情報が間違っている",
    "①pgAdminでPostgreSQLを起動\n②.envのDATABASE_URLを確認（ユーザー名・パスワード・DB名）\n③npx prisma db pull で接続確認",
    ".envのDATABASE_URLを正確に設定する。パスワードに@が含まれる場合は%40にエンコードが必要"],
  ["Module not found: '@/app/generated/prisma/client'", "npx prisma generateを実行していない",
    "npx prisma generate を実行してPrisma Clientを再生成する",
    "スキーマ変更後は必ずprisma generateを実行する習慣をつける"],
  ["TypeError: Expected 1 arguments, but got 0 (PrismaClient)", "Prisma 7でアダプターなしでnew PrismaClient()を呼んでいる",
    "lib/db.tsで@prisma/adapter-pgを使ったアダプター設定になっているか確認",
    "Prisma 7ではnew PrismaClient({ adapter })が必須"],
  ["ページが/loginにリダイレクトされ続ける", "セッション（Cookie）の保存に失敗している、またはAUTH_SECRETが未設定",
    "①.envにAUTH_SECRETが設定されているか確認\n②ブラウザのCookieをクリアして再ログイン\n③開発者ツールのApplicationタブでCookieを確認",
    ".envのAUTH_SECRETに十分な長さのランダム文字列を設定する"],
  ["TypeScript型エラー多数", "Prisma Clientが生成されていないか、インポートパスが間違っている",
    "①npx prisma generateを実行\n②インポートが@/app/generated/prisma/clientになっているか確認\n③npx tsc --noEmitで全エラーを確認",
    "スキーマ変更→マイグレーション→generateの順に実行"],
]

for (const [i, row] of troubles.entries()) {
  const r = sheet8.getRow(tsRow + 2 + i)
  r.height = 70
  const bg = i % 2 === 0 ? C.white : C.redLight
  ;["B", "C", "D", "E"].forEach((col, j) => {
    const cell = r.getCell(col)
    cell.value = row[j]
    applyDataStyle(cell, bg)
  })
}

// =============================================
// シート9: フォルダ構成・まとめ
// =============================================
const sheet9 = workbook.addWorksheet("⑨ フォルダ構成・まとめ", {
  views: [{ showGridLines: false }],
})
sheet9.columns = [{ width: 4 }, { width: 36 }, { width: 60 }]

sheet9.mergeCells("A1:C1")
const t9 = sheet9.getCell("A1")
t9.value = "⑨ 最終的なフォルダ構成・まとめ"
t9.font = { bold: true, size: 14, color: hd(C.white) }
t9.fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigo) }
t9.alignment = { vertical: "middle", horizontal: "center" }
sheet9.getRow(1).height = 36

sheet9.mergeCells("A2:C2")
sheet9.getCell("A2").value = "完成したプロジェクトのフォルダ・ファイル構成と各ファイルの説明"
sheet9.getCell("A2").font = { size: 10, color: hd(C.gray500) }
sheet9.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: hd(C.indigoLight) }
sheet9.getCell("A2").alignment = { vertical: "middle", horizontal: "center" }
sheet9.getRow(2).height = 20

sheet9.addRow([])

const fh9 = sheet9.getRow(4)
fh9.height = 22
;["B", "C"].forEach((col, i) => {
  applyTitleStyle(fh9.getCell(col))
  fh9.getCell(col).value = ["ファイル・フォルダパス", "役割・説明"][i]
})

const structure = [
  ["kakeibo-app/  ← プロジェクトルート", "Next.jsプロジェクトのルートディレクトリ"],
  ["├─ .env", "DB接続URL・認証シークレットなどの機密環境変数（Gitに含めない）"],
  ["├─ proxy.ts", "アクセス制御。Next.js 16でmiddleware.tsから改名された保護ルート設定ファイル"],
  ["├─ prisma.config.ts", "Prisma設定ファイル（DB接続URL・マイグレーションパスを設定）"],
  ["├─ prisma/", "Prisma関連ファイルフォルダ"],
  ["│  ├─ schema.prisma", "DBのテーブル構造定義。UserModel・CategoryModel・TransactionModelを定義"],
  ["│  └─ migrations/", "マイグレーション履歴（自動生成SQL）。DBのバージョン管理"],
  ["├─ app/", "Next.js App Routerのメインフォルダ"],
  ["│  ├─ generated/prisma/", "npx prisma generateで自動生成されたPrisma Client（編集禁止）"],
  ["│  ├─ globals.css", "Tailwind CSSのインポートとグローバルスタイル"],
  ["│  ├─ layout.tsx", "全ページ共通レイアウト（html・bodyタグ、フォント設定）"],
  ["│  ├─ page.tsx", "トップページ（/）。ログイン状態に応じてリダイレクト"],
  ["│  ├─ (auth)/", "認証ページグループ（URLには(auth)は含まれない）"],
  ["│  │  ├─ login/page.tsx", "ログインページ（/login）"],
  ["│  │  └─ register/page.tsx", "新規登録ページ（/register）"],
  ["│  ├─ (dashboard)/", "ダッシュボードページグループ（ログイン後のページ）"],
  ["│  │  ├─ layout.tsx", "サイドバー付きレイアウト（ナビゲーション・ログアウト）"],
  ["│  │  ├─ dashboard/page.tsx", "ダッシュボード（/dashboard）収支サマリー・グラフ"],
  ["│  │  ├─ transactions/page.tsx", "収支一覧（/transactions）"],
  ["│  │  └─ categories/page.tsx", "カテゴリ管理（/categories）"],
  ["│  └─ actions/", "Server Actions（サーバーサイドの処理関数）"],
  ["│     ├─ auth.ts", "login・register・logout（認証関連処理）"],
  ["│     ├─ transactions.ts", "createTransaction・deleteTransaction・updateTransaction"],
  ["│     └─ categories.ts", "createCategory・deleteCategory・updateCategory"],
  ["├─ components/", "再利用可能なUIコンポーネント"],
  ["│  ├─ dashboard/", "ダッシュボード用コンポーネント"],
  ["│  │  ├─ MonthlyChart.tsx", "月別収支棒グラフ（Recharts BarChart）"],
  ["│  │  └─ CategoryChart.tsx", "支出カテゴリ円グラフ（Recharts PieChart）"],
  ["│  ├─ transactions/", "収支関連コンポーネント"],
  ["│  │  ├─ TransactionForm.tsx", "取引追加モーダルフォーム（Client Component）"],
  ["│  │  └─ DeleteTransactionButton.tsx", "取引削除ボタン"],
  ["│  └─ categories/", "カテゴリ関連コンポーネント"],
  ["│     ├─ CategoryForm.tsx", "カテゴリ追加モーダルフォーム"],
  ["│     └─ DeleteCategoryButton.tsx", "カテゴリ削除ボタン（取引数に応じた警告あり）"],
  ["├─ lib/", "共通ユーティリティ・ライブラリ"],
  ["│  ├─ db.ts", "Prisma Clientシングルトン（DB接続インスタンス管理）"],
  ["│  ├─ session.ts", "JWTセッション管理（encrypt・decrypt・Cookie操作）"],
  ["│  └─ dal.ts", "Data Access Layer（verifySession：認証確認の共通処理）"],
  ["└─ scripts/", "ユーティリティスクリプト"],
  ["   └─ generate-excel.mjs", "この手順書Excelファイルを生成するスクリプト"],
]

for (const [i, row] of structure.entries()) {
  const r = sheet9.getRow(5 + i)
  r.height = 22
  const isFolder = row[0].includes("/  ") || (row[0].includes("/") && !row[0].includes("."))
  const bg = isFolder ? C.indigoLight : i % 2 === 0 ? C.white : C.gray100
  const bCell = r.getCell("B")
  bCell.value = row[0]
  bCell.font = {
    name: "Consolas",
    size: 9,
    bold: isFolder,
    color: hd(isFolder ? C.indigoDark : C.gray700),
  }
  bCell.fill = { type: "pattern", pattern: "solid", fgColor: hd(bg) }
  bCell.alignment = { vertical: "middle" }
  bCell.border = {
    top: { style: "thin", color: hd(C.gray200) },
    bottom: { style: "thin", color: hd(C.gray200) },
    left: { style: "thin", color: hd(C.gray200) },
    right: { style: "thin", color: hd(C.gray200) },
  }
  const cCell = r.getCell("C")
  cCell.value = row[1]
  applyDataStyle(cCell, bg)
}

// =============================================
// 保存
// =============================================
await workbook.xlsx.writeFile(OUTPUT)
console.log(`✅ Excelファイルを作成しました:\n   ${OUTPUT}`)
