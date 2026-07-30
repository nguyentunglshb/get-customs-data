import type { Metadata } from "next"
import "./globals.css"

export const metadata: Metadata = {
  title: "Customs Data Export",
  description: "Export customs registration transport data from a pasted curl command.",
}

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode
}>) {
  return (
    <html lang="vi">
      <body>{children}</body>
    </html>
  )
}
