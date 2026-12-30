import "./globals.css";
import type { Metadata } from "next";

export const metadata: Metadata = {
  title: "BPiring · Sales Import",
  description: "Sistem data penjualan Bakmi Piring"
};

export default function RootLayout({
  children
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="id">
      <body>{children}</body>
    </html>
  );
}
