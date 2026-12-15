import { Fraunces, Figtree, IBM_Plex_Mono } from "next/font/google";
import "./globals.css";

const fraunces = Fraunces({
  subsets: ["latin"],
  variable: "--font-fraunces",
  display: "swap",
});

const figtree = Figtree({
  subsets: ["latin"],
  variable: "--font-figtree",
  display: "swap",
});

const plexMono = IBM_Plex_Mono({
  subsets: ["latin"],
  weight: ["400", "500", "600"],
  variable: "--font-plex-mono",
  display: "swap",
});

export const metadata = {
  title: "DataSains — Analisis Data & Statistik",
  description: "Eksplorasi data, visualisasi interaktif, dan uji statistik otomatis",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id" className={`${fraunces.variable} ${figtree.variable} ${plexMono.variable}`}>
      <body className="bg-[#e6e2ef] font-sans text-slate-800 antialiased selection:bg-violet-300/60 selection:text-slate-900">
        {children}
      </body>
    </html>
  );
}
