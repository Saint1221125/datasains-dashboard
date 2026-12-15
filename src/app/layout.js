import { Bricolage_Grotesque, Instrument_Sans, DM_Mono } from "next/font/google";
import "./globals.css";

const bricolage = Bricolage_Grotesque({
  subsets: ["latin"],
  variable: "--font-bricolage",
  display: "swap",
});

const instrument = Instrument_Sans({
  subsets: ["latin"],
  variable: "--font-instrument",
  display: "swap",
});

const dmMono = DM_Mono({
  subsets: ["latin"],
  weight: ["400", "500"],
  variable: "--font-dm-mono",
  display: "swap",
});

export const metadata = {
  title: "DataSains — Analisis Data & Statistik",
  description: "Eksplorasi data, visualisasi interaktif, dan uji statistik otomatis",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id" className={`${bricolage.variable} ${instrument.variable} ${dmMono.variable}`}>
      <body className="bg-[#e6e2ef] font-sans text-slate-800 antialiased selection:bg-violet-300/60 selection:text-slate-900">
        {children}
      </body>
    </html>
  );
}
