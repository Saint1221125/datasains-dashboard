import { Plus_Jakarta_Sans, JetBrains_Mono } from "next/font/google";
import "./globals.css";

const jakarta = Plus_Jakarta_Sans({
  subsets: ["latin"],
  variable: "--font-jakarta",
  display: "swap",
});

const jetbrains = JetBrains_Mono({
  subsets: ["latin"],
  variable: "--font-jetbrains",
  display: "swap",
});

export const metadata = {
  title: "DataSains — Analisis Data & Statistik",
  description: "Eksplorasi data, visualisasi interaktif, dan uji statistik otomatis",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id" className={`dark ${jakarta.variable} ${jetbrains.variable}`}>
      <body className="bg-[#07090e] font-sans text-slate-100 antialiased selection:bg-cyan-500/30 selection:text-cyan-100">
        {children}
      </body>
    </html>
  );
}
