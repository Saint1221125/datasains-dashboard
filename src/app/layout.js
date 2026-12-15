import { Poppins, Roboto_Mono } from "next/font/google";
import "./globals.css";

const poppins = Poppins({
  subsets: ["latin"],
  weight: ["400", "500", "600", "700"],
  variable: "--font-poppins",
  display: "swap",
});

const robotoMono = Roboto_Mono({
  subsets: ["latin"],
  variable: "--font-roboto-mono",
  display: "swap",
});

export const metadata = {
  title: "DataSains — Analisis Data & Statistik",
  description: "Eksplorasi data, visualisasi interaktif, dan uji statistik otomatis",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id" className={`${poppins.variable} ${robotoMono.variable}`}>
      <body className="bg-[#e6e2ef] font-sans text-slate-800 antialiased selection:bg-violet-300/60 selection:text-slate-900">
        {children}
      </body>
    </html>
  );
}
