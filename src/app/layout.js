import "./globals.css";

export const metadata = {
  title: "DataSains Dashboard — Analisis Data & Statistik Otomatis",
  description: "Platform Eksplorasi Data, Visualisasi Interaktif, dan Analisis Statistik",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id" className="dark">
      <body className="bg-zinc-950 text-zinc-100 antialiased selection:bg-cyan-500/30 selection:text-cyan-200">
        {children}
      </body>
    </html>
  );
}