import "./globals.css";

export const metadata = {
  title: "DataSains Dashboard — Analisis Data & Statistik Otomatis",
  description: "Platform Eksplorasi Data, Visualisasi Interaktif, dan Analisis Statistik",
};

export default function RootLayout({ children }) {
  return (
    <html lang="id">
      <body className="bg-violet-50 text-slate-700 antialiased selection:bg-violet-200 selection:text-violet-900">
        {children}
      </body>
    </html>
  );
}