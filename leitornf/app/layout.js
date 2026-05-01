export const metadata = {
  title: "LeitorNF — Notas Fiscais de Serviço",
  description: "Extração automática de dados de NFS-e com IA",
};

export default function RootLayout({ children }) {
  return (
    <html lang="pt-BR">
      <body style={{ margin: 0 }}>{children}</body>
    </html>
  );
}
