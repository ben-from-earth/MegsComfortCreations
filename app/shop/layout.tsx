export default function ShopLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <div className="min-h-screen bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      {children}
    </div>
  );
}
