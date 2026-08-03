import '../styles/globals.css';
import Nav from '@/components/Nav';

export const metadata = {
  title: 'TGS Tracker',
  description: 'Single source of truth for TGS weekly tracking',
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>
        <div className="app-shell">
          <Nav />
          <main className="main">{children}</main>
        </div>
      </body>
    </html>
  );
}
