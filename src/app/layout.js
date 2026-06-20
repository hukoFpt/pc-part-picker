import { Inter, Be_Vietnam_Pro } from 'next/font/google';
import './globals.css';

const inter = Inter({
  subsets: ['latin'],
  weight: ['300', '400', '500', '600', '700', '800'],
  variable: '--font-main',
  display: 'swap',
});

const beVietnamPro = Be_Vietnam_Pro({
  subsets: ['vietnamese', 'latin'],
  weight: ['300', '400', '500', '600', '700', '800'],
  variable: '--font-vietnam',
  display: 'swap',
});

export const metadata = {
  title: 'PC Part Picker & Hóa Đơn Bán Hàng - Premium Builder',
  description: '',
};

export default function RootLayout({ children }) {
  return (
    <html lang="vi" className={`${inter.variable} ${beVietnamPro.variable}`}>
      <body>{children}</body>
    </html>
  );
}
