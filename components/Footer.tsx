import Link from 'next/link';
import { BrandMark } from './Header';

const COLUMNS = [
  {
    heading: 'Learn',
    links: [
      { label: 'Formula library', href: '/formulas/' },
      { label: 'Guides', href: '/learn/' },
      { label: 'Blog', href: '/blog/' },
      { label: 'AI formula assistant', href: '/ai/formula-assistant/' },
    ],
  },
  {
    heading: 'Resources',
    links: [
      { label: 'Free templates', href: '/templates/' },
      { label: 'KPI dashboard', href: '/templates/kpi-dashboard/' },
      { label: 'Bank reconciliation', href: '/templates/bank-reconciliation/' },
      { label: 'Loan amortization', href: '/templates/loan-amortization/' },
    ],
  },
  {
    heading: 'Explore Excel',
    links: [
      { label: 'About', href: '/about/' },
      { label: 'Contact', href: '/contact/' },
      { label: 'Privacy', href: '/privacy/' },
      { label: 'Terms', href: '/terms/' },
    ],
  },
];

export default function Footer() {
  return (
    <footer className="foot">
      <div className="shell foot-in">
        <div>
          <Link className="brand" href="/">
            <BrandMark onDark />
            <span className="brand-txt" style={{ color: '#fff' }}>
              Explore<b style={{ color: 'var(--em-300)' }}>Excel</b>
            </span>
          </Link>
          <p className="foot-tag">Explore. Learn. Automate.</p>
        </div>

        {COLUMNS.map((col) => (
          <div className="foot-col" key={col.heading}>
            <h4>{col.heading}</h4>
            {col.links.map((l) => (
              <Link key={l.label} href={l.href}>
                {l.label}
              </Link>
            ))}
          </div>
        ))}
      </div>
      <div className="shell foot-btm">
        © {new Date().getFullYear()} Explore Excel, a{' '}
        <a href="https://wakdigitalworks.com/">WAK Digital Works</a> product. Built by Waseem
        Ahmad Khan, ACCA. Not affiliated with Microsoft.
      </div>
    </footer>
  );
}
