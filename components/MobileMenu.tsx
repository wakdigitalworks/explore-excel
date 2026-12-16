'use client';

import { useEffect, useState } from 'react';
import Link from 'next/link';
import { usePathname } from 'next/navigation';

export interface MobileMenuGroup {
  title: string;
  links: { href: string; label: string; sub?: string }[];
}

/**
 * The desktop links and their hover menus are hidden below 1000px, which
 * used to leave phones with no way to reach Formulas, Learn or the Blog
 * except search. This is the same set of destinations as one tappable panel.
 */
export default function MobileMenu({ groups }: { groups: MobileMenuGroup[] }) {
  const [open, setOpen] = useState(false);
  const pathname = usePathname();

  // Close after navigating. Done during render (React's "adjusting state when
  // a prop changes" pattern) so the open panel is never painted on the new page.
  const [pathAtLastClose, setPathAtLastClose] = useState(pathname);
  if (pathname !== pathAtLastClose) {
    setPathAtLastClose(pathname);
    setOpen(false);
  }

  useEffect(() => {
    if (!open) return;
    function onKey(e: KeyboardEvent) {
      if (e.key === 'Escape') setOpen(false);
    }
    window.addEventListener('keydown', onKey);
    document.body.style.overflow = 'hidden';
    return () => {
      window.removeEventListener('keydown', onKey);
      document.body.style.overflow = '';
    };
  }, [open]);

  return (
    <>
      <button
        type="button"
        className="menubtn"
        aria-label={open ? 'Close menu' : 'Open menu'}
        aria-expanded={open}
        aria-controls="mobile-menu"
        onClick={() => setOpen((v) => !v)}
      >
        <svg viewBox="0 0 20 20" fill="none" aria-hidden="true">
          {open ? (
            <path d="M5 5l10 10M15 5L5 15" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
          ) : (
            <path d="M3 6h14M3 10h14M3 14h14" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
          )}
        </svg>
      </button>

      {open && (
        <div className="mmenu" id="mobile-menu">
          <div className="mmenu-in">
            {groups.map((g) => (
              <div className="mmenu-group" key={g.title}>
                <div className="mmenu-h">{g.title}</div>
                {g.links.map((l) => (
                  <Link key={l.href + l.label} href={l.href} onClick={() => setOpen(false)}>
                    <span className="mmenu-t">{l.label}</span>
                    {l.sub && <span className="mmenu-s">{l.sub}</span>}
                  </Link>
                ))}
              </div>
            ))}
          </div>
        </div>
      )}
    </>
  );
}
