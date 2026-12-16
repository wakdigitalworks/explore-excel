'use client';

import { useEffect } from 'react';

/**
 * The desktop menus open on hover and on keyboard focus (`.ni:hover .dd`,
 * `.ni:focus-within .dd`). Next.js changes pages without a full reload, so
 * after a click the clicked link kept focus and the pointer was still over the
 * menu: the dropdown stayed open on the new page until you clicked elsewhere.
 *
 * On a click inside a menu, this drops focus and marks that menu closed. The
 * mark comes off when the pointer leaves the menu, so hovering opens it again
 * as normal.
 */
export default function DropdownCloser() {
  useEffect(() => {
    function onClick(e: MouseEvent) {
      const link = (e.target as Element | null)?.closest?.('.ni a');
      if (!link) return;
      const item = link.closest('.ni');
      if (!item) return;
      item.classList.add('dd-off');
      (link as HTMLElement).blur();
      const reopen = () => {
        item.classList.remove('dd-off');
        item.removeEventListener('mouseleave', reopen);
      };
      item.addEventListener('mouseleave', reopen);
    }
    document.addEventListener('click', onClick);
    return () => document.removeEventListener('click', onClick);
  }, []);

  return null;
}
