/** Surfaces that make the rest of the page unusable, or that are drawn above it. */
const MODAL = 'dialog,[role=dialog],[role=alertdialog],[popover]';
/** Make the element that holds menus and dialogs: at the end of the page or shadow root, or inside the modal or the fullscreen element the spreadsheet is in, above it. */
export function openPortal(root: HTMLElement): { el: HTMLElement; close: () => void } {
  const el = document.createElement('div'), home = root.getRootNode() as Document | ShadowRoot, shadow = home instanceof ShadowRoot, base = shadow ? home : document.body;
  const near = root.closest(MODAL), modal = near ?? (shadow ? home.host.closest(MODAL) : null);
  const raise = () => { // the browser's top layer, so that neither a modal nor a transform on the way moves or hides it
    if (!el.hasAttribute('popover')) return; try { if (el.matches(':popover-open')) el.hidePopover(); el.showPopover(); } catch { el.removeAttribute('popover'); }
  };
  const place = () => {
    const full = home.fullscreenElement, on = full?.contains(root) ? full : null, host = on && !(near && on.contains(near)) ? on : near ?? base;
    if (el.parentNode !== host) host.appendChild(el);
    if (modal || on) el.setAttribute('popover', 'manual'); else el.removeAttribute('popover'); raise();
  };
  place(); document.addEventListener('fullscreenchange', place);
  const seen = modal ? new MutationObserver(raise) : null; if (modal) seen!.observe(modal, { attributes: true, attributeFilter: ['open'] });
  return { el, close: () => { document.removeEventListener('fullscreenchange', place); seen?.disconnect(); el.remove(); } };
}
