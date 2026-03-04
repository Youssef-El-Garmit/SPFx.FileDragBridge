export function supportsDataTransferFile(): boolean {
  try {
    const dt = new DataTransfer();
    dt.items.add(new File([], ''));
    return true;
  } catch {
    return false;
  }
}

export function createDragGhost(
  items: { name: string }[],
  summaryFormat: string,
  ghostClassName: string
): HTMLDivElement {
  const label = items.length === 1 ? items[0].name : summaryFormat.replace('{0}', String(items.length));
  const el = document.createElement('div');
  el.className = ghostClassName;
  el.style.cssText = 'position:absolute;left:-9999px;display:flex;align-items:center;gap:8px;padding:6px 10px;background:#fff;border:1px solid #e0e0e0;border-radius:8px;box-shadow:0 4px 12px rgba(0,0,0,.15);font-size:12px;white-space:nowrap;z-index:999999;';
  el.innerHTML = `<span style="width:16px;height:16px;"><svg width="16" height="16" viewBox="0 0 16 16" fill="none"><path d="M4 2a1.5 1.5 0 0 0-1.5 1.5v9A1.5 1.5 0 0 0 4 14h8a1.5 1.5 0 0 0 1.5-1.5V5.5L9.5 2H4z" fill="#424242"/><path d="M9.5 2v3a.5.5 0 0 0 .5.5h3L9.5 2z" fill="#6b6b6b"/></svg></span><span>${label}</span>`;
  document.body.appendChild(el);
  return el;
}
