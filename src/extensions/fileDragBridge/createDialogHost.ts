/**
 * Creates a div mounted to document.body for rendering the React dialog.
 */
export function createDialogHost(): HTMLDivElement {
  const host = document.createElement('div');
  host.id = 'file-drag-bridge-dialog-host';
  document.body.appendChild(host);
  return host;
}
