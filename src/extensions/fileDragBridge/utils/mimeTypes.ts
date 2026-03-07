/**
 * MIME type helpers for file creation and drag/drop.
 */

const EXTENSION_TO_MIME: Record<string, string> = {
  pdf: 'application/pdf',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  txt: 'text/plain',
  csv: 'text/csv',
  json: 'application/json',
  xml: 'application/xml',
  html: 'text/html',
  htm: 'text/html',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  webp: 'image/webp',
  zip: 'application/zip'
};

function getExtension(fileName: string): string {
  return (fileName || '').split('.').pop()?.toLowerCase() || '';
}

/**
 * Returns MIME type for a file name (e.g. for File constructor).
 */
export function getMimeType(fileName: string): string {
  const ext = getExtension(fileName);
  return EXTENSION_TO_MIME[ext] ?? 'application/octet-stream';
}

/**
 * Returns MIME type for DataTransfer/drag. Uses application/octet-stream for
 * Office formats so Windows uses the file extension for the handler.
 */
export function getMimeTypeForDataTransfer(fileName: string): string {
  const ext = getExtension(fileName);
  const office = ['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx'];
  if (office.indexOf(ext) !== -1) {
    return 'application/octet-stream';
  }
  return EXTENSION_TO_MIME[ext] ?? 'application/octet-stream';
}
