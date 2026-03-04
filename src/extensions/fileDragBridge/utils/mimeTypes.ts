/**
 * Extension → MIME type map for SharePoint file types.
 * Fallback: application/octet-stream
 */
export const MIME_TYPES: Record<string, string> = {
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf',
  odt: 'application/vnd.oasis.opendocument.text',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  odp: 'application/vnd.oasis.opendocument.presentation',
  rtf: 'application/rtf',
  txt: 'text/plain',
  csv: 'text/csv',
  html: 'text/html',
  htm: 'text/html',
  xml: 'application/xml',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  ico: 'image/x-icon',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  tif: 'image/tiff',
  mp3: 'audio/mpeg',
  mp4: 'video/mp4',
  wav: 'audio/wav',
  webm: 'video/webm',
  zip: 'application/zip',
  rar: 'application/vnd.rar',
  json: 'application/json',
  js: 'text/javascript',
  ts: 'text/typescript',
  css: 'text/css',
  md: 'text/markdown',
  msg: 'application/vnd.ms-outlook',
  eml: 'message/rfc822'
};

const FALLBACK_MIME = 'application/octet-stream';

export function getMimeType(fileName: string | undefined): string {
  if (!fileName || typeof fileName !== 'string') return FALLBACK_MIME;
  const lastDot = fileName.lastIndexOf('.');
  if (lastDot === -1) return FALLBACK_MIME;
  const ext = fileName.slice(lastDot + 1).toLowerCase();
  return MIME_TYPES[ext] ?? FALLBACK_MIME;
}
