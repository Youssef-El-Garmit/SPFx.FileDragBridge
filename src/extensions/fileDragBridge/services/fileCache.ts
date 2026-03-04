import { getMimeType } from '../utils/mimeTypes';

const MAX_ENTRIES = 100;
const cache = new Map<string, File>();
const order: string[] = [];

function key(webUrl: string, serverPath: string): string {
  return `${webUrl}\0${serverPath}`;
}

export function get(webUrl: string, serverPath: string, fileName: string): File | undefined {
  const f = cache.get(key(webUrl, serverPath));
  if (!f) return undefined;
  return f.name !== fileName ? new File([f], fileName, { type: getMimeType(fileName) }) : f;
}

export function set(webUrl: string, serverPath: string, file: File): void {
  const k = key(webUrl, serverPath);
  if (cache.has(k)) {
    cache.set(k, file);
    return;
  }
  if (order.length >= MAX_ENTRIES) {
    const oldest = order.shift();
    if (oldest !== undefined) cache.delete(oldest);
  }
  order.push(k);
  cache.set(k, file);
}
