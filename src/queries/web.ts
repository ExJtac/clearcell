import { maxQueryFileBytes } from './files';

export type QueryWebRequest = {
  address: string;
  method: 'GET' | 'HEAD';
  headers: Headers;
  timeout: number;
  statuses: number[];
};

export type QueryWebResponse = { bytes: Uint8Array; headers: Headers; status: number };

export function queryWebAddress(address: string, relative: string | undefined, params: [string, string][]): string {
  let url: URL;
  try { url = new URL(address); }
  catch { throw new Error('Enter an absolute HTTP or HTTPS URL for the web query.'); }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') throw new Error('Web queries use HTTP or HTTPS URLs.');
  if (url.username || url.password) throw new Error('Use a URL without a username or password.');
  if (relative) url.pathname = url.pathname.replace(/\/$/, '') + '/' + relative.replace(/^\/+/, '');
  for (const [name, value] of params) url.searchParams.set(name, value);
  url.hash = '';
  return url.href;
}

export function webRequestKey(request: QueryWebRequest): string {
  return JSON.stringify([request.address, request.method, [...request.headers], request.timeout, request.statuses]);
}

export async function readQueryWeb(request: QueryWebRequest, cancellation?: AbortSignal): Promise<QueryWebResponse> {
  const time = AbortSignal.timeout(request.timeout);
  const signal = cancellation ? AbortSignal.any([time, cancellation]) : time;
  let response: Response;
  try {
    response = await fetch(request.address, {
      method: request.method, headers: request.headers, credentials: 'omit', referrerPolicy: 'no-referrer', cache: 'no-store', signal,
    });
  } catch {
    cancellation?.throwIfAborted();
    if (time.aborted) throw new Error('The web query timed out.');
    throw new Error('The web query could not connect. Check the URL and the server’s browser access settings.');
  }
  if (!response.ok && !request.statuses.includes(response.status)) {
    await response.body?.cancel().catch(() => {});
    throw new Error(`The web query returned HTTP ${response.status}.`);
  }
  if (request.method !== 'HEAD' && Number(response.headers.get('Content-Length')) > maxQueryFileBytes) {
    await response.body?.cancel().catch(() => {});
    throw new Error('The web query response exceeds 32 MiB.');
  }
  const reader = response.body?.getReader();
  const chunks: Uint8Array[] = [];
  let length = 0;
  if (reader) {
    try {
      for (;;) {
        let part: ReadableStreamReadResult<Uint8Array>;
        try { part = await reader.read(); }
        catch {
          cancellation?.throwIfAborted();
          if (time.aborted) throw new Error('The web query timed out while reading the response.');
          throw new Error('The web query response ended before it could be read.');
        }
        if (part.done) break;
        length += part.value.byteLength;
        if (length > maxQueryFileBytes) {
          await reader.cancel().catch(() => {});
          throw new Error('The web query response exceeds 32 MiB.');
        }
        chunks.push(part.value);
      }
    } finally { reader.releaseLock(); }
  }
  const bytes = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.length;
  }
  return { bytes, headers: response.headers, status: response.status };
}
