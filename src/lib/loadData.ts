import type { WorkbookData } from '../types';

/**
 * Carrega os dados da planilha (JSON compactado em gzip) de /public/dados.
 * Funciona mesmo se o servidor já entregar o arquivo descompactado.
 */
export async function loadWorkbookData(): Promise<WorkbookData> {
  let base = import.meta.env.BASE_URL || './';
  if (!base.endsWith('/')) {
    base += '/';
  }
  const primaryUrl = `${base}dados/planilha.json.gz`;

  let res: Response | null = null;
  try {
    const r = await fetch(primaryUrl);
    if (r.ok) res = r;
  } catch {
    // Continua para o fallback relativo
  }

  if (!res) {
    try {
      const fallbackUrl = 'dados/planilha.json.gz';
      const r = await fetch(fallbackUrl);
      if (r.ok) res = r;
    } catch {
      // Ignora erro do fallback
    }
  }

  if (!res || !res.ok) {
    throw new Error(`Falha ao baixar os dados da planilha (${res ? res.status : 'rede'})`);
  }

  const buf = new Uint8Array(await res.arrayBuffer());
  const isGzip = buf[0] === 0x1f && buf[1] === 0x8b;
  const bytes = isGzip ? await new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer() : buf;
  return JSON.parse(new TextDecoder().decode(bytes)) as WorkbookData;
}
