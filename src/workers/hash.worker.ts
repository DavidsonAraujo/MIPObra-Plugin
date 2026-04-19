/**
 * Web Worker dedicado ao cálculo de hashes SHA-1 por linha.
 * Roda em thread separada para não bloquear o task pane durante 500k linhas.
 *
 * Protocolo de mensagens:
 *   → { rows: CelulaValor[][], startIdx: number }
 *   ← { hashes: string[], startIdx: number }
 */

type CelulaValor = string | number | boolean | null;

self.onmessage = async (
  e: MessageEvent<{ rows: CelulaValor[][]; startIdx: number }>,
) => {
  const { rows, startIdx } = e.data;
  const enc = new TextEncoder();
  const hashes: string[] = [];

  for (const row of rows) {
    // Serialização determinística: JSON sem espaços, null explícito
    const str = JSON.stringify(row.map((v) => (v === undefined ? null : v)));
    const buf = await crypto.subtle.digest("SHA-1", enc.encode(str));
    const hex = Array.from(new Uint8Array(buf))
      .map((b) => b.toString(16).padStart(2, "0"))
      .join("");
    hashes.push(hex);
  }

  self.postMessage({ hashes, startIdx });
};
