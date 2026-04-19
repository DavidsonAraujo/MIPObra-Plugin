/**
 * Utilitários para interação com Office.js. Evita duplicar padrões repetitivos
 * entre os módulos download/lookups/meta/upload.
 */

/**
 * Retorna a worksheet com o nome dado; cria se não existir. Deve ser chamado
 * dentro de um `Excel.run`.
 */
export function getOrCreateSheet(
  context: Excel.RequestContext,
  nome: string,
): Excel.Worksheet {
  const sheet = context.workbook.worksheets.getItemOrNullObject(nome);
  sheet.load("name");
  return sheet;
}

/**
 * Resolve uma sheet que pode não existir ainda. Chama isLoaded + sync antes.
 * Se não existir, cria.
 */
export async function ensureSheet(
  context: Excel.RequestContext,
  nome: string,
): Promise<Excel.Worksheet> {
  const existing = context.workbook.worksheets.getItemOrNullObject(nome);
  await context.sync();
  if (existing.isNullObject) {
    return context.workbook.worksheets.add(nome);
  }
  return existing;
}

/** Apaga uma sheet se existir (sem erro se não existir). */
export async function removeSheetIfExists(
  context: Excel.RequestContext,
  nome: string,
): Promise<void> {
  const s = context.workbook.worksheets.getItemOrNullObject(nome);
  await context.sync();
  if (!s.isNullObject) {
    s.delete();
  }
}

/**
 * Wrapper que suspende screen updating + coloca calc em manual durante uma
 * operação pesada. Essencial para escrever grandes volumes sem travar o Excel.
 *
 * Garante restauração mesmo se a callback lançar.
 */
export async function comCalculoSuspenso<T>(
  fn: () => Promise<T>,
): Promise<T> {
  let modoAnterior: string | null = null;

  // Captura o modo atual para restaurar depois.
  await Excel.run(async (ctx) => {
    const app = ctx.workbook.application;
    app.load("calculationMode");
    await ctx.sync();
    modoAnterior = app.calculationMode as string;
    app.calculationMode = Excel.CalculationMode.manual;
    app.suspendScreenUpdatingUntilNextSync();
    await ctx.sync();
  });

  try {
    return await fn();
  } finally {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      app.calculationMode = (modoAnterior as Excel.CalculationMode) ?? Excel.CalculationMode.automatic;
      app.calculate(Excel.CalculationType.fullRebuild);
      await ctx.sync();
    });
  }
}

/** Converte índice de coluna (0-based) em letra ("A", "B", ..., "AA"). */
export function colunaParaLetra(n: number): string {
  let s = "";
  let x = n;
  do {
    s = String.fromCharCode(65 + (x % 26)) + s;
    x = Math.floor(x / 26) - 1;
  } while (x >= 0);
  return s;
}

/** Retorna "A1:C5" dado início e dimensões. */
export function a1(startCol: number, startRow: number, cols: number, rows: number): string {
  const c1 = colunaParaLetra(startCol);
  const c2 = colunaParaLetra(startCol + cols - 1);
  return `${c1}${startRow + 1}:${c2}${startRow + rows}`;
}
