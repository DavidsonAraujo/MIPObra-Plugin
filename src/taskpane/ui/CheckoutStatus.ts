/**
 * Componente de status do checkout ativo — dois estados:
 *
 * Estado 1 (pré-upload): checkout ativo, dados ainda não salvos.
 *   ┌─────────────────────────────────────────────────────┐
 *   │ 🔒 Checkout ativo                                   │
 *   │ 6 itens em edição — Obra / OS / Disc                │
 *   │ Desde: 18/04/2026 07:40                             │
 *   │ [ ⬆ Salvar e liberar checkout ]   ← ação principal │
 *   │ [ ✖ Descartar alterações e liberar ]  ← destrutivo │
 *   └─────────────────────────────────────────────────────┘
 *
 * Estado 2 (pós-upload): checkout encerrado, dados salvos.
 *   ┌─────────────────────────────────────────────────────┐
 *   │ ✅ Upload concluído — checkout encerrado            │
 *   │ 6 item(ns) salvo(s) com sucesso.                    │
 *   └─────────────────────────────────────────────────────┘
 *   (some automaticamente em 3 segundos)
 */

import type { MetaContexto } from "@/excel/meta";
import type { ItemBloqueado } from "@/supabase/rpc";
import { rpcLiberarCheckout } from "@/supabase/rpc";
import { limparMeta } from "@/excel/meta";
import { limparLookups } from "@/excel/lookups";

export interface CheckoutStatusProps {
  meta: MetaContexto;
  nomeObra: string;
  nomeOs: string;
  nomeDisc: string;
  bloqueados?: ItemBloqueado[];
  /** Dispara o upload a partir da badge (botão primário). */
  onUpload?: () => void;
  /** Chamado após descarte bem-sucedido (botão destrutivo). */
  onLiberado: () => void;
}

export function renderCheckoutStatus(
  container: HTMLElement,
  props: CheckoutStatusProps,
): void {
  const { meta, nomeObra, nomeOs, nomeDisc, bloqueados = [], onUpload, onLiberado } = props;

  const dtFormatada = new Date(meta.dtCheckout).toLocaleString("pt-BR", {
    day: "2-digit", month: "2-digit", year: "numeric",
    hour: "2-digit", minute: "2-digit",
  });

  const bloqueadosHtml = bloqueados.length > 0 ? `
    <div class="alert alert-checkout-warn" style="margin-top:8px">
      <strong>⚠ ${bloqueados.length} item(ns) em edição por outros usuários</strong>
      <ul style="margin:6px 0 0;padding-left:16px;font-size:11px">
        ${bloqueados.slice(0, 5).map((b) => {
          const dt = new Date(b.dtCheckout).toLocaleTimeString("pt-BR", {
            hour: "2-digit", minute: "2-digit",
          });
          return `<li>${escapeHtml(b.tag)} — ${escapeHtml(b.usuario)} (desde ${dt})</li>`;
        }).join("")}
        ${bloqueados.length > 5 ? `<li>… e mais ${bloqueados.length - 5}</li>` : ""}
      </ul>
    </div>` : "";

  const el = document.createElement("div");
  el.id = "checkout-status";
  el.innerHTML = `
    <div class="card" style="border-color:#e8630a;margin-bottom:10px">
      <div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">
        <span style="font-size:18px">🔒</span>
        <strong style="color:#e8630a">Checkout ativo</strong>
      </div>
      <div style="font-size:12px;color:#ccc;line-height:1.6">
        <div><strong>${meta.totalItens.toLocaleString("pt-BR")}</strong> itens em edição</div>
        <div>${escapeHtml(nomeObra)} / ${escapeHtml(nomeOs)} / ${escapeHtml(nomeDisc)}</div>
        <div style="color:#999">Desde: ${dtFormatada}</div>
      </div>

      <!-- Ação primária: Upload -->
      <button id="btn-checkout-upload" class="btn btn-success btn-full" style="margin-top:10px">
        ⬆ Salvar e liberar checkout
      </button>

      <!-- Ação secundária: Descartar (aparece só ao clicar) -->
      <button id="btn-descartar-show" class="btn btn-ghost btn-full"
        style="margin-top:6px;font-size:11px;color:#888;border-color:#444;padding:4px 8px">
        ✖ Descartar alterações e liberar
      </button>

      <!-- Confirmação inline do descarte -->
      <div id="descartar-confirm" hidden
        style="margin-top:8px;padding:10px;background:#3b0000;border:1px solid #dc2626;border-radius:6px;font-size:12px">
        <div style="color:#fca5a5;margin-bottom:8px">
          ⚠ As alterações feitas no Excel <strong>não serão salvas</strong>.<br>
          ${meta.totalItens.toLocaleString("pt-BR")} item(ns) serão desbloqueados sem gravar.
        </div>
        <div style="display:flex;gap:8px">
          <button id="btn-descartar-confirmar" class="btn btn-full"
            style="background:#dc2626;color:#fff;border:none;font-size:12px">
            Confirmar descarte
          </button>
          <button id="btn-descartar-cancelar" class="btn btn-ghost btn-full" style="font-size:12px">
            Cancelar
          </button>
        </div>
      </div>

      <div id="liberar-erro" class="alert alert-error" hidden style="margin-top:8px"></div>
    </div>
    ${bloqueadosHtml}
  `;

  container.insertBefore(el, container.firstChild);

  // ── Referências ───────────────────────────────────────────────────────────
  const btnUploadCheckout  = el.querySelector<HTMLButtonElement>("#btn-checkout-upload")!;
  const btnDescartarShow   = el.querySelector<HTMLButtonElement>("#btn-descartar-show")!;
  const divDescartarConfirm = el.querySelector<HTMLDivElement>("#descartar-confirm")!;
  const btnDescartarConfirmar = el.querySelector<HTMLButtonElement>("#btn-descartar-confirmar")!;
  const btnDescartarCancelar  = el.querySelector<HTMLButtonElement>("#btn-descartar-cancelar")!;
  const liberarErro        = el.querySelector<HTMLDivElement>("#liberar-erro")!;

  // ── Botão primário: dispara upload ────────────────────────────────────────
  btnUploadCheckout.addEventListener("click", () => {
    if (onUpload) {
      onUpload();
    }
  });

  // ── Botão secundário: mostra confirmação inline ───────────────────────────
  btnDescartarShow.addEventListener("click", () => {
    btnDescartarShow.hidden = true;
    divDescartarConfirm.hidden = false;
    liberarErro.hidden = true;
  });

  btnDescartarCancelar.addEventListener("click", () => {
    divDescartarConfirm.hidden = true;
    btnDescartarShow.hidden = false;
  });

  // ── Confirma descarte ─────────────────────────────────────────────────────
  btnDescartarConfirmar.addEventListener("click", () => {
    btnDescartarConfirmar.disabled = true;
    btnDescartarCancelar.disabled  = true;
    btnDescartarConfirmar.textContent = "Descartando…";

    rpcLiberarCheckout(meta.obraId, meta.osId, meta.disciplinaId)
      .then(async (res) => {
        await Promise.all([limparMeta(), limparLookups()]);
        await limparSheetItens();
        el.remove();
        onLiberado();
        if (import.meta.env.DEV) {
          console.info(`[checkout] ${res.liberados} itens descartados`);
        }
      })
      .catch((err) => {
        liberarErro.hidden = false;
        liberarErro.textContent = "Falha ao descartar. Tente novamente.";
        btnDescartarConfirmar.disabled = false;
        btnDescartarCancelar.disabled  = false;
        btnDescartarConfirmar.textContent = "Confirmar descarte";
        if (import.meta.env.DEV) console.error("[descartar]", err);
      });
  });
}

// ─── Estado 2: pós-upload ─────────────────────────────────────────────────────

/**
 * Exibe o banner verde de confirmação após upload bem-sucedido.
 * Remove-se automaticamente após 3 segundos.
 */
export function renderCheckoutConcluido(
  container: HTMLElement,
  totalSalvos: number,
): void {
  // Remove badge anterior se ainda existir
  container.querySelector("#checkout-status")?.remove();

  const el = document.createElement("div");
  el.id = "checkout-status";
  el.style.cssText = "transition:opacity .5s ease";
  el.innerHTML = `
    <div class="card" style="border-color:#16a34a;background:#052e16;margin-bottom:10px">
      <div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">
        <span style="font-size:18px">✅</span>
        <strong style="color:#4ade80">Upload concluído — checkout encerrado</strong>
      </div>
      <div style="font-size:12px;color:#86efac">
        ${totalSalvos.toLocaleString("pt-BR")} item(ns) salvo(s) com sucesso.
      </div>
    </div>
  `;
  container.insertBefore(el, container.firstChild);

  // Fade-out e remoção após 3 segundos
  setTimeout(() => {
    el.style.opacity = "0";
    setTimeout(() => el.remove(), 500);
  }, 3000);
}

/** Remove o badge de checkout ativo se ele existir. */
export function removerCheckoutStatus(container: HTMLElement): void {
  container.querySelector("#checkout-status")?.remove();
}

// ─── Helpers ─────────────────────────────────────────────────────────────────

async function limparSheetItens(): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject("Itens");
    await ctx.sync();
    if (!sheet.isNullObject) {
      sheet.getUsedRange().clear();
      await ctx.sync();
    }
  });
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
