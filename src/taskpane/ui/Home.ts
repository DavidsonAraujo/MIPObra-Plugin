import type { Session } from "@supabase/supabase-js";
import {
  getContexto,
  resetContexto,
  setCarregando,
  setEmpresas,
  setErro,
  subscribeContexto,
} from "@/state/contexto";
import { carregarEmpresasEObras, carregarPerfil } from "@/supabase/contexto";
import { lerMeta } from "@/excel/meta";
import { rpcLiberarExpirados } from "@/supabase/rpc";
import { renderCheckoutStatus, renderCheckoutConcluido, removerCheckoutStatus } from "./CheckoutStatus";
import { renderFiltros } from "./Filtros";

const ROLE_ADMIN = "admin";

export function renderHome(root: HTMLElement, session: Session): () => void {
  const email = session.user.email ?? "usuário";

  root.innerHTML = `
    <div id="home-checkout"></div>
    <div id="home-filtros"></div>

    <div class="contador">
      <div class="numero" id="contador-numero">0</div>
      <div class="rotulo">registros carregados</div>
    </div>

    <div class="card">
      <div class="empty" id="home-empty">
        <div class="empty-icon">📋</div>
        <div id="home-empty-msg">Selecione os filtros e clique em "Download"</div>
      </div>
    </div>

    <div class="alert alert-info">
      Logado como <strong>${escapeHtml(email)}</strong>.
    </div>
  `;

  const filtrosEl    = root.querySelector<HTMLDivElement>("#home-filtros")!;
  const checkoutEl   = root.querySelector<HTMLDivElement>("#home-checkout")!;
  const emptyMsg     = root.querySelector<HTMLDivElement>("#home-empty-msg")!;
  const contador     = root.querySelector<HTMLDivElement>("#contador-numero")!;

  let unsubscribeFiltros: (() => void) | null = null;
  let unsubscribeStore:   (() => void) | null = null;
  let triggerUpload:      (() => void) | null = null;
  let nomeObra = "";
  let nomeOs   = "";
  let nomeDisc = "";

  // ─── 1. Limpeza de locks expirados (preventivo, silencioso) ───────────────
  void rpcLiberarExpirados(8).catch(() => {/* não bloqueia a UI */});

  // ─── 2. Restaura badge de checkout caso o painel seja reaberto ───────────
  lerMeta()
    .then((meta) => {
      if (!meta || meta.modo !== "checkout" || meta.totalItens === 0) return;
      contador.textContent = meta.totalItens.toLocaleString("pt-BR");

      // Exibe o badge com contexto resumido (nomes ainda não carregados aqui)
      renderCheckoutStatus(checkoutEl, {
        meta,
        nomeObra: meta.obraId,   // substituído por nome real no Marco 5b se necessário
        nomeOs:   meta.osId,
        nomeDisc: meta.disciplinaId,
        onUpload: () => triggerUpload?.(),
        onLiberado: () => {
          contador.textContent = "0";
          removerCheckoutStatus(checkoutEl);
        },
      });
    })
    .catch(() => {/* workbook sem _Meta — sem problema */});

  // ─── 3. Carrega perfil + contexto inicial ────────────────────────────────
  void (async () => {
    setCarregando(true);
    filtrosEl.innerHTML = `<div class="carregando">Carregando contexto…</div>`;
    try {
      const perfil = await carregarPerfil(session.user.id);
      if (!perfil) {
        filtrosEl.innerHTML = `
          <div class="alert alert-error">
            Acesso negado. Seu usuário não possui perfil cadastrado no MIP Obras.
            Contate o administrador.
          </div>`;
        return;
      }

      const isAdmin = perfil.role === ROLE_ADMIN;
      const { empresas, obras } = await carregarEmpresasEObras(perfil);

      if (empresas.length === 0) {
        filtrosEl.innerHTML = `
          <div class="alert alert-info">
            Você ainda não tem acesso a nenhuma obra. Contate o administrador.
          </div>`;
        return;
      }

      setEmpresas(empresas, obras);
      const filtrosHandle = renderFiltros(filtrosEl, {
        userId:  session.user.id,
        isAdmin,
        onNomesContexto: (obra, os, disc) => {
          nomeObra = obra;
          nomeOs   = os;
          nomeDisc = disc;
        },
      });
      unsubscribeFiltros = filtrosHandle.unsubscribe;
      triggerUpload      = filtrosHandle.triggerUpload;
    } catch (err) {
      setErro("Falha ao carregar contexto. Tente recarregar.");
      filtrosEl.innerHTML = `
        <div class="alert alert-error">
          Falha ao carregar dados do servidor. Tente recarregar o painel.
        </div>`;
      if (import.meta.env.DEV) console.error("[home] contexto:", err);
    }
  })();

  // ─── 4. Mensagem dinâmica do empty state ─────────────────────────────────
  unsubscribeStore = subscribeContexto(() => {
    const s = getContexto();
    if (!s.obraId) {
      emptyMsg.textContent = "Selecione Empresa e Obra para começar";
    } else if (!s.osId) {
      emptyMsg.textContent = "Selecione uma OS";
    } else if (!s.disciplinaId) {
      emptyMsg.textContent = "Selecione uma Disciplina";
    } else {
      emptyMsg.textContent = 'Clique em "Download" para carregar os itens';
    }
  });

  // ─── 5. Eventos vindos dos componentes filhos ────────────────────────────

  // Download concluído → atualiza contador + mostra badge de checkout
  root.addEventListener("mip:download-concluido", (e) => {
    const { total, bloqueados } = (e as CustomEvent<{
      total: number;
      bloqueados: import("@/supabase/rpc").ItemBloqueado[];
    }>).detail;

    contador.textContent = total.toLocaleString("pt-BR");

    // Exibe (ou atualiza) o badge de checkout
    removerCheckoutStatus(checkoutEl);
    lerMeta().then((meta) => {
      if (!meta) return;
      renderCheckoutStatus(checkoutEl, {
        meta,
        nomeObra,
        nomeOs,
        nomeDisc,
        bloqueados,
        onUpload: () => triggerUpload?.(),
        onLiberado: () => {
          contador.textContent = "0";
          removerCheckoutStatus(checkoutEl);
        },
      });
    }).catch(() => {/* sem _Meta */});
  });

  // Checkout liberado via upload → mostra banner verde e reseta contador
  root.addEventListener("mip:checkout-liberado", (e) => {
    const { totalSalvos } = (e as CustomEvent<{ totalSalvos: number }>).detail ?? {};
    contador.textContent = "0";
    renderCheckoutConcluido(checkoutEl, totalSalvos ?? 0);
  });

  // Retorna cleanup para quando o main.ts trocar de view (logout).
  return () => {
    unsubscribeFiltros?.();
    unsubscribeStore?.();
    resetContexto();
  };
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
