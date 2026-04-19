import {
  cacheDisciplinas,
  cacheOS,
  disciplinasDaOS,
  getContexto,
  obrasDaEmpresa,
  osDaObra,
  selecionarDisciplina,
  selecionarEmpresa,
  selecionarObra,
  selecionarOS,
  setErro,
  subscribeContexto,
} from "@/state/contexto";
import { carregarDisciplinas, carregarOS } from "@/supabase/contexto";
import { executarDownload } from "@/excel/download";
import { executarUpload } from "@/excel/upload";
import { getLookups } from "@/state/lookups";
import { criarProgresso } from "./Progresso";

interface FiltrosProps {
  userId: string;
  isAdmin: boolean;
  /** Callback para informar os rótulos do contexto selecionado à Home. */
  onNomesContexto?: (obra: string, os: string, disc: string) => void;
}

export interface FiltrosHandle {
  unsubscribe: () => void;
  /** Dispara o upload programaticamente (mesma lógica do botão "⬆ Upload"). */
  triggerUpload: () => void;
}

/**
 * Renderiza os 4 selects em cascata Empresa → Obra → OS → Disciplina.
 * Reage a mudanças no store e carrega OS/Disciplina sob demanda.
 */
export function renderFiltros(container: HTMLElement, props: FiltrosProps): FiltrosHandle {
  container.innerHTML = `
    <div class="card">
      <h3 class="card-title">Filtros de Dados</h3>

      <div class="field">
        <label for="f-empresa">Empresa</label>
        <select class="select" id="f-empresa"></select>
      </div>
      <div class="field">
        <label for="f-obra">Obra</label>
        <select class="select" id="f-obra"></select>
      </div>
      <div class="field">
        <label for="f-os">Núm. OS</label>
        <select class="select" id="f-os"></select>
      </div>
      <div class="field">
        <label for="f-disciplina">Disciplina</label>
        <select class="select" id="f-disciplina"></select>
      </div>

      <div id="filtros-erro" class="alert alert-error" hidden></div>

      <div class="acoes-grid" style="margin-top:12px">
        <button class="btn btn-ghost" id="btn-limpar-filtros">Limpar Filtros</button>
        <button class="btn btn-success" id="btn-download" disabled>⬇ Download</button>
      </div>
      <button class="btn btn-secondary btn-full" id="btn-upload" disabled style="margin-top:8px">
        ⬆ Upload de Dados
      </button>
    </div>
  `;

  const selEmpresa = container.querySelector<HTMLSelectElement>("#f-empresa")!;
  const selObra = container.querySelector<HTMLSelectElement>("#f-obra")!;
  const selOS = container.querySelector<HTMLSelectElement>("#f-os")!;
  const selDisc = container.querySelector<HTMLSelectElement>("#f-disciplina")!;
  const btnLimpar = container.querySelector<HTMLButtonElement>("#btn-limpar-filtros")!;
  const btnDownload = container.querySelector<HTMLButtonElement>("#btn-download")!;
  const btnUpload = container.querySelector<HTMLButtonElement>("#btn-upload")!;
  const divErro = container.querySelector<HTMLDivElement>("#filtros-erro")!;

  // ─── Popula um select ─────────────────────────────────────────────────────
  function preencher(sel: HTMLSelectElement, opcoes: Array<{ id: string; nome: string }>, selecionado: string | null, placeholder: string) {
    const pendente = sel.dataset.loading === "1";
    sel.innerHTML = "";
    const opt0 = document.createElement("option");
    opt0.value = "";
    opt0.textContent = pendente ? "Carregando…" : placeholder;
    sel.appendChild(opt0);
    for (const o of opcoes) {
      const opt = document.createElement("option");
      opt.value = o.id;
      opt.textContent = o.nome;
      sel.appendChild(opt);
    }
    sel.value = selecionado ?? "";
    sel.disabled = opcoes.length === 0 && !selecionado;
  }

  // ─── Sincroniza DOM com o store ───────────────────────────────────────────
  function render() {
    const s = getContexto();

    if (s.erro) {
      divErro.hidden = false;
      divErro.textContent = s.erro;
    } else {
      divErro.hidden = true;
    }

    preencher(selEmpresa, s.empresas, s.empresaId, "— Todas —");
    preencher(selObra, obrasDaEmpresa(s, s.empresaId), s.obraId, "— Todas —");
    preencher(selOS, osDaObra(s, s.obraId), s.osId, s.obraId ? "— Todas —" : "Selecione uma obra");
    preencher(selDisc, disciplinasDaOS(s, s.osId), s.disciplinaId, s.osId ? "— Todas —" : "Selecione uma OS");

    // Download habilita assim que tiver obra + os + disciplina.
    const contextoCompleto = Boolean(s.obraId && s.osId && s.disciplinaId);
    btnDownload.disabled = !contextoCompleto;
    btnUpload.disabled = !contextoCompleto;
  }

  // ─── Carregamento sob demanda ─────────────────────────────────────────────
  async function garantirOS(idObra: string) {
    const s = getContexto();
    if (s.osPorObra.has(idObra)) return;
    try {
      selOS.dataset.loading = "1";
      render();
      const lista = await carregarOS(idObra);
      cacheOS(idObra, lista);
    } catch (err) {
      setErro("Falha ao carregar OS da obra.");
      if (import.meta.env.DEV) console.error("[contexto] OS:", err);
    } finally {
      delete selOS.dataset.loading;
      render();
    }
  }

  async function garantirDisciplinas(idOs: string) {
    const s = getContexto();
    if (s.discPorOs.has(idOs)) return;
    try {
      selDisc.dataset.loading = "1";
      render();
      const lista = await carregarDisciplinas(idOs, props.userId, props.isAdmin);
      cacheDisciplinas(idOs, lista);
    } catch (err) {
      setErro("Falha ao carregar disciplinas da OS.");
      if (import.meta.env.DEV) console.error("[contexto] Disciplinas:", err);
    } finally {
      delete selDisc.dataset.loading;
      render();
    }
  }

  // ─── Listeners ────────────────────────────────────────────────────────────
  selEmpresa.addEventListener("change", () => {
    selecionarEmpresa(selEmpresa.value || null);
  });

  selObra.addEventListener("change", () => {
    const id = selObra.value || null;
    selecionarObra(id);
    if (id) void garantirOS(id);
  });

  selOS.addEventListener("change", () => {
    const id = selOS.value || null;
    selecionarOS(id);
    if (id) void garantirDisciplinas(id);
  });

  selDisc.addEventListener("change", () => {
    selecionarDisciplina(selDisc.value || null);
    // Informa Home dos rótulos do contexto atual para o badge de checkout
    if (props.onNomesContexto) {
      const s = getContexto();
      const obra = obrasDaEmpresa(s, s.empresaId).find((o) => o.id === s.obraId);
      const os   = osDaObra(s, s.obraId).find((o) => o.id === s.osId);
      const disc = disciplinasDaOS(s, s.osId).find((d) => d.id === selDisc.value);
      props.onNomesContexto(
        obra?.nome ?? s.obraId ?? "",
        os?.nome   ?? s.osId   ?? "",
        disc?.nome ?? selDisc.value ?? "",
      );
    }
  });

  btnLimpar.addEventListener("click", () => {
    selecionarEmpresa(null);
  });

  btnDownload.addEventListener("click", () => {
    const s = getContexto();
    if (!s.obraId || !s.osId || !s.disciplinaId) return;

    // Bloqueia botões durante o download
    btnDownload.disabled = true;
    btnUpload.disabled = true;
    divErro.hidden = true;

    const progresso = criarProgresso(container);

    executarDownload({
      filtro: {
        idObra: s.obraId,
        idOs: s.osId,
        idDisciplina: s.disciplinaId,
      },
      userId: props.userId,
      onProgress: (baixados, total, fase) => {
        progresso.atualizar(baixados, total, fase);
      },
    })
      .then((result) => {
        progresso.concluir(
          `✓ ${result.totalItens.toLocaleString("pt-BR")} itens carregados`,
        );
        // Notifica a Home com total + bloqueados para o badge de checkout
        container.dispatchEvent(
          new CustomEvent("mip:download-concluido", {
            detail: { total: result.totalItens, bloqueados: result.bloqueados },
            bubbles: true,
          }),
        );
        render(); // reabilita botões via estado
      })
      .catch((err) => {
        const msg =
          err instanceof Error && err.message.length < 120
            ? err.message
            : "Falha no download. Tente novamente.";
        progresso.erro(msg);
        divErro.hidden = false;
        divErro.textContent = msg;
        if (import.meta.env.DEV) console.error("[download]", err);
        btnDownload.disabled = false;
        btnUpload.disabled = !s.disciplinaId;
      });
  });

  // ── Lógica de upload extraída para ser reutilizável via triggerUpload ────────
  function dispararUpload() {
    const lookups = getLookups();
    if (!lookups) {
      divErro.hidden = false;
      divErro.textContent = "Faça o download antes de enviar alterações.";
      return;
    }

    btnDownload.disabled = true;
    btnUpload.disabled = true;
    divErro.hidden = true;

    const progresso = criarProgresso(container);

    executarUpload({
      lookups,
      onProgress: (enviadas, total, fase) => progresso.atualizar(enviadas, total, fase),
    })
      .then((result) => {
        if (result.ok === 0 && result.erros === 0) {
          progresso.concluir("Nenhuma alteração detectada.");
        } else {
          const msg = result.erros > 0
            ? `✓ ${result.ok} salvo(s)  ✗ ${result.erros} erro(s) — veja coluna _Status`
            : `✓ ${result.ok} item(ns) salvo(s) com sucesso`;
          progresso.concluir(msg);
        }
        // Notifica a Home para exibir o banner de sucesso e zerar o contador
        if (result.liberado) {
          container.dispatchEvent(
            new CustomEvent("mip:checkout-liberado", {
              detail: { totalSalvos: result.ok },
              bubbles: true,
            }),
          );
        }
        render();
      })
      .catch((err) => {
        const msg = err instanceof Error && err.message.length < 120
          ? err.message
          : "Falha no upload. Tente novamente.";
        progresso.erro(msg);
        divErro.hidden = false;
        divErro.textContent = msg;
        if (import.meta.env.DEV) console.error("[upload]", err);
        btnDownload.disabled = false;
        btnUpload.disabled = false;
      });
  }

  btnUpload.addEventListener("click", dispararUpload);

  const unsubscribe = subscribeContexto(render);
  render();
  return { unsubscribe, triggerUpload: dispararUpload };
}
