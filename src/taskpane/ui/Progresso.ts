/**
 * Componente de progresso inline — exibido no task pane durante o download.
 * Atualizado via referência direta ao DOM (sem re-render completo).
 */

export interface ProgressoHandle {
  atualizar: (baixados: number, total: number, fase: string) => void;
  concluir: (msg: string) => void;
  erro: (msg: string) => void;
  remover: () => void;
}

export function criarProgresso(container: HTMLElement): ProgressoHandle {
  const el = document.createElement("div");
  el.className = "card";
  el.innerHTML = `
    <div id="pg-fase" style="font-size:12px;color:#999;margin-bottom:6px;">Iniciando…</div>
    <div style="background:#2a2a2a;border-radius:4px;overflow:hidden;height:8px;">
      <div id="pg-bar" style="height:100%;background:#e8630a;width:0%;transition:width 0.2s;"></div>
    </div>
    <div id="pg-label" style="font-size:11px;color:#999;margin-top:4px;text-align:right;">0 / 0</div>
  `;
  container.appendChild(el);

  const pgFase = el.querySelector<HTMLDivElement>("#pg-fase")!;
  const pgBar = el.querySelector<HTMLDivElement>("#pg-bar")!;
  const pgLabel = el.querySelector<HTMLDivElement>("#pg-label")!;

  return {
    atualizar(baixados, total, fase) {
      pgFase.textContent = fase;
      const pct = total > 0 ? Math.min(100, Math.round((baixados / total) * 100)) : 0;
      pgBar.style.width = `${pct}%`;
      pgLabel.textContent =
        total > 0
          ? `${baixados.toLocaleString("pt-BR")} / ${total.toLocaleString("pt-BR")}`
          : fase;
    },
    concluir(msg) {
      pgFase.textContent = msg;
      pgBar.style.width = "100%";
      pgBar.style.background = "#16a34a";
      pgLabel.textContent = "";
      setTimeout(() => el.remove(), 3000);
    },
    erro(msg) {
      pgFase.textContent = msg;
      pgFase.style.color = "#fca5a5";
      pgBar.style.width = "100%";
      pgBar.style.background = "#dc2626";
      pgLabel.textContent = "";
    },
    remover() {
      el.remove();
    },
  };
}
