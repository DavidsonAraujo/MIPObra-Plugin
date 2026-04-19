-- ============================================================
-- Migration 01 — Colunas de Checkout na tabela Item
-- MIP Obras Excel Add-in
-- ============================================================
-- Adiciona 2 colunas para controle de lock de edição em massa.
-- Complementa a coluna "EmProcessoEdicao" (boolean) já existente,
-- adicionando rastreabilidade de quem está editando e desde quando.
--
-- ATENÇÃO: Executar apenas com autorização do DBA/responsável.
-- Rollback no final do arquivo.
-- ============================================================

-- ── Novas colunas ──────────────────────────────────────────

ALTER TABLE "Item"
  ADD COLUMN IF NOT EXISTS "IdUsuarioCheckout" uuid
    REFERENCES "Usuarios"(id) ON DELETE SET NULL,
  ADD COLUMN IF NOT EXISTS "DtCheckout" timestamptz;

-- Índice para consultas de checkout ativo (e limpeza de locks expirados)
-- EmProcessoEdicao é smallint no banco (1=true, 0=false), não boolean.
CREATE INDEX IF NOT EXISTS idx_item_checkout
  ON "Item" ("IdUsuarioCheckout", "DtCheckout")
  WHERE "EmProcessoEdicao" = 1;

COMMENT ON COLUMN "Item"."IdUsuarioCheckout"
  IS 'Usuário que fez checkout deste item via suplemento Excel. NULL = item livre.';

COMMENT ON COLUMN "Item"."DtCheckout"
  IS 'Timestamp do último checkout. Usado para liberar locks expirados automaticamente.';

-- ── Rollback (não executar em produção sem revisão) ─────────
-- ALTER TABLE "Item" DROP COLUMN IF EXISTS "IdUsuarioCheckout";
-- ALTER TABLE "Item" DROP COLUMN IF EXISTS "DtCheckout";
-- DROP INDEX IF EXISTS idx_item_checkout;
