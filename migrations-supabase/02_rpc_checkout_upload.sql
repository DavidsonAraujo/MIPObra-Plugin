-- ============================================================
-- Migration 02 — RPCs de Checkout/Upload
-- MIP Obras Excel Add-in
-- ============================================================
-- Define 4 funções chamadas pelo suplemento Excel via RPC Supabase:
--
--   p_checkout_itens          → select + lock atômico
--   p_liberar_checkout        → libera lock sem salvar alterações
--   p_upload_itens            → insert/update/delete + release de lock
--   p_liberar_checkouts_expirados → limpeza automática de locks velhos
--
-- Todas as funções usam SECURITY DEFINER para executar com privilégios
-- do owner, mas verificam auth.uid() internamente para não burlar a RLS.
-- ============================================================

-- ──────────────────────────────────────────────────────────────────────────────
-- 1) p_checkout_itens
--    Faz SELECT + UPDATE atômicos numa única transação.
--    NÃO retorna os dados dos itens (pode ser 500k rows) — o suplemento
--    lê em chunks paginados após o lock via query normal filtrada por
--    IdUsuarioCheckout = auth.uid().
--
--    Retorna apenas:
--      totalLocked  int    — itens que passaram para o lock do usuário
--      bloqueados   jsonb  — itens com lock de OUTRO usuário (id, tag, usuario, dtCheckout)
-- ──────────────────────────────────────────────────────────────────────────────
CREATE OR REPLACE FUNCTION p_checkout_itens(
  p_obra        uuid,
  p_os          uuid,
  p_disciplina  uuid
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_user_id    uuid := auth.uid();
  v_agora      timestamptz := now();
  v_locked     int;
  v_bloqueados jsonb;
BEGIN
  -- Valida autenticação
  IF v_user_id IS NULL THEN
    RAISE EXCEPTION 'Não autenticado';
  END IF;

  -- Verifica permissão: usuário deve ter acesso à obra
  IF NOT EXISTS (
    SELECT 1 FROM "UsuariosParObra"
     WHERE "idUsuario" = v_user_id
       AND "idParObra" = p_obra
    UNION ALL
    SELECT 1 FROM "Usuarios"
     WHERE id = v_user_id AND role = 'admin'  -- Admin acessa tudo
  ) THEN
    RAISE EXCEPTION 'Sem permissão para esta obra';
  END IF;

  -- ── Lock dos itens livres ou já com lock do mesmo usuário ──────────────────
  -- FOR UPDATE SKIP LOCKED evita deadlock quando dois usuários fazem checkout
  -- simultâneo: itens já locados por outro são silenciosamente pulados.
  WITH alvos AS (
    SELECT "Id"
      FROM "Item"
     WHERE "IdObra"         = p_obra
       AND "idOrdemServico" = p_os
       AND "idDisciplina"   = p_disciplina
       AND (
             "EmProcessoEdicao" IS NULL
          OR "EmProcessoEdicao" = 0
          OR "IdUsuarioCheckout" = v_user_id   -- renova lock próprio
           )
     FOR UPDATE SKIP LOCKED
  )
  UPDATE "Item" i
     SET "EmProcessoEdicao"  = true,
         "IdUsuarioCheckout" = v_user_id,
         "DtCheckout"        = v_agora
    FROM alvos
   WHERE i."Id" = alvos."Id";

  -- Total de itens com lock do usuário neste escopo
  SELECT COUNT(*) INTO v_locked
    FROM "Item"
   WHERE "IdObra"            = p_obra
     AND "idOrdemServico"    = p_os
     AND "idDisciplina"      = p_disciplina
     AND "IdUsuarioCheckout" = v_user_id;

  -- ── Itens bloqueados por OUTROS (info resumida — sem dados sensíveis) ───────
  SELECT jsonb_agg(jsonb_build_object(
    'id',        i."Id",
    'tag',       i."Tag",
    'usuario',   COALESCE(u."nome", 'outro usuário'),
    'dtCheckout', i."DtCheckout"
  ))
    INTO v_bloqueados
    FROM "Item" i
    LEFT JOIN "Usuarios" u ON u.id = i."IdUsuarioCheckout"
   WHERE i."IdObra"           = p_obra
     AND i."idOrdemServico"   = p_os
     AND i."idDisciplina"     = p_disciplina
     AND i."EmProcessoEdicao" = 1
     AND i."IdUsuarioCheckout" <> v_user_id;

  RETURN jsonb_build_object(
    'totalLocked', v_locked,
    'bloqueados',  COALESCE(v_bloqueados, '[]'::jsonb)
  );
END;
$$;

-- ──────────────────────────────────────────────────────────────────────────────
-- 2) p_liberar_checkout
--    Libera o lock sem salvar — chamado por "Descartar e Liberar" na UI.
-- ──────────────────────────────────────────────────────────────────────────────
CREATE OR REPLACE FUNCTION p_liberar_checkout(
  p_obra        uuid,
  p_os          uuid,
  p_disciplina  uuid
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_user_id uuid := auth.uid();
  v_count   int;
BEGIN
  IF v_user_id IS NULL THEN
    RAISE EXCEPTION 'Não autenticado';
  END IF;

  UPDATE "Item"
     SET "EmProcessoEdicao"  = false,
         "IdUsuarioCheckout" = NULL,
         "DtCheckout"        = NULL
   WHERE "IdObra"            = p_obra
     AND "idOrdemServico"    = p_os
     AND "idDisciplina"      = p_disciplina
     AND "IdUsuarioCheckout" = v_user_id;

  GET DIAGNOSTICS v_count = ROW_COUNT;

  RETURN jsonb_build_object('liberados', v_count);
END;
$$;

-- ──────────────────────────────────────────────────────────────────────────────
-- 3) p_upload_itens
--    Recebe payload JSONB com array de operações (INSERT / UPDATE / DELETE).
--    Cada item do array:
--      { "id": "uuid|null", "op": "I|U|D", "Tag": "...", ... }
--    FKs já vêm como UUID (resolvidos pelo task pane antes da chamada).
--    Retorna array de resultados por linha: { id, op, status, motivo }
-- ──────────────────────────────────────────────────────────────────────────────
CREATE OR REPLACE FUNCTION p_upload_itens(
  p_payload   jsonb,
  p_obra      uuid,
  p_os        uuid,
  p_disciplina uuid
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_user_id   uuid := auth.uid();
  v_item      jsonb;
  v_op        text;
  v_id        uuid;
  v_resultado jsonb := '[]'::jsonb;
  v_ok        boolean;
  v_motivo    text;
  v_novo_id   uuid;
BEGIN
  IF v_user_id IS NULL THEN
    RAISE EXCEPTION 'Não autenticado';
  END IF;

  FOR v_item IN SELECT * FROM jsonb_array_elements(p_payload)
  LOOP
    v_op      := v_item->>'op';
    v_id      := (v_item->>'id')::uuid;
    v_ok      := true;
    v_motivo  := null;
    v_novo_id := v_id;

    BEGIN
      -- ── INSERT ─────────────────────────────────────────────────────────────
      IF v_op = 'I' THEN
        INSERT INTO "Item" (
          "Tag", "Revisao", "Descricao",
          "IdItemTipo", "IdUnidade", "IdPai", "flagEngenharia",
          "IdSistema", "IdSubSistema", "IdArea", "IdSubArea", "IdModulo",
          "Quantidade", "Peso", "PesoProjeto", "Area", "Comprimento",
          "Altura", "Largura", "Espessura", "HH", "Preco",
          "IdExclusivo", "desenhoReferencia", "desenhoFabricacao",
          "IdObra", "idOrdemServico", "idDisciplina",
          "EmProcessoEdicao", "IdUsuarioCheckout", "DtCheckout"
        )
        VALUES (
          v_item->>'Tag',         v_item->>'Revisao',       v_item->>'Descricao',
          (v_item->>'IdItemTipo')::uuid,  (v_item->>'IdUnidade')::uuid,
          (v_item->>'IdPai')::uuid,       (v_item->>'flagEngenharia')::boolean,
          (v_item->>'IdSistema')::uuid,   (v_item->>'IdSubSistema')::uuid,
          (v_item->>'IdArea')::uuid,      (v_item->>'IdSubArea')::uuid,
          (v_item->>'IdModulo')::uuid,
          (v_item->>'Quantidade')::numeric, (v_item->>'Peso')::numeric,
          (v_item->>'PesoProjeto')::numeric,(v_item->>'Area')::numeric,
          (v_item->>'Comprimento')::numeric,(v_item->>'Altura')::numeric,
          (v_item->>'Largura')::numeric,    (v_item->>'Espessura')::numeric,
          (v_item->>'HH')::numeric,         (v_item->>'Preco')::numeric,
          v_item->>'IdExclusivo',  v_item->>'desenhoReferencia',
          v_item->>'desenhoFabricacao',
          p_obra, p_os, p_disciplina,
          false, NULL, NULL          -- novo item já nasce sem lock
        )
        RETURNING "Id" INTO v_novo_id;

      -- ── UPDATE ─────────────────────────────────────────────────────────────
      ELSIF v_op = 'U' THEN
        -- Só atualiza se o lock pertence a este usuário (defesa em profundidade)
        UPDATE "Item" SET
          "Tag"                = COALESCE(v_item->>'Tag',          "Tag"),
          "Revisao"            = v_item->>'Revisao',
          "Descricao"          = COALESCE(v_item->>'Descricao',    "Descricao"),
          "IdItemTipo"         = COALESCE((v_item->>'IdItemTipo')::uuid,  "IdItemTipo"),
          "IdUnidade"          = (v_item->>'IdUnidade')::uuid,
          "IdPai"              = (v_item->>'IdPai')::uuid,
          "flagEngenharia"     = COALESCE((v_item->>'flagEngenharia')::boolean, "flagEngenharia"),
          "IdSistema"          = (v_item->>'IdSistema')::uuid,
          "IdSubSistema"       = (v_item->>'IdSubSistema')::uuid,
          "IdArea"             = (v_item->>'IdArea')::uuid,
          "IdSubArea"          = (v_item->>'IdSubArea')::uuid,
          "IdModulo"           = (v_item->>'IdModulo')::uuid,
          "Quantidade"         = (v_item->>'Quantidade')::numeric,
          "Peso"               = (v_item->>'Peso')::numeric,
          "PesoProjeto"        = (v_item->>'PesoProjeto')::numeric,
          "Area"               = (v_item->>'Area')::numeric,
          "Comprimento"        = (v_item->>'Comprimento')::numeric,
          "Altura"             = (v_item->>'Altura')::numeric,
          "Largura"            = (v_item->>'Largura')::numeric,
          "Espessura"          = (v_item->>'Espessura')::numeric,
          "HH"                 = (v_item->>'HH')::numeric,
          "Preco"              = (v_item->>'Preco')::numeric,
          "IdExclusivo"        = v_item->>'IdExclusivo',
          "desenhoReferencia"  = v_item->>'desenhoReferencia',
          "desenhoFabricacao"  = v_item->>'desenhoFabricacao',
          -- Libera lock após salvar com sucesso
          "EmProcessoEdicao"   = false,
          "IdUsuarioCheckout"  = NULL,
          "DtCheckout"         = NULL
        WHERE "Id"               = v_id
          AND "IdUsuarioCheckout" = v_user_id;   -- garante ownership

        IF NOT FOUND THEN
          v_ok     := false;
          v_motivo := 'Item não encontrado ou sem permissão de edição';
        END IF;

      -- ── DELETE ─────────────────────────────────────────────────────────────
      ELSIF v_op = 'D' THEN
        DELETE FROM "Item"
         WHERE "Id"                = v_id
           AND "IdUsuarioCheckout" = v_user_id;

        IF NOT FOUND THEN
          v_ok     := false;
          v_motivo := 'Item não encontrado ou sem permissão de exclusão';
        END IF;

      ELSE
        v_ok     := false;
        v_motivo := 'Operação inválida: ' || COALESCE(v_op, 'null');
      END IF;

    EXCEPTION WHEN OTHERS THEN
      v_ok     := false;
      v_motivo := SQLERRM;
      -- Rollback apenas deste item (savepoint implícito por PL/pgSQL exception block)
    END;

    v_resultado := v_resultado || jsonb_build_object(
      'id',     v_novo_id,
      'op',     v_op,
      'status', CASE WHEN v_ok THEN 'ok' ELSE 'erro' END,
      'motivo', v_motivo
    );
  END LOOP;

  RETURN v_resultado;
END;
$$;

-- ──────────────────────────────────────────────────────────────────────────────
-- 4) p_liberar_checkouts_expirados
--    Libera locks com mais de p_horas horas. Chamada ao abrir o suplemento
--    (detecta sessões abandonadas) ou via cron no Supabase pg_cron.
-- ──────────────────────────────────────────────────────────────────────────────
CREATE OR REPLACE FUNCTION p_liberar_checkouts_expirados(
  p_horas integer DEFAULT 8
)
RETURNS jsonb
LANGUAGE plpgsql
SECURITY DEFINER
SET search_path = public
AS $$
DECLARE
  v_user_id uuid := auth.uid();
  v_count   int;
BEGIN
  -- Apenas admin (role = 1) pode liberar locks de outros usuários globalmente.
  -- Usuário comum só libera os próprios locks expirados.
  IF EXISTS (SELECT 1 FROM "Usuarios" WHERE id = v_user_id AND role = 'admin') THEN
    UPDATE "Item"
       SET "EmProcessoEdicao"  = false,
           "IdUsuarioCheckout" = NULL,
           "DtCheckout"        = NULL
     WHERE "EmProcessoEdicao"  = true
       AND "DtCheckout"        < now() - (p_horas || ' hours')::interval;
  ELSE
    -- Usuário comum: libera apenas os próprios locks expirados
    UPDATE "Item"
       SET "EmProcessoEdicao"  = false,
           "IdUsuarioCheckout" = NULL,
           "DtCheckout"        = NULL
     WHERE "EmProcessoEdicao"  = true
       AND "IdUsuarioCheckout" = v_user_id
       AND "DtCheckout"        < now() - (p_horas || ' hours')::interval;
  END IF;

  GET DIAGNOSTICS v_count = ROW_COUNT;

  RETURN jsonb_build_object('liberados', v_count, 'horas', p_horas);
END;
$$;

-- ── Permissões ────────────────────────────────────────────────────────────────
-- Garante que usuários autenticados podem chamar as RPCs via PostgREST/Supabase.
GRANT EXECUTE ON FUNCTION p_checkout_itens(uuid, uuid, uuid)             TO authenticated;
GRANT EXECUTE ON FUNCTION p_liberar_checkout(uuid, uuid, uuid)           TO authenticated;
GRANT EXECUTE ON FUNCTION p_upload_itens(jsonb, uuid, uuid, uuid)        TO authenticated;
GRANT EXECUTE ON FUNCTION p_liberar_checkouts_expirados(integer)         TO authenticated;

-- ── Rollback ──────────────────────────────────────────────────────────────────
-- DROP FUNCTION IF EXISTS p_checkout_itens(uuid,uuid,uuid);
-- DROP FUNCTION IF EXISTS p_liberar_checkout(uuid,uuid,uuid);
-- DROP FUNCTION IF EXISTS p_upload_itens(jsonb,uuid,uuid,uuid);
-- DROP FUNCTION IF EXISTS p_liberar_checkouts_expirados(integer);
