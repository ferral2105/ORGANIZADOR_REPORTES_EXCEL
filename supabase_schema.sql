-- ============================================================================
-- ORGANIZADOR DE REPORTES DE EXCEL — Esquema persistente en Supabase
-- Ejecutar una sola vez en: Supabase Dashboard -> SQL Editor -> New query
-- ============================================================================

CREATE TABLE IF NOT EXISTS public.perfiles_config (
    id TEXT PRIMARY KEY,
    nombre TEXT NOT NULL,
    descripcion TEXT NOT NULL DEFAULT '',
    es_sistema BOOLEAN NOT NULL DEFAULT FALSE,
    creado_en TEXT NOT NULL,
    actualizado_en TEXT NOT NULL,
    version INTEGER NOT NULL DEFAULT 1,
    opciones JSONB NOT NULL DEFAULT '{}'::jsonb,
    equivalencias JSONB NOT NULL DEFAULT '{}'::jsonb,
    columnas JSONB NOT NULL DEFAULT '[]'::jsonb
);

CREATE TABLE IF NOT EXISTS public.perfiles_meta (
    meta_key TEXT PRIMARY KEY,
    active_config_id TEXT NOT NULL DEFAULT 'formato_rd',
    profile_order JSONB NOT NULL DEFAULT '[]'::jsonb,
    actualizado_en TEXT NOT NULL
);

-- Índice para búsquedas rápidas por nombre sin duplicados
CREATE INDEX IF NOT EXISTS idx_perfiles_config_nombre
    ON public.perfiles_config (nombre);

-- Permisos de esquema y tablas para roles API de Supabase
GRANT USAGE ON SCHEMA public TO anon, authenticated, service_role;
GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.perfiles_config TO anon, authenticated, service_role;
GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.perfiles_meta TO anon, authenticated, service_role;

-- Habilitar Row Level Security (RLS)
-- Nota: Si usas la clave secreta (`sb_secret_...` o `service_role`) en Streamlit Secrets,
-- esta omite RLS automáticamente. Si usas clave `anon`/`publishable`, aplican estas políticas:
ALTER TABLE public.perfiles_config ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.perfiles_meta ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Acceso perfiles_config" ON public.perfiles_config;
CREATE POLICY "Acceso perfiles_config"
    ON public.perfiles_config
    FOR ALL
    TO anon, authenticated
    USING (true)
    WITH CHECK (true);

DROP POLICY IF EXISTS "Acceso perfiles_meta" ON public.perfiles_meta;
CREATE POLICY "Acceso perfiles_meta"
    ON public.perfiles_meta
    FOR ALL
    TO anon, authenticated
    USING (true)
    WITH CHECK (true);

