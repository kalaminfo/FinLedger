-- =============================================================================
-- FinLedger – Supabase Migration: Username-to-Email Auth & Singleton Safety
-- =============================================================================
-- Safe & idempotent to run on your existing FinLedger Supabase database after
-- finledger_database.sql has been executed. Does NOT drop or delete any data.
-- =============================================================================

BEGIN;

-- 1. Ensure case-insensitive uniqueness on `public.user_profiles.username`
--    so username-based login never matches ambiguous accounts (e.g. Admin vs admin).
CREATE UNIQUE INDEX IF NOT EXISTS idx_user_profiles_username_lower
  ON public.user_profiles (lower(btrim(username)));

-- 2. Normalize existing whitespace on usernames if any was pasted accidentally
UPDATE public.user_profiles
   SET username = btrim(username)
 WHERE username <> btrim(username);

-- 3. Ensure singleton rows exist in `app_settings` and `detail_sql_config`
INSERT INTO public.app_settings (id)
VALUES (1)
ON CONFLICT (id) DO NOTHING;

INSERT INTO public.detail_sql_config (id)
VALUES (1)
ON CONFLICT (id) DO NOTHING;

-- 4. Server-only helper for Edge Function `username-login`
--    Resolves username -> email + active flag WITHOUT exposing `user_profiles`
--    to `anon` or unauthenticated callers. Restricted exclusively to `service_role`.
CREATE OR REPLACE FUNCTION public.resolve_login_profile_by_username(p_username text)
RETURNS TABLE (
  id uuid,
  username text,
  email text,
  active boolean
)
LANGUAGE sql
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT up.id, up.username, up.email, up.active
  FROM public.user_profiles up
  WHERE lower(btrim(up.username)) = lower(btrim(p_username))
  LIMIT 1;
$$;

REVOKE ALL ON FUNCTION public.resolve_login_profile_by_username(text) FROM PUBLIC;
REVOKE ALL ON FUNCTION public.resolve_login_profile_by_username(text) FROM anon;
REVOKE ALL ON FUNCTION public.resolve_login_profile_by_username(text) FROM authenticated;
GRANT EXECUTE ON FUNCTION public.resolve_login_profile_by_username(text) TO service_role;

COMMIT;
