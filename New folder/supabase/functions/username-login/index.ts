// Supabase Edge Function: username-login
// Deploy with: supabase functions deploy username-login --no-verify-jwt
// (Or verify anon JWT automatically via Supabase gateway; client sends apikey + Authorization headers.)
//
// Security guarantees:
// - Never exposes the `user_profiles` directory, emails, or password hashes to callers.
// - Resolves `username -> email` strictly server-side using `SUPABASE_SERVICE_ROLE_KEY`.
// - Verifies `active === true` before attempting `signInWithPassword`.
// - Returns identical generic 401 errors for unknown username, inactive account, or bad password.

import { createClient } from 'https://esm.sh/@supabase/supabase-js@2';

const corsHeaders: Record<string, string> = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type',
  'Access-Control-Allow-Methods': 'POST, OPTIONS',
};

function jsonResponse(body: Record<string, unknown>, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      ...corsHeaders,
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
    },
  });
}

Deno.serve(async (req: Request) => {
  if (req.method === 'OPTIONS') {
    return new Response('ok', { headers: corsHeaders });
  }

  if (req.method !== 'POST') {
    return jsonResponse({ error: 'Method not allowed.' }, 405);
  }

  const supabaseUrl = Deno.env.get('SUPABASE_URL');
  const supabaseAnonKey = Deno.env.get('SUPABASE_ANON_KEY');
  const supabaseServiceKey = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY');

  if (!supabaseUrl || !supabaseAnonKey || !supabaseServiceKey) {
    return jsonResponse({ error: 'Server authentication environment is not configured.' }, 500);
  }

  let payload: { username?: unknown; password?: unknown };
  try {
    payload = await req.json();
  } catch {
    return jsonResponse({ error: 'Invalid JSON request body.' }, 400);
  }

  const username = typeof payload.username === 'string' ? payload.username.trim() : '';
  const password = typeof payload.password === 'string' ? payload.password : '';

  if (!username || username.length > 64 || !password || password.length > 256) {
    return jsonResponse({ error: 'Username and password are required.' }, 400);
  }

  const adminClient = createClient(supabaseUrl, supabaseServiceKey, {
    auth: { persistSession: false, autoRefreshToken: false },
  });

  // 1. Resolve username -> email server-side via restricted RPC (fallback to exact case-insensitive lookup)
  let matchedProfile: { id: string; username: string; email: string; active: boolean } | null = null;

  const { data: rpcRows, error: rpcErr } = await adminClient.rpc('resolve_login_profile_by_username', {
    p_username: username,
  });

  if (!rpcErr && Array.isArray(rpcRows) && rpcRows.length > 0) {
    matchedProfile = rpcRows[0];
  } else {
    // Fallback if migration RPC has not been applied yet: escape ILIKE wildcards and verify exact lower match
    const escaped = username.replace(/\\/g, '\\\\').replace(/%/g, '\\%').replace(/_/g, '\\_');
    const { data: rows } = await adminClient
      .from('user_profiles')
      .select('id, username, email, active')
      .ilike('username', escaped)
      .limit(5);

    if (Array.isArray(rows)) {
      matchedProfile =
        rows.find((r) => String(r.username || '').trim().toLowerCase() === username.toLowerCase()) || null;
    }
  }

  // Never reveal whether the username exists or is inactive
  if (!matchedProfile || !matchedProfile.active || !matchedProfile.email) {
    return jsonResponse({ error: 'Invalid username or password.' }, 401);
  }

  // 2. Authenticate directly against Supabase Auth using the resolved email + supplied password
  const authClient = createClient(supabaseUrl, supabaseAnonKey, {
    auth: { persistSession: false, autoRefreshToken: false },
  });

  const { data: signInData, error: signInErr } = await authClient.auth.signInWithPassword({
    email: matchedProfile.email,
    password,
  });

  if (signInErr || !signInData?.session) {
    return jsonResponse({ error: 'Invalid username or password.' }, 401);
  }

  // 3. Return only the signed Supabase Auth session (client retrieves profile via auth.uid() under RLS)
  return jsonResponse({
    session: {
      access_token: signInData.session.access_token,
      refresh_token: signInData.session.refresh_token,
      expires_in: signInData.session.expires_in,
      expires_at: signInData.session.expires_at,
      token_type: signInData.session.token_type,
      user: {
        id: signInData.user.id,
      },
    },
  });
});
