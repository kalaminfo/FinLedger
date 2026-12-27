// Supabase Edge Function: admin-users
// Optional Admin Console helper allowing an authenticated FinLedger admin to create/update/delete
// authorized accounts (up to 9 max) in Supabase Auth + `public.user_profiles` without exposing
// `SUPABASE_SERVICE_ROLE_KEY` to the browser.

import { createClient } from 'https://esm.sh/@supabase/supabase-js@2';

const corsHeaders: Record<string, string> = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type',
  'Access-Control-Allow-Methods': 'POST, OPTIONS',
};

const MAX_USERS = 9;
const VALID_ROLES = new Set(['admin', 'manager', 'operator', 'viewer']);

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
    return jsonResponse({ error: 'Server environment is not configured.' }, 500);
  }

  const authHeader = req.headers.get('Authorization') || '';
  const jwt = authHeader.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';
  if (!jwt) {
    return jsonResponse({ error: 'Unauthorized.' }, 401);
  }

  const callerClient = createClient(supabaseUrl, supabaseAnonKey, {
    global: { headers: { Authorization: `Bearer ${jwt}` } },
    auth: { persistSession: false, autoRefreshToken: false },
  });

  const { data: userData, error: userErr } = await callerClient.auth.getUser(jwt);
  if (userErr || !userData?.user) {
    return jsonResponse({ error: 'Invalid session.' }, 401);
  }

  const adminClient = createClient(supabaseUrl, supabaseServiceKey, {
    auth: { persistSession: false, autoRefreshToken: false },
  });

  const { data: callerProfile } = await adminClient
    .from('user_profiles')
    .select('id, role, active')
    .eq('id', userData.user.id)
    .single();

  if (!callerProfile || !callerProfile.active || callerProfile.role !== 'admin') {
    return jsonResponse({ error: 'Administrator privileges required.' }, 403);
  }

  let body: Record<string, unknown>;
  try {
    body = await req.json();
  } catch {
    return jsonResponse({ error: 'Invalid JSON request.' }, 400);
  }

  const action = String(body.action || '');

  if (action === 'create') {
    const username = String(body.username || '').trim();
    const displayName = String(body.displayName || '').trim();
    const email = String(body.email || '').trim().toLowerCase();
    const password = String(body.password || '');
    const role = String(body.role || 'operator');
    const permissions = Array.isArray(body.permissions) ? body.permissions.map(String) : ['dashboard'];
    const viewPermissions = Array.isArray(body.viewPermissions)
      ? body.viewPermissions.map(String)
      : ['ticket_cards', 'table_grid', 'seven_views', 'pdf_split'];

    if (!username || !displayName || !email || password.length < 6 || !VALID_ROLES.has(role)) {
      return jsonResponse({ error: 'Valid username, display name, email, role, and password (min 6 chars) required.' }, 400);
    }

    const { count } = await adminClient.from('user_profiles').select('*', { count: 'exact', head: true });
    if ((count || 0) >= MAX_USERS) {
      return jsonResponse({ error: `Maximum ${MAX_USERS} authorized users reached.` }, 400);
    }

    const { data: createdAuth, error: createAuthErr } = await adminClient.auth.admin.createUser({
      email,
      password,
      email_confirm: true,
      user_metadata: { username, display_name: displayName },
    });

    if (createAuthErr || !createdAuth?.user) {
      return jsonResponse({ error: createAuthErr?.message || 'Failed to create auth account.' }, 400);
    }

    const { data: profile, error: profErr } = await adminClient
      .from('user_profiles')
      .insert({
        id: createdAuth.user.id,
        username,
        display_name: displayName,
        email,
        role,
        permissions,
        view_permissions: viewPermissions,
        active: true,
      })
      .select('*')
      .single();

    if (profErr) {
      await adminClient.auth.admin.deleteUser(createdAuth.user.id);
      return jsonResponse({ error: profErr.message }, 400);
    }

    return jsonResponse({ profile }, 201);
  }

  if (action === 'update') {
    const id = String(body.id || '').trim();
    const username = String(body.username || '').trim();
    const displayName = String(body.displayName || '').trim();
    const email = body.email ? String(body.email).trim().toLowerCase() : undefined;
    const password = typeof body.password === 'string' ? body.password : '';
    const role = String(body.role || 'operator');
    const active = typeof body.active === 'boolean' ? body.active : true;
    const permissions = Array.isArray(body.permissions) ? body.permissions.map(String) : undefined;
    const viewPermissions = Array.isArray(body.viewPermissions) ? body.viewPermissions.map(String) : undefined;

    if (!id || !username || !displayName || !VALID_ROLES.has(role)) {
      return jsonResponse({ error: 'Valid user id, username, displayName, and role required.' }, 400);
    }

    if (password.length > 0 && password.length < 6) {
      return jsonResponse({ error: 'New password must be at least 6 characters.' }, 400);
    }

    if (password.length >= 6 || email) {
      const authPatch: Record<string, unknown> = {};
      if (password.length >= 6) authPatch.password = password;
      if (email) authPatch.email = email;
      const { error: authUpdErr } = await adminClient.auth.admin.updateUserById(id, authPatch);
      if (authUpdErr) {
        return jsonResponse({ error: authUpdErr.message }, 400);
      }
    }

    const patch: Record<string, unknown> = {
      username,
      display_name: displayName,
      role,
      active,
    };
    if (email) patch.email = email;
    if (permissions) patch.permissions = permissions;
    if (viewPermissions) patch.view_permissions = viewPermissions;

    const { data: profile, error: updErr } = await adminClient
      .from('user_profiles')
      .update(patch)
      .eq('id', id)
      .select('*')
      .single();

    if (updErr) {
      return jsonResponse({ error: updErr.message }, 400);
    }
    return jsonResponse({ profile });
  }

  if (action === 'delete') {
    const id = String(body.id || '').trim();
    if (!id || id === userData.user.id) {
      return jsonResponse({ error: 'Cannot delete yourself or missing user id.' }, 400);
    }
    const { error: delProfErr } = await adminClient.from('user_profiles').delete().eq('id', id);
    if (delProfErr) {
      return jsonResponse({ error: delProfErr.message }, 400);
    }
    await adminClient.auth.admin.deleteUser(id);
    return jsonResponse({ ok: true });
  }

  return jsonResponse({ error: 'Unsupported action.' }, 400);
});
