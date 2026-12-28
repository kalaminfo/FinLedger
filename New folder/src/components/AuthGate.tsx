import React, { useEffect, useState } from 'react';
import { Lock, ShieldCheck, KeyRound, AlertCircle, Globe } from 'lucide-react';
import type { BrandConfig, UserAccount } from '../types';
import { api } from '../utils/api';
import { GroupLogoBadge } from './HelpShowcaseModal';

interface AuthGateProps {
  onAuthenticated: (token: string, user: UserAccount) => void;
}

const FALLBACK_BRAND: BrandConfig = {
  groupName: 'FinLedger Corporate Group',
  groupLogoUrl: '',
  companyName: 'FinLedger Query & Invoice Suite',
  tagline: 'Authorized Corporate Finance Access',
  logoUrl: '',
  airImageUrl: '',
  maritimeImageUrl: '',
  terreImageUrl: '',
};

export const AuthGate: React.FC<AuthGateProps> = ({ onAuthenticated }) => {
  const [loadingStatus, setLoadingStatus] = useState(true);
  const [needsBootstrap, setNeedsBootstrap] = useState(false);
  const [showBootstrapClaim, setShowBootstrapClaim] = useState(false);
  const [hasEnvPasscode, setHasEnvPasscode] = useState(false);
  const [brand, setBrand] = useState<BrandConfig>(FALLBACK_BRAND);

  const [username, setUsername] = useState('');
  const [displayName, setDisplayName] = useState('Finance Administrator');
  const [email, setEmail] = useState('admin@finledger.local');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [serverUrlInput, setServerUrlInput] = useState(api.getBaseUrl());
  const [showServerConfig, setShowServerConfig] = useState(false);
  const [error, setError] = useState('');
  const [submitting, setSubmitting] = useState(false);

  const checkServerStatus = async () => {
    setLoadingStatus(true);
    setError('');
    try {
      const brandRes = await fetch(api.resolveUrl('/api/brand-public')).catch(() => null);
      if (brandRes && brandRes.ok) {
        const d = (await brandRes.json()) as { brandConfig?: BrandConfig };
        if (d?.brandConfig) setBrand(d.brandConfig);
      }

      const stRes = await fetch(api.resolveUrl('/api/auth/status'));
      if (!stRes.ok) throw new Error('Status check failed');
      const data = (await stRes.json()) as { needsBootstrap?: boolean; hasEnvPasscode?: boolean };
      setNeedsBootstrap(Boolean(data.needsBootstrap));
      setHasEnvPasscode(Boolean(data.hasEnvPasscode));
    } catch {
      setNeedsBootstrap(false);
      setError('Workspace server unreachable at current origin. Verify server status or configure Remote Server URL below.');
    } finally {
      setLoadingStatus(false);
    }
  };

  useEffect(() => {
    void checkServerStatus();
  }, []);

  const handleBootstrap = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    if (password.length < 6) {
      setError('Administrator password must be at least 6 characters.');
      return;
    }
    if (password !== confirmPassword) {
      setError('Passwords do not match.');
      return;
    }
    setSubmitting(true);
    try {
      const res = await api.request<{ token: string; user: UserAccount }>('/api/auth/bootstrap', {
        method: 'POST',
        body: JSON.stringify({
          username: username || 'admin',
          displayName,
          email,
          password,
        }),
      });
      onAuthenticated(res.token, res.user);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to initialize administrator account.');
    } finally {
      setSubmitting(false);
    }
  };

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    setSubmitting(true);
    try {
      if (serverUrlInput.trim()) {
        api.setBaseUrl(serverUrlInput.trim());
      }
      const res = await api.request<{ token: string; user: UserAccount }>('/api/auth/login', {
        method: 'POST',
        body: JSON.stringify({ username, password }),
      });
      onAuthenticated(res.token, res.user);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Authentication failed.');
    } finally {
      setSubmitting(false);
    }
  };

  const handleApplyServerUrl = async () => {
    try {
      api.setBaseUrl(serverUrlInput);
      await checkServerStatus();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Invalid server URL.');
    }
  };

  return (
    <div className="min-h-screen bg-slate-900 flex items-center justify-center p-6">
      <div className="w-full max-w-md bg-white border border-slate-200 rounded-xl shadow-xl overflow-hidden">
        <div className="bg-slate-950 px-7 py-5 border-b border-slate-800 space-y-3">
          <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-800/80">
            <GroupLogoBadge brand={brand} darkBg compact />
            <span className="text-[10px] font-mono text-slate-400">Authorized Access · Max 5 Users</span>
          </div>
          <div className="flex items-center gap-3 text-white">
            <div className="w-10 h-10 rounded-lg bg-blue-700 flex items-center justify-center shrink-0">
              {showBootstrapClaim && needsBootstrap ? <ShieldCheck className="w-5 h-5" /> : <Lock className="w-5 h-5" />}
            </div>
            <div className="min-w-0">
              <h1 className="text-base font-bold tracking-tight truncate">
                {brand.companyName || 'FinLedger Query & Invoice Suite'}
              </h1>
              <p className="text-xs text-slate-400 truncate">
                {showBootstrapClaim && needsBootstrap
                  ? 'Initial Server Administrator Claim'
                  : 'Authorized Corporate Finance Sign In'}
              </p>
            </div>
          </div>
        </div>

        <div className="p-7">
          {loadingStatus ? (
            <div className="space-y-3 py-4">
              <div className="h-4 bg-slate-200 rounded w-3/4 animate-pulse" />
              <div className="h-10 bg-slate-100 rounded w-full animate-pulse" />
              <div className="h-10 bg-slate-100 rounded w-full animate-pulse" />
            </div>
          ) : showBootstrapClaim && needsBootstrap ? (
            <form onSubmit={handleBootstrap} className="space-y-4">
              <p className="text-xs text-slate-600 leading-relaxed">
                Public registration is disabled. Claim the primary Administrator account once to activate up to 5 authorized user logins.
              </p>

              {error && (
                <div className="flex items-start gap-2 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{error}</span>
                </div>
              )}

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Admin Username</label>
                <input
                  type="text"
                  required
                  value={username || 'admin'}
                  onChange={(e) => setUsername(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  placeholder="admin"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Full Name</label>
                  <input
                    type="text"
                    required
                    value={displayName}
                    onChange={(e) => setDisplayName(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700 mb-1">Email</label>
                  <input
                    type="email"
                    required
                    value={email}
                    onChange={(e) => setEmail(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Password (min 6 characters)</label>
                <input
                  type="password"
                  required
                  minLength={6}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  placeholder="Create administrator password"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Confirm Password</label>
                <input
                  type="password"
                  required
                  minLength={6}
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  placeholder="Confirm password"
                />
              </div>

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setShowBootstrapClaim(false);
                    setError('');
                  }}
                  className="px-3 py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-semibold rounded-lg"
                >
                  Back to Login
                </button>
                <button
                  type="submit"
                  disabled={submitting}
                  className="flex-1 py-2.5 px-4 bg-blue-800 hover:bg-blue-900 disabled:opacity-50 text-white text-sm font-semibold rounded-lg transition-colors flex items-center justify-center gap-2"
                >
                  <ShieldCheck className="w-4 h-4" />
                  {submitting ? 'Initializing...' : 'Claim Admin & Sign In'}
                </button>
              </div>
            </form>
          ) : (
            <form onSubmit={handleLogin} className="space-y-4">
              {hasEnvPasscode && (
                <p className="text-xs text-slate-600 bg-slate-100 border border-slate-200 rounded-lg p-3">
                  Environment administrator passcode is active. Sign in with your authorized username and password.
                </p>
              )}

              {error && (
                <div className="flex items-start gap-2 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{error}</span>
                </div>
              )}

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Username</label>
                <input
                  type="text"
                  required
                  autoFocus
                  value={username}
                  onChange={(e) => setUsername(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  placeholder="Enter authorized username"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Password</label>
                <input
                  type="password"
                  required
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
                  placeholder="Enter your password"
                />
              </div>

              <button
                type="submit"
                disabled={submitting}
                className="w-full py-2.5 px-4 bg-slate-900 hover:bg-blue-900 disabled:opacity-50 text-white text-sm font-semibold rounded-lg transition-colors flex items-center justify-center gap-2"
              >
                <KeyRound className="w-4 h-4" />
                {submitting ? 'Verifying Credentials...' : 'Sign In to Workspace'}
              </button>

              <div className="pt-2 border-t border-slate-200 space-y-2 text-[11px] text-slate-500">
                <div className="flex items-center justify-between gap-2">
                  <span>Private workspace · Public registration disabled</span>
                  <button
                    type="button"
                    onClick={() => setShowServerConfig((v) => !v)}
                    className="inline-flex items-center gap-1 text-blue-700 hover:text-blue-900 font-semibold"
                  >
                    <Globe className="w-3 h-3" />
                    Server URL
                  </button>
                </div>

                {showServerConfig && (
                  <div className="p-2.5 bg-slate-50 border border-slate-200 rounded-lg space-y-1.5">
                    <label className="block text-[10px] font-semibold text-slate-600">
                      Workspace Backend URL (for static GitHub Pages cross-device sync)
                    </label>
                    <div className="flex gap-1.5">
                      <input
                        type="url"
                        value={serverUrlInput}
                        onChange={(e) => setServerUrlInput(e.target.value)}
                        placeholder="https://your-finledger-server.run.app"
                        className="flex-1 px-2 py-1 text-xs border border-slate-300 rounded bg-white"
                      />
                      <button
                        type="button"
                        onClick={() => void handleApplyServerUrl()}
                        className="px-2.5 py-1 bg-slate-900 text-white text-[11px] font-semibold rounded"
                      >
                        Connect
                      </button>
                    </div>
                  </div>
                )}

                {needsBootstrap && (
                  <div className="text-center pt-1">
                    <button
                      type="button"
                      onClick={() => {
                        setUsername('admin');
                        setShowBootstrapClaim(true);
                        setError('');
                      }}
                      className="text-[11px] text-slate-500 hover:text-blue-700 underline"
                    >
                      Fresh server deployment? Initialize primary Administrator
                    </button>
                  </div>
                )}
              </div>
            </form>
          )}
        </div>
      </div>
    </div>
  );
};
