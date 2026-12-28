import React from 'react';
import { Anchor, Plane, Truck, X, ShieldCheck, FileSpreadsheet, Clock } from 'lucide-react';
import type { BrandConfig } from '../types';

interface GroupLogoBadgeProps {
  brand: BrandConfig;
  darkBg?: boolean;
  compact?: boolean;
}

export const GroupLogoBadge: React.FC<GroupLogoBadgeProps> = ({
  brand,
  darkBg = false,
  compact = false,
}) => {
  const groupLabel = brand.groupName || 'FinLedger Corporate Group';
  return (
    <div className="flex items-center gap-2 shrink-0">
      {brand.groupLogoUrl ? (
        <img
          src={brand.groupLogoUrl}
          alt={groupLabel}
          referrerPolicy="no-referrer"
          className={`${
            compact ? 'h-7 w-7' : 'h-9 w-9'
          } rounded-md object-contain bg-white border border-slate-300 p-0.5 shadow-sm shrink-0`}
        />
      ) : (
        <div
          className={`${
            compact ? 'h-7 w-7' : 'h-9 w-9'
          } rounded-md bg-blue-950 text-white flex items-center justify-center border border-blue-600/60 shadow-sm shrink-0`}
        >
          <svg
            viewBox="0 0 32 32"
            className={compact ? 'w-4 h-4' : 'w-5 h-5'}
            fill="none"
            aria-hidden="true"
          >
            <circle cx="16" cy="16" r="12" stroke="#93C5FD" strokeWidth="1.8" />
            <ellipse cx="16" cy="16" rx="5.5" ry="12" stroke="#60A5FA" strokeWidth="1.5" />
            <line x1="4" y1="16" x2="28" y2="16" stroke="#FFFFFF" strokeWidth="1.5" />
          </svg>
        </div>
      )}
      <div className="min-w-0 leading-tight">
        <div
          className={`${
            compact ? 'text-[10px]' : 'text-[11px]'
          } font-bold tracking-tight truncate ${darkBg ? 'text-blue-200' : 'text-slate-700'}`}
        >
          {groupLabel}
        </div>
      </div>
    </div>
  );
};

interface AnimatedCompanyLogoProps {
  brand: BrandConfig;
  size?: 'sm' | 'lg';
}

export const AnimatedCompanyLogo: React.FC<AnimatedCompanyLogoProps> = ({ brand, size = 'sm' }) => {
  const isLg = size === 'lg';
  return (
    <div className="flex items-center gap-2.5 animate-logo-float">
      {brand.logoUrl ? (
        <img
          src={brand.logoUrl}
          alt={brand.companyName}
          referrerPolicy="no-referrer"
          className={`${
            isLg ? 'h-16 w-16' : 'h-8 w-8'
          } rounded-lg object-contain bg-white border border-slate-200 p-0.5 shadow-sm shrink-0`}
        />
      ) : (
        <div
          className={`${
            isLg ? 'h-16 w-16' : 'h-8 w-8'
          } rounded-lg bg-slate-900 text-white flex items-center justify-center border border-blue-700 shadow-sm shrink-0`}
        >
          <svg
            viewBox="0 0 36 36"
            className={isLg ? 'w-10 h-10' : 'w-5 h-5'}
            fill="none"
            aria-hidden="true"
          >
            <rect x="3" y="6" width="30" height="24" rx="4" stroke="#60A5FA" strokeWidth="2.2" />
            <path d="M9 22L15 14L20 19L27 11" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
            <circle cx="27" cy="11" r="2.2" fill="#60A5FA" />
          </svg>
        </div>
      )}
      <div className="min-w-0">
        <div
          className={`${
            isLg ? 'text-lg font-extrabold text-white' : 'text-xs font-extrabold text-slate-900'
          } tracking-tight truncate`}
        >
          {brand.companyName}
        </div>
        {isLg && <div className="text-xs text-blue-200 truncate">{brand.tagline}</div>}
      </div>
    </div>
  );
};

interface HelpShowcaseModalProps {
  brand: BrandConfig;
  onClose: () => void;
}

export const HelpShowcaseModal: React.FC<HelpShowcaseModalProps> = ({ brand, onClose }) => {
  const modes = [
    {
      key: 'air',
      title: 'Air Freight Transport (Aerien)',
      subtitle: 'Express Cargo · AWB Discrepancy & Surcharge Control',
      imageUrl: brand.airImageUrl,
      icon: Plane,
      detail: 'Validates air waybill tariffs, fuel security surcharges, and airport handling variances before ledger posting.',
    },
    {
      key: 'maritime',
      title: 'Maritime Freight Transport (Maritime)',
      subtitle: 'Ocean FCL/LCL · Port Demurrage, THC & BAF Verification',
      imageUrl: brand.maritimeImageUrl,
      icon: Anchor,
      detail: 'Tracks ocean freight drafts, container detention disputes, terminal handling charges, and supplier credit notes.',
    },
    {
      key: 'terre',
      title: 'Land Freight Transport (Terrestre)',
      subtitle: 'Road Haulage · CMR Proof of Delivery & Cross-Border Invoices',
      imageUrl: brand.terreImageUrl,
      icon: Truck,
      detail: 'Manages European haulage invoicing, customs clearance backup checks, and workflow follow-up escalation timelines.',
    },
  ];

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/75 flex items-center justify-center p-4 md:p-6">
      <div className="bg-white border border-slate-300 rounded-xl shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Big Animated Company + Group Brand Banner */}
        <div className="bg-slate-950 text-white px-6 py-5 border-b border-slate-800 flex flex-wrap items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-5 min-w-0">
            <GroupLogoBadge brand={brand} darkBg />
            <div className="h-8 w-px bg-slate-700 hidden sm:block" />
            <AnimatedCompanyLogo brand={brand} size="lg" />
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-2 text-slate-300 hover:text-white hover:bg-slate-800 rounded-lg shrink-0"
            aria-label="Close Showcase"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 overflow-y-auto space-y-6 bg-slate-50">
          {/* Corporate Showcase Headline */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-base font-extrabold text-slate-900">
                Multi-Modal Freight Invoice &amp; Query Control Platform
              </h2>
              <p className="text-xs text-slate-600 mt-1">
                Unified accounting supervision across Air, Maritime, and Land freight operations with governance rules and PDF/Excel exports.
              </p>
            </div>
            <div className="flex items-center gap-4 text-xs text-slate-700 font-semibold">
              <span className="inline-flex items-center gap-1.5">
                <ShieldCheck className="w-4 h-4 text-blue-800" /> Role Governance
              </span>
              <span className="inline-flex items-center gap-1.5">
                <Clock className="w-4 h-4 text-amber-700" /> Admin Rules
              </span>
              <span className="inline-flex items-center gap-1.5">
                <FileSpreadsheet className="w-4 h-4 text-emerald-700" /> Excel &amp; PDF Ready
              </span>
            </div>
          </div>

          {/* 3 Big Transport Pictures: Air, Maritime, Terre */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
            {modes.map((m) => {
              const Icon = m.icon;
              return (
                <div
                  key={m.key}
                  className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm flex flex-col"
                >
                  <div className="h-48 w-full bg-slate-900 overflow-hidden relative">
                    <img
                      src={m.imageUrl}
                      alt={m.title}
                      referrerPolicy="no-referrer"
                      className="w-full h-full object-cover"
                    />
                  </div>
                  <div className="p-4 flex-1 flex flex-col justify-between space-y-2">
                    <div>
                      <div className="flex items-center gap-2 text-blue-900 font-bold text-sm">
                        <Icon className="w-4 h-4 shrink-0" />
                        <span>{m.title}</span>
                      </div>
                      <div className="text-[11px] font-semibold text-slate-500 mt-0.5">
                        {m.subtitle}
                      </div>
                      <p className="text-xs text-slate-700 mt-2 leading-relaxed">
                        {m.detail}
                      </p>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Quick Guidance Footer */}
          <div className="bg-slate-900 text-slate-200 rounded-lg p-4 grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
            <div>
              <div className="font-bold text-white mb-1">1. Draft &amp; SQL Unposted Dispatch</div>
              <p className="text-slate-400 leading-relaxed">
                Register pre-posting Drafts with unique RefAZ and run ExtractUnpostedALL3 to route BBL, BBL/1, and EFS rows cleanly.
              </p>
            </div>
            <div>
              <div className="font-bold text-white mb-1">2. Multi-Line Queries &amp; Follow-up</div>
              <p className="text-slate-400 leading-relaxed">
                Log up to 20 invoice lines per query with drag-and-drop PDFs and line comments, then manage status transitions in Query Follow-up.
              </p>
            </div>
            <div>
              <div className="font-bold text-white mb-1">3. Admin Group Logo &amp; Direct Save</div>
              <p className="text-slate-400 leading-relaxed">
                Administrators can upload a Group Logo, Company Logo, and Air/Maritime/Terre visuals, plus manage SLA rules and direct HTML saves in the Admin Console.
              </p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
