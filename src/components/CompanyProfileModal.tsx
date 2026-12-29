import React, { useState, useEffect } from 'react';
import { X, Building2, Check, Calendar, Plus, Trash2, Users } from 'lucide-react';
import {
  CompanyProfile,
  EntityType,
  OwnershipType,
  PartnerAccountConfig,
  AccountingFramework,
  CurrencySymbol,
  MultiplierUnit,
  FinancialYearEndOption,
} from '../types/financial';
import {
  COMPANY_TYPE_TEMPLATES,
  OWNERSHIP_TYPE_BLUEPRINTS,
  DEFAULT_PARTNERS,
  normalizeFinancialYearEnd,
  normalizeOwnershipType,
  getEntityTypeStatementSummary,
  getOwnershipTypeBlueprint,
} from '../services/financialEngine';

interface CompanyProfileModalProps {
  isOpen: boolean;
  onClose: () => void;
  profile: CompanyProfile;
  onSave: (updated: CompanyProfile) => void;
}

export const CompanyProfileModal: React.FC<CompanyProfileModalProps> = ({
  isOpen,
  onClose,
  profile,
  onSave,
}) => {
  const [formData, setFormData] = useState<CompanyProfile>(profile);

  useEffect(() => {
    if (isOpen) {
      setFormData(profile);
    }
  }, [profile, isOpen]);

  if (!isOpen) return null;

  const activeFyEnd = normalizeFinancialYearEnd(formData.financialYearEnd);
  const activeOwnership = normalizeOwnershipType(formData.ownershipType);
  const savedOwnership = normalizeOwnershipType(profile.ownershipType);
  const activePartners: PartnerAccountConfig[] =
    Array.isArray(formData.partners) && formData.partners.length > 0
      ? formData.partners
      : DEFAULT_PARTNERS;
  const partnerShareTotal = Math.round(
    activePartners.reduce((sum, p) => sum + (Number(p.profitSharePct) || 0), 0) * 100
  ) / 100;
  const ownershipBlueprint = getOwnershipTypeBlueprint(activeOwnership);
  const entitySummary = getEntityTypeStatementSummary(formData.entityType, activeOwnership);
  const isEntityTypeChanging = formData.entityType !== profile.entityType;
  const isOwnershipTypeChanging = activeOwnership !== savedOwnership;
  const isStructureChanging = isEntityTypeChanging || isOwnershipTypeChanging;

  const handleOwnershipChange = (nextOwnership: OwnershipType) => {
    setFormData(prev => ({
      ...prev,
      ownershipType: nextOwnership,
      partners:
        nextOwnership === 'partnership'
          ? Array.isArray(prev.partners) && prev.partners.length > 0
            ? prev.partners
            : DEFAULT_PARTNERS.map(p => ({ ...p }))
          : prev.partners,
    }));
  };

  const handleAddPartner = () => {
    const nextIdx = activePartners.length + 1;
    setFormData(prev => ({
      ...prev,
      partners: [
        ...activePartners,
        { id: `partner_${Date.now()}`, name: `Partner ${nextIdx}`, profitSharePct: 0 },
      ],
    }));
  };

  const handleUpdatePartner = (id: string, patch: Partial<PartnerAccountConfig>) => {
    setFormData(prev => ({
      ...prev,
      partners: activePartners.map(p => (p.id === id ? { ...p, ...patch } : p)),
    }));
  };

  const handleRemovePartner = (id: string) => {
    if (activePartners.length <= 1) return;
    setFormData(prev => ({
      ...prev,
      partners: activePartners.filter(p => p.id !== id),
    }));
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    onSave({
      ...formData,
      ownershipType: activeOwnership,
      partners: activeOwnership === 'partnership' ? activePartners : formData.partners,
      financialYearEnd: normalizeFinancialYearEnd(formData.financialYearEnd),
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-sm animate-in fade-in duration-200">
      <div 
        className="bg-white border border-slate-200 rounded-2xl max-w-2xl w-full shadow-2xl overflow-hidden flex flex-col max-h-[90vh]"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200 bg-slate-50/90">
          <div className="flex items-center gap-2">
            <Building2 className="w-5 h-5 text-emerald-600" />
            <h2 className="text-lg font-bold text-slate-900 tracking-tight">
              Reporting Entity & Accounting Configuration
            </h2>
          </div>
          <button
            onClick={onClose}
            className="text-slate-500 hover:text-slate-900 p-1 rounded-lg hover:bg-slate-200/70 transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 overflow-y-auto space-y-5 text-xs text-slate-700">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Company Legal Name</label>
              <input
                type="text"
                value={formData.companyName}
                onChange={(e) => setFormData({ ...formData, companyName: e.target.value })}
                placeholder="Enter company legal name..."
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Trading / Brand Name</label>
              <input
                type="text"
                value={formData.tradingName || ''}
                onChange={(e) => setFormData({ ...formData, tradingName: e.target.value })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Registration / Incorporated No.</label>
              <input
                type="text"
                value={formData.registrationNumber}
                onChange={(e) => setFormData({ ...formData, registrationNumber: e.target.value })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Tax Identification Number (TIN)</label>
              <input
                type="text"
                value={formData.taxId}
                onChange={(e) => setFormData({ ...formData, taxId: e.target.value })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>

            <div className="sm:col-span-2 space-y-1">
              <label className="font-semibold text-slate-800">Registered Corporate Address</label>
              <input
                type="text"
                value={formData.registeredAddress}
                onChange={(e) => setFormData({ ...formData, registeredAddress: e.target.value })}
                placeholder="Enter registered corporate address..."
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>

            <div className="sm:col-span-2 space-y-2.5">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="font-semibold text-slate-800">Entity Type (Section 76.5) *</label>
                  <select
                    value={formData.entityType}
                    onChange={(e) => setFormData({ ...formData, entityType: e.target.value as EntityType })}
                    className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
                  >
                    {Object.entries(COMPANY_TYPE_TEMPLATES).map(([key, item]) => (
                      <option key={key} value={key}>{item.title}</option>
                    ))}
                  </select>
                  <p className="text-[11px] text-slate-500">
                    {COMPANY_TYPE_TEMPLATES[formData.entityType]?.desc}
                  </p>
                </div>

                <div className="space-y-1">
                  <label className="font-semibold text-slate-800">Ownership Type *</label>
                  <select
                    value={activeOwnership}
                    onChange={(e) => handleOwnershipChange(e.target.value as OwnershipType)}
                    className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
                  >
                    <option value="proprietorship">Proprietorship</option>
                    <option value="partnership">Partnership</option>
                    <option value="limited_company">Limited Company</option>
                    <option value="public_limited_company">Public Limited Company</option>
                  </select>
                  <p className="text-[11px] text-slate-500">
                    {ownershipBlueprint.statutoryRef}
                  </p>
                </div>
              </div>

              {activeOwnership === 'partnership' && (
                <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-3 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5 font-semibold text-indigo-900 text-[11px]">
                      <Users className="w-3.5 h-3.5 text-indigo-600" />
                      <span>Partners &amp; Profit / Loss Sharing Ratio (Partnership Act 1932)</span>
                    </div>
                    <div className="flex items-center gap-2">
                      <span className={`font-mono text-[10px] px-1.5 py-0.5 rounded border ${
                        Math.abs(partnerShareTotal - 100) < 0.01
                          ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                          : 'bg-amber-50 text-amber-800 border-amber-200'
                      }`}>
                        Total: {partnerShareTotal}%
                      </span>
                      <button
                        type="button"
                        onClick={handleAddPartner}
                        className="text-[10px] font-semibold bg-white hover:bg-indigo-100 text-indigo-800 border border-indigo-300 rounded px-2 py-0.5 flex items-center gap-1"
                      >
                        <Plus className="w-3 h-3" />
                        Add Partner
                      </button>
                    </div>
                  </div>
                  <div className="space-y-1.5">
                    {activePartners.map((partner, idx) => (
                      <div key={partner.id} className="grid grid-cols-[1fr_92px_28px] gap-2 items-center">
                        <input
                          type="text"
                          value={partner.name}
                          onChange={(e) => handleUpdatePartner(partner.id, { name: e.target.value })}
                          placeholder={`Partner ${idx + 1} Name`}
                          className="bg-white border border-slate-300 rounded-md px-2.5 py-1 text-[11px] text-slate-900 focus:outline-none focus:ring-1 focus:ring-indigo-500"
                        />
                        <div className="relative">
                          <input
                            type="number"
                            min={0}
                            max={100}
                            step="any"
                            value={partner.profitSharePct}
                            onChange={(e) =>
                              handleUpdatePartner(partner.id, {
                                profitSharePct: Math.max(0, Number(e.target.value) || 0),
                              })
                            }
                            className="w-full bg-white border border-slate-300 rounded-md pl-2 pr-5 py-1 text-[11px] font-mono text-right text-slate-900 focus:outline-none focus:ring-1 focus:ring-indigo-500"
                          />
                          <span className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[10px] text-slate-500">%</span>
                        </div>
                        <button
                          type="button"
                          onClick={() => handleRemovePartner(partner.id)}
                          disabled={activePartners.length <= 1}
                          className="p-1 rounded text-slate-400 hover:text-rose-600 hover:bg-rose-50 disabled:opacity-30 disabled:cursor-not-allowed"
                          title="Remove partner"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div className={`rounded-xl border p-3 space-y-2 text-[11px] transition-colors ${
                isStructureChanging
                  ? 'bg-emerald-50/70 border-emerald-300'
                  : 'bg-slate-50/80 border-slate-200'
              }`}>
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-semibold text-slate-800">
                    Applicable Elements · {entitySummary.classification} ({entitySummary.ownershipLabel})
                  </span>
                  <span className="font-mono text-[10px] text-emerald-800 bg-white border border-emerald-200 px-1.5 py-0.5 rounded">
                    {entitySummary.totalActiveStandard} std active
                    {entitySummary.addedCustomCount > 0 ? ` · +${entitySummary.addedCustomCount} added` : ''}
                    {entitySummary.hiddenCount > 0 ? ` · ${entitySummary.hiddenCount} excluded` : ''}
                  </span>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-5 gap-1.5 text-[10px]">
                  {(
                    [
                      { key: 'income', label: 'Profit & Loss' },
                      { key: 'balanceSheet', label: 'Balance Sheet' },
                      { key: 'cashFlow', label: 'Cash Flows' },
                      { key: 'equity', label: 'Equity / Capital' },
                      { key: 'fixedAssets', label: 'Fixed Assets' },
                    ] as const
                  ).map(st => {
                    const c = entitySummary.perStatementCounts[st.key];
                    return (
                      <div key={st.key} className="bg-white border border-slate-200 rounded-lg px-2 py-1">
                        <div className="font-semibold text-slate-700 truncate">{st.label}</div>
                        <div className="font-mono text-slate-600">
                          {c.active + c.added} items
                          {c.added > 0 && <span className="text-indigo-700"> (+{c.added})</span>}
                        </div>
                      </div>
                    );
                  })}
                </div>

                <p className="text-[10px] text-slate-600 leading-relaxed">
                  <span className="font-semibold text-slate-800">{OWNERSHIP_TYPE_BLUEPRINTS[activeOwnership].label} Elements:</span>{' '}
                  {entitySummary.ownershipKeyElements.join(' · ')}
                </p>

                {entitySummary.sampleAddedLabels.length > 0 && (
                  <p className="text-[10px] text-slate-600 leading-relaxed">
                    <span className="font-semibold text-slate-800">Included Sector &amp; Ownership Lines:</span>{' '}
                    {entitySummary.sampleAddedLabels.join(', ')}
                    {entitySummary.addedCustomCount > entitySummary.sampleAddedLabels.length
                      ? `, +${entitySummary.addedCustomCount - entitySummary.sampleAddedLabels.length} more`
                      : ''}
                  </p>
                )}

                {entitySummary.hiddenLabels.length > 0 && (
                  <p className="text-[10px] text-slate-500 leading-relaxed">
                    <span className="font-semibold text-slate-700">Auto-Excluded (N/A):</span>{' '}
                    {entitySummary.hiddenLabels.slice(0, 5).join(', ')}
                    {entitySummary.hiddenLabels.length > 5 ? `, +${entitySummary.hiddenLabels.length - 5} more` : ''}
                  </p>
                )}

                {isStructureChanging && (
                  <p className="text-[10px] font-medium text-emerald-800">
                    Saving will automatically update labels, classifications, active statement elements, and ownership-specific input fields while preserving your entered figures and custom items.
                  </p>
                )}
              </div>
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Accounting Framework *</label>
              <select
                value={formData.accountingFramework}
                onChange={(e) => setFormData({ ...formData, accountingFramework: e.target.value as AccountingFramework })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              >
                <option value="IFRS">IFRS / IAS 7 (International Financial Reporting Standards)</option>
                <option value="US_GAAP">US GAAP / ASC 230 (Financial Accounting Standards)</option>
                <option value="LOCAL_GAAP">Local Statutory GAAP / National Accounting Standards</option>
              </select>
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Reporting Currency</label>
              <select
                value={formData.reportingCurrency}
                onChange={(e) => setFormData({ ...formData, reportingCurrency: e.target.value as CurrencySymbol })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              >
                <option value="$">US Dollar ($ USD)</option>
                <option value="€">Euro (€ EUR)</option>
                <option value="£">British Pound (£ GBP)</option>
                <option value="৳">Bangladeshi Taka (৳ BDT)</option>
                <option value="AED">UAE Dirham (AED)</option>
                <option value="₹">Indian Rupee (₹ INR)</option>
                <option value="¥">Japanese Yen (¥ JPY)</option>
              </select>
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Unit of Presentation</label>
              <select
                value={formData.reportingUnit}
                onChange={(e) => setFormData({ ...formData, reportingUnit: e.target.value as MultiplierUnit })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              >
                <option value="Units">Exact Units (1)</option>
                <option value="Thousands">In Thousands (000)</option>
                <option value="Millions">In Millions (M)</option>
                <option value="Billions">In Billions (B)</option>
              </select>
            </div>

            <div className="space-y-1.5">
              <label className="font-semibold text-slate-800 flex items-center gap-1.5">
                <Calendar className="w-3.5 h-3.5 text-emerald-600" />
                Financial Year End *
              </label>
              <div className="grid grid-cols-2 gap-2">
                {(
                  [
                    { value: 'June 30', sub: '30.06.YYYY · Jul 1 – Jun 30' },
                    { value: 'December 31', sub: '31.12.YYYY · Jan 1 – Dec 31' },
                  ] as { value: FinancialYearEndOption; sub: string }[]
                ).map((opt) => {
                  const selected = activeFyEnd === opt.value;
                  return (
                    <button
                      key={opt.value}
                      type="button"
                      onClick={() => setFormData({ ...formData, financialYearEnd: opt.value })}
                      className={`text-left px-3 py-2 rounded-lg border transition-all ${
                        selected
                          ? 'bg-emerald-50 border-emerald-500 text-emerald-900 ring-1 ring-emerald-500/30 shadow-xs'
                          : 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50 hover:border-slate-400'
                      }`}
                    >
                      <div className="font-bold text-xs">{opt.value}</div>
                      <div className="text-[10px] font-mono text-slate-500 mt-0.5">{opt.sub}</div>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="space-y-1">
              <label className="font-semibold text-slate-800">Independent Statutory Auditors</label>
              <input
                type="text"
                value={formData.auditorName}
                onChange={(e) => setFormData({ ...formData, auditorName: e.target.value })}
                className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500 focus:border-emerald-600"
              />
            </div>
          </div>

          <div className="flex items-center justify-end gap-3 pt-4 border-t border-slate-200">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 rounded-lg transition-colors font-medium"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="px-4 py-2 bg-emerald-600 hover:bg-emerald-500 text-white rounded-lg transition-colors font-medium flex items-center gap-1.5"
            >
              <Check className="w-4 h-4" />
              Save Entity Profile
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
