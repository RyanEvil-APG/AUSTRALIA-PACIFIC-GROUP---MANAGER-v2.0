import React, { useState, useEffect, useMemo } from 'react';
import {
  LayoutDashboard, FileText, Building2, Users, Wallet, BarChart3,
  Plus, Search, Edit2, Trash2, X, ChevronDown, Download,
  TrendingUp, TrendingDown, AlertCircle, CheckCircle2, Clock, Package,
  ArrowUpRight, ArrowDownRight, Filter, Eye, Link2, Settings, FileSpreadsheet
} from 'lucide-react';
import {
  LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid,
  Tooltip, ResponsiveContainer, PieChart, Pie, Cell
} from 'recharts';
import * as XLSX from 'xlsx';

// ============================================================
// CONSTANTS
// ============================================================
const CURRENCIES = ['AUD', 'USD', 'VND'];
const CONTRACT_STATUSES = [
  { value: 'draft', label: 'Nháp', color: 'bg-stone-200 text-stone-700' },
  { value: 'signed', label: 'Đã ký', color: 'bg-blue-100 text-blue-800' },
  { value: 'in_progress', label: 'Đang thực hiện', color: 'bg-amber-100 text-amber-800' },
  { value: 'completed', label: 'Hoàn thành', color: 'bg-emerald-100 text-emerald-800' },
  { value: 'cancelled', label: 'Đã hủy', color: 'bg-red-100 text-red-700' },
];
const PAYMENT_METHODS = ['Bank Transfer', 'Cash', 'TT', 'LC', 'D/P', 'Khác'];

// Default exchange rates - user can override per transaction
const DEFAULT_FX = { AUD: 1, USD: 1.52, VND: 0.0000625 }; // to AUD

// ============================================================
// STORAGE HELPERS
// ============================================================
const STORE_KEYS = {
  suppliers: 'apg:suppliers',
  customers: 'apg:customers',
  contracts: 'apg:contracts',
  transactions: 'apg:transactions',
  fxRates: 'apg:fxRates',
};

async function loadData(key, fallback = []) {
  try {
    const value = localStorage.getItem(key);
    return value ? JSON.parse(value) : fallback;
  } catch {
    return fallback;
  }
}

async function saveData(key, data) {
  try {
    localStorage.setItem(key, JSON.stringify(data));
  } catch (e) {
    console.error('Save failed', e);
    if (e.name === 'QuotaExceededError') {
      alert('Bộ nhớ trình duyệt đầy. Vui lòng tải file Excel xuống để sao lưu, sau đó xóa bớt dữ liệu cũ.');
    }
  }
}

// ============================================================
// UTILITIES
// ============================================================
const fmtCurrency = (amount, currency = 'AUD') => {
  if (amount == null || isNaN(amount)) return '—';
  const opts = currency === 'VND'
    ? { maximumFractionDigits: 0 }
    : { minimumFractionDigits: 2, maximumFractionDigits: 2 };
  return `${new Intl.NumberFormat('en-AU', opts).format(amount)} ${currency}`;
};

const fmtDate = (d) => {
  if (!d) return '—';
  return new Date(d).toLocaleDateString('en-AU', { day: '2-digit', month: 'short', year: 'numeric' });
};

const toAUD = (amount, currency, fxRates = DEFAULT_FX) => {
  return amount * (fxRates[currency] || 1);
};

const newId = () => `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

// ============================================================
// REUSABLE UI COMPONENTS
// ============================================================
function Button({ children, variant = 'primary', onClick, type = 'button', icon: Icon, className = '' }) {
  const variants = {
    primary: 'bg-stone-900 text-stone-50 hover:bg-stone-800 active:bg-stone-700',
    secondary: 'bg-stone-100 text-stone-900 hover:bg-stone-200 border border-stone-300',
    ghost: 'bg-transparent text-stone-700 hover:bg-stone-100',
    danger: 'bg-red-600 text-white hover:bg-red-700',
    accent: 'bg-amber-700 text-amber-50 hover:bg-amber-800',
  };
  return (
    <button
      type={type}
      onClick={onClick}
      className={`inline-flex items-center gap-2 px-4 py-2 rounded-md text-sm font-medium transition-all ${variants[variant]} ${className}`}
    >
      {Icon && <Icon size={16} />}
      {children}
    </button>
  );
}

function Input({ label, value, onChange, type = 'text', placeholder, required, className = '' }) {
  return (
    <label className={`block ${className}`}>
      {label && <span className="block text-xs font-semibold tracking-wide uppercase text-stone-600 mb-1.5">{label}{required && <span className="text-red-600 ml-0.5">*</span>}</span>}
      <input
        type={type}
        value={value ?? ''}
        onChange={(e) => onChange(type === 'number' ? parseFloat(e.target.value) || 0 : e.target.value)}
        placeholder={placeholder}
        required={required}
        className="w-full px-3 py-2 bg-white border border-stone-300 rounded-md text-sm text-stone-900 placeholder-stone-400 focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
      />
    </label>
  );
}

function Select({ label, value, onChange, options, required, className = '' }) {
  return (
    <label className={`block ${className}`}>
      {label && <span className="block text-xs font-semibold tracking-wide uppercase text-stone-600 mb-1.5">{label}{required && <span className="text-red-600 ml-0.5">*</span>}</span>}
      <select
        value={value ?? ''}
        onChange={(e) => onChange(e.target.value)}
        required={required}
        className="w-full px-3 py-2 bg-white border border-stone-300 rounded-md text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
      >
        <option value="">— Chọn —</option>
        {options.map(opt => (
          <option key={opt.value ?? opt} value={opt.value ?? opt}>{opt.label ?? opt}</option>
        ))}
      </select>
    </label>
  );
}

function Textarea({ label, value, onChange, rows = 3, placeholder, className = '' }) {
  return (
    <label className={`block ${className}`}>
      {label && <span className="block text-xs font-semibold tracking-wide uppercase text-stone-600 mb-1.5">{label}</span>}
      <textarea
        value={value ?? ''}
        onChange={(e) => onChange(e.target.value)}
        rows={rows}
        placeholder={placeholder}
        className="w-full px-3 py-2 bg-white border border-stone-300 rounded-md text-sm text-stone-900 placeholder-stone-400 focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700 resize-none"
      />
    </label>
  );
}

function Modal({ open, onClose, title, children, size = 'md' }) {
  if (!open) return null;
  const sizes = { sm: 'max-w-md', md: 'max-w-2xl', lg: 'max-w-4xl', xl: 'max-w-6xl' };
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-stone-900/40 backdrop-blur-sm" onClick={onClose}>
      <div
        className={`relative w-full ${sizes[size]} max-h-[90vh] overflow-hidden bg-stone-50 rounded-lg shadow-2xl flex flex-col`}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-6 py-4 border-b border-stone-200 bg-white">
          <h2 className="text-xl font-serif text-stone-900">{title}</h2>
          <button onClick={onClose} className="p-1 rounded-md hover:bg-stone-100 text-stone-500">
            <X size={20} />
          </button>
        </div>
        <div className="overflow-y-auto p-6">{children}</div>
      </div>
    </div>
  );
}

function StatusBadge({ status }) {
  const s = CONTRACT_STATUSES.find(s => s.value === status);
  if (!s) return null;
  return (
    <span className={`inline-flex items-center px-2 py-0.5 rounded text-xs font-medium ${s.color}`}>
      {s.label}
    </span>
  );
}

function EmptyState({ icon: Icon, title, description, action }) {
  return (
    <div className="flex flex-col items-center justify-center py-20 px-4 text-center">
      <div className="w-16 h-16 rounded-full bg-stone-100 flex items-center justify-center mb-4">
        <Icon size={28} className="text-stone-400" />
      </div>
      <h3 className="text-lg font-serif text-stone-800 mb-2">{title}</h3>
      <p className="text-sm text-stone-500 max-w-sm mb-6">{description}</p>
      {action}
    </div>
  );
}

function ConfirmDialog({ open, onClose, onConfirm, title, message }) {
  return (
    <Modal open={open} onClose={onClose} title={title} size="sm">
      <p className="text-sm text-stone-700 mb-6">{message}</p>
      <div className="flex justify-end gap-3">
        <Button variant="secondary" onClick={onClose}>Hủy</Button>
        <Button variant="danger" onClick={() => { onConfirm(); onClose(); }}>Xác nhận xóa</Button>
      </div>
    </Modal>
  );
}

// Show original currency with AUD equivalent below for non-AUD amounts
function CurrencyDisplay({ amount, currency, fxRates, className = '', align = 'right' }) {
  if (amount == null || isNaN(amount)) return <span className="text-stone-400">—</span>;
  const alignClass = align === 'right' ? 'text-right' : 'text-left';
  if (currency === 'AUD') {
    return <div className={`${alignClass} ${className}`}>{fmtCurrency(amount, 'AUD')}</div>;
  }
  const aud = toAUD(amount, currency, fxRates);
  return (
    <div className={`${alignClass} ${className}`}>
      <div>{fmtCurrency(amount, currency)}</div>
      <div className="text-xs text-stone-500">≈ {fmtCurrency(aud, 'AUD')}</div>
    </div>
  );
}

// Settings modal for FX rates
function SettingsModal({ open, onClose, fxRates, setFxRates }) {
  const [usd, setUsd] = useState(fxRates.USD);
  const [vnd, setVnd] = useState(fxRates.VND);
  useEffect(() => { setUsd(fxRates.USD); setVnd(fxRates.VND); }, [fxRates, open]);

  const handleSave = () => {
    setFxRates({ AUD: 1, USD: parseFloat(usd) || 1.52, VND: parseFloat(vnd) || 0.0000625 });
    onClose();
  };

  // Helper: how many VND per 1 AUD
  const vndPerAud = vnd > 0 ? (1 / vnd) : 0;
  const audPerUsd = usd; // 1 USD = X AUD

  return (
    <Modal open={open} onClose={onClose} title="Cài đặt tỷ giá" size="md">
      <div className="space-y-5">
        <div className="bg-amber-50 border border-amber-200 rounded-md p-3 text-xs text-amber-900">
          Tỷ giá dùng để quy đổi USD/VND về AUD trong các báo cáo tổng hợp. Hãy cập nhật khi tỷ giá thị trường thay đổi đáng kể.
        </div>

        <div>
          <div className="text-xs font-semibold uppercase tracking-wide text-stone-600 mb-2">USD → AUD</div>
          <div className="flex items-center gap-3">
            <span className="text-sm text-stone-600">1 USD =</span>
            <input
              type="number"
              step="0.01"
              value={usd}
              onChange={(e) => setUsd(e.target.value)}
              className="w-32 px-3 py-2 bg-white border border-stone-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
            />
            <span className="text-sm text-stone-600">AUD</span>
          </div>
          <div className="text-xs text-stone-500 mt-1">Tham khảo: thường ~1.50–1.55</div>
        </div>

        <div>
          <div className="text-xs font-semibold uppercase tracking-wide text-stone-600 mb-2">VND → AUD</div>
          <div className="flex items-center gap-3">
            <span className="text-sm text-stone-600">1 AUD =</span>
            <input
              type="number"
              step="100"
              value={vndPerAud ? Math.round(vndPerAud) : ''}
              onChange={(e) => {
                const perAud = parseFloat(e.target.value);
                setVnd(perAud > 0 ? (1 / perAud) : 0);
              }}
              className="w-32 px-3 py-2 bg-white border border-stone-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
            />
            <span className="text-sm text-stone-600">VND</span>
          </div>
          <div className="text-xs text-stone-500 mt-1">Tham khảo: thường ~15,500–16,500 VND/AUD</div>
        </div>

        <div className="flex justify-end gap-3 pt-4 border-t border-stone-200">
          <Button variant="secondary" onClick={onClose}>Hủy</Button>
          <Button variant="primary" onClick={handleSave}>Lưu tỷ giá</Button>
        </div>
      </div>
    </Modal>
  );
}

// ============================================================
// PARTY (Supplier/Customer) FORM
// ============================================================
function PartyForm({ party, onSave, onCancel, type }) {
  const [data, setData] = useState(party || {
    id: newId(), name: '', taxId: '', contactName: '', email: '', phone: '',
    address: '', country: type === 'supplier' ? 'Australia' : 'Vietnam',
    currency: type === 'supplier' ? 'AUD' : 'USD',
    notes: ''
  });
  const update = (k, v) => setData({ ...data, [k]: v });
  return (
    <form onSubmit={(e) => { e.preventDefault(); onSave(data); }} className="space-y-4">
      <Input label="Tên công ty" value={data.name} onChange={(v) => update('name', v)} required />
      <div className="grid grid-cols-2 gap-4">
        <Input label={type === 'supplier' ? 'ABN' : 'Mã số thuế'} value={data.taxId} onChange={(v) => update('taxId', v)} />
        <Select label="Tiền tệ chính" value={data.currency} onChange={(v) => update('currency', v)} options={CURRENCIES} />
      </div>
      <div className="grid grid-cols-2 gap-4">
        <Input label="Người liên hệ" value={data.contactName} onChange={(v) => update('contactName', v)} />
        <Input label="Quốc gia" value={data.country} onChange={(v) => update('country', v)} />
      </div>
      <div className="grid grid-cols-2 gap-4">
        <Input label="Email" type="email" value={data.email} onChange={(v) => update('email', v)} />
        <Input label="Điện thoại" value={data.phone} onChange={(v) => update('phone', v)} />
      </div>
      <Textarea label="Địa chỉ" value={data.address} onChange={(v) => update('address', v)} rows={2} />
      <Textarea label="Ghi chú" value={data.notes} onChange={(v) => update('notes', v)} />
      <div className="flex justify-end gap-3 pt-2">
        <Button variant="secondary" onClick={onCancel}>Hủy</Button>
        <Button type="submit" variant="primary">Lưu</Button>
      </div>
    </form>
  );
}

// ============================================================
// PARTIES VIEW (Suppliers + Customers)
// ============================================================
function PartiesView({ parties, setParties, type, contracts, transactions, fxRates }) {
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [search, setSearch] = useState('');
  const [confirmDelete, setConfirmDelete] = useState(null);

  const title = type === 'supplier' ? 'Nhà cung cấp (Australia)' : 'Khách hàng (Vietnam)';
  const subtitle = type === 'supplier' ? 'Các công ty bạn nhập hàng tại Úc' : 'Khách hàng nhập hàng tại Việt Nam';

  // Calculate balance for each party
  const partiesWithBalance = useMemo(() => {
    return parties.map(p => {
      const partyContracts = contracts.filter(c => c.partyId === p.id);
      const partyTransactions = transactions.filter(t => t.partyId === p.id);
      const contractTotal = partyContracts.reduce((sum, c) => sum + toAUD(c.totalAmount, c.currency, fxRates), 0);
      const paidTotal = partyTransactions.reduce((sum, t) => sum + toAUD(t.amount, t.currency, fxRates), 0);
      const balance = contractTotal - paidTotal;
      return { ...p, contractCount: partyContracts.length, contractTotal, paidTotal, balance };
    });
  }, [parties, contracts, transactions, fxRates]);

  const filtered = partiesWithBalance.filter(p =>
    p.name.toLowerCase().includes(search.toLowerCase()) ||
    p.contactName?.toLowerCase().includes(search.toLowerCase())
  );

  const handleSave = (data) => {
    if (editing) {
      setParties(parties.map(p => p.id === data.id ? data : p));
    } else {
      setParties([...parties, data]);
    }
    setShowForm(false);
    setEditing(null);
  };

  const handleDelete = (id) => {
    setParties(parties.filter(p => p.id !== id));
  };

  return (
    <div className="space-y-6">
      <div className="flex items-end justify-between gap-4 flex-wrap">
        <div>
          <h1 className="text-3xl font-serif text-stone-900">{title}</h1>
          <p className="text-sm text-stone-500 mt-1">{subtitle}</p>
        </div>
        <Button icon={Plus} onClick={() => { setEditing(null); setShowForm(true); }}>Thêm mới</Button>
      </div>

      <div className="relative">
        <Search size={16} className="absolute left-3 top-1/2 -translate-y-1/2 text-stone-400" />
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Tìm theo tên hoặc người liên hệ..."
          className="w-full pl-10 pr-4 py-2.5 bg-white border border-stone-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
        />
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={type === 'supplier' ? Building2 : Users}
          title={`Chưa có ${type === 'supplier' ? 'nhà cung cấp' : 'khách hàng'} nào`}
          description="Thêm đối tác để bắt đầu quản lý hợp đồng và dòng tiền."
          action={<Button icon={Plus} onClick={() => setShowForm(true)}>Thêm {type === 'supplier' ? 'nhà cung cấp' : 'khách hàng'}</Button>}
        />
      ) : (
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-stone-50 border-b border-stone-200">
              <tr className="text-left text-xs uppercase tracking-wide text-stone-600">
                <th className="px-4 py-3 font-semibold">Công ty</th>
                <th className="px-4 py-3 font-semibold">Liên hệ</th>
                <th className="px-4 py-3 font-semibold text-right">Hợp đồng</th>
                <th className="px-4 py-3 font-semibold text-right">{type === 'supplier' ? 'Còn phải trả' : 'Còn phải thu'}</th>
                <th className="px-4 py-3 font-semibold w-24"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {filtered.map(p => (
                <tr key={p.id} className="hover:bg-stone-50/50">
                  <td className="px-4 py-3">
                    <div className="font-medium text-stone-900">{p.name}</div>
                    <div className="text-xs text-stone-500">{p.country} • {p.currency}</div>
                  </td>
                  <td className="px-4 py-3">
                    <div className="text-stone-700">{p.contactName || '—'}</div>
                    <div className="text-xs text-stone-500">{p.email || p.phone || ''}</div>
                  </td>
                  <td className="px-4 py-3 text-right">
                    <div className="font-medium text-stone-900">{p.contractCount}</div>
                    <div className="text-xs text-stone-500">{fmtCurrency(p.contractTotal, 'AUD')}</div>
                  </td>
                  <td className="px-4 py-3 text-right">
                    <div className={`font-semibold ${p.balance > 0 ? (type === 'supplier' ? 'text-amber-700' : 'text-emerald-700') : 'text-stone-400'}`}>
                      {fmtCurrency(p.balance, 'AUD')}
                    </div>
                  </td>
                  <td className="px-4 py-3">
                    <div className="flex justify-end gap-1">
                      <button onClick={() => { setEditing(p); setShowForm(true); }} className="p-1.5 rounded hover:bg-stone-200 text-stone-600">
                        <Edit2 size={14} />
                      </button>
                      <button onClick={() => setConfirmDelete(p)} className="p-1.5 rounded hover:bg-red-100 text-red-600">
                        <Trash2 size={14} />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <Modal open={showForm} onClose={() => { setShowForm(false); setEditing(null); }} title={editing ? `Sửa ${type === 'supplier' ? 'nhà cung cấp' : 'khách hàng'}` : `Thêm ${type === 'supplier' ? 'nhà cung cấp' : 'khách hàng'}`}>
        <PartyForm party={editing} onSave={handleSave} onCancel={() => { setShowForm(false); setEditing(null); }} type={type} />
      </Modal>
      <ConfirmDialog
        open={!!confirmDelete}
        onClose={() => setConfirmDelete(null)}
        onConfirm={() => handleDelete(confirmDelete.id)}
        title="Xóa đối tác"
        message={`Bạn có chắc muốn xóa "${confirmDelete?.name}"? Hợp đồng và giao dịch liên quan sẽ vẫn được giữ nhưng mất liên kết.`}
      />
    </div>
  );
}

// ============================================================
// CONTRACT FORM
// ============================================================
function ContractForm({ contract, onSave, onCancel, suppliers, customers, contracts }) {
  const [data, setData] = useState(contract || {
    id: newId(),
    type: 'purchase',
    contractNumber: '',
    partyId: '',
    date: new Date().toISOString().split('T')[0],
    deliveryDate: '',
    items: [{ name: '', quantity: 1, unitPrice: 0 }],
    currency: 'AUD',
    status: 'draft',
    paymentTerms: '',
    linkedContractId: '',
    notes: ''
  });

  const update = (k, v) => setData({ ...data, [k]: v });

  const updateItem = (i, k, v) => {
    const items = [...data.items];
    items[i] = { ...items[i], [k]: v };
    setData({ ...data, items });
  };

  const addItem = () => setData({ ...data, items: [...data.items, { name: '', quantity: 1, unitPrice: 0 }] });
  const removeItem = (i) => setData({ ...data, items: data.items.filter((_, idx) => idx !== i) });

  const totalAmount = data.items.reduce((sum, item) => sum + (item.quantity * item.unitPrice), 0);

  const parties = data.type === 'purchase' ? suppliers : customers;
  const oppositeContracts = data.type === 'sales' ? contracts.filter(c => c.type === 'purchase') : [];

  return (
    <form onSubmit={(e) => { e.preventDefault(); onSave({ ...data, totalAmount }); }} className="space-y-5">
      <div className="grid grid-cols-2 gap-4">
        <Select
          label="Loại hợp đồng"
          value={data.type}
          onChange={(v) => update('type', v)}
          options={[
            { value: 'purchase', label: 'Mua (từ NCC Úc)' },
            { value: 'sales', label: 'Bán (về VN)' }
          ]}
          required
        />
        <Input label="Số hợp đồng" value={data.contractNumber} onChange={(v) => update('contractNumber', v)} placeholder="VD: APG-2025-001" required />
      </div>

      <Select
        label={data.type === 'purchase' ? 'Nhà cung cấp' : 'Khách hàng'}
        value={data.partyId}
        onChange={(v) => update('partyId', v)}
        options={parties.map(p => ({ value: p.id, label: p.name }))}
        required
      />

      <div className="grid grid-cols-3 gap-4">
        <Input label="Ngày ký" type="date" value={data.date} onChange={(v) => update('date', v)} required />
        <Input label="Ngày giao" type="date" value={data.deliveryDate} onChange={(v) => update('deliveryDate', v)} />
        <Select label="Tiền tệ" value={data.currency} onChange={(v) => update('currency', v)} options={CURRENCIES} required />
      </div>

      {data.type === 'sales' && oppositeContracts.length > 0 && (
        <Select
          label="Liên kết với HĐ mua (tùy chọn)"
          value={data.linkedContractId}
          onChange={(v) => update('linkedContractId', v)}
          options={oppositeContracts.map(c => ({ value: c.id, label: `${c.contractNumber} - ${fmtCurrency(c.totalAmount, c.currency)}` }))}
        />
      )}

      <div>
        <div className="flex items-center justify-between mb-2">
          <span className="text-xs font-semibold tracking-wide uppercase text-stone-600">Hàng hóa</span>
          <button type="button" onClick={addItem} className="text-xs text-amber-700 font-medium hover:underline flex items-center gap-1">
            <Plus size={12} /> Thêm dòng
          </button>
        </div>
        <div className="border border-stone-200 rounded-md overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-stone-50 text-xs uppercase tracking-wide text-stone-600">
              <tr>
                <th className="px-3 py-2 text-left font-semibold">Mặt hàng</th>
                <th className="px-3 py-2 text-right font-semibold w-24">SL</th>
                <th className="px-3 py-2 text-right font-semibold w-32">Đơn giá</th>
                <th className="px-3 py-2 text-right font-semibold w-32">Thành tiền</th>
                <th className="w-10"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {data.items.map((item, i) => (
                <tr key={i}>
                  <td className="p-1">
                    <input value={item.name} onChange={(e) => updateItem(i, 'name', e.target.value)} placeholder="Tên hàng" className="w-full px-2 py-1.5 text-sm border-0 focus:ring-1 focus:ring-amber-700 rounded" />
                  </td>
                  <td className="p-1">
                    <input type="number" value={item.quantity} onChange={(e) => updateItem(i, 'quantity', parseFloat(e.target.value) || 0)} className="w-full px-2 py-1.5 text-sm text-right border-0 focus:ring-1 focus:ring-amber-700 rounded" />
                  </td>
                  <td className="p-1">
                    <input type="number" step="0.01" value={item.unitPrice} onChange={(e) => updateItem(i, 'unitPrice', parseFloat(e.target.value) || 0)} className="w-full px-2 py-1.5 text-sm text-right border-0 focus:ring-1 focus:ring-amber-700 rounded" />
                  </td>
                  <td className="px-3 py-1.5 text-right font-medium text-stone-700">
                    {(item.quantity * item.unitPrice).toLocaleString('en-AU', { minimumFractionDigits: 2 })}
                  </td>
                  <td className="px-2">
                    {data.items.length > 1 && (
                      <button type="button" onClick={() => removeItem(i)} className="p-1 text-red-500 hover:bg-red-50 rounded">
                        <X size={14} />
                      </button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot className="bg-stone-50 border-t border-stone-200">
              <tr>
                <td colSpan={3} className="px-3 py-2 text-right text-sm font-semibold text-stone-700">Tổng cộng</td>
                <td className="px-3 py-2 text-right text-base font-serif font-semibold text-stone-900">
                  {fmtCurrency(totalAmount, data.currency)}
                </td>
                <td></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

      <div className="grid grid-cols-2 gap-4">
        <Select label="Trạng thái" value={data.status} onChange={(v) => update('status', v)} options={CONTRACT_STATUSES} required />
        <Input label="Điều khoản thanh toán" value={data.paymentTerms} onChange={(v) => update('paymentTerms', v)} placeholder="VD: 30 ngày, TT 30/70..." />
      </div>

      <Textarea label="Ghi chú" value={data.notes} onChange={(v) => update('notes', v)} />

      <div className="flex justify-end gap-3 pt-2">
        <Button variant="secondary" onClick={onCancel}>Hủy</Button>
        <Button type="submit" variant="primary">Lưu hợp đồng</Button>
      </div>
    </form>
  );
}

// ============================================================
// CONTRACTS VIEW
// ============================================================
function ContractsView({ contracts, setContracts, suppliers, customers, transactions, fxRates }) {
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [viewing, setViewing] = useState(null);
  const [filterType, setFilterType] = useState('all');
  const [filterStatus, setFilterStatus] = useState('all');
  const [search, setSearch] = useState('');
  const [confirmDelete, setConfirmDelete] = useState(null);

  const allParties = [...suppliers, ...customers];
  const partyMap = Object.fromEntries(allParties.map(p => [p.id, p]));

  const filtered = contracts
    .filter(c => filterType === 'all' || c.type === filterType)
    .filter(c => filterStatus === 'all' || c.status === filterStatus)
    .filter(c => {
      const party = partyMap[c.partyId];
      const q = search.toLowerCase();
      return c.contractNumber?.toLowerCase().includes(q) || party?.name.toLowerCase().includes(q);
    })
    .sort((a, b) => new Date(b.date) - new Date(a.date));

  const handleSave = (data) => {
    if (editing) {
      setContracts(contracts.map(c => c.id === data.id ? data : c));
    } else {
      setContracts([...contracts, data]);
    }
    setShowForm(false);
    setEditing(null);
  };

  return (
    <div className="space-y-6">
      <div className="flex items-end justify-between gap-4 flex-wrap">
        <div>
          <h1 className="text-3xl font-serif text-stone-900">Hợp đồng</h1>
          <p className="text-sm text-stone-500 mt-1">Quản lý hợp đồng mua từ Úc & bán về Việt Nam</p>
        </div>
        <Button icon={Plus} onClick={() => { setEditing(null); setShowForm(true); }}>Tạo hợp đồng</Button>
      </div>

      <div className="flex gap-3 flex-wrap">
        <div className="relative flex-1 min-w-[200px]">
          <Search size={16} className="absolute left-3 top-1/2 -translate-y-1/2 text-stone-400" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm số HĐ hoặc tên đối tác..."
            className="w-full pl-10 pr-4 py-2.5 bg-white border border-stone-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
          />
        </div>
        <select value={filterType} onChange={(e) => setFilterType(e.target.value)} className="px-3 py-2.5 bg-white border border-stone-300 rounded-md text-sm">
          <option value="all">Tất cả loại</option>
          <option value="purchase">Mua</option>
          <option value="sales">Bán</option>
        </select>
        <select value={filterStatus} onChange={(e) => setFilterStatus(e.target.value)} className="px-3 py-2.5 bg-white border border-stone-300 rounded-md text-sm">
          <option value="all">Tất cả trạng thái</option>
          {CONTRACT_STATUSES.map(s => <option key={s.value} value={s.value}>{s.label}</option>)}
        </select>
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={FileText}
          title="Chưa có hợp đồng"
          description="Tạo hợp đồng đầu tiên để bắt đầu theo dõi giao dịch và dòng tiền."
          action={<Button icon={Plus} onClick={() => setShowForm(true)}>Tạo hợp đồng</Button>}
        />
      ) : (
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-stone-50 border-b border-stone-200">
              <tr className="text-left text-xs uppercase tracking-wide text-stone-600">
                <th className="px-4 py-3 font-semibold">Số HĐ</th>
                <th className="px-4 py-3 font-semibold">Loại</th>
                <th className="px-4 py-3 font-semibold">Đối tác</th>
                <th className="px-4 py-3 font-semibold">Ngày ký</th>
                <th className="px-4 py-3 font-semibold text-right">Giá trị</th>
                <th className="px-4 py-3 font-semibold text-right">Đã TT</th>
                <th className="px-4 py-3 font-semibold">Trạng thái</th>
                <th className="px-4 py-3 w-28"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {filtered.map(c => {
                const party = partyMap[c.partyId];
                const paid = transactions
                  .filter(t => t.contractId === c.id)
                  .reduce((sum, t) => sum + t.amount, 0);
                const remaining = c.totalAmount - paid;
                return (
                  <tr key={c.id} className="hover:bg-stone-50/50 cursor-pointer" onClick={() => setViewing(c)}>
                    <td className="px-4 py-3 font-mono text-xs text-stone-700">{c.contractNumber}</td>
                    <td className="px-4 py-3">
                      <span className={`inline-flex items-center gap-1 text-xs font-medium ${c.type === 'purchase' ? 'text-amber-700' : 'text-emerald-700'}`}>
                        {c.type === 'purchase' ? <ArrowDownRight size={12} /> : <ArrowUpRight size={12} />}
                        {c.type === 'purchase' ? 'Mua' : 'Bán'}
                      </span>
                    </td>
                    <td className="px-4 py-3 text-stone-900">{party?.name || <span className="text-stone-400 italic">— đã xóa —</span>}</td>
                    <td className="px-4 py-3 text-stone-600">{fmtDate(c.date)}</td>
                    <td className="px-4 py-3 text-right font-medium text-stone-900">{fmtCurrency(c.totalAmount, c.currency)}</td>
                    <td className="px-4 py-3 text-right">
                      <div className="text-stone-700">{fmtCurrency(paid, c.currency)}</div>
                      {remaining > 0.01 && <div className="text-xs text-amber-700">Còn {fmtCurrency(remaining, c.currency)}</div>}
                    </td>
                    <td className="px-4 py-3"><StatusBadge status={c.status} /></td>
                    <td className="px-4 py-3">
                      <div className="flex justify-end gap-1" onClick={(e) => e.stopPropagation()}>
                        <button onClick={() => { setEditing(c); setShowForm(true); }} className="p-1.5 rounded hover:bg-stone-200 text-stone-600">
                          <Edit2 size={14} />
                        </button>
                        <button onClick={() => setConfirmDelete(c)} className="p-1.5 rounded hover:bg-red-100 text-red-600">
                          <Trash2 size={14} />
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      <Modal open={showForm} onClose={() => { setShowForm(false); setEditing(null); }} title={editing ? 'Sửa hợp đồng' : 'Tạo hợp đồng mới'} size="lg">
        <ContractForm contract={editing} onSave={handleSave} onCancel={() => { setShowForm(false); setEditing(null); }} suppliers={suppliers} customers={customers} contracts={contracts} />
      </Modal>

      <Modal open={!!viewing} onClose={() => setViewing(null)} title={`HĐ ${viewing?.contractNumber || ''}`} size="lg">
        {viewing && <ContractDetail contract={viewing} party={partyMap[viewing.partyId]} transactions={transactions.filter(t => t.contractId === viewing.id)} contracts={contracts} />}
      </Modal>

      <ConfirmDialog
        open={!!confirmDelete}
        onClose={() => setConfirmDelete(null)}
        onConfirm={() => setContracts(contracts.filter(c => c.id !== confirmDelete.id))}
        title="Xóa hợp đồng"
        message={`Xóa hợp đồng ${confirmDelete?.contractNumber}? Giao dịch liên quan sẽ vẫn được giữ.`}
      />
    </div>
  );
}

function ContractDetail({ contract, party, transactions, contracts }) {
  const linkedContract = contract.linkedContractId ? contracts.find(c => c.id === contract.linkedContractId) : null;
  const totalPaid = transactions.reduce((sum, t) => sum + t.amount, 0);
  const remaining = contract.totalAmount - totalPaid;

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-2 gap-6">
        <div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Loại</div>
          <div className="font-medium text-stone-900 mb-3">{contract.type === 'purchase' ? 'Mua từ NCC' : 'Bán cho KH'}</div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Đối tác</div>
          <div className="font-medium text-stone-900 mb-3">{party?.name || '—'}</div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Ngày ký / Giao</div>
          <div className="font-medium text-stone-900">{fmtDate(contract.date)} → {fmtDate(contract.deliveryDate)}</div>
        </div>
        <div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Giá trị HĐ</div>
          <div className="text-2xl font-serif text-stone-900 mb-3">{fmtCurrency(contract.totalAmount, contract.currency)}</div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Đã thanh toán</div>
          <div className="font-medium text-emerald-700 mb-3">{fmtCurrency(totalPaid, contract.currency)}</div>
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Còn lại</div>
          <div className={`font-medium ${remaining > 0.01 ? 'text-amber-700' : 'text-stone-400'}`}>{fmtCurrency(remaining, contract.currency)}</div>
        </div>
      </div>

      <div className="flex items-center gap-3">
        <StatusBadge status={contract.status} />
        {contract.paymentTerms && <span className="text-xs text-stone-600">• {contract.paymentTerms}</span>}
        {linkedContract && (
          <span className="inline-flex items-center gap-1 text-xs text-stone-600">
            <Link2 size={12} /> Liên kết HĐ: {linkedContract.contractNumber}
          </span>
        )}
      </div>

      <div>
        <h3 className="text-sm font-semibold text-stone-700 mb-2">Hàng hóa</h3>
        <div className="border border-stone-200 rounded-md overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-stone-50 text-xs uppercase tracking-wide text-stone-600">
              <tr>
                <th className="px-3 py-2 text-left font-semibold">Mặt hàng</th>
                <th className="px-3 py-2 text-right font-semibold">SL</th>
                <th className="px-3 py-2 text-right font-semibold">Đơn giá</th>
                <th className="px-3 py-2 text-right font-semibold">Thành tiền</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {contract.items.map((item, i) => (
                <tr key={i}>
                  <td className="px-3 py-2 text-stone-900">{item.name}</td>
                  <td className="px-3 py-2 text-right text-stone-700">{item.quantity}</td>
                  <td className="px-3 py-2 text-right text-stone-700">{fmtCurrency(item.unitPrice, contract.currency)}</td>
                  <td className="px-3 py-2 text-right font-medium text-stone-900">{fmtCurrency(item.quantity * item.unitPrice, contract.currency)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      <div>
        <h3 className="text-sm font-semibold text-stone-700 mb-2">Giao dịch ({transactions.length})</h3>
        {transactions.length === 0 ? (
          <p className="text-sm text-stone-500 italic">Chưa có giao dịch nào liên kết với HĐ này.</p>
        ) : (
          <div className="border border-stone-200 rounded-md overflow-hidden">
            <table className="w-full text-sm">
              <thead className="bg-stone-50 text-xs uppercase tracking-wide text-stone-600">
                <tr>
                  <th className="px-3 py-2 text-left font-semibold">Ngày</th>
                  <th className="px-3 py-2 text-left font-semibold">Mô tả</th>
                  <th className="px-3 py-2 text-right font-semibold">Số tiền</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100">
                {transactions.map(t => (
                  <tr key={t.id}>
                    <td className="px-3 py-2 text-stone-700">{fmtDate(t.date)}</td>
                    <td className="px-3 py-2 text-stone-900">{t.description}</td>
                    <td className="px-3 py-2 text-right font-medium text-stone-900">{fmtCurrency(t.amount, t.currency)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {contract.notes && (
        <div>
          <h3 className="text-sm font-semibold text-stone-700 mb-1">Ghi chú</h3>
          <p className="text-sm text-stone-600 whitespace-pre-wrap">{contract.notes}</p>
        </div>
      )}
    </div>
  );
}

// ============================================================
// TRANSACTION FORM
// ============================================================
function TransactionForm({ transaction, onSave, onCancel, suppliers, customers, contracts }) {
  const [data, setData] = useState(transaction || {
    id: newId(),
    date: new Date().toISOString().split('T')[0],
    type: 'expense',
    amount: 0,
    currency: 'AUD',
    contractId: '',
    partyId: '',
    paymentMethod: 'Bank Transfer',
    description: '',
    exchangeRate: 1,
    notes: ''
  });

  const update = (k, v) => setData({ ...data, [k]: v });

  const allParties = [...suppliers, ...customers];

  // When contract is selected, auto-populate party and currency
  const handleContractSelect = (contractId) => {
    const contract = contracts.find(c => c.id === contractId);
    if (contract) {
      setData({
        ...data,
        contractId,
        partyId: contract.partyId,
        currency: contract.currency,
        type: contract.type === 'purchase' ? 'expense' : 'income'
      });
    } else {
      update('contractId', contractId);
    }
  };

  const relevantContracts = data.type === 'expense'
    ? contracts.filter(c => c.type === 'purchase')
    : contracts.filter(c => c.type === 'sales');

  return (
    <form onSubmit={(e) => { e.preventDefault(); onSave(data); }} className="space-y-4">
      <div className="grid grid-cols-2 gap-4">
        <Select
          label="Loại giao dịch"
          value={data.type}
          onChange={(v) => update('type', v)}
          options={[
            { value: 'income', label: '⬆ Thu (từ KH)' },
            { value: 'expense', label: '⬇ Chi (cho NCC)' }
          ]}
          required
        />
        <Input label="Ngày" type="date" value={data.date} onChange={(v) => update('date', v)} required />
      </div>

      <Select
        label="Hợp đồng (tùy chọn)"
        value={data.contractId}
        onChange={handleContractSelect}
        options={relevantContracts.map(c => {
          const party = allParties.find(p => p.id === c.partyId);
          return { value: c.id, label: `${c.contractNumber} - ${party?.name || '?'} - ${fmtCurrency(c.totalAmount, c.currency)}` };
        })}
      />

      <Select
        label="Đối tác"
        value={data.partyId}
        onChange={(v) => update('partyId', v)}
        options={(data.type === 'expense' ? suppliers : customers).map(p => ({ value: p.id, label: p.name }))}
      />

      <div className="grid grid-cols-3 gap-4">
        <Input label="Số tiền" type="number" value={data.amount} onChange={(v) => update('amount', v)} required />
        <Select label="Tiền tệ" value={data.currency} onChange={(v) => update('currency', v)} options={CURRENCIES} required />
        <Select label="Phương thức" value={data.paymentMethod} onChange={(v) => update('paymentMethod', v)} options={PAYMENT_METHODS} />
      </div>

      <Input label="Mô tả" value={data.description} onChange={(v) => update('description', v)} placeholder="VD: Thanh toán đợt 1, hoa hồng, vận chuyển..." required />

      <Textarea label="Ghi chú" value={data.notes} onChange={(v) => update('notes', v)} />

      <div className="flex justify-end gap-3 pt-2">
        <Button variant="secondary" onClick={onCancel}>Hủy</Button>
        <Button type="submit" variant="primary">Lưu giao dịch</Button>
      </div>
    </form>
  );
}

// ============================================================
// TRANSACTIONS VIEW
// ============================================================
function TransactionsView({ transactions, setTransactions, suppliers, customers, contracts, fxRates }) {
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState(null);
  const [filterType, setFilterType] = useState('all');
  const [search, setSearch] = useState('');
  const [confirmDelete, setConfirmDelete] = useState(null);

  const allParties = [...suppliers, ...customers];
  const partyMap = Object.fromEntries(allParties.map(p => [p.id, p]));
  const contractMap = Object.fromEntries(contracts.map(c => [c.id, c]));

  const filtered = transactions
    .filter(t => filterType === 'all' || t.type === filterType)
    .filter(t => {
      const q = search.toLowerCase();
      const party = partyMap[t.partyId];
      const contract = contractMap[t.contractId];
      return t.description?.toLowerCase().includes(q) ||
        party?.name.toLowerCase().includes(q) ||
        contract?.contractNumber?.toLowerCase().includes(q);
    })
    .sort((a, b) => new Date(b.date) - new Date(a.date));

  const handleSave = (data) => {
    if (editing) {
      setTransactions(transactions.map(t => t.id === data.id ? data : t));
    } else {
      setTransactions([...transactions, data]);
    }
    setShowForm(false);
    setEditing(null);
  };

  // Quick stats
  const totalIn = transactions.filter(t => t.type === 'income').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);
  const totalOut = transactions.filter(t => t.type === 'expense').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);

  return (
    <div className="space-y-6">
      <div className="flex items-end justify-between gap-4 flex-wrap">
        <div>
          <h1 className="text-3xl font-serif text-stone-900">Dòng tiền</h1>
          <p className="text-sm text-stone-500 mt-1">Theo dõi thu - chi đa tiền tệ</p>
        </div>
        <Button icon={Plus} onClick={() => { setEditing(null); setShowForm(true); }}>Thêm giao dịch</Button>
      </div>

      <div className="grid grid-cols-3 gap-4">
        <div className="bg-white border border-stone-200 rounded-lg p-5">
          <div className="flex items-center gap-2 text-xs uppercase tracking-wide text-stone-500 mb-2">
            <ArrowUpRight size={14} className="text-emerald-600" /> Tổng thu
          </div>
          <div className="text-2xl font-serif text-stone-900">{fmtCurrency(totalIn, 'AUD')}</div>
          <div className="text-xs text-stone-500 mt-1">Quy đổi sang AUD</div>
        </div>
        <div className="bg-white border border-stone-200 rounded-lg p-5">
          <div className="flex items-center gap-2 text-xs uppercase tracking-wide text-stone-500 mb-2">
            <ArrowDownRight size={14} className="text-amber-700" /> Tổng chi
          </div>
          <div className="text-2xl font-serif text-stone-900">{fmtCurrency(totalOut, 'AUD')}</div>
          <div className="text-xs text-stone-500 mt-1">Quy đổi sang AUD</div>
        </div>
        <div className="bg-stone-900 text-stone-50 rounded-lg p-5">
          <div className="text-xs uppercase tracking-wide text-stone-400 mb-2">Số dư ròng</div>
          <div className="text-2xl font-serif">{fmtCurrency(totalIn - totalOut, 'AUD')}</div>
          <div className="text-xs text-stone-400 mt-1">Thu - Chi</div>
        </div>
      </div>

      <div className="flex gap-3 flex-wrap">
        <div className="relative flex-1 min-w-[200px]">
          <Search size={16} className="absolute left-3 top-1/2 -translate-y-1/2 text-stone-400" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm mô tả, đối tác, hợp đồng..."
            className="w-full pl-10 pr-4 py-2.5 bg-white border border-stone-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-amber-700/30 focus:border-amber-700"
          />
        </div>
        <select value={filterType} onChange={(e) => setFilterType(e.target.value)} className="px-3 py-2.5 bg-white border border-stone-300 rounded-md text-sm">
          <option value="all">Tất cả</option>
          <option value="income">Thu</option>
          <option value="expense">Chi</option>
        </select>
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={Wallet}
          title="Chưa có giao dịch"
          description="Ghi nhận thu chi để theo dõi dòng tiền và công nợ tự động."
          action={<Button icon={Plus} onClick={() => setShowForm(true)}>Thêm giao dịch</Button>}
        />
      ) : (
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-stone-50 border-b border-stone-200">
              <tr className="text-left text-xs uppercase tracking-wide text-stone-600">
                <th className="px-4 py-3 font-semibold">Ngày</th>
                <th className="px-4 py-3 font-semibold">Mô tả</th>
                <th className="px-4 py-3 font-semibold">Đối tác</th>
                <th className="px-4 py-3 font-semibold">HĐ</th>
                <th className="px-4 py-3 font-semibold text-right">Số tiền</th>
                <th className="px-4 py-3 font-semibold text-right">Quy đổi</th>
                <th className="px-4 py-3 w-20"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {filtered.map(t => {
                const party = partyMap[t.partyId];
                const contract = contractMap[t.contractId];
                const aud = toAUD(t.amount, t.currency, fxRates);
                const vnd = aud / fxRates.VND;
                return (
                  <tr key={t.id} className="hover:bg-stone-50/50">
                    <td className="px-4 py-3 text-stone-700">{fmtDate(t.date)}</td>
                    <td className="px-4 py-3">
                      <div className="flex items-center gap-2">
                        {t.type === 'income'
                          ? <ArrowUpRight size={14} className="text-emerald-600 flex-shrink-0" />
                          : <ArrowDownRight size={14} className="text-amber-700 flex-shrink-0" />}
                        <span className="text-stone-900">{t.description}</span>
                      </div>
                      {t.paymentMethod && <div className="text-xs text-stone-500 ml-6">{t.paymentMethod}</div>}
                    </td>
                    <td className="px-4 py-3 text-stone-700">{party?.name || '—'}</td>
                    <td className="px-4 py-3 font-mono text-xs text-stone-600">{contract?.contractNumber || '—'}</td>
                    <td className={`px-4 py-3 text-right font-semibold ${t.type === 'income' ? 'text-emerald-700' : 'text-amber-700'}`}>
                      {t.type === 'income' ? '+' : '−'} {fmtCurrency(t.amount, t.currency)}
                    </td>
                    <td className="px-4 py-3 text-right text-xs text-stone-500">
                      {t.currency !== 'AUD' && <div>≈ {fmtCurrency(aud, 'AUD')}</div>}
                      {t.currency !== 'VND' && <div>≈ {fmtCurrency(vnd, 'VND')}</div>}
                    </td>
                    <td className="px-4 py-3">
                      <div className="flex justify-end gap-1">
                        <button onClick={() => { setEditing(t); setShowForm(true); }} className="p-1.5 rounded hover:bg-stone-200 text-stone-600">
                          <Edit2 size={14} />
                        </button>
                        <button onClick={() => setConfirmDelete(t)} className="p-1.5 rounded hover:bg-red-100 text-red-600">
                          <Trash2 size={14} />
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      <Modal open={showForm} onClose={() => { setShowForm(false); setEditing(null); }} title={editing ? 'Sửa giao dịch' : 'Thêm giao dịch'} size="md">
        <TransactionForm transaction={editing} onSave={handleSave} onCancel={() => { setShowForm(false); setEditing(null); }} suppliers={suppliers} customers={customers} contracts={contracts} />
      </Modal>

      <ConfirmDialog
        open={!!confirmDelete}
        onClose={() => setConfirmDelete(null)}
        onConfirm={() => setTransactions(transactions.filter(t => t.id !== confirmDelete.id))}
        title="Xóa giao dịch"
        message="Bạn có chắc muốn xóa giao dịch này?"
      />
    </div>
  );
}

// ============================================================
// DASHBOARD
// ============================================================
function Dashboard({ contracts, transactions, suppliers, customers, fxRates, onNavigate }) {
  const stats = useMemo(() => {
    const totalRevenue = transactions.filter(t => t.type === 'income').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);
    const totalCost = transactions.filter(t => t.type === 'expense').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);
    const netProfit = totalRevenue - totalCost;

    // Receivables (customer owes us)
    const receivables = contracts
      .filter(c => c.type === 'sales' && c.status !== 'cancelled')
      .reduce((sum, c) => {
        const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
        const remaining = Math.max(0, c.totalAmount - paid);
        return sum + toAUD(remaining, c.currency, fxRates);
      }, 0);

    // Payables (we owe suppliers)
    const payables = contracts
      .filter(c => c.type === 'purchase' && c.status !== 'cancelled')
      .reduce((sum, c) => {
        const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
        const remaining = Math.max(0, c.totalAmount - paid);
        return sum + toAUD(remaining, c.currency, fxRates);
      }, 0);

    const activeContracts = contracts.filter(c => ['signed', 'in_progress'].includes(c.status)).length;

    return { totalRevenue, totalCost, netProfit, receivables, payables, activeContracts };
  }, [contracts, transactions, fxRates]);

  // Monthly cash flow chart
  const chartData = useMemo(() => {
    const months = {};
    transactions.forEach(t => {
      const month = t.date.slice(0, 7);
      if (!months[month]) months[month] = { month, income: 0, expense: 0 };
      const aud = toAUD(t.amount, t.currency, fxRates);
      if (t.type === 'income') months[month].income += aud;
      else months[month].expense += aud;
    });
    return Object.values(months).sort((a, b) => a.month.localeCompare(b.month)).slice(-6);
  }, [transactions, fxRates]);

  const recentTransactions = [...transactions].sort((a, b) => new Date(b.date) - new Date(a.date)).slice(0, 5);
  const recentContracts = [...contracts].sort((a, b) => new Date(b.date) - new Date(a.date)).slice(0, 5);
  const allParties = [...suppliers, ...customers];
  const partyMap = Object.fromEntries(allParties.map(p => [p.id, p]));

  return (
    <div className="space-y-8">
      <div className="flex items-end justify-between gap-4 flex-wrap">
        <div>
          <h1 className="text-3xl font-serif text-stone-900">Tổng quan</h1>
          <p className="text-sm text-stone-500 mt-1">Australia Pacific Group • Adelaide ↔ Vietnam</p>
        </div>
        <div className="text-xs text-stone-500 text-right bg-white border border-stone-200 rounded-md px-3 py-2">
          <div className="font-semibold text-stone-700 mb-0.5">Tỷ giá quy đổi</div>
          <div className="font-mono">1 USD = {fxRates.USD} AUD</div>
          <div className="font-mono">1 AUD = {Math.round(1/fxRates.VND).toLocaleString()} VND</div>
        </div>
      </div>

      {/* Top stats - the headline numbers */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="bg-stone-900 text-stone-50 rounded-lg p-6 relative overflow-hidden">
          <div className="absolute -top-8 -right-8 w-32 h-32 bg-amber-700/20 rounded-full blur-2xl" />
          <div className="relative">
            <div className="text-xs uppercase tracking-widest text-stone-400 mb-2">Lợi nhuận ròng</div>
            <div className="text-4xl font-serif">{fmtCurrency(stats.netProfit, 'AUD')}</div>
            <div className="text-xs text-stone-400 mt-3 flex items-center gap-1">
              {stats.netProfit >= 0 ? <TrendingUp size={12} /> : <TrendingDown size={12} />}
              Doanh thu − Chi phí
            </div>
          </div>
        </div>
        <div className="bg-emerald-50 border border-emerald-200 rounded-lg p-6">
          <div className="text-xs uppercase tracking-widest text-emerald-800 mb-2">Phải thu (KH VN)</div>
          <div className="text-3xl font-serif text-emerald-900">{fmtCurrency(stats.receivables, 'AUD')}</div>
          <button onClick={() => onNavigate('contracts')} className="text-xs text-emerald-700 mt-3 hover:underline">Xem chi tiết →</button>
        </div>
        <div className="bg-amber-50 border border-amber-200 rounded-lg p-6">
          <div className="text-xs uppercase tracking-widest text-amber-800 mb-2">Phải trả (NCC AU)</div>
          <div className="text-3xl font-serif text-amber-900">{fmtCurrency(stats.payables, 'AUD')}</div>
          <button onClick={() => onNavigate('contracts')} className="text-xs text-amber-700 mt-3 hover:underline">Xem chi tiết →</button>
        </div>
      </div>

      {/* Secondary stats */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Tổng doanh thu</div>
          <div className="text-xl font-serif text-stone-900">{fmtCurrency(stats.totalRevenue, 'AUD')}</div>
        </div>
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Tổng chi phí</div>
          <div className="text-xl font-serif text-stone-900">{fmtCurrency(stats.totalCost, 'AUD')}</div>
        </div>
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">HĐ đang xử lý</div>
          <div className="text-xl font-serif text-stone-900">{stats.activeContracts}</div>
        </div>
        <div className="bg-white border border-stone-200 rounded-lg p-4">
          <div className="text-xs uppercase tracking-wide text-stone-500 mb-1">Đối tác</div>
          <div className="text-xl font-serif text-stone-900">{suppliers.length + customers.length}</div>
          <div className="text-xs text-stone-500 mt-0.5">{suppliers.length} NCC • {customers.length} KH</div>
        </div>
      </div>

      {/* Chart */}
      {chartData.length > 0 && (
        <div className="bg-white border border-stone-200 rounded-lg p-6">
          <h3 className="font-serif text-lg text-stone-900 mb-4">Dòng tiền theo tháng (AUD)</h3>
          <ResponsiveContainer width="100%" height={280}>
            <BarChart data={chartData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e7e5e4" />
              <XAxis dataKey="month" tick={{ fontSize: 11, fill: '#78716c' }} />
              <YAxis tick={{ fontSize: 11, fill: '#78716c' }} />
              <Tooltip
                formatter={(val) => fmtCurrency(val, 'AUD')}
                contentStyle={{ background: '#fafaf9', border: '1px solid #d6d3d1', borderRadius: 6, fontSize: 12 }}
              />
              <Bar dataKey="income" fill="#047857" name="Thu" radius={[4, 4, 0, 0]} />
              <Bar dataKey="expense" fill="#b45309" name="Chi" radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        {/* Recent contracts */}
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-stone-200 flex items-center justify-between">
            <h3 className="font-serif text-lg text-stone-900">Hợp đồng gần đây</h3>
            <button onClick={() => onNavigate('contracts')} className="text-xs text-amber-700 hover:underline">Xem tất cả</button>
          </div>
          {recentContracts.length === 0 ? (
            <div className="p-8 text-center text-sm text-stone-500">Chưa có hợp đồng</div>
          ) : (
            <ul className="divide-y divide-stone-100">
              {recentContracts.map(c => (
                <li key={c.id} className="px-5 py-3 flex items-center gap-3">
                  <div className={`w-1.5 h-10 rounded-full ${c.type === 'purchase' ? 'bg-amber-500' : 'bg-emerald-500'}`} />
                  <div className="flex-1 min-w-0">
                    <div className="text-sm font-medium text-stone-900 truncate">{partyMap[c.partyId]?.name || '—'}</div>
                    <div className="text-xs text-stone-500">{c.contractNumber} • {fmtDate(c.date)}</div>
                  </div>
                  <div className="text-right">
                    <div className="text-sm font-medium text-stone-900">{fmtCurrency(c.totalAmount, c.currency)}</div>
                    <StatusBadge status={c.status} />
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>

        {/* Recent transactions */}
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-stone-200 flex items-center justify-between">
            <h3 className="font-serif text-lg text-stone-900">Giao dịch gần đây</h3>
            <button onClick={() => onNavigate('transactions')} className="text-xs text-amber-700 hover:underline">Xem tất cả</button>
          </div>
          {recentTransactions.length === 0 ? (
            <div className="p-8 text-center text-sm text-stone-500">Chưa có giao dịch</div>
          ) : (
            <ul className="divide-y divide-stone-100">
              {recentTransactions.map(t => (
                <li key={t.id} className="px-5 py-3 flex items-center gap-3">
                  <div className={`w-8 h-8 rounded-full flex items-center justify-center ${t.type === 'income' ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-700'}`}>
                    {t.type === 'income' ? <ArrowUpRight size={14} /> : <ArrowDownRight size={14} />}
                  </div>
                  <div className="flex-1 min-w-0">
                    <div className="text-sm font-medium text-stone-900 truncate">{t.description}</div>
                    <div className="text-xs text-stone-500">{partyMap[t.partyId]?.name || '—'} • {fmtDate(t.date)}</div>
                  </div>
                  <div className={`text-sm font-semibold ${t.type === 'income' ? 'text-emerald-700' : 'text-amber-700'}`}>
                    {t.type === 'income' ? '+' : '−'}{fmtCurrency(t.amount, t.currency)}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>
      </div>
    </div>
  );
}

// ============================================================
// REPORTS VIEW
// ============================================================
function ReportsView({ contracts, transactions, suppliers, customers, fxRates }) {
  const allParties = [...suppliers, ...customers];
  const partyMap = Object.fromEntries(allParties.map(p => [p.id, p]));

  // P&L per linked-pair (sales contract → purchase contract)
  const linkedPairs = useMemo(() => {
    return contracts
      .filter(c => c.type === 'sales' && c.linkedContractId)
      .map(sales => {
        const purchase = contracts.find(c => c.id === sales.linkedContractId);
        if (!purchase) return null;
        const revenue = toAUD(sales.totalAmount, sales.currency, fxRates);
        const cost = toAUD(purchase.totalAmount, purchase.currency, fxRates);
        return {
          sales,
          purchase,
          revenue,
          cost,
          profit: revenue - cost,
          margin: revenue > 0 ? ((revenue - cost) / revenue) * 100 : 0,
        };
      })
      .filter(Boolean);
  }, [contracts, fxRates]);

  // Outstanding balances per party
  const outstandingBalances = useMemo(() => {
    const balances = {};
    contracts.forEach(c => {
      if (c.status === 'cancelled') return;
      const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
      const remaining = c.totalAmount - paid;
      if (Math.abs(remaining) < 0.01) return;
      if (!balances[c.partyId]) balances[c.partyId] = { partyId: c.partyId, type: c.type, amount: 0 };
      balances[c.partyId].amount += toAUD(remaining, c.currency, fxRates);
    });
    return Object.values(balances).filter(b => b.amount > 0).sort((a, b) => b.amount - a.amount);
  }, [contracts, transactions, fxRates]);

  // Currency breakdown
  const currencyBreakdown = useMemo(() => {
    const out = {};
    transactions.forEach(t => {
      if (!out[t.currency]) out[t.currency] = { currency: t.currency, income: 0, expense: 0 };
      if (t.type === 'income') out[t.currency].income += t.amount;
      else out[t.currency].expense += t.amount;
    });
    return Object.values(out);
  }, [transactions]);

  return (
    <div className="space-y-6">
      <div className="flex items-end justify-between gap-4 flex-wrap">
        <div>
          <h1 className="text-3xl font-serif text-stone-900">Báo cáo</h1>
          <p className="text-sm text-stone-500 mt-1">Phân tích lợi nhuận và công nợ</p>
        </div>
        <div className="text-xs text-stone-500 text-right">
          <div>Tỷ giá hiện tại:</div>
          <div className="font-mono">1 USD = {fxRates.USD} AUD</div>
          <div className="font-mono">1 AUD = {Math.round(1/fxRates.VND).toLocaleString()} VND</div>
        </div>
      </div>

      {/* P&L per shipment */}
      <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
        <div className="px-5 py-4 border-b border-stone-200">
          <h3 className="font-serif text-lg text-stone-900">P&L theo lô hàng</h3>
          <p className="text-xs text-stone-500 mt-0.5">Lợi nhuận giữa HĐ bán & HĐ mua liên kết</p>
        </div>
        {linkedPairs.length === 0 ? (
          <div className="p-8 text-center text-sm text-stone-500">
            Chưa có HĐ bán nào liên kết với HĐ mua. Khi tạo HĐ bán, chọn HĐ mua liên quan để theo dõi P&L theo lô.
          </div>
        ) : (
          <table className="w-full text-sm">
            <thead className="bg-stone-50 border-b border-stone-200">
              <tr className="text-left text-xs uppercase tracking-wide text-stone-600">
                <th className="px-4 py-3 font-semibold">HĐ bán</th>
                <th className="px-4 py-3 font-semibold">HĐ mua</th>
                <th className="px-4 py-3 font-semibold text-right">Doanh thu</th>
                <th className="px-4 py-3 font-semibold text-right">Giá vốn</th>
                <th className="px-4 py-3 font-semibold text-right">Lợi nhuận</th>
                <th className="px-4 py-3 font-semibold text-right">Margin</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {linkedPairs.map(p => (
                <tr key={p.sales.id}>
                  <td className="px-4 py-3 font-mono text-xs">{p.sales.contractNumber}</td>
                  <td className="px-4 py-3 font-mono text-xs">{p.purchase.contractNumber}</td>
                  <td className="px-4 py-3 text-right">{fmtCurrency(p.revenue, 'AUD')}</td>
                  <td className="px-4 py-3 text-right">{fmtCurrency(p.cost, 'AUD')}</td>
                  <td className={`px-4 py-3 text-right font-semibold ${p.profit >= 0 ? 'text-emerald-700' : 'text-red-700'}`}>
                    {fmtCurrency(p.profit, 'AUD')}
                  </td>
                  <td className={`px-4 py-3 text-right font-semibold ${p.margin >= 0 ? 'text-emerald-700' : 'text-red-700'}`}>
                    {p.margin.toFixed(1)}%
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {/* Outstanding balances */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-stone-200 bg-emerald-50/50">
            <h3 className="font-serif text-lg text-emerald-900">Phải thu (Khách hàng VN)</h3>
          </div>
          {outstandingBalances.filter(b => b.type === 'sales').length === 0 ? (
            <div className="p-6 text-center text-sm text-stone-500">Không có công nợ phải thu</div>
          ) : (
            <ul className="divide-y divide-stone-100">
              {outstandingBalances.filter(b => b.type === 'sales').map(b => (
                <li key={b.partyId} className="px-5 py-3 flex items-center justify-between">
                  <span className="text-sm font-medium text-stone-900">{partyMap[b.partyId]?.name || '—'}</span>
                  <div className="text-right">
                    <div className="text-sm font-semibold text-emerald-700">{fmtCurrency(b.amount, 'AUD')}</div>
                    <div className="text-xs text-stone-500">≈ {fmtCurrency(b.amount / fxRates.VND, 'VND')}</div>
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>
        <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
          <div className="px-5 py-4 border-b border-stone-200 bg-amber-50/50">
            <h3 className="font-serif text-lg text-amber-900">Phải trả (Nhà cung cấp AU)</h3>
          </div>
          {outstandingBalances.filter(b => b.type === 'purchase').length === 0 ? (
            <div className="p-6 text-center text-sm text-stone-500">Không có công nợ phải trả</div>
          ) : (
            <ul className="divide-y divide-stone-100">
              {outstandingBalances.filter(b => b.type === 'purchase').map(b => (
                <li key={b.partyId} className="px-5 py-3 flex items-center justify-between">
                  <span className="text-sm font-medium text-stone-900">{partyMap[b.partyId]?.name || '—'}</span>
                  <div className="text-right">
                    <div className="text-sm font-semibold text-amber-700">{fmtCurrency(b.amount, 'AUD')}</div>
                    <div className="text-xs text-stone-500">≈ {fmtCurrency(b.amount / fxRates.VND, 'VND')}</div>
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>
      </div>

      {/* Currency breakdown */}
      <div className="bg-white border border-stone-200 rounded-lg overflow-hidden">
        <div className="px-5 py-4 border-b border-stone-200">
          <h3 className="font-serif text-lg text-stone-900">Phân tích theo tiền tệ</h3>
        </div>
        {currencyBreakdown.length === 0 ? (
          <div className="p-8 text-center text-sm text-stone-500">Chưa có giao dịch</div>
        ) : (
          <table className="w-full text-sm">
            <thead className="bg-stone-50 border-b border-stone-200">
              <tr className="text-left text-xs uppercase tracking-wide text-stone-600">
                <th className="px-4 py-3 font-semibold">Tiền tệ</th>
                <th className="px-4 py-3 font-semibold text-right">Tổng thu</th>
                <th className="px-4 py-3 font-semibold text-right">Tổng chi</th>
                <th className="px-4 py-3 font-semibold text-right">Số dư ròng</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {currencyBreakdown.map(c => (
                <tr key={c.currency}>
                  <td className="px-4 py-3 font-semibold text-stone-900">{c.currency}</td>
                  <td className="px-4 py-3 text-right text-emerald-700">{fmtCurrency(c.income, c.currency)}</td>
                  <td className="px-4 py-3 text-right text-amber-700">{fmtCurrency(c.expense, c.currency)}</td>
                  <td className={`px-4 py-3 text-right font-semibold ${c.income - c.expense >= 0 ? 'text-stone-900' : 'text-red-700'}`}>
                    {fmtCurrency(c.income - c.expense, c.currency)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

// ============================================================
// MAIN APP
// ============================================================
export default function App() {
  const [view, setView] = useState('dashboard');
  const [loading, setLoading] = useState(true);
  const [suppliers, setSuppliers] = useState([]);
  const [customers, setCustomers] = useState([]);
  const [contracts, setContracts] = useState([]);
  const [transactions, setTransactions] = useState([]);
  const [fxRates, setFxRates] = useState(DEFAULT_FX);
  const [showSettings, setShowSettings] = useState(false);

  // Load data on mount
  useEffect(() => {
    (async () => {
      const [s, c, ct, tx, fx] = await Promise.all([
        loadData(STORE_KEYS.suppliers),
        loadData(STORE_KEYS.customers),
        loadData(STORE_KEYS.contracts),
        loadData(STORE_KEYS.transactions),
        loadData(STORE_KEYS.fxRates, DEFAULT_FX),
      ]);
      setSuppliers(s);
      setCustomers(c);
      setContracts(ct);
      setTransactions(tx);
      setFxRates(fx && fx.AUD ? fx : DEFAULT_FX);
      setLoading(false);
    })();
  }, []);

  // Persist on changes
  useEffect(() => { if (!loading) saveData(STORE_KEYS.suppliers, suppliers); }, [suppliers, loading]);
  useEffect(() => { if (!loading) saveData(STORE_KEYS.customers, customers); }, [customers, loading]);
  useEffect(() => { if (!loading) saveData(STORE_KEYS.contracts, contracts); }, [contracts, loading]);
  useEffect(() => { if (!loading) saveData(STORE_KEYS.transactions, transactions); }, [transactions, loading]);
  useEffect(() => { if (!loading) saveData(STORE_KEYS.fxRates, fxRates); }, [fxRates, loading]);

  // Backup: download all data as Excel (multi-sheet)
  const handleBackup = () => {
    try {
      const wb = XLSX.utils.book_new();

      // Suppliers
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(suppliers.length ? suppliers : [{}]),
        'Suppliers'
      );

      // Customers
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(customers.length ? customers : [{}]),
        'Customers'
      );

      // Contracts (without items - items go to separate sheet)
      const contractsForSheet = contracts.map(c => {
        const { items, ...rest } = c;
        return rest;
      });
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(contractsForSheet.length ? contractsForSheet : [{}]),
        'Contracts'
      );

      // ContractItems (flattened, with contractId as foreign key)
      const contractItems = contracts.flatMap(c =>
        (c.items || []).map((item, idx) => ({
          contractId: c.id,
          contractNumber: c.contractNumber,
          lineNumber: idx + 1,
          name: item.name,
          quantity: item.quantity,
          unitPrice: item.unitPrice,
          total: (item.quantity || 0) * (item.unitPrice || 0),
        }))
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(contractItems.length ? contractItems : [{}]),
        'ContractItems'
      );

      // Transactions
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(transactions.length ? transactions : [{}]),
        'Transactions'
      );

      // Metadata
      const metadata = [{
        exportedAt: new Date().toISOString(),
        appVersion: '1.0',
        suppliers: suppliers.length,
        customers: customers.length,
        contracts: contracts.length,
        transactions: transactions.length,
      }];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(metadata), 'Metadata');

      const dateStr = new Date().toISOString().split('T')[0];
      XLSX.writeFile(wb, `apg-backup-${dateStr}.xlsx`);
    } catch (err) {
      alert('Lỗi khi tạo file Excel: ' + err.message);
    }
  };

  // Restore: import data from Excel file
  const handleRestore = (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'binary' });

        const cleanRow = (row) => {
          const cleaned = {};
          Object.keys(row).forEach(k => {
            if (row[k] !== undefined && row[k] !== '' && row[k] !== null) {
              cleaned[k] = row[k];
            }
          });
          return cleaned;
        };

        const readSheet = (name) => {
          const sheet = wb.Sheets[name];
          if (!sheet) return [];
          return XLSX.utils.sheet_to_json(sheet).map(cleanRow).filter(r => r.id);
        };

        const newSuppliers = readSheet('Suppliers');
        const newCustomers = readSheet('Customers');
        const newContractsRaw = readSheet('Contracts');
        const itemsRaw = XLSX.utils.sheet_to_json(wb.Sheets['ContractItems'] || {}).map(cleanRow);
        const newTransactions = readSheet('Transactions').map(t => ({
          ...t,
          amount: parseFloat(t.amount) || 0,
        }));

        // Reattach items to their contracts
        const itemsByContract = {};
        itemsRaw.forEach(item => {
          if (!item.contractId) return;
          if (!itemsByContract[item.contractId]) itemsByContract[item.contractId] = [];
          itemsByContract[item.contractId].push({
            name: item.name || '',
            quantity: parseFloat(item.quantity) || 0,
            unitPrice: parseFloat(item.unitPrice) || 0,
          });
        });

        const newContracts = newContractsRaw.map(c => ({
          ...c,
          items: itemsByContract[c.id] || [{ name: '', quantity: 1, unitPrice: 0 }],
          totalAmount: parseFloat(c.totalAmount) || 0,
        }));

        const confirmMsg = `Phục hồi dữ liệu từ file Excel?\n\nDữ liệu hiện tại sẽ bị THAY THẾ:\n• ${newSuppliers.length} nhà cung cấp\n• ${newCustomers.length} khách hàng\n• ${newContracts.length} hợp đồng\n• ${newTransactions.length} giao dịch`;
        if (window.confirm(confirmMsg)) {
          setSuppliers(newSuppliers);
          setCustomers(newCustomers);
          setContracts(newContracts);
          setTransactions(newTransactions);
          alert('Phục hồi thành công!');
        }
      } catch (err) {
        alert('Không đọc được file Excel. Lỗi: ' + err.message);
      }
    };
    reader.readAsBinaryString(file);
    event.target.value = '';
  };

  // Accountant report: clean Excel for external accountant review
  const handleAccountantReport = () => {
    try {
      const wb = XLSX.utils.book_new();
      const allParties = [...suppliers, ...customers];
      const partyMap = Object.fromEntries(allParties.map(p => [p.id, p]));
      const contractMap = Object.fromEntries(contracts.map(c => [c.id, c]));

      // Sheet 1: Tóm tắt
      const totalRevenue = transactions.filter(t => t.type === 'income').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);
      const totalCost = transactions.filter(t => t.type === 'expense').reduce((s, t) => s + toAUD(t.amount, t.currency, fxRates), 0);
      const receivables = contracts
        .filter(c => c.type === 'sales' && c.status !== 'cancelled')
        .reduce((sum, c) => {
          const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
          return sum + Math.max(0, toAUD(c.totalAmount - paid, c.currency, fxRates));
        }, 0);
      const payables = contracts
        .filter(c => c.type === 'purchase' && c.status !== 'cancelled')
        .reduce((sum, c) => {
          const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
          return sum + Math.max(0, toAUD(c.totalAmount - paid, c.currency, fxRates));
        }, 0);

      const summary = [
        { 'Chỉ tiêu': 'Công ty', 'Giá trị': 'Australia Pacific Group Pty. Ltd.' },
        { 'Chỉ tiêu': 'Địa điểm', 'Giá trị': 'Adelaide, South Australia' },
        { 'Chỉ tiêu': 'Ngày xuất báo cáo', 'Giá trị': new Date().toLocaleString('vi-VN') },
        { 'Chỉ tiêu': '', 'Giá trị': '' },
        { 'Chỉ tiêu': 'Tỷ giá USD/AUD', 'Giá trị': `1 USD = ${fxRates.USD} AUD` },
        { 'Chỉ tiêu': 'Tỷ giá VND/AUD', 'Giá trị': `1 AUD = ${Math.round(1/fxRates.VND).toLocaleString()} VND` },
        { 'Chỉ tiêu': '', 'Giá trị': '' },
        { 'Chỉ tiêu': 'TỔNG QUAN TÀI CHÍNH (AUD)', 'Giá trị': '' },
        { 'Chỉ tiêu': 'Tổng doanh thu', 'Giá trị': totalRevenue },
        { 'Chỉ tiêu': 'Tổng chi phí', 'Giá trị': totalCost },
        { 'Chỉ tiêu': 'Lợi nhuận ròng', 'Giá trị': totalRevenue - totalCost },
        { 'Chỉ tiêu': '', 'Giá trị': '' },
        { 'Chỉ tiêu': 'Phải thu (KH Việt Nam)', 'Giá trị': receivables },
        { 'Chỉ tiêu': 'Phải trả (NCC Australia)', 'Giá trị': payables },
        { 'Chỉ tiêu': '', 'Giá trị': '' },
        { 'Chỉ tiêu': 'Số nhà cung cấp', 'Giá trị': suppliers.length },
        { 'Chỉ tiêu': 'Số khách hàng', 'Giá trị': customers.length },
        { 'Chỉ tiêu': 'Tổng số hợp đồng', 'Giá trị': contracts.length },
        { 'Chỉ tiêu': 'Tổng số giao dịch', 'Giá trị': transactions.length },
      ];
      const wsSummary = XLSX.utils.json_to_sheet(summary);
      wsSummary['!cols'] = [{ wch: 35 }, { wch: 30 }];
      XLSX.utils.book_append_sheet(wb, wsSummary, 'Tóm tắt');

      // Sheet 2: Hợp đồng (with party names, AUD equivalents)
      const statusMap = Object.fromEntries(CONTRACT_STATUSES.map(s => [s.value, s.label]));
      const contractsReport = [...contracts]
        .sort((a, b) => new Date(b.date) - new Date(a.date))
        .map(c => {
          const party = partyMap[c.partyId];
          const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
          const remaining = c.totalAmount - paid;
          return {
            'Số HĐ': c.contractNumber,
            'Loại': c.type === 'purchase' ? 'Mua (từ AU)' : 'Bán (về VN)',
            'Đối tác': party?.name || '—',
            'Ngày ký': c.date,
            'Ngày giao': c.deliveryDate || '',
            'Tiền tệ': c.currency,
            'Giá trị (gốc)': c.totalAmount,
            'Giá trị (AUD)': Math.round(toAUD(c.totalAmount, c.currency, fxRates) * 100) / 100,
            'Giá trị (VND)': Math.round(toAUD(c.totalAmount, c.currency, fxRates) / fxRates.VND),
            'Đã thanh toán (gốc)': paid,
            'Còn lại (gốc)': remaining,
            'Còn lại (AUD)': Math.round(toAUD(remaining, c.currency, fxRates) * 100) / 100,
            'Trạng thái': statusMap[c.status] || c.status,
            'Điều khoản TT': c.paymentTerms || '',
            'Ghi chú': c.notes || '',
          };
        });
      if (contractsReport.length) {
        const wsContracts = XLSX.utils.json_to_sheet(contractsReport);
        wsContracts['!cols'] = [
          { wch: 14 }, { wch: 12 }, { wch: 28 }, { wch: 11 }, { wch: 11 },
          { wch: 8 }, { wch: 16 }, { wch: 14 }, { wch: 18 }, { wch: 16 },
          { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 18 }, { wch: 30 }
        ];
        XLSX.utils.book_append_sheet(wb, wsContracts, 'Hợp đồng');
      }

      // Sheet 3: Giao dịch
      const transactionsReport = [...transactions]
        .sort((a, b) => new Date(b.date) - new Date(a.date))
        .map(t => {
          const party = partyMap[t.partyId];
          const contract = contractMap[t.contractId];
          return {
            'Ngày': t.date,
            'Loại': t.type === 'income' ? 'Thu' : 'Chi',
            'Mô tả': t.description || '',
            'Đối tác': party?.name || '—',
            'Số HĐ': contract?.contractNumber || '',
            'Tiền tệ': t.currency,
            'Số tiền (gốc)': t.amount,
            'Số tiền (AUD)': Math.round(toAUD(t.amount, t.currency, fxRates) * 100) / 100,
            'Số tiền (VND)': Math.round(toAUD(t.amount, t.currency, fxRates) / fxRates.VND),
            'Phương thức': t.paymentMethod || '',
            'Ghi chú': t.notes || '',
          };
        });
      if (transactionsReport.length) {
        const wsTx = XLSX.utils.json_to_sheet(transactionsReport);
        wsTx['!cols'] = [
          { wch: 11 }, { wch: 7 }, { wch: 35 }, { wch: 28 }, { wch: 14 },
          { wch: 8 }, { wch: 16 }, { wch: 14 }, { wch: 18 }, { wch: 14 }, { wch: 30 }
        ];
        XLSX.utils.book_append_sheet(wb, wsTx, 'Giao dịch');
      }

      // Sheet 4: Công nợ
      const receivablesByParty = {};
      const payablesByParty = {};
      contracts.forEach(c => {
        if (c.status === 'cancelled') return;
        const paid = transactions.filter(t => t.contractId === c.id).reduce((s, t) => s + t.amount, 0);
        const remainingAUD = toAUD(c.totalAmount - paid, c.currency, fxRates);
        if (Math.abs(remainingAUD) < 0.01) return;
        const target = c.type === 'sales' ? receivablesByParty : payablesByParty;
        if (!target[c.partyId]) target[c.partyId] = 0;
        target[c.partyId] += remainingAUD;
      });
      const debtRows = [
        { 'Loại': 'PHẢI THU (Khách hàng VN)', 'Đối tác': '', 'Số tiền (AUD)': '', 'Số tiền (VND)': '' },
        ...Object.entries(receivablesByParty).map(([id, amt]) => ({
          'Loại': '',
          'Đối tác': partyMap[id]?.name || '—',
          'Số tiền (AUD)': Math.round(amt * 100) / 100,
          'Số tiền (VND)': Math.round(amt / fxRates.VND),
        })),
        { 'Loại': '', 'Đối tác': 'Tổng phải thu', 'Số tiền (AUD)': Math.round(receivables * 100) / 100, 'Số tiền (VND)': Math.round(receivables / fxRates.VND) },
        { 'Loại': '', 'Đối tác': '', 'Số tiền (AUD)': '', 'Số tiền (VND)': '' },
        { 'Loại': 'PHẢI TRẢ (Nhà cung cấp AU)', 'Đối tác': '', 'Số tiền (AUD)': '', 'Số tiền (VND)': '' },
        ...Object.entries(payablesByParty).map(([id, amt]) => ({
          'Loại': '',
          'Đối tác': partyMap[id]?.name || '—',
          'Số tiền (AUD)': Math.round(amt * 100) / 100,
          'Số tiền (VND)': Math.round(amt / fxRates.VND),
        })),
        { 'Loại': '', 'Đối tác': 'Tổng phải trả', 'Số tiền (AUD)': Math.round(payables * 100) / 100, 'Số tiền (VND)': Math.round(payables / fxRates.VND) },
      ];
      const wsDebt = XLSX.utils.json_to_sheet(debtRows);
      wsDebt['!cols'] = [{ wch: 30 }, { wch: 30 }, { wch: 16 }, { wch: 18 }];
      XLSX.utils.book_append_sheet(wb, wsDebt, 'Công nợ');

      const dateStr = new Date().toISOString().split('T')[0];
      XLSX.writeFile(wb, `apg-baocao-ketoan-${dateStr}.xlsx`);
    } catch (err) {
      alert('Lỗi xuất báo cáo: ' + err.message);
    }
  };

  const navigation = [
    { id: 'dashboard', label: 'Tổng quan', icon: LayoutDashboard },
    { id: 'contracts', label: 'Hợp đồng', icon: FileText },
    { id: 'suppliers', label: 'Nhà cung cấp', icon: Building2 },
    { id: 'customers', label: 'Khách hàng', icon: Users },
    { id: 'transactions', label: 'Dòng tiền', icon: Wallet },
    { id: 'reports', label: 'Báo cáo', icon: BarChart3 },
  ];

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center" style={{ background: '#FAF7F2' }}>
        <div className="text-stone-600">Đang tải...</div>
      </div>
    );
  }

  return (
    <div className="min-h-screen flex" style={{ background: '#FAF7F2', fontFamily: "'Plus Jakarta Sans', system-ui, sans-serif" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,500;9..144,600;9..144,700&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');
        .font-serif { font-family: 'Fraunces', Georgia, serif; font-optical-sizing: auto; letter-spacing: -0.01em; }
        body { background: #FAF7F2; }
      `}</style>

      {/* Sidebar */}
      <aside className="w-60 bg-stone-900 text-stone-100 flex flex-col flex-shrink-0">
        <div className="px-6 py-6 border-b border-stone-800">
          <div className="font-serif text-xl text-amber-50 leading-tight">Australia Pacific</div>
          <div className="text-xs uppercase tracking-widest text-stone-400 mt-0.5">Group · Adelaide</div>
        </div>
        <nav className="flex-1 px-3 py-4">
          {navigation.map(item => {
            const Icon = item.icon;
            const active = view === item.id;
            return (
              <button
                key={item.id}
                onClick={() => setView(item.id)}
                className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-md text-sm transition-all mb-1 ${
                  active
                    ? 'bg-amber-700 text-amber-50 font-medium'
                    : 'text-stone-400 hover:bg-stone-800 hover:text-stone-100'
                }`}
              >
                <Icon size={16} />
                {item.label}
              </button>
            );
          })}
        </nav>
        <div className="px-3 py-3 border-t border-stone-800 space-y-1">
          <div className="px-3 pb-1 text-[10px] uppercase tracking-widest text-stone-500">Báo cáo</div>
          <button
            onClick={handleAccountantReport}
            className="w-full flex items-center gap-3 px-3 py-2 rounded-md text-xs text-stone-300 hover:bg-stone-800 hover:text-amber-100 transition-all"
            title="Xuất báo cáo Excel sạch cho kế toán bên ngoài"
          >
            <FileSpreadsheet size={14} />
            Báo cáo cho kế toán
          </button>
          <div className="px-3 pt-2 pb-1 text-[10px] uppercase tracking-widest text-stone-500">Sao lưu Excel</div>
          <button
            onClick={handleBackup}
            className="w-full flex items-center gap-3 px-3 py-2 rounded-md text-xs text-stone-400 hover:bg-stone-800 hover:text-stone-100 transition-all"
            title="Tải file .xlsx về máy để lưu lên Google Drive"
          >
            <Download size={14} />
            Tải Excel xuống
          </button>
          <label className="w-full flex items-center gap-3 px-3 py-2 rounded-md text-xs text-stone-400 hover:bg-stone-800 hover:text-stone-100 transition-all cursor-pointer">
            <ArrowUpRight size={14} />
            Tải Excel lên
            <input type="file" accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={handleRestore} className="hidden" />
          </label>
          <button
            onClick={() => setShowSettings(true)}
            className="w-full flex items-center gap-3 px-3 py-2 rounded-md text-xs text-stone-400 hover:bg-stone-800 hover:text-stone-100 transition-all mt-2"
          >
            <Settings size={14} />
            Cài đặt tỷ giá
          </button>
        </div>
      </aside>

      {/* Main content */}
      <main className="flex-1 overflow-auto">
        <div className="max-w-7xl mx-auto px-8 py-8">
          {view === 'dashboard' && <Dashboard contracts={contracts} transactions={transactions} suppliers={suppliers} customers={customers} fxRates={fxRates} onNavigate={setView} />}
          {view === 'contracts' && <ContractsView contracts={contracts} setContracts={setContracts} suppliers={suppliers} customers={customers} transactions={transactions} fxRates={fxRates} />}
          {view === 'suppliers' && <PartiesView parties={suppliers} setParties={setSuppliers} type="supplier" contracts={contracts.filter(c => c.type === 'purchase')} transactions={transactions.filter(t => t.type === 'expense')} fxRates={fxRates} />}
          {view === 'customers' && <PartiesView parties={customers} setParties={setCustomers} type="customer" contracts={contracts.filter(c => c.type === 'sales')} transactions={transactions.filter(t => t.type === 'income')} fxRates={fxRates} />}
          {view === 'transactions' && <TransactionsView transactions={transactions} setTransactions={setTransactions} suppliers={suppliers} customers={customers} contracts={contracts} fxRates={fxRates} />}
          {view === 'reports' && <ReportsView contracts={contracts} transactions={transactions} suppliers={suppliers} customers={customers} fxRates={fxRates} />}
        </div>
      </main>

      <SettingsModal open={showSettings} onClose={() => setShowSettings(false)} fxRates={fxRates} setFxRates={setFxRates} />
    </div>
  );
}
