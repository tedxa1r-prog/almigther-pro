
import React, { useState, useMemo, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import { Html5Qrcode } from 'html5-qrcode';
import { 
  INITIAL_ITEMS, 
  INITIAL_WAREHOUSES, 
  INITIAL_INVENTORY, 
  INITIAL_BATCHES, 
  INITIAL_LEDGER,
} from './constants';
import { WMSState, MovementType, Item, Warehouse, LedgerEntry, InventoryCounting, CountingLine } from './types';
import { InventoryService } from './services/InventoryService';

// Localization Dictionary
const translations: any = {
  en: {
    loginTitle: 'WMS Administrator Login',
    username: 'Username',
    password: 'Password',
    loginBtn: 'Sign In to System',
    logout: 'Secure Logout',
    invalidAuth: 'Invalid username or password',
    sessionExpired: 'Session expired due to inactivity',
    dashboard: 'Dashboard',
    items: 'Inventory Status',
    masterData: 'Items Master Data',
    warehouses: 'Warehouses',
    receipt: 'Goods Receipt',
    issue: 'Goods Issue',
    transfer: 'Stock Transfer',
    reports: 'Reporting Center',
    ledger: 'Audit Ledger',
    counting: 'Physical Counting',
    settings: 'System Settings',
    onHand: 'On Hand',
    valuation: 'Valuation',
    itemCode: 'Item Code',
    itemName: 'Item Name',
    barcode: 'Barcode',
    uom: 'UoM',
    actions: 'Actions',
    add: 'Add New Item',
    edit: 'Edit',
    save: 'Save Changes',
    saveDraft: 'Save Draft',
    cancel: 'Cancel',
    success: 'Operation Successful!',
    error: 'Operation failed.',
    lang: 'العربية',
    whs: 'Warehouse',
    qty: 'Quantity',
    selectItem: 'Search and Select Item...',
    selectWhs: 'Select Warehouse',
    stockStatusReport: 'Real-time Stock Levels',
    auditReport: 'General Audit Trail',
    countingReport: 'Physical Count Log',
    settlementReport: 'Financial Adjustments (Settlements)',
    print: 'Print Report',
    export: 'Export Excel',
    exportSql: 'Export SQL Dump',
    exportDraft: 'Export Draft',
    exportDoc: 'Export Doc',
    importExcel: 'Sync (Excel)',
    importCount: 'Import Count (Excel)',
    chooseFile: 'Choose Excel File',
    confirmImport: 'Sync Inventory',
    filterBy: 'Filter By',
    reset: 'Reset',
    startCounting: 'Start New Count',
    expected: 'System Qty',
    counted: 'Physical Count',
    variance: 'Variance',
    postSettlement: 'Post Settlement',
    barcodeSearch: 'Scan or Search...',
    status: 'Status',
    posted: 'Posted (Settled)',
    draft: 'Draft (Saved)',
    match: 'Match',
    over: 'Surplus',
    short: 'Shortage',
    countGuide: 'Columns: ItemCode, CountedQty',
    invalidFile: 'Invalid file format.',
    fiscalYear: 'Fiscal Year',
    selectYear: 'Select Year',
    allYears: 'All Years',
    openCamera: 'Scan with Camera',
    stopCamera: 'Stop Scanner',
    cameraError: 'Camera Access Denied or Error',
    sameWhsError: 'Source and destination warehouses cannot be the same.',
    fromWhs: 'From Warehouse',
    toWhs: 'To Warehouse',
    allItems: 'All Items',
    allWhs: 'All Warehouses',
    openingBalance: 'Opening Balance',
    initialQty: 'Initial Quantity',
    addWhs: 'Add Warehouse',
    siteSettings: 'General Site Settings',
    companyName: 'Company Name',
    siteTitle: 'System Title',
    adminEmail: 'Admin Email',
    currency: 'Default Currency',
    security: 'Security & Password',
    currentPass: 'Current Password',
    newPass: 'New Password',
    confirmPass: 'Confirm New Password',
    passMismatch: 'Passwords do not match',
    incorrectPass: 'Current password is incorrect',
    saveSettings: 'Update System Settings',
    saveSecurity: 'Update Security Credentials',
    logoUrl: 'Logo URL',
    uploadLogo: 'Upload Company Logo',
    reportDate: 'Report Date',
    generatedAt: 'Generated At',
    credits: 'Developed by Al Faris Group',
    copyright: '© 2025 Al Faris Group. All Rights Reserved.'
  },
  ar: {
    loginTitle: 'تسجيل دخول مدير النظام (WMS)',
    username: 'اسم المستخدم',
    password: 'كلمة المرور',
    loginBtn: 'دخول للنظام',
    logout: 'خروج آمن',
    invalidAuth: 'خطأ في اسم المستخدم أو كلمة المرور',
    sessionExpired: 'انتهت الجلسة بسبب الخمول لحماية بياناتك',
    dashboard: 'لوحة التحكم',
    items: 'حالة المخزون',
    masterData: 'بيانات الأصناف',
    warehouses: 'المستودعات',
    receipt: 'إضافة مخزنية',
    issue: 'صرف مخزني',
    transfer: 'تحويل مخزني',
    reports: 'مركز التقارير',
    ledger: 'سجل التدقيق',
    counting: 'الجرد المخزني',
    settings: 'الإعدادات العامة',
    onHand: 'متوفر',
    valuation: 'التقييم',
    itemCode: 'كود الصنف',
    itemName: 'اسم الصنف',
    barcode: 'الباركود',
    uom: 'وحدة القياس',
    actions: 'إجراءات',
    add: 'إضافة صنف جديد',
    edit: 'تعديل',
    save: 'حفظ التغييرات',
    saveDraft: 'حفظ كمسودة',
    cancel: 'إلغاء',
    success: 'تمت العملية بنجاح!',
    error: 'فشلت العملية.',
    lang: 'English',
    whs: 'المستودع',
    qty: 'الكمية',
    selectItem: 'ابحث واختر الصنف...',
    selectWhs: 'اختر المستودع',
    stockStatusReport: 'مستويات المخزون اللحظية',
    auditReport: 'سجل التدقيق العام',
    countingReport: 'سجل الجرد الفعلي',
    settlementReport: 'تقرير التسويات المالية',
    print: 'طباعة التقرير',
    export: 'تصدير إكسل',
    exportSql: 'تصدير SQL كامل',
    exportDraft: 'تصدير المسودة',
    exportDoc: 'تصدير المستند',
    importExcel: 'مزامنة (إكسل)',
    importCount: 'استيراد الجرد (إكسل)',
    chooseFile: 'اختر ملف إكسل',
    confirmImport: 'مزامنة الأرصدة',
    filterBy: 'تصفية حسب',
    reset: 'إعادة تعيين',
    startCounting: 'بدء جرد جديد',
    expected: 'رصيد النظام',
    counted: 'الجرد الفعلي',
    variance: 'الفرق',
    postSettlement: 'اعتماد التسوية',
    barcodeSearch: 'امسح أو ابحث...',
    status: 'الحالة',
    posted: 'معتمد (تمت التسوية)',
    draft: 'مسودة (محفوظ)',
    match: 'مطابق',
    over: 'زيادة',
    short: 'عجز',
    countGuide: 'أعمدة الإكسل: كود الصنف (ItemCode)، الكمية الفعلية (CountedQty)',
    invalidFile: 'تنسيق الملف غير صحيح.',
    fiscalYear: 'السنة المالية',
    selectYear: 'اختر السنة',
    allYears: 'كل السنوات',
    openCamera: 'مسح بالكاميرا',
    stopCamera: 'إيقاف الكاميرا',
    cameraError: 'خطأ في الوصول للكاميرا',
    sameWhsError: 'لا يمكن النقل لنفس المستودع.',
    fromWhs: 'من المستودع',
    toWhs: 'إلى المستودع',
    allItems: 'جميع الأصناف',
    allWhs: 'جميع المستودعات',
    openingBalance: 'رصيد أول المدة',
    initialQty: 'الكمية الافتتاحية',
    addWhs: 'إضافة مستودع',
    siteSettings: 'إعدادات الموقع العامة',
    companyName: 'اسم الشركة',
    siteTitle: 'عنوان النظام',
    adminEmail: 'البريد الإلكتروني للمدير',
    currency: 'العملة الافتراضية',
    security: 'الأمان وكلمة المرور',
    currentPass: 'كلمة المرور الحالية',
    newPass: 'كلمة المرور الجديدة',
    confirmPass: 'تأكيد كلمة المرور الجديدة',
    passMismatch: 'كلمات المرور غير متطابقة',
    incorrectPass: 'كلمة المرور الحالية غير صحيحة',
    saveSettings: 'تحديث إعدادات النظام',
    saveSecurity: 'تحديث بيانات الأمان',
    logoUrl: 'رابط الشعار (URL)',
    uploadLogo: 'تحميل شعار الشركة',
    reportDate: 'تاريخ التقرير',
    generatedAt: 'تاريخ الاستخراج',
    credits: 'تطوير: مجموعة الفارس',
    copyright: '© 2025 مجموعة الفارس. جميع الحقوق محفوظة.'
  }
};

const FISCAL_YEARS = Array.from({ length: 11 }, (_, i) => ({ v: (2020 + i).toString(), l: (2020 + i).toString() }));
const INACTIVITY_TIMEOUT = 15 * 60 * 1000; // 15 minutes

const exportToExcel = (data: any[], filename: string) => {
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Report");
  XLSX.writeFile(wb, `${filename}_${new Date().toISOString().split('T')[0]}.xlsx`);
};

const exportToSql = (state: WMSState) => {
  let sql = `-- WMS ERP Database Dump\n-- Generated on: ${new Date().toLocaleString()}\n-- Company: Al Faris Group\n\n`;
  
  // Table Schemas
  sql += `CREATE TABLE IF NOT EXISTS oitm_items (\n  id VARCHAR(255) PRIMARY KEY,\n  item_code VARCHAR(100) UNIQUE,\n  item_name VARCHAR(255),\n  barcode VARCHAR(100),\n  uom VARCHAR(50),\n  man_batch_num BOOLEAN\n);\n\n`;
  sql += `CREATE TABLE IF NOT EXISTS owhs_warehouses (\n  whs_code VARCHAR(100) PRIMARY KEY,\n  whs_name VARCHAR(255),\n  location VARCHAR(255)\n);\n\n`;
  sql += `CREATE TABLE IF NOT EXISTS oitw_item_warehouse (\n  item_code VARCHAR(100),\n  whs_code VARCHAR(100),\n  on_hand DECIMAL(18, 4),\n  PRIMARY KEY (item_code, whs_code)\n);\n\n`;
  sql += `CREATE TABLE IF NOT EXISTS oinm_ledger (\n  trans_num INT PRIMARY KEY,\n  doc_type VARCHAR(20),\n  item_code VARCHAR(100),\n  whs_code VARCHAR(100),\n  quantity DECIMAL(18, 4),\n  balance_after DECIMAL(18, 4),\n  create_date TIMESTAMP\n);\n\n`;

  // Data: Items
  sql += `-- Dumping Data: oitm_items\n`;
  state.items.forEach(i => {
    sql += `INSERT INTO oitm_items (id, item_code, item_name, barcode, uom, man_batch_num) VALUES ('${i.id}', '${i.itemCode}', '${i.itemName.replace(/'/g, "''")}', '${i.barcode || ''}', '${i.uom}', ${i.manBatchNum});\n`;
  });

  // Data: Warehouses
  sql += `\n-- Dumping Data: owhs_warehouses\n`;
  state.warehouses.forEach(w => {
    sql += `INSERT INTO owhs_warehouses (whs_code, whs_name, location) VALUES ('${w.whsCode}', '${w.whsName.replace(/'/g, "''")}', '${w.location.replace(/'/g, "''")}');\n`;
  });

  // Data: Inventory
  sql += `\n-- Dumping Data: oitw_item_warehouse\n`;
  state.inventory.forEach(inv => {
    sql += `INSERT INTO oitw_item_warehouse (item_code, whs_code, on_hand) VALUES ('${inv.itemCode}', '${inv.whsCode}', ${inv.onHand});\n`;
  });

  // Data: Ledger
  sql += `\n-- Dumping Data: oinm_ledger\n`;
  state.ledger.forEach(l => {
    sql += `INSERT INTO oinm_ledger (trans_num, doc_type, item_code, whs_code, quantity, balance_after, create_date) VALUES (${l.transNum}, '${l.docType}', '${l.itemCode}', '${l.whsCode}', ${l.quantity}, ${l.balanceAfter}, '${l.createDate}');\n`;
  });

  const blob = new Blob([sql], { type: 'text/sql' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `wms_dump_${new Date().toISOString().split('T')[0]}.sql`;
  link.click();
  URL.revokeObjectURL(url);
};

// --- Reusable UI Components ---

const NavItemComponent = ({ icon, label, active, onClick, color }: any) => (
  <button
    onClick={onClick}
    className={`w-full flex items-center gap-3 px-4 py-3 rounded-xl transition-all border-0 cursor-pointer text-sm font-bold ${
      active ? 'bg-blue-600 text-white shadow-lg' : 'text-slate-400 hover:bg-slate-800 hover:text-white'
    } ${color || ''}`}
  >
    <i className={`fa-solid fa-${icon} w-5`}></i>
    <span>{label}</span>
  </button>
);

const FormInputComponent = ({ label, type = 'text', value, onChange, disabled, placeholder }: any) => (
  <div className="space-y-2">
    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest">{label}</label>
    <input
      type={type}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      disabled={disabled}
      placeholder={placeholder}
      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-xl outline-none font-bold text-slate-700 shadow-sm focus:border-blue-500 focus:bg-white transition-all disabled:opacity-50"
    />
  </div>
);

const FormSelectComponent = ({ label, value, onChange, options, placeholder }: any) => (
  <div className="space-y-2">
    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest">{label}</label>
    <select
      value={value}
      onChange={(e) => onChange(e.target.value)}
      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-xl outline-none font-bold text-slate-700 shadow-sm focus:border-blue-500 focus:bg-white transition-all appearance-none cursor-pointer"
    >
      <option value="">{placeholder}</option>
      {options.map((opt: any) => (
        <option key={opt.v} value={opt.v}>{opt.l}</option>
      ))}
    </select>
  </div>
);

const NotificationComponent = ({ type, message }: { type: 'success' | 'error'; message: string }) => (
  <div className={`fixed top-20 right-8 z-[100] p-4 rounded-2xl shadow-2xl flex items-center gap-4 animate-slide-in border ${
    type === 'success' ? 'bg-emerald-50 text-emerald-700 border-emerald-100' : 'bg-rose-50 text-rose-700 border-rose-100'
  }`}>
    <div className={`w-8 h-8 rounded-full flex items-center justify-center ${
      type === 'success' ? 'bg-emerald-500 text-white' : 'bg-rose-500 text-white'
    }`}>
      <i className={`fa-solid ${type === 'success' ? 'fa-check' : 'fa-xmark'}`}></i>
    </div>
    <span className="font-bold text-sm uppercase tracking-tight">{message}</span>
  </div>
);

const ModalComponent = ({ title, children, onClose }: any) => (
  <div className="fixed inset-0 z-50 flex items-center justify-center p-6 bg-slate-900/60 backdrop-blur-sm animate-fade-in">
    <div className="bg-white w-full max-w-xl rounded-3xl shadow-2xl overflow-hidden border border-slate-200">
      <div className="p-6 border-b border-slate-100 flex items-center justify-between">
        <h3 className="text-lg font-black text-slate-800 uppercase tracking-tighter">{title}</h3>
        <button onClick={onClose} className="w-8 h-8 rounded-full hover:bg-slate-100 text-slate-400 border-0 cursor-pointer transition-all">
          <i className="fa-solid fa-xmark"></i>
        </button>
      </div>
      <div className="p-8">{children}</div>
    </div>
  </div>
);

// --- Settings Module Component ---
const SettingsModule = ({ t, onNotify, settings, onUpdateSettings }: any) => {
  const [security, setSecurity] = useState({ current: '', new: '', confirm: '' });

  const handleSaveGeneral = (e: React.FormEvent) => {
    e.preventDefault();
    onUpdateSettings(settings);
    onNotify('success', t('success'));
  };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        onUpdateSettings({ ...settings, logoUrl: reader.result as string });
      };
      reader.readAsDataURL(file);
    }
  };

  const handleSaveSecurity = (e: React.FormEvent) => {
    e.preventDefault();
    const currentStored = localStorage.getItem('erp_admin_pass') || 'admin123';
    if (security.current !== currentStored) return onNotify('error', t('incorrectPass'));
    if (security.new !== security.confirm) return onNotify('error', t('passMismatch'));
    localStorage.setItem('erp_admin_pass', security.new);
    onNotify('success', t('success'));
    setSecurity({ current: '', new: '', confirm: '' });
  };

  return (
    <div className="max-w-4xl mx-auto space-y-8 animate-fade-in">
      <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-xl space-y-6">
        <div className="flex items-center gap-4 mb-4">
          <div className="bg-blue-600 w-12 h-12 rounded-2xl flex items-center justify-center text-white text-xl">
            <i className="fa-solid fa-gears"></i>
          </div>
          <h2 className="text-2xl font-black text-slate-800 uppercase tracking-tighter">{t('siteSettings')}</h2>
        </div>
        <form onSubmit={handleSaveGeneral} className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <FormInputComponent label={t('companyName')} value={settings.companyName} onChange={(v:any) => onUpdateSettings({...settings, companyName: v})} />
          <FormInputComponent label={t('siteTitle')} value={settings.siteTitle} onChange={(v:any) => onUpdateSettings({...settings, siteTitle: v})} />
          
          <div className="md:col-span-2 space-y-4">
            <div className="p-4 bg-slate-50 border border-slate-200 rounded-2xl flex items-center gap-6">
               <div className="w-24 h-24 bg-white rounded-xl border-2 border-dashed border-slate-200 flex items-center justify-center overflow-hidden">
                  {settings.logoUrl ? (
                    <img src={settings.logoUrl} alt="Logo" className="w-full h-full object-contain" />
                  ) : (
                    <i className="fa-solid fa-image text-slate-300 text-3xl"></i>
                  )}
               </div>
               <div className="flex-grow space-y-2">
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest">{t('uploadLogo')}</label>
                  <input type="file" accept="image/*" onChange={handleLogoUpload} className="block w-full text-xs text-slate-500 file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-xs file:font-black file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100 cursor-pointer" />
               </div>
            </div>
            <FormInputComponent label={t('logoUrl')} value={settings.logoUrl} onChange={(v:any) => onUpdateSettings({...settings, logoUrl: v})} placeholder="Image URL..." />
          </div>

          <FormInputComponent label={t('currency')} value={settings.currency} onChange={(v:any) => onUpdateSettings({...settings, currency: v})} />
          <FormInputComponent label={t('adminEmail')} value={settings.adminEmail} onChange={(v:any) => onUpdateSettings({...settings, adminEmail: v})} />
          <div className="md:col-span-2">
            <button type="submit" className="w-full bg-blue-600 text-white py-4 rounded-xl font-bold shadow-lg border-0 cursor-pointer transition-all hover:bg-blue-700">
              {t('saveSettings')}
            </button>
          </div>
        </form>
      </div>

      <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-xl space-y-6">
        <div className="flex items-center gap-4 mb-4">
          <div className="bg-rose-600 w-12 h-12 rounded-2xl flex items-center justify-center text-white text-xl">
            <i className="fa-solid fa-shield-halved"></i>
          </div>
          <h2 className="text-2xl font-black text-slate-800 uppercase tracking-tighter">{t('security')}</h2>
        </div>
        <form onSubmit={handleSaveSecurity} className="space-y-6">
          <FormInputComponent label={t('currentPass')} type="password" value={security.current} onChange={(v:any) => setSecurity({...security, current: v})} />
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            <FormInputComponent label={t('newPass')} type="password" value={security.new} onChange={(v:any) => setSecurity({...security, new: v})} />
            <FormInputComponent label={t('confirmPass')} type="password" value={security.confirm} onChange={(v:any) => setSecurity({...security, confirm: v})} />
          </div>
          <button type="submit" className="w-full bg-rose-600 text-white py-4 rounded-xl font-bold shadow-lg border-0 cursor-pointer transition-all hover:bg-rose-700">
            {t('saveSecurity')}
          </button>
        </form>
      </div>
    </div>
  );
};

// --- Authentication Components ---
const LoginPage = ({ onLogin, t, settings }: any) => {
  const [user, setUser] = useState('');
  const [pass, setPass] = useState('');
  const [err, setErr] = useState('');

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const storedPass = localStorage.getItem('erp_admin_pass') || 'admin123';
    if (user === 'admin' && pass === storedPass) onLogin();
    else setErr(t('invalidAuth'));
  };

  return (
    <div className="min-h-screen bg-slate-900 flex flex-col items-center justify-center p-6 bg-[url('https://www.transparenttextures.com/patterns/cubes.png')]">
      <div className="max-w-md w-full bg-white rounded-3xl shadow-2xl overflow-hidden animate-fade-in border border-slate-200">
        <div className="bg-blue-600 p-10 text-center text-white">
          <div className="bg-white/20 w-20 h-20 rounded-2xl flex items-center justify-center mx-auto mb-6 backdrop-blur-md shadow-xl border border-white/30 overflow-hidden">
            {settings.logoUrl ? <img src={settings.logoUrl} alt="Logo" className="w-full h-full object-contain" /> : <i className="fa-solid fa-lock-open text-4xl"></i>}
          </div>
          <h1 className="text-2xl font-black uppercase tracking-tighter">{settings.siteTitle}</h1>
          <p className="text-blue-100 text-[10px] mt-2 font-bold tracking-[0.2em] uppercase">{settings.companyName}</p>
        </div>
        <form onSubmit={handleSubmit} className="p-10 space-y-6">
          {err && <div className="bg-rose-50 text-rose-600 p-4 rounded-xl text-xs font-bold border border-rose-100 flex items-center gap-3 animate-fade-in"><i className="fa-solid fa-triangle-exclamation"></i> {err}</div>}
          <div className="space-y-4">
            <FormInputComponent label={t('username')} value={user} onChange={setUser} placeholder="admin" />
            <FormInputComponent label={t('password')} type="password" value={pass} onChange={setPass} placeholder="••••••••" />
          </div>
          <button type="submit" className="w-full bg-blue-600 hover:bg-blue-700 text-white py-4 rounded-2xl font-black text-sm shadow-xl transition-all uppercase tracking-widest border-0 cursor-pointer">{t('loginBtn')}</button>
        </form>
      </div>
      <div className="mt-8 text-center"><p className="text-white/40 font-black text-[10px] uppercase tracking-[0.3em] mb-1">{t('credits')}</p></div>
    </div>
  );
};

// --- Autocomplete ---
const Autocomplete = ({ label, items, value, onChange, placeholder, t }: any) => {
  const [query, setQuery] = useState('');
  const [isOpen, setIsOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const selectedItem = items.find((i: any) => i.itemCode === value);
    if (selectedItem) setQuery(selectedItem.itemCode + ' - ' + selectedItem.itemName);
    else if (!value) setQuery('');
  }, [value, items]);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) setIsOpen(false);
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const filteredItems = useMemo(() => {
    if (!query || value) return items.slice(0, 10);
    const lowQuery = query.toLowerCase();
    return items.filter((i: any) => i.itemCode.toLowerCase().includes(lowQuery) || i.itemName.toLowerCase().includes(lowQuery)).slice(0, 10);
  }, [query, items, value]);

  return (
    <div className="relative flex-grow" ref={containerRef}>
      <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">{label}</label>
      <input type="text" value={query} onChange={(e) => { setQuery(e.target.value); if (value) onChange(''); setIsOpen(true); }} onFocus={() => setIsOpen(true)} placeholder={placeholder} className="w-full p-4 bg-slate-50 border border-slate-200 rounded-xl outline-none font-bold text-slate-700 shadow-sm focus:border-blue-500 focus:bg-white transition-all" />
      {isOpen && filteredItems.length > 0 && (
        <div className="absolute z-50 mt-2 w-full bg-white border border-slate-200 rounded-xl shadow-2xl max-h-60 overflow-y-auto animate-fade-in">
          {filteredItems.map((item: any) => (
            <div key={item.id} onClick={() => { onChange(item.itemCode); setQuery(item.itemCode + ' - ' + item.itemName); setIsOpen(false); }} className="p-4 hover:bg-slate-50 cursor-pointer border-b border-slate-50 last:border-0">
              <div className="font-bold text-slate-800">{item.itemCode} - {item.itemName}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

// --- Mobile Scanner ---
const MobileScanner = ({ onScan, onClose, t }: any) => {
  const scannerRef = useRef<Html5Qrcode | null>(null);
  useEffect(() => {
    scannerRef.current = new Html5Qrcode("scanner-region");
    scannerRef.current.start({ facingMode: "environment" }, { fps: 10, qrbox: { width: 250, height: 150 } }, (decodedText) => onScan(decodedText), () => {}).catch(console.error);
    return () => { if (scannerRef.current && scannerRef.current.isScanning) scannerRef.current.stop().catch(console.error); };
  }, []);
  return (
    <div className="fixed inset-0 z-[60] bg-black flex flex-col items-center justify-center">
      <div id="scanner-region" className="w-full h-full max-w-md"></div>
      <button onClick={onClose} className="absolute bottom-10 bg-white text-slate-900 px-8 py-4 rounded-full font-bold shadow-2xl uppercase tracking-widest border-0 cursor-pointer">{t('stopCamera')}</button>
    </div>
  );
};

// --- Dashboard Modules ---
const StatCard = ({ icon, label, value, color }: any) => (
  <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm flex items-center gap-6">
    <div className={`${color} w-14 h-14 rounded-2xl flex items-center justify-center text-white text-2xl shadow-lg shadow-slate-200`}>
      <i className={`fa-solid fa-${icon}`}></i>
    </div>
    <div>
      <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{label}</p>
      <p className="text-2xl font-black text-slate-800 tracking-tighter">{value}</p>
    </div>
  </div>
);

const DashboardModule = ({ state, t }: any) => {
  const totalItems = state.items.length;
  const totalWhs = state.warehouses.length;
  const totalStock = state.inventory.reduce((acc: number, inv: any) => acc + inv.onHand, 0);
  return (
    <div className="space-y-8">
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <StatCard icon="box" label={t('items')} value={totalItems} color="bg-blue-500" />
        <StatCard icon="warehouse" label={t('warehouses')} value={totalWhs} color="bg-amber-500" />
        <StatCard icon="cubes" label={t('onHand')} value={totalStock} color="bg-emerald-500" />
      </div>
      <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
        <h3 className="text-xl font-black text-slate-800 uppercase tracking-tighter mb-6">{t('valuation')}</h3>
        <div className="h-64 flex items-center justify-center bg-slate-50 rounded-2xl border border-dashed border-slate-200 text-slate-400 font-bold italic">[Stock Valuation Chart Placeholder]</div>
      </div>
    </div>
  );
};

// --- Inventory Modules ---
const InventoryDataModule = ({ state, t }: any) => (
  <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
    <table className="w-full text-left rtl:text-right">
      <thead className="bg-slate-50 border-b text-[10px] font-black text-slate-500 uppercase tracking-widest">
        <tr><th className="px-6 py-4">{t('itemCode')}</th><th className="px-6 py-4">{t('itemName')}</th><th className="px-6 py-4">{t('whs')}</th><th className="px-6 py-4 text-center">{t('onHand')}</th></tr>
      </thead>
      <tbody className="divide-y divide-slate-100 text-sm">
        {state.inventory.map((inv: any, i: number) => (
          <tr key={i} className="hover:bg-slate-50 transition-all">
            <td className="px-6 py-4 font-bold">{inv.itemCode}</td>
            <td className="px-6 py-4 font-medium text-slate-600">{state.items.find((it: any) => it.itemCode === inv.itemCode)?.itemName || '---'}</td>
            <td className="px-6 py-4 font-bold text-slate-400">{inv.whsCode}</td>
            <td className="px-6 py-4 text-center font-black text-blue-600">{inv.onHand}</td>
          </tr>
        ))}
      </tbody>
    </table>
  </div>
);

const ItemsMasterModule = ({ state, t, onOpenModal }: any) => (
  <div className="space-y-6">
    <div className="flex justify-between items-center bg-white p-4 rounded-2xl border border-slate-200">
      <button onClick={() => onOpenModal()} className="px-6 py-2 bg-blue-600 text-white rounded-xl font-bold text-xs shadow-lg border-0 cursor-pointer"><i className="fa-solid fa-plus mr-2"></i> {t('add')}</button>
    </div>
    <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
      <table className="w-full text-left rtl:text-right">
        <thead className="bg-slate-50 border-b text-[10px] font-black text-slate-500 uppercase tracking-widest">
          <tr><th className="px-6 py-4">{t('itemCode')}</th><th className="px-6 py-4">{t('itemName')}</th><th className="px-6 py-4">{t('barcode')}</th><th className="px-6 py-4">{t('uom')}</th><th className="px-6 py-4 text-right">{t('actions')}</th></tr>
        </thead>
        <tbody className="divide-y divide-slate-100 text-sm">
          {state.items.map((item: any, i: number) => (
            <tr key={i} className="hover:bg-slate-50 transition-all">
              <td className="px-6 py-4 font-bold">{item.itemCode}</td>
              <td className="px-6 py-4 font-medium text-slate-600">{item.itemName}</td>
              <td className="px-6 py-4 text-slate-400">{item.barcode || '---'}</td>
              <td className="px-6 py-4 text-slate-400 uppercase font-bold">{item.uom}</td>
              <td className="px-6 py-4 text-right">
                <button onClick={() => onOpenModal(item)} className="p-2 text-blue-600 hover:bg-blue-50 rounded-lg border-0 bg-transparent cursor-pointer"><i className="fa-solid fa-pen-to-square"></i></button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  </div>
);

const StockFormModule = ({ title, state, t, color, onSubmit }: any) => {
  const [form, setForm] = useState({ itemCode: '', whsCode: '', quantity: 0 });
  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!form.itemCode || !form.whsCode || form.quantity <= 0) return;
    onSubmit(form);
    setForm({ itemCode: '', whsCode: '', quantity: 0 });
  };
  return (
    <div className="max-w-xl mx-auto bg-white p-8 rounded-3xl border border-slate-200 shadow-xl space-y-6">
      <div className="text-center"><h2 className="text-2xl font-black text-slate-800 uppercase tracking-tighter">{title}</h2></div>
      <form onSubmit={handleSubmit} className="space-y-6">
        <Autocomplete label={t('itemCode')} items={state.items} value={form.itemCode} onChange={(v:any) => setForm({...form, itemCode: v})} placeholder={t('selectItem')} t={t} />
        <FormSelectComponent label={t('whs')} value={form.whsCode} onChange={(v:any) => setForm({...form, whsCode: v})} options={state.warehouses.map((w:any) => ({ v: w.whsCode, l: w.whsName }))} placeholder={t('selectWhs')} />
        <FormInputComponent label={t('qty')} type="number" value={form.quantity} onChange={(v:any) => setForm({...form, quantity: Number(v)})} />
        <button type="submit" className={`w-full ${color === 'emerald' ? 'bg-emerald-600' : 'bg-rose-600'} text-white py-4 rounded-xl font-bold shadow-lg border-0 cursor-pointer`}>{t('save')}</button>
      </form>
    </div>
  );
};

// --- Reports Center ---
const ReportsCenterModule = ({ state, t, settings }: any) => {
  const [reportType, setReportType] = useState<'status' | 'audit' | 'counting' | 'settlement'>('status');
  const [filters, setFilters] = useState({ itemCode: '', whsCode: '', fiscalYear: '' });

  const filteredData = useMemo(() => {
    const f = (val: any) => {
       if (filters.whsCode && val.whsCode !== filters.whsCode) return false;
       if (filters.itemCode && val.itemCode !== filters.itemCode) return false;
       if (filters.fiscalYear && val.fiscalYear?.toString() !== filters.fiscalYear) return false;
       return true;
    };
    if (reportType === 'status') return state.inventory.filter(f);
    if (reportType === 'audit') return state.ledger.filter((l:any) => !l.baseEntry).filter(f);
    return [];
  }, [state, reportType, filters]);

  return (
    <div className="space-y-6">
      <div className="hidden print:flex flex-col border-b-2 border-slate-900 pb-6 mb-8 gap-4">
        <div className="flex justify-between items-start">
           <div className="flex items-center gap-4">
              {settings.logoUrl ? <img src={settings.logoUrl} alt="Logo" className="w-16 h-16 object-contain" /> : <div className="w-16 h-16 bg-blue-600 rounded-xl flex items-center justify-center text-white text-3xl"><i className="fa-solid fa-warehouse"></i></div>}
              <div><h2 className="text-2xl font-black text-slate-900 uppercase tracking-tighter">{settings.companyName}</h2><p className="text-xs font-bold text-slate-500 uppercase tracking-widest">{settings.siteTitle}</p></div>
           </div>
           <div className="text-right"><h1 className="text-xl font-black text-blue-600 uppercase tracking-tighter mb-1">{t(`${reportType}Report`)}</h1><p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">{t('generatedAt')}: {new Date().toLocaleString()}</p></div>
        </div>
      </div>

      <div className="flex justify-between items-center bg-white p-4 rounded-2xl border border-slate-200 print:hidden flex-wrap gap-4">
        <div className="flex bg-slate-100 p-1 rounded-xl overflow-x-auto scrollbar-hide">
           {['status', 'audit', 'counting', 'settlement'].map(rt => (
             <button key={rt} onClick={() => setReportType(rt as any)} className={`px-4 py-2 rounded-lg text-xs font-bold transition-all border-0 cursor-pointer whitespace-nowrap ${reportType === rt ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500'}`}>{t(`${rt}Report`)}</button>
           ))}
        </div>
        <div className="flex gap-2">
           <button onClick={() => exportToExcel(filteredData, `Report_${reportType}`)} className="px-6 py-2 bg-emerald-50 text-emerald-700 rounded-xl font-bold text-xs border border-emerald-100 cursor-pointer flex items-center gap-2"><i className="fa-solid fa-file-excel"></i> {t('export')}</button>
           <button onClick={() => exportToSql(state)} className="px-6 py-2 bg-amber-50 text-amber-700 rounded-xl font-bold text-xs border border-amber-100 cursor-pointer flex items-center gap-2"><i className="fa-solid fa-database"></i> {t('exportSql')}</button>
           <button onClick={() => window.print()} className="px-6 py-2 bg-slate-900 text-white rounded-xl font-bold text-xs cursor-pointer border-0 flex items-center gap-2"><i className="fa-solid fa-print"></i> {t('print')}</button>
        </div>
      </div>

      <div className="bg-white p-6 rounded-2xl border border-slate-200 print:hidden grid grid-cols-1 md:grid-cols-4 gap-4 items-end">
         <Autocomplete label={t('itemCode')} items={state.items} value={filters.itemCode} onChange={(v:any)=>setFilters({...filters, itemCode:v})} placeholder={t('allItems')} t={t} />
         <FormSelectComponent label={t('whs')} value={filters.whsCode} onChange={(v:any)=>setFilters({...filters, whsCode:v})} options={state.warehouses.map((w:any)=>({v:w.whsCode,l:w.whsName}))} placeholder={t('allWhs')} />
         <button onClick={() => setFilters({itemCode:'', whsCode:'', fiscalYear:''})} className="px-6 py-4 bg-slate-100 text-slate-600 rounded-xl font-bold text-xs border-0 cursor-pointer hover:bg-slate-200 transition-all flex items-center gap-2"><i className="fa-solid fa-rotate-left"></i> {t('reset')}</button>
      </div>

      <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
         <div className="p-4 bg-slate-50 border-b border-slate-100 flex justify-between items-center print:bg-white print:border-slate-900">
            <h3 className="text-xs font-black text-slate-500 uppercase tracking-widest print:text-slate-900">{t(`${reportType}Report`)}</h3>
            <span className="text-[10px] font-bold text-slate-400 print:text-slate-900">{filteredData.length} records • Currency: {settings.currency}</span>
         </div>
         <div className="overflow-x-auto">
           <table className="w-full text-left rtl:text-right">
              <thead className="bg-slate-50 border-b text-[10px] font-black text-slate-500 uppercase tracking-widest print:bg-white print:border-b-2 print:border-slate-900">
                 <tr><th className="px-6 py-4">{t('itemCode')}</th><th className="px-6 py-4">{t('whs')}</th><th className="px-6 py-4 text-center">{t('onHand')}</th></tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm print:divide-slate-900">
                 {filteredData.map((d:any, i:number) => (
                    <tr key={i} className="hover:bg-slate-50 transition-all">
                       <td className="px-6 py-4 font-bold">{d.itemCode}</td><td className="px-6 py-4 font-bold text-slate-400">{d.whsCode}</td><td className="px-6 py-4 text-center font-black text-blue-600">{d.onHand || d.quantity}</td>
                    </tr>
                 ))}
              </tbody>
           </table>
        </div>
      </div>
    </div>
  );
};

// --- App Main ---
const App: React.FC = () => {
  const [lang, setLang] = useState<'en' | 'ar'>('ar');
  const t = (key: string) => translations[lang][key] || key;

  const [siteSettings, setSiteSettings] = useState(() => {
    const saved = localStorage.getItem('erp_settings');
    return saved ? JSON.parse(saved) : { companyName: 'Al Faris Group', siteTitle: 'SAP WMS Pro', adminEmail: 'admin@alfaris.com', currency: 'SAR', logoUrl: '' };
  });

  const handleUpdateSettings = (newSettings: any) => { setSiteSettings(newSettings); localStorage.setItem('erp_settings', JSON.stringify(newSettings)); };

  const [isLoggedIn, setIsLoggedIn] = useState<boolean>(() => sessionStorage.getItem('erp_auth_token') === 'active');
  const [state, setState] = useState<WMSState>({ items: INITIAL_ITEMS, warehouses: INITIAL_WAREHOUSES, inventory: INITIAL_INVENTORY, batches: INITIAL_BATCHES, ledger: INITIAL_LEDGER, transfers: [], inventoryCounts: [] });
  const [activeTab, setActiveTab] = useState<string>('dashboard');
  const [notification, setNotification] = useState<{ type: 'success' | 'error'; message: string } | null>(null);

  const inventoryService = useMemo(() => new InventoryService(state, setState), [state]);
  const showNotification = (type: 'success' | 'error', message: string) => { setNotification({ type, message }); setTimeout(() => setNotification(null), 3000); };

  const [isItemModalOpen, setIsItemModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<Item | null>(null);
  const [itemForm, setItemForm] = useState({ itemCode: '', itemName: '', barcode: '', uom: 'pcs', manBatchNum: true, isFrozen: false, initialQty: 0, targetWhs: '' });

  const handleSaveItem = () => {
    if (!itemForm.itemCode || !itemForm.itemName) return showNotification('error', 'Fields missing');
    let newState = { ...state };
    if (editingItem) {
      const idx = newState.items.findIndex(i => i.id === editingItem.id);
      if (idx > -1) newState.items[idx] = { ...editingItem, ...itemForm };
    } else {
      if (newState.items.some(i => i.itemCode === itemForm.itemCode)) return showNotification('error', 'Code exists');
      newState.items.push({ id: Date.now().toString(), ...itemForm });
    }
    setState(newState); setIsItemModalOpen(false); showNotification('success', t('success'));
  };

  if (!isLoggedIn) return <LoginPage onLogin={() => { sessionStorage.setItem('erp_auth_token', 'active'); setIsLoggedIn(true); }} t={t} settings={siteSettings} />;

  return (
    <div className="flex min-h-screen bg-slate-50" dir={lang === 'ar' ? 'rtl' : 'ltr'}>
      <aside className="w-64 bg-slate-900 text-white flex-shrink-0 print:hidden flex flex-col">
        <div className="p-6 border-b border-slate-800 flex items-center gap-3">
          <div className="bg-blue-600 p-2 rounded-lg shadow-lg overflow-hidden flex items-center justify-center w-10 h-10">{siteSettings.logoUrl ? <img src={siteSettings.logoUrl} alt="Logo" className="w-full h-full object-contain" /> : <i className="fa-solid fa-warehouse text-xl"></i>}</div>
          <span className="font-bold text-lg tracking-tight truncate">{siteSettings.siteTitle}</span>
        </div>
        <nav className="mt-6 px-3 space-y-1 flex-grow overflow-y-auto scrollbar-hide">
          <NavItemComponent icon="chart-line" label={t('dashboard')} active={activeTab === 'dashboard'} onClick={() => setActiveTab('dashboard')} />
          <NavItemComponent icon="boxes-stacked" label={t('items')} active={activeTab === 'items'} onClick={() => setActiveTab('items')} />
          <NavItemComponent icon="folder-tree" label={t('masterData')} active={activeTab === 'masterData'} onClick={() => setActiveTab('masterData')} />
          <NavItemComponent icon="circle-plus" label={t('receipt')} active={activeTab === 'receipt'} onClick={() => setActiveTab('receipt')} color="text-emerald-400" />
          <NavItemComponent icon="circle-minus" label={t('issue')} active={activeTab === 'issue'} onClick={() => setActiveTab('issue')} color="text-rose-400" />
          <NavItemComponent icon="file-invoice-dollar" label={t('reports')} active={activeTab === 'reports'} onClick={() => setActiveTab('reports')} color="text-amber-400" />
          <NavItemComponent icon="sliders" label={t('settings')} active={activeTab === 'settings'} onClick={() => setActiveTab('settings')} />
        </nav>
        <div className="p-4 border-t border-slate-800 text-center"><p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">{t('credits')}</p></div>
      </aside>

      <main className="flex-grow overflow-y-auto flex flex-col relative">
        <header className="bg-white h-16 border-b flex items-center justify-between px-8 sticky top-0 z-10 shadow-sm print:hidden">
          <div className="flex items-center gap-4"><h1 className="text-xl font-bold text-slate-700 uppercase tracking-tighter">{t(activeTab)}</h1><div className="hidden md:flex bg-slate-100 px-3 py-1 rounded-full text-[10px] font-black text-slate-400 border border-slate-200">{siteSettings.companyName.toUpperCase()}</div></div>
          <button onClick={() => setLang(lang === 'en' ? 'ar' : 'en')} className="px-4 py-1.5 bg-slate-100 hover:bg-slate-200 rounded-full text-xs font-bold border border-slate-200 cursor-pointer">{t('lang')}</button>
        </header>

        <div className="p-8 max-w-7xl mx-auto w-full animate-fade-in print:p-0">
          {notification && <NotificationComponent type={notification.type} message={notification.message} />}
          {activeTab === 'dashboard' && <DashboardModule state={state} t={t} />}
          {activeTab === 'items' && <InventoryDataModule state={state} t={t} />}
          {activeTab === 'masterData' && <ItemsMasterModule state={state} t={t} onOpenModal={(i?: Item) => { if(i) { setEditingItem(i); setItemForm({itemCode: i.itemCode, itemName: i.itemName, barcode: i.barcode || '', uom: i.uom, manBatchNum: i.manBatchNum, isFrozen: !!i.isFrozen, initialQty: 0, targetWhs: ''}); } else { setEditingItem(null); setItemForm({itemCode: '', itemName: '', barcode: '', uom: 'pcs', manBatchNum: true, isFrozen: false, initialQty: 0, targetWhs: state.warehouses[0]?.whsCode || ''}); } setIsItemModalOpen(true); }} />}
          {activeTab === 'receipt' && <StockFormModule title={t('receipt')} state={state} t={t} color="emerald" onSubmit={(d: any) => { inventoryService.goodsReceipt(d.whsCode, { lineNum: 1, ...d }); showNotification('success', t('success')); }} />}
          {activeTab === 'issue' && <StockFormModule title={t('issue')} state={state} t={t} color="rose" onSubmit={(d: any) => { const r = inventoryService.goodsIssue(d.whsCode, { lineNum: 1, ...d }); if(r.success) showNotification('success', t('success')); else showNotification('error', r.error || t('error')); }} />}
          {activeTab === 'reports' && <ReportsCenterModule state={state} t={t} settings={siteSettings} />}
          {activeTab === 'settings' && <SettingsModule t={t} onNotify={showNotification} lang={lang} settings={siteSettings} onUpdateSettings={handleUpdateSettings} />}
        </div>
      </main>

      {isItemModalOpen && (
        <ModalComponent title={editingItem ? t('edit') : t('add')} onClose={() => setIsItemModalOpen(false)}>
           <div className="space-y-4">
              <FormInputComponent label={t('itemCode')} value={itemForm.itemCode} onChange={(v:any) => setItemForm({...itemForm, itemCode: v})} disabled={!!editingItem} />
              <FormInputComponent label={t('itemName')} value={itemForm.itemName} onChange={(v:any) => setItemForm({...itemForm, itemName: v})} />
              <button onClick={handleSaveItem} className="w-full bg-indigo-600 text-white py-3 rounded-xl font-bold mt-4 shadow-lg">{t('save')}</button>
           </div>
        </ModalComponent>
      )}
    </div>
  );
};

export default App;
