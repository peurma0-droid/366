import React, { useDeferredValue, useEffect, useMemo, useRef, useState, useTransition } from 'react';
import {
  Bell,
  Building2,
  Calendar,
  CheckSquare,
  DatabaseBackup,
  Download,
  FileSpreadsheet,
  FileText,
  ImagePlus,
  Mail,
  MapPin,
  MessageCircle,
  Phone,
  Plus,
  Printer,
  Receipt,
  Search,
  Send,
  Settings,
  ShoppingCart,
  Star,
  QrCode,
  Square,
  Trash2,
  Upload,
  Users,
  Wrench,
  XCircle,
  Sun,
  Moon,
  Monitor,
} from 'lucide-react';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import QRCode from 'qrcode';
import * as XLSX from 'xlsx';
import { Customer, ServiceType, TabType } from './types';
import {
  downloadExcelTemplate,
  downloadHomeExcelTemplate,
  exportBackup,
  exportToExcel,
  getFutureDateStr,
  importBackup,
  importFromExcel,
  isReminderDue,
} from './utils';

const STORAGE_KEY = 'smart_crm_customers';
const STORAGE_MIRROR_KEY = 'smart_crm_customers_mirror';
const STORAGE_LAST_NON_EMPTY_KEY = 'smart_crm_customers_last_non_empty';
const BACKUP_KEY = 'smart_crm_last_backup';
const TECHNICIANS_KEY = 'smart_crm_technicians';
const TEST_ACCOUNTS_KEY = 'smart_crm_test_accounts';
const SENT_LOG_KEY = 'smart_crm_sent_log';
const MESSAGE_TEMPLATES_KEY = 'smart_crm_message_templates';
const SERVICE_TEMPLATES_KEY = 'smart_crm_service_templates';
const HOME_ORDERS_KEY = 'smart_crm_home_orders';
const HOME_CUSTOMERS_KEY = 'smart_crm_home_customers';
const WEBSITE_CUSTOMERS_KEY = 'smart_crm_website_customers';
const TECHNICIAN_JOBS_KEY = 'smart_crm_technician_jobs';
const CASHIER_CONFIG_KEY = 'smart_crm_cashier_config';
const CASHIER_CATALOG_KEY = 'smart_crm_cashier_catalog';
const CASHIER_INVOICES_KEY = 'smart_crm_cashier_invoices';
const CASHIER_ORDERS_KEY = 'smart_crm_cashier_orders';
const CASHIER_COMPANY_SETTINGS_HIDDEN_KEY = 'smart_crm_cashier_company_settings_hidden';
const HARAJ_REVIEW_LINKS_KEY = 'smart_crm_haraj_review_links';
const THEME_MODE_KEY = 'smart_crm_theme_mode';
const APP_LOGO_URL =
  'https://cdn.salla.sa/cdn-cgi/image/fit=scale-down,width=400,height=400,onerror=redirect,format=auto/dPxZNz/stores/logos/TeIAqBE7LoPYbhylnXD1itVcbKxrq54UMTySMNdg.png';
const HARAJ_REVIEW_URL = 'https://haraj.com.sa';

type ThemeMode = 'system' | 'dark' | 'light';

type Technician = {
  id: string;
  name: string;
  phone: string;
};

type TestAccount = {
  id: string;
  name: string;
  phone: string;
};

type SentLog = {
  id: string;
  customerId: string;
  customerName: string;
  customerPhone: string;
  message: string;
  hasImage: boolean;
  source: 'direct' | 'bulk' | 'technician';
  department: 'business' | 'homes';
  createdAt: string;
};

type MessageTemplate = {
  id: string;
  name: string;
  text: string;
  createdAt: string;
};

type HomeOrder = {
  id: string;
  name: string;
  phone: string;
  email: string;
  location: string;
  installationType: string;
  notes: string;
  source: string;
  reminderPlanMonths: 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12;
  appointmentDate: string;
  appointmentTime: string;
  status: 'pending' | 'completed';
  completedAt: string;
  createdAt: string;
};

type TechnicianJob = {
  id: string;
  technicianId: string;
  technicianName: string;
  technicianPhone: string;
  customerId: string;
  customerName: string;
  customerPhone: string;
  department: 'business' | 'homes';
  paymentType: 'network' | 'cash' | 'pending';
  amount: number;
  status: 'assigned' | 'completed';
  location: string;
  source: string;
  createdAt: string;
  completedAt: string;
};

type CashierConfig = {
  companyName: string;
  logoUrl: string;
  taxNumber: string;
  phone: string;
  address: string;
  website: string;
};

type CatalogItem = {
  id: string;
  name: string;
  type: 'product' | 'service';
  price: number;
  taxRate: number;
  defaultQty: number;
};

type InvoiceLine = {
  id: string;
  name: string;
  itemType: 'service' | 'product';
  unitPrice: number;
  quantity: number;
  taxRate: number;
};

type InvoiceRecord = {
  id: string;
  invoiceNumber: string;
  customerName: string;
  customerPhone: string;
  customerLocation: string;
  customerCompanyName?: string;
  customerCompanyContact?: string;
  customerCompanyTaxNumber?: string;
  issuerCompanyName?: string;
  issuerTaxNumber?: string;
  issuerPhone?: string;
  issuerAddress?: string;
  issuerLogoUrl?: string;
  footerNote?: string;
  items: InvoiceLine[];
  subtotal: number;
  taxTotal: number;
  total: number;
  createdAt: string;
};

type SalesOrder = {
  id: string;
  department: 'business' | 'homes' | 'website';
  customerName: string;
  customerPhone: string;
  customerLocation: string;
  serviceText: string;
  paymentType: 'network' | 'cash' | 'pending';
  appointmentDate: string;
  appointmentTime: string;
  details: string;
  itemType: 'service' | 'product';
  amount: number;
  paidAmount: number;
  amountStatus: 'set' | 'pending';
  status: 'new' | 'completed';
  reminderMonths?: number;
  reminderDate?: string;
  technicianJobId?: string;
  invoiceId?: string;
  createdAt: string;
};

type MessageTarget = {
  id: string;
  name: string;
  phone: string;
  location?: string;
  appointmentDate?: string;
  appointmentTime?: string;
  department: 'business' | 'homes';
};

type HarajReviewLink = {
  id: string;
  name: string;
  url: string;
  createdAt: string;
};

type CustomerReportTarget = {
  id: string;
  name: string;
  phone: string;
  department: 'business' | 'homes';
};

type WeekDayOption = {
  value: string;
  dayLabel: string;
  dateLabel: string;
};

const BULK_RESEND_LOCK_MS = 7 * 24 * 60 * 60 * 1000;
const REMINDER_MONTH_OPTIONS = Array.from({ length: 12 }, (_, index) => index + 1) as Array<
  1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12
>;

const serviceOptions: { value: ServiceType; label: string }[] = [
  { value: 'none', label: 'غير محدد' },
  { value: 'station_installation', label: 'تركيب محطة' },
  { value: 'filter_change', label: 'تغيير فلاتر' },
  { value: 'spare_parts_change', label: 'تغيير قطع غيار' },
];

const serviceLabel = (value: ServiceType) => serviceOptions.find((s) => s.value === value)?.label || 'غير محدد';

const departmentLabel = (department: 'business' | 'homes' | 'website') => {
  if (department === 'business') return 'قسم المطاعم والكافيهات';
  if (department === 'homes') return 'قسم المنازل';
  return 'قسم طلبات الموقع الإلكتروني';
};

const mapHomeInstallationToServiceType = (value: string): ServiceType => {
  const text = value.trim();
  if (!text) return 'none';
  if (text.includes('محطة')) return 'station_installation';
  if (text.includes('فلتر')) return 'filter_change';
  if (text.includes('غيار') || text.includes('قطع')) return 'spare_parts_change';
  return 'none';
};

const normalizePhone = (value: string) => value.replace(/[^0-9]/g, '');

const normalizeSaudiWhatsappPhone = (value: string) => {
  let digits = normalizePhone(value);
  if (digits.startsWith('00')) digits = digits.slice(2);
  if (digits.startsWith('966')) return digits;
  if (digits.startsWith('0') && digits.length === 10) return `966${digits.slice(1)}`;
  if (digits.startsWith('5') && digits.length === 9) return `966${digits}`;
  return digits;
};

const sanitizeMessageText = (message: string) => message.replace(/\n{3,}/g, '\n\n').trim();

const normalizeLink = (value: string) => {
  const trimmed = value.trim();
  if (!trimmed) return '';
  if (/^https?:\/\//i.test(trimmed)) return trimmed;
  return `https://${trimmed}`;
};

const normalizeSearchValue = (value: string) => value.trim().toLowerCase();

const formatReminderMonthsLabel = (months: number) => {
  if (months === 1) return 'شهر';
  if (months === 2) return 'شهرين';
  if (months === 12) return 'سنة';
  return `${months} أشهر`;
};

const formatDateForInput = (date: Date) => {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
};

const parseDateOnly = (value: string) => {
  if (!value) return null;
  const [yearStr, monthStr, dayStr] = value.split('-');
  const year = Number(yearStr);
  const month = Number(monthStr);
  const day = Number(dayStr);
  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day)) return null;
  const parsed = new Date(year, month - 1, day);
  parsed.setHours(0, 0, 0, 0);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
};

const normalizeReminderMonths = (value: unknown) => {
  const months = Number(value);
  if (!Number.isFinite(months)) return 1;
  const roundedMonths = Math.floor(months);
  if (roundedMonths < 1) return 1;
  if (roundedMonths > 12) return 12;
  return roundedMonths as 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12;
};

const escapeHtml = (value: string) =>
  value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');

const toSafeNumber = (value: unknown, fallback = 0) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};

const blobToDataUrl = (blob: Blob) =>
  new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => {
      if (typeof reader.result === 'string') resolve(reader.result);
      else reject(new Error('Unable to read blob as data URL'));
    };
    reader.onerror = () => reject(new Error('Unable to read blob as data URL'));
    reader.readAsDataURL(blob);
  });

const fetchImageAsDataUrl = async (url: string) => {
  if (!url.trim()) return '';
  try {
    const response = await fetch(url);
    if (!response.ok) return '';
    const blob = await response.blob();
    return await blobToDataUrl(blob);
  } catch {
    return '';
  }
};

const buildTlvField = (tag: number, value: string) => {
  const encoder = new TextEncoder();
  const valueBytes = encoder.encode(value);
  const buffer = new Uint8Array(2 + valueBytes.length);
  buffer[0] = tag;
  buffer[1] = valueBytes.length;
  buffer.set(valueBytes, 2);
  return buffer;
};

const buildZatcaQrPayload = (payload: {
  sellerName: string;
  vatNumber: string;
  timestamp: string;
  invoiceTotal: string;
  vatTotal: string;
}) => {
  const fields = [
    buildTlvField(1, payload.sellerName),
    buildTlvField(2, payload.vatNumber),
    buildTlvField(3, payload.timestamp),
    buildTlvField(4, payload.invoiceTotal),
    buildTlvField(5, payload.vatTotal),
  ];
  const totalLength = fields.reduce((sum, field) => sum + field.length, 0);
  const merged = new Uint8Array(totalLength);
  let offset = 0;
  fields.forEach((field) => {
    merged.set(field, offset);
    offset += field.length;
  });

  let binary = '';
  merged.forEach((byte) => {
    binary += String.fromCharCode(byte);
  });
  return btoa(binary);
};

const appointmentTimeOptions = Array.from({ length: 12 }, (_, index) => {
  const hour = index + 1;
  return [
    {
      value: `${String(hour).padStart(2, '0')}:00`,
      label: `${hour}:00`,
    },
    {
      value: `${String(hour).padStart(2, '0')}:30`,
      label: `${hour}:30`,
    },
  ];
}).flat();

const parseCustomersFromStorage = (raw: string | null): Customer[] | null => {
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return null;
    return parsed.map((item: any) => ({
      id: item.id || crypto.randomUUID(),
      name: item.name || '',
      phone: item.phone || '',
      email: item.email || '',
      location: item.location || '',
      neighborhood: item.neighborhood || '',
      notes: item.notes || '',
      isInstalled: Boolean(item.isInstalled),
      serviceType: (item.serviceType || 'none') as ServiceType,
      serviceText: item.serviceText || serviceLabel((item.serviceType || 'none') as ServiceType),
      paymentType: item.paymentType || 'unspecified',
      cashPrice: item.cashPrice || '',
      sparePartType: item.sparePartType || '',
      appointmentDate: item.appointmentDate || '',
      appointmentTime: item.appointmentTime || '',
      reminderDate: item.reminderDate || '',
      createdAt: item.createdAt || new Date().toISOString(),
    })) as Customer[];
  } catch {
    return null;
  }
};

const loadCustomersSafely = (): Customer[] => {
  const primary = parseCustomersFromStorage(localStorage.getItem(STORAGE_KEY));
  if (primary) return primary;

  const mirror = parseCustomersFromStorage(localStorage.getItem(STORAGE_MIRROR_KEY));
  if (mirror) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(mirror));
    return mirror;
  }

  const lastNonEmpty = parseCustomersFromStorage(localStorage.getItem(STORAGE_LAST_NON_EMPTY_KEY));
  if (lastNonEmpty) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(lastNonEmpty));
    localStorage.setItem(STORAGE_MIRROR_KEY, JSON.stringify(lastNonEmpty));
    return lastNonEmpty;
  }

  return [];
};

export default function App() {
  const [customers, setCustomers] = useState<Customer[]>(() => loadCustomersSafely());
  const [homeCustomers, setHomeCustomers] = useState<Customer[]>(() => {
    const parsed = parseCustomersFromStorage(localStorage.getItem(HOME_CUSTOMERS_KEY));
    return parsed || [];
  });
  const [websiteCustomers, setWebsiteCustomers] = useState<Customer[]>(() => {
    const parsed = parseCustomersFromStorage(localStorage.getItem(WEBSITE_CUSTOMERS_KEY));
    return parsed || [];
  });

  const [activePage, setActivePage] = useState<'crm' | 'reports' | 'reminders' | 'cashier' | 'technicians' | 'websiteOrders'>('crm');
  const [activeDepartment, setActiveDepartment] = useState<'business' | 'homes'>('business');
  const [activeTab, setActiveTab] = useState<TabType>('unsent');
  const [searchTerm, setSearchTerm] = useState('');
  const [homeSearchTerm, setHomeSearchTerm] = useState('');
  const deferredSearchTerm = useDeferredValue(searchTerm);
  const deferredHomeSearchTerm = useDeferredValue(homeSearchTerm);
  const [homeStatusFilter, setHomeStatusFilter] = useState<'all' | 'pending' | 'completed'>('pending');
  const [homeSummaryFocus, setHomeSummaryFocus] = useState<'pending' | 'completed' | 'customers'>('pending');
  const [neighborhoodFilter, setNeighborhoodFilter] = useState('all');
  const [serviceFilter, setServiceFilter] = useState<'all' | ServiceType>('all');

  const [showForm, setShowForm] = useState(false);
  const [showHomeForm, setShowHomeForm] = useState(false);
  const [editingCustomer, setEditingCustomer] = useState<Customer | null>(null);
  const [editingHomeOrder, setEditingHomeOrder] = useState<HomeOrder | null>(null);
  const [homeCustomerTypeDraft, setHomeCustomerTypeDraft] = useState<'homes' | 'business'>('homes');
  const [homeAppointmentDateDraft, setHomeAppointmentDateDraft] = useState('');
  const [homeAppointmentTimeDraft, setHomeAppointmentTimeDraft] = useState('01:00');

  const [selectedCustomers, setSelectedCustomers] = useState<Set<string>>(new Set());
  const [selectedHomeCustomerIds, setSelectedHomeCustomerIds] = useState<Set<string>>(new Set());
  const [showSettings, setShowSettings] = useState(false);
  const [showWhatsAppWebPopup, setShowWhatsAppWebPopup] = useState(false);
  const [showBulkMessage, setShowBulkMessage] = useState(false);
  const [bulkMessageText, setBulkMessageText] = useState('');
  const [bulkMessageLink, setBulkMessageLink] = useState('');
  const [templateNameDraft, setTemplateNameDraft] = useState('');
  const [bulkImageFile, setBulkImageFile] = useState<File | null>(null);
  const [bulkImagePreview, setBulkImagePreview] = useState('');
  const [sentLog, setSentLog] = useState<SentLog[]>(() => {
    try {
      const saved = localStorage.getItem(SENT_LOG_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed.slice(0, 300).map((item: any) => ({
        id: item.id || crypto.randomUUID(),
        customerId: item.customerId || '',
        customerName: item.customerName || '',
        customerPhone: item.customerPhone || '',
        message: item.message || '',
        hasImage: Boolean(item.hasImage),
        source: item.source === 'bulk' || item.source === 'technician' ? item.source : 'direct',
        department: item.department === 'homes' ? 'homes' : 'business',
        createdAt: item.createdAt || new Date().toISOString(),
      }));
    } catch {
      return [];
    }
  });
  const [technicians, setTechnicians] = useState<Technician[]>(() => {
    try {
      const saved = localStorage.getItem(TECHNICIANS_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed
        .map((item: any) => ({
          id: item.id || crypto.randomUUID(),
          name: String(item.name || '').trim(),
          phone: normalizeSaudiWhatsappPhone(String(item.phone || '')),
        }))
        .filter((item: Technician) => item.name && item.phone);
    } catch {
      return [];
    }
  });
  const [testAccounts, setTestAccounts] = useState<TestAccount[]>(() => {
    try {
      const saved = localStorage.getItem(TEST_ACCOUNTS_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed
        .map((item: any) => ({
          id: item.id || crypto.randomUUID(),
          name: String(item.name || '').trim(),
          phone: normalizeSaudiWhatsappPhone(String(item.phone || '')),
        }))
        .filter((item: TestAccount) => item.name && item.phone);
    } catch {
      return [];
    }
  });
  const [messageTemplates, setMessageTemplates] = useState<MessageTemplate[]>(() => {
    try {
      const saved = localStorage.getItem(MESSAGE_TEMPLATES_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed
        .map((item: any) => ({
          id: item.id || crypto.randomUUID(),
          name: String(item.name || '').trim(),
          text: String(item.text || ''),
          createdAt: item.createdAt || new Date().toISOString(),
        }))
        .filter((item: MessageTemplate) => item.name && item.text);
    } catch {
      return [];
    }
  });
  const [serviceTemplates, setServiceTemplates] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem(SERVICE_TEMPLATES_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed.map((item: any) => String(item || '').trim()).filter(Boolean).slice(0, 60);
    } catch {
      return [];
    }
  });
  const [homeOrders, setHomeOrders] = useState<HomeOrder[]>(() => {
    try {
      const saved = localStorage.getItem(HOME_ORDERS_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed.map((item: any): HomeOrder => ({
        id: item.id || crypto.randomUUID(),
        name: String(item.name || '').trim(),
        phone: String(item.phone || '').trim(),
        email: String(item.email || '').trim(),
        location: String(item.location || '').trim(),
        installationType: String(item.installationType || '').trim(),
        notes: String(item.notes || '').trim(),
        source: String(item.source || 'حراج').trim(),
        reminderPlanMonths: normalizeReminderMonths(item.reminderPlanMonths),
        appointmentDate: String(item.appointmentDate || '').trim(),
        appointmentTime: String(item.appointmentTime || '').trim(),
        status: item.status === 'completed' ? 'completed' : 'pending',
        completedAt: String(item.completedAt || '').trim(),
        createdAt: item.createdAt || new Date().toISOString(),
      })).filter((item: HomeOrder) => Boolean(item.name && item.phone));
    } catch {
      return [];
    }
  });
  const [technicianJobs, setTechnicianJobs] = useState<TechnicianJob[]>(() => {
    try {
      const saved = localStorage.getItem(TECHNICIAN_JOBS_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed.map((item: any): TechnicianJob => ({
        id: item.id || crypto.randomUUID(),
        technicianId: String(item.technicianId || ''),
        technicianName: String(item.technicianName || '').trim(),
        technicianPhone: normalizeSaudiWhatsappPhone(String(item.technicianPhone || '')),
        customerId: String(item.customerId || ''),
        customerName: String(item.customerName || '').trim(),
        customerPhone: String(item.customerPhone || '').trim(),
        department: item.department === 'homes' ? 'homes' : 'business',
        paymentType: item.paymentType === 'cash' ? 'cash' : item.paymentType === 'pending' ? 'pending' : 'network',
        amount: Number(item.amount) > 0 ? Number(item.amount) : 0,
        status: item.status === 'completed' ? 'completed' : 'assigned',
        location: String(item.location || '').trim(),
        source: String(item.source || '').trim(),
        createdAt: item.createdAt || new Date().toISOString(),
        completedAt: String(item.completedAt || '').trim(),
      }));
    } catch {
      return [];
    }
  });

  const [isSearchPending, startSearchTransition] = useTransition();
  const [visibleCustomerCount, setVisibleCustomerCount] = useState(120);

  const [showCashier, setShowCashier] = useState(false);
  const [cashierTab, setCashierTab] = useState<'catalog' | 'invoice' | 'orders' | 'reports'>('invoice');
  const [isCompanySettingsHidden, setIsCompanySettingsHidden] = useState(
    () => localStorage.getItem(CASHIER_COMPANY_SETTINGS_HIDDEN_KEY) === '1',
  );
  const [cashierConfig, setCashierConfig] = useState<CashierConfig>(() => {
    try {
      const parsed = JSON.parse(localStorage.getItem(CASHIER_CONFIG_KEY) || '{}');
      return {
        companyName: String(parsed.companyName || 'إدارة العملاء الذكية'),
        logoUrl: String(parsed.logoUrl || APP_LOGO_URL),
        taxNumber: String(parsed.taxNumber || ''),
        phone: String(parsed.phone || ''),
        address: String(parsed.address || ''),
        website: String(parsed.website || ''),
      };
    } catch {
      return {
        companyName: 'إدارة العملاء الذكية',
        logoUrl: APP_LOGO_URL,
        taxNumber: '',
        phone: '',
        address: '',
        website: '',
      };
    }
  });
  const [catalogItems, setCatalogItems] = useState<CatalogItem[]>(() => {
    try {
      const parsed = JSON.parse(localStorage.getItem(CASHIER_CATALOG_KEY) || '[]');
      if (!Array.isArray(parsed)) return [];
      return parsed.map((item: any) => ({
        id: item.id || crypto.randomUUID(),
        name: String(item.name || '').trim(),
        type: item.type === 'service' ? 'service' : 'product',
        price: Number(item.price) > 0 ? Number(item.price) : 0,
        taxRate: Number(item.taxRate) >= 0 ? Number(item.taxRate) : 15,
        defaultQty: Number(item.defaultQty) > 0 ? Number(item.defaultQty) : 1,
      }));
    } catch {
      return [];
    }
  });
  const [invoices, setInvoices] = useState<InvoiceRecord[]>(() => {
    try {
      const parsed = JSON.parse(localStorage.getItem(CASHIER_INVOICES_KEY) || '[]');
      if (!Array.isArray(parsed)) return [];
      return parsed.slice(0, 1000).map((item: any): InvoiceRecord => ({
        id: item.id || crypto.randomUUID(),
        invoiceNumber: String(item.invoiceNumber || `INV-${Date.now()}`),
        customerName: String(item.customerName || '').trim(),
        customerPhone: String(item.customerPhone || '').trim(),
        customerLocation: String(item.customerLocation || '').trim(),
        customerCompanyName: String(item.customerCompanyName || '').trim(),
        customerCompanyContact: String(item.customerCompanyContact || '').trim(),
        customerCompanyTaxNumber: String(item.customerCompanyTaxNumber || '').trim(),
        issuerCompanyName: String(item.issuerCompanyName || '').trim(),
        issuerTaxNumber: String(item.issuerTaxNumber || '').trim(),
        issuerPhone: String(item.issuerPhone || '').trim(),
        issuerAddress: String(item.issuerAddress || '').trim(),
        issuerLogoUrl: String(item.issuerLogoUrl || '').trim(),
        footerNote: String(item.footerNote || '').trim(),
        items: Array.isArray(item.items)
          ? item.items
              .map((line: any): InvoiceLine => ({
                id: line.id || crypto.randomUUID(),
                name: String(line.name || '').trim(),
                itemType: line.itemType === 'product' ? 'product' : 'service',
                unitPrice: Number(line.unitPrice) > 0 ? Number(line.unitPrice) : 0,
                quantity: Number(line.quantity) > 0 ? Number(line.quantity) : 1,
                taxRate: Number(line.taxRate) >= 0 ? Number(line.taxRate) : 15,
              }))
              .filter((line: InvoiceLine) => line.name && line.unitPrice > 0)
          : [],
        subtotal: Number(item.subtotal) >= 0 ? Number(item.subtotal) : 0,
        taxTotal: Number(item.taxTotal) >= 0 ? Number(item.taxTotal) : 0,
        total: Number(item.total) >= 0 ? Number(item.total) : 0,
        createdAt: item.createdAt || new Date().toISOString(),
      }));
    } catch {
      return [];
    }
  });
  const [salesOrders, setSalesOrders] = useState<SalesOrder[]>(() => {
    try {
      const parsed = JSON.parse(localStorage.getItem(CASHIER_ORDERS_KEY) || '[]');
      if (!Array.isArray(parsed)) return [];
      return parsed.slice(0, 1000).map((item: any): SalesOrder => ({
        id: item.id || crypto.randomUUID(),
        department: item.department === 'homes' ? 'homes' : item.department === 'website' ? 'website' : 'business',
        customerName: String(item.customerName || '').trim(),
        customerPhone: String(item.customerPhone || '').trim(),
        customerLocation: String(item.customerLocation || '').trim(),
        serviceText: String(item.serviceText || item.details || '').trim(),
        paymentType: item.paymentType === 'network' ? 'network' : item.paymentType === 'cash' ? 'cash' : 'pending',
        appointmentDate: String(item.appointmentDate || '').trim(),
        appointmentTime: String(item.appointmentTime || '').trim(),
        details: String(item.details || '').trim(),
        itemType: item.itemType === 'product' ? 'product' : 'service',
        amount: Number(item.amount) > 0 ? Number(item.amount) : 0,
        paidAmount: Number(item.paidAmount) > 0 ? Number(item.paidAmount) : 0,
        amountStatus: item.amountStatus === 'pending' ? 'pending' : 'set',
        status: item.status === 'completed' ? 'completed' : 'new',
        reminderMonths: item.reminderMonths ? normalizeReminderMonths(item.reminderMonths) : undefined,
        reminderDate: String(item.reminderDate || '').trim() || undefined,
        technicianJobId: String(item.technicianJobId || '').trim() || undefined,
        invoiceId: String(item.invoiceId || '').trim() || undefined,
        createdAt: item.createdAt || new Date().toISOString(),
      }));
    } catch {
      return [];
    }
  });

  const [catalogNameDraft, setCatalogNameDraft] = useState('');
  const [catalogPriceDraft, setCatalogPriceDraft] = useState('');
  const [catalogTypeDraft, setCatalogTypeDraft] = useState<'product' | 'service'>('product');
  const [catalogTaxDraft, setCatalogTaxDraft] = useState('15');

  const [invoicePhoneDraft, setInvoicePhoneDraft] = useState('');
  const [invoiceNameDraft, setInvoiceNameDraft] = useState('');
  const [invoiceLocationDraft, setInvoiceLocationDraft] = useState('');
  const [invoiceCustomerCompanyNameDraft, setInvoiceCustomerCompanyNameDraft] = useState('');
  const [invoiceCustomerCompanyContactDraft, setInvoiceCustomerCompanyContactDraft] = useState('');
  const [invoiceCustomerCompanyTaxDraft, setInvoiceCustomerCompanyTaxDraft] = useState('');
  const [invoiceFooterNoteDraft, setInvoiceFooterNoteDraft] = useState('');
  const [invoiceSelectedCatalogId, setInvoiceSelectedCatalogId] = useState('');
  const [invoiceItems, setInvoiceItems] = useState<InvoiceLine[]>([]);
  const [showQuickSettings, setShowQuickSettings] = useState(false);
  const [messageTarget, setMessageTarget] = useState<MessageTarget | null>(null);
  const [harajReviewTarget, setHarajReviewTarget] = useState<{
    id: string;
    name: string;
    phone: string;
    location?: string;
    department: 'business' | 'homes';
  } | null>(null);
  const [showHarajReviewModal, setShowHarajReviewModal] = useState(false);
  const [harajReviewLinks, setHarajReviewLinks] = useState<HarajReviewLink[]>(() => {
    try {
      const saved = localStorage.getItem(HARAJ_REVIEW_LINKS_KEY);
      if (!saved) {
        return [
          {
            id: 'default-haraj',
            name: 'رابط تقييم حراج',
            url: HARAJ_REVIEW_URL,
            createdAt: new Date().toISOString(),
          },
        ];
      }
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      const normalized = parsed
        .map((item: any): HarajReviewLink => ({
          id: item.id || crypto.randomUUID(),
          name: String(item.name || '').trim(),
          url: normalizeLink(String(item.url || '')),
          createdAt: item.createdAt || new Date().toISOString(),
        }))
        .filter((item: HarajReviewLink) => item.name && item.url);
      return normalized.length > 0
        ? normalized
        : [
            {
              id: 'default-haraj',
              name: 'رابط تقييم حراج',
              url: HARAJ_REVIEW_URL,
              createdAt: new Date().toISOString(),
            },
          ];
    } catch {
      return [
        {
          id: 'default-haraj',
          name: 'رابط تقييم حراج',
          url: HARAJ_REVIEW_URL,
          createdAt: new Date().toISOString(),
        },
      ];
    }
  });
  const [selectedHarajReviewLinkId, setSelectedHarajReviewLinkId] = useState('');
  const [harajReviewLinkNameDraft, setHarajReviewLinkNameDraft] = useState('');
  const [harajReviewLinkUrlDraft, setHarajReviewLinkUrlDraft] = useState('');
  const [harajReviewMessageDraft, setHarajReviewMessageDraft] = useState(
    'شكرا لك {اسم_العميل} على ثقتك بنا.\nيسعدنا تقييمك على حراج عبر الرابط التالي:\n{رابط_حراج}',
  );
  const [showDirectMessageModal, setShowDirectMessageModal] = useState(false);
  const [directMessageText, setDirectMessageText] = useState('');
  const [directMessageTemplateId, setDirectMessageTemplateId] = useState('');
  const [directMessageTemplateNameDraft, setDirectMessageTemplateNameDraft] = useState('');
  const [directMessageDateDraft, setDirectMessageDateDraft] = useState('');
  const [directMessageTimeDraft, setDirectMessageTimeDraft] = useState('');
  const [bulkMessageDateDraft, setBulkMessageDateDraft] = useState('');
  const [bulkMessageTimeDraft, setBulkMessageTimeDraft] = useState('');
  const [customerReportTarget, setCustomerReportTarget] = useState<CustomerReportTarget | null>(null);
  const [reportAppointmentDraft, setReportAppointmentDraft] = useState('');
  const [reportReminderDateDraft, setReportReminderDateDraft] = useState('');
  const [reportHomeOrderIdDraft, setReportHomeOrderIdDraft] = useState('');
  const [reportHomeOrderAppointmentDraft, setReportHomeOrderAppointmentDraft] = useState('');
  const [reportHomeOrderReminderMonthsDraft, setReportHomeOrderReminderMonthsDraft] = useState('1');
  const [isPreparingReportPdf, setIsPreparingReportPdf] = useState(false);
  const [technicianReportTargetId, setTechnicianReportTargetId] = useState('');

  const [orderPhoneDraft, setOrderPhoneDraft] = useState('');
  const [orderDepartmentDraft, setOrderDepartmentDraft] = useState<'business' | 'homes' | 'website'>('business');
  const [websiteOrderSearchTerm, setWebsiteOrderSearchTerm] = useState('');
  const [orderNameDraft, setOrderNameDraft] = useState('');
  const [orderLocationDraft, setOrderLocationDraft] = useState('');
  const [orderServiceDraft, setOrderServiceDraft] = useState('');
  const [orderPaymentTypeDraft, setOrderPaymentTypeDraft] = useState<'network' | 'cash' | 'pending'>('pending');
  const [orderAppointmentDateDraft, setOrderAppointmentDateDraft] = useState('');
  const [orderAppointmentTimeDraft, setOrderAppointmentTimeDraft] = useState('01:00');
  const [orderAmountDraft, setOrderAmountDraft] = useState('');
  const [orderItemTypeDraft, setOrderItemTypeDraft] = useState<'service' | 'product'>('service');
  const [weekAnchor, setWeekAnchor] = useState(() => {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    return today.getTime();
  });
  const [themeMode, setThemeMode] = useState<ThemeMode>(() => {
    const saved = localStorage.getItem(THEME_MODE_KEY);
    if (saved === 'dark' || saved === 'light' || saved === 'system') return saved;
    return 'system';
  });
  const [systemPrefersDark, setSystemPrefersDark] = useState(() =>
    window.matchMedia('(prefers-color-scheme: dark)').matches,
  );

  const resolvedTheme: 'dark' | 'light' =
    themeMode === 'system' ? (systemPrefersDark ? 'dark' : 'light') : themeMode;

  const fileInputRef = useRef<HTMLInputElement>(null);
  const backupInputRef = useRef<HTMLInputElement>(null);
  const bulkImageInputRef = useRef<HTMLInputElement>(null);
  const catalogImportInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    localStorage.setItem(THEME_MODE_KEY, themeMode);
  }, [themeMode]);

  useEffect(() => {
    const media = window.matchMedia('(prefers-color-scheme: dark)');
    const onChange = (event: MediaQueryListEvent) => setSystemPrefersDark(event.matches);
    media.addEventListener('change', onChange);
    return () => media.removeEventListener('change', onChange);
  }, []);

  useEffect(() => {
    document.documentElement.style.colorScheme = resolvedTheme;
  }, [resolvedTheme]);

  useEffect(() => {
    const payload = JSON.stringify(customers);
    localStorage.setItem(STORAGE_KEY, payload);
    localStorage.setItem(STORAGE_MIRROR_KEY, payload);
    if (customers.length > 0) {
      localStorage.setItem(STORAGE_LAST_NON_EMPTY_KEY, payload);
    }
  }, [customers]);

  useEffect(() => {
    localStorage.setItem(HOME_CUSTOMERS_KEY, JSON.stringify(homeCustomers));
  }, [homeCustomers]);

  useEffect(() => {
    localStorage.setItem(WEBSITE_CUSTOMERS_KEY, JSON.stringify(websiteCustomers));
  }, [websiteCustomers]);

  useEffect(() => {
    localStorage.setItem(TECHNICIANS_KEY, JSON.stringify(technicians));
  }, [technicians]);

  useEffect(() => {
    localStorage.setItem(TEST_ACCOUNTS_KEY, JSON.stringify(testAccounts));
  }, [testAccounts]);

  useEffect(() => {
    localStorage.setItem(SENT_LOG_KEY, JSON.stringify(sentLog.slice(0, 300)));
  }, [sentLog]);

  useEffect(() => {
    localStorage.setItem(MESSAGE_TEMPLATES_KEY, JSON.stringify(messageTemplates.slice(0, 100)));
  }, [messageTemplates]);

  useEffect(() => {
    localStorage.setItem(HARAJ_REVIEW_LINKS_KEY, JSON.stringify(harajReviewLinks.slice(0, 100)));
  }, [harajReviewLinks]);

  useEffect(() => {
    localStorage.setItem(SERVICE_TEMPLATES_KEY, JSON.stringify(serviceTemplates.slice(0, 60)));
  }, [serviceTemplates]);

  useEffect(() => {
    localStorage.setItem(HOME_ORDERS_KEY, JSON.stringify(homeOrders));
  }, [homeOrders]);

  useEffect(() => {
    localStorage.setItem(TECHNICIAN_JOBS_KEY, JSON.stringify(technicianJobs.slice(0, 2000)));
  }, [technicianJobs]);

  useEffect(() => {
    localStorage.setItem(CASHIER_CONFIG_KEY, JSON.stringify(cashierConfig));
  }, [cashierConfig]);

  useEffect(() => {
    localStorage.setItem(CASHIER_COMPANY_SETTINGS_HIDDEN_KEY, isCompanySettingsHidden ? '1' : '0');
  }, [isCompanySettingsHidden]);

  useEffect(() => {
    localStorage.setItem(CASHIER_CATALOG_KEY, JSON.stringify(catalogItems.slice(0, 500)));
  }, [catalogItems]);

  useEffect(() => {
    localStorage.setItem(CASHIER_INVOICES_KEY, JSON.stringify(invoices.slice(0, 1000)));
  }, [invoices]);

  useEffect(() => {
    localStorage.setItem(CASHIER_ORDERS_KEY, JSON.stringify(salesOrders.slice(0, 1000)));
  }, [salesOrders]);

  useEffect(() => {
    if (invoiceItems.length > 0) return;
    setInvoiceItems([{ id: crypto.randomUUID(), name: '', itemType: 'service', unitPrice: 0, quantity: 1, taxRate: 15 }]);
  }, [invoiceItems]);

  useEffect(() => {
    const now = new Date();
    const nextDay = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    const delay = Math.max(1000, nextDay.getTime() - now.getTime() + 1000);
    const timer = window.setTimeout(() => {
      setWeekAnchor(Date.now());
    }, delay);
    return () => window.clearTimeout(timer);
  }, [weekAnchor]);

  useEffect(() => {
    return () => {
      if (bulkImagePreview) URL.revokeObjectURL(bulkImagePreview);
    };
  }, [bulkImagePreview]);

  useEffect(() => {
    if (customers.length === 0) return;
    const lastBackupStr = localStorage.getItem(BACKUP_KEY);
    const now = Date.now();
    const oneDay = 24 * 60 * 60 * 1000;

    if (!lastBackupStr || now - Number(lastBackupStr) >= oneDay) {
      const timer = setTimeout(async () => {
        const approved = confirm('مر 24 ساعة منذ آخر نسخة احتياطية. هل تريد تحديث نفس ملف النسخة الآن؟');
        if (!approved) return;
        await exportBackup(customers);
        localStorage.setItem(BACKUP_KEY, String(Date.now()));
      }, 1200);
      return () => clearTimeout(timer);
    }
  }, [customers]);

  const remindersCount = customers.filter((c) => c.reminderDate && isReminderDue(c.reminderDate)).length;
  const installedCount = customers.filter((c) => c.isInstalled).length;
  const pendingCount = customers.filter((c) => !c.isInstalled).length;
  const homeRemindersCount = homeCustomers.filter((c) => c.reminderDate && isReminderDue(c.reminderDate)).length;

  const businessReminderQueue = useMemo(() => {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    return customers
      .filter((customer) => Boolean(customer.reminderDate))
      .map((customer) => {
        const reminderAt = parseDateOnly(customer.reminderDate);
        const daysLeft = reminderAt
          ? Math.ceil((reminderAt.getTime() - now.getTime()) / (1000 * 60 * 60 * 24))
          : Number.POSITIVE_INFINITY;
        return {
          customer,
          daysLeft,
          isUrgent: Number.isFinite(daysLeft) && daysLeft <= 7,
        };
      })
      .filter((item) => Number.isFinite(item.daysLeft))
      .sort((a, b) => a.daysLeft - b.daysLeft)
      .slice(0, 30);
  }, [customers]);

  const homeReminderQueue = useMemo(() => {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    return homeCustomers
      .filter((customer) => Boolean(customer.reminderDate))
      .map((customer) => {
        const reminderAt = parseDateOnly(customer.reminderDate);
        const daysLeft = reminderAt
          ? Math.ceil((reminderAt.getTime() - now.getTime()) / (1000 * 60 * 60 * 24))
          : Number.POSITIVE_INFINITY;
        return {
          customer,
          daysLeft,
          isUrgent: Number.isFinite(daysLeft) && daysLeft <= 7,
        };
      })
      .filter((item) => Number.isFinite(item.daysLeft))
      .sort((a, b) => a.daysLeft - b.daysLeft)
      ;
  }, [homeCustomers]);

  const combinedReminderQueue = useMemo(() => {
    const merged = [
      ...businessReminderQueue.map((entry) => ({ ...entry, department: 'business' as const })),
      ...homeReminderQueue.map((entry) => ({ ...entry, department: 'homes' as const })),
    ];
    return merged.sort((a, b) => a.daysLeft - b.daysLeft);
  }, [businessReminderQueue, homeReminderQueue]);

  const homeSummaryHint = useMemo(() => {
    if (homeSummaryFocus === 'completed') {
      return 'المكتملة: طلبات تم تنفيذها. يمكن فتح تقرير العميل وتعديل الموعد والتذكير للطلب الأخير.';
    }
    if (homeSummaryFocus === 'customers') {
      return 'عملاء بعد الإكمال: هذه القائمة جاهزة للمتابعة. أي تذكير أقل من 7 أيام يظهر باللون الأحمر في قائمة التذكير.';
    }
    return 'المعلقة: راجع الطلب، أرسله للفني، وبعد التنفيذ اختر "تم التنفيذ" لإلزام تحديد التذكير.';
  }, [homeSummaryFocus]);

  const neighborhoods = useMemo(() => {
    return Array.from(new Set(customers.map((c) => c.neighborhood.trim()).filter(Boolean))).sort();
  }, [customers]);

  const businessSentLog = useMemo(() => sentLog.filter((log) => log.department === 'business'), [sentLog]);
  const homeSentLog = useMemo(() => sentLog.filter((log) => log.department === 'homes'), [sentLog]);

  const sentCustomerIds = useMemo(() => {
    const ids = new Set<string>();
    businessSentLog.forEach((log) => {
      if (!log.customerId || log.source === 'technician') return;
      ids.add(log.customerId);
    });
    return ids;
  }, [businessSentLog]);

  const unsentCount = customers.filter((c) => !sentCustomerIds.has(c.id)).length;

  const businessSearchKey = normalizeSearchValue(deferredSearchTerm);
  const homeSearchKey = normalizeSearchValue(deferredHomeSearchTerm);

  const weekDayOptions = useMemo<WeekDayOption[]>(() => {
    const baseDate = new Date(weekAnchor);
    baseDate.setHours(0, 0, 0, 0);

    return Array.from({ length: 7 }, (_, index) => {
      const date = new Date(baseDate);
      date.setDate(baseDate.getDate() + index);
      return {
        value: formatDateForInput(date),
        dayLabel: date.toLocaleDateString('ar-SA', { weekday: 'long' }),
        dateLabel: date.toLocaleDateString('ar-SA'),
      };
    });
  }, [weekAnchor]);

  const customerSearchIndex = useMemo(
    () =>
      customers.map((customer) => ({
        customer,
        name: customer.name.toLowerCase(),
        email: customer.email.toLowerCase(),
        location: customer.location.toLowerCase(),
        neighborhood: customer.neighborhood.toLowerCase(),
        phone: customer.phone,
        digits: normalizePhone(customer.phone),
      })),
    [customers],
  );

  const homeOrderSearchIndex = useMemo(
    () =>
      homeOrders.map((order) => ({
        order,
        name: order.name.toLowerCase(),
        email: order.email.toLowerCase(),
        location: order.location.toLowerCase(),
        source: order.source.toLowerCase(),
        phone: order.phone,
        digits: normalizePhone(order.phone),
      })),
    [homeOrders],
  );

  const filteredCustomers = useMemo(() => {
    const searchDigits = normalizePhone(businessSearchKey);

    return customerSearchIndex.filter((entry) => {
      const c = entry.customer;
      const matchesSearch =
        !businessSearchKey ||
        entry.name.includes(businessSearchKey) ||
        entry.email.includes(businessSearchKey) ||
        entry.location.includes(businessSearchKey) ||
        entry.neighborhood.includes(businessSearchKey) ||
        entry.phone.includes(businessSearchKey) ||
        (searchDigits.length > 0 && entry.digits.includes(searchDigits));

      if (!matchesSearch) return false;
      if (neighborhoodFilter !== 'all' && c.neighborhood !== neighborhoodFilter) return false;
      if (serviceFilter !== 'all' && c.serviceType !== serviceFilter) return false;

      if (activeTab === 'unsent') return !sentCustomerIds.has(c.id);
      if (activeTab === 'installed') return c.isInstalled;
      if (activeTab === 'pending') return !c.isInstalled;
      if (activeTab === 'reminders') return Boolean(c.reminderDate) && isReminderDue(c.reminderDate);
      if (activeTab === 'sent') return false;
      return true;
    }).map((entry) => entry.customer);
  }, [activeTab, businessSearchKey, customerSearchIndex, neighborhoodFilter, sentCustomerIds, serviceFilter]);

  const visibleFilteredCustomers = useMemo(
    () => filteredCustomers.slice(0, visibleCustomerCount),
    [filteredCustomers, visibleCustomerCount],
  );

  useEffect(() => {
    setVisibleCustomerCount(120);
  }, [businessSearchKey, neighborhoodFilter, serviceFilter, activeTab]);

  const filteredHomeOrders = useMemo(() => {
    const searchDigits = normalizePhone(homeSearchKey);

    return homeOrderSearchIndex
      .filter((entry) => {
        const item = entry.order;
        const matchesSearch =
          !homeSearchKey ||
          entry.name.includes(homeSearchKey) ||
          entry.email.includes(homeSearchKey) ||
          entry.location.includes(homeSearchKey) ||
          entry.source.includes(homeSearchKey) ||
          entry.phone.includes(homeSearchKey) ||
          (searchDigits.length > 0 && entry.digits.includes(searchDigits));

        if (!matchesSearch) return false;
        if (homeStatusFilter === 'all') return true;
        return item.status === homeStatusFilter;
      })
      .map((entry) => entry.order)
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  }, [homeOrderSearchIndex, homeSearchKey, homeStatusFilter]);

  const handleBusinessSearchInput = (value: string) => {
    startSearchTransition(() => setSearchTerm(value));
  };

  const handleHomeSearchInput = (value: string) => {
    startSearchTransition(() => setHomeSearchTerm(value));
  };

  const pendingHomeOrdersCount = homeOrders.filter((item) => item.status === 'pending').length;
  const completedHomeOrdersCount = homeOrders.filter((item) => item.status === 'completed').length;

  const selectedBulkRecipients = useMemo(() => {
    if (activeDepartment === 'business') {
      return customers.filter((customer) => selectedCustomers.has(customer.id));
    }
    return homeCustomers.filter((customer) => selectedHomeCustomerIds.has(customer.id));
  }, [activeDepartment, customers, homeCustomers, selectedCustomers, selectedHomeCustomerIds]);

  const toggleSelection = (id: string) => {
    setSelectedCustomers((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAll = () => {
    if (selectedCustomers.size === filteredCustomers.length && filteredCustomers.length > 0) {
      setSelectedCustomers(new Set());
      return;
    }
    setSelectedCustomers(new Set(filteredCustomers.map((c) => c.id)));
  };

  const toggleHomeCustomerSelection = (id: string) => {
    setSelectedHomeCustomerIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllHomeCustomers = () => {
    if (selectedHomeCustomerIds.size === homeCustomers.length && homeCustomers.length > 0) {
      setSelectedHomeCustomerIds(new Set());
      return;
    }
    setSelectedHomeCustomerIds(new Set(homeCustomers.map((customer) => customer.id)));
  };

  const deleteSelectedHomeCustomers = () => {
    if (selectedHomeCustomerIds.size === 0) return;
    if (!confirm('هل أنت متأكد من حذف عملاء المنازل المحددين؟')) return;
    setHomeCustomers((prev) => prev.filter((customer) => !selectedHomeCustomerIds.has(customer.id)));
    setSelectedHomeCustomerIds(new Set());
  };

  const handleDelete = (id: string) => {
    if (!confirm('هل أنت متأكد من حذف العميل؟')) return;
    setCustomers((prev) => prev.filter((c) => c.id !== id));
    setSelectedCustomers((prev) => {
      const next = new Set(prev);
      next.delete(id);
      return next;
    });
  };

  const deleteSelected = () => {
    if (!confirm('هل أنت متأكد من حذف العملاء المحددين؟')) return;
    setCustomers((prev) => prev.filter((c) => !selectedCustomers.has(c.id)));
    setSelectedCustomers(new Set());
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const imported = await importFromExcel(file);
      const targetCustomers = activeDepartment === 'business' ? customers : homeCustomers;
      const existingPhones = new Set(targetCustomers.map((c) => normalizePhone(c.phone)));
      const seenInImport = new Set<string>();
      const newCustomers = imported.filter((c) => {
        const phoneKey = normalizePhone(c.phone);
        if (!phoneKey) return false;
        if (existingPhones.has(phoneKey)) return false;
        if (seenInImport.has(phoneKey)) return false;
        seenInImport.add(phoneKey);
        return true;
      });
      if (activeDepartment === 'business') {
        setCustomers((prev) => [...newCustomers, ...prev]);
      } else {
        setHomeCustomers((prev) => [...newCustomers, ...prev]);
      }
      const skippedCount = imported.length - newCustomers.length;
      alert(`تم الاستيراد بنجاح. تمت إضافة ${newCustomers.length} عميل${skippedCount > 0 ? `، وتخطي ${skippedCount} سجل مكرر/غير صالح` : ''}.`);
    } catch {
      alert('حدث خطأ أثناء الاستيراد');
    }
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleImportBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const rawText = await file.text();
      const parsed = JSON.parse(rawText);
      const fullBackup = parsed && typeof parsed === 'object' && !Array.isArray(parsed) && parsed.version === 2;

      if (fullBackup) {
        const business = parseCustomersFromStorage(JSON.stringify(parsed.customers)) || [];
        const homes = parseCustomersFromStorage(JSON.stringify(parsed.homeCustomers)) || [];
        const website = parseCustomersFromStorage(JSON.stringify(parsed.websiteCustomers)) || [];
        setCustomers(business);
        setHomeCustomers(homes);
        setWebsiteCustomers(website);
        setTechnicians(Array.isArray(parsed.technicians) ? parsed.technicians : []);
        setTestAccounts(Array.isArray(parsed.testAccounts) ? parsed.testAccounts : []);
        setSentLog(Array.isArray(parsed.sentLog) ? parsed.sentLog : []);
        setMessageTemplates(Array.isArray(parsed.messageTemplates) ? parsed.messageTemplates : []);
        setServiceTemplates(Array.isArray(parsed.serviceTemplates) ? parsed.serviceTemplates : []);
        setHomeOrders(Array.isArray(parsed.homeOrders) ? parsed.homeOrders : []);
        setTechnicianJobs(Array.isArray(parsed.technicianJobs) ? parsed.technicianJobs : []);
        setCashierConfig(parsed.cashierConfig || cashierConfig);
        setCatalogItems(Array.isArray(parsed.catalogItems) ? parsed.catalogItems : []);
        setInvoices(Array.isArray(parsed.invoices) ? parsed.invoices : []);
        setSalesOrders(Array.isArray(parsed.salesOrders) ? parsed.salesOrders : []);
        alert('تمت استعادة النسخة الكاملة للنظام بنجاح.');
      } else {
        const imported = await importBackup(file);
        if (activeDepartment === 'business') {
          setCustomers(imported);
        } else {
          setHomeCustomers(imported);
        }
        alert('تمت استعادة نسخة العملاء بنجاح');
      }
    } catch {
      alert('ملف النسخة الاحتياطية غير صالح');
    }
    if (backupInputRef.current) backupInputRef.current.value = '';
  };

  const exportFullSystemBackup = () => {
    const payload = {
      version: 2,
      exportedAt: new Date().toISOString(),
      customers,
      homeCustomers,
      websiteCustomers,
      technicians,
      testAccounts,
      sentLog,
      messageTemplates,
      serviceTemplates,
      homeOrders,
      technicianJobs,
      cashierConfig,
      catalogItems,
      invoices,
      salesOrders,
    };
    const dataStr = JSON.stringify(payload, null, 2);
    const dataUri = `data:application/json;charset=utf-8,${encodeURIComponent(dataStr)}`;
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', `smart-crm-full-backup-${Date.now()}.json`);
    linkElement.click();
  };

  const handleSaveCustomer = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const id = editingCustomer ? editingCustomer.id : crypto.randomUUID();
    const createdAt = editingCustomer ? editingCustomer.createdAt : new Date().toISOString();

    const name = String(formData.get('name') || '').trim();
    const phone = String(formData.get('phone') || '').trim();
    const email = String(formData.get('email') || '').trim();
    const location = String(formData.get('location') || '').trim();
    const neighborhood = String(formData.get('neighborhood') || '').trim();

    const base = editingCustomer;
    const customer: Customer = {
      id,
      name,
      phone,
      email,
      location,
      neighborhood,
      notes: base?.notes || '',
      isInstalled: base?.isInstalled ?? false,
      serviceType: base?.serviceType || 'none',
      serviceText: base?.serviceText || '',
      paymentType: base?.paymentType || 'unspecified',
      cashPrice: base?.cashPrice || '',
      sparePartType: base?.sparePartType || '',
      appointmentDate: base?.appointmentDate || '',
      appointmentTime: base?.appointmentTime || '',
      reminderDate: base?.reminderDate || '',
      createdAt,
    };

    if (editingCustomer) {
      setCustomers((prev) => prev.map((item) => (item.id === id ? customer : item)));
    } else {
      setCustomers((prev) => [customer, ...prev]);
    }

    setShowForm(false);
    setEditingCustomer(null);
  };

  const openEditForm = (customer: Customer) => {
    setEditingCustomer(customer);
    setShowForm(true);
  };

  const openCreateForm = () => {
    setEditingCustomer(null);
    setShowForm(true);
  };

  const openHomeCreateForm = () => {
    setEditingHomeOrder(null);
    setHomeCustomerTypeDraft('homes');
    setHomeAppointmentDateDraft('');
    setHomeAppointmentTimeDraft('01:00');
    setShowHomeForm(true);
  };

  const openHomeEditForm = (order: HomeOrder) => {
    setEditingHomeOrder(order);
    setHomeCustomerTypeDraft('homes');
    setHomeAppointmentDateDraft(order.appointmentDate || '');
    setHomeAppointmentTimeDraft(order.appointmentTime || '01:00');
    setShowHomeForm(true);
  };

  const handleSaveHomeOrder = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const customerType = (formData.get('customerType') === 'business' ? 'business' : 'homes') as 'business' | 'homes';

    if (!editingHomeOrder && customerType === 'business') {
      const businessCustomer: Customer = {
        id: crypto.randomUUID(),
        name: String(formData.get('name') || '').trim(),
        phone: String(formData.get('phone') || '').trim(),
        email: String(formData.get('email') || '').trim(),
        location: String(formData.get('location') || '').trim(),
        neighborhood: '',
        notes: String(formData.get('notes') || '').trim(),
        isInstalled: false,
        serviceType: mapHomeInstallationToServiceType(String(formData.get('installationType') || '').trim()),
        serviceText: String(formData.get('installationType') || '').trim(),
        paymentType: 'unspecified',
        cashPrice: '',
        sparePartType: '',
        appointmentDate: String(formData.get('appointmentDate') || '').trim(),
        appointmentTime: String(formData.get('appointmentTime') || '').trim(),
        reminderDate: '',
        createdAt: new Date().toISOString(),
      };

      setCustomers((prev) => [businessCustomer, ...prev]);
      setActiveDepartment('business');
      setShowHomeForm(false);
      setHomeAppointmentDateDraft('');
      setHomeAppointmentTimeDraft('01:00');
      alert('تم إضافة العميل إلى قسم المطاعم والكافيهات.');
      return;
    }

    const id = editingHomeOrder ? editingHomeOrder.id : crypto.randomUUID();
    const createdAt = editingHomeOrder ? editingHomeOrder.createdAt : new Date().toISOString();

    const order: HomeOrder = {
      id,
      name: String(formData.get('name') || '').trim(),
      phone: String(formData.get('phone') || '').trim(),
      email: String(formData.get('email') || '').trim(),
      location: String(formData.get('location') || '').trim(),
      installationType: String(formData.get('installationType') || '').trim(),
      notes: String(formData.get('notes') || '').trim(),
      source: String(formData.get('source') || 'حراج').trim(),
      reminderPlanMonths: normalizeReminderMonths(formData.get('reminderPlanMonths')),
      appointmentDate: String(formData.get('appointmentDate') || '').trim(),
      appointmentTime: String(formData.get('appointmentTime') || '').trim(),
      status: editingHomeOrder?.status || 'pending',
      completedAt: editingHomeOrder?.completedAt || '',
      createdAt,
    };

    if (editingHomeOrder) {
      setHomeOrders((prev) => prev.map((item) => (item.id === id ? order : item)));
    } else {
      setHomeOrders((prev) => [order, ...prev]);
    }

    setShowHomeForm(false);
    setEditingHomeOrder(null);
    setHomeAppointmentDateDraft('');
    setHomeAppointmentTimeDraft('01:00');
  };

  const deleteHomeOrder = (id: string) => {
    if (!confirm('هل تريد حذف طلب المنزل؟')) return;
    setHomeOrders((prev) => prev.filter((item) => item.id !== id));
  };

  const sendHomeOrderToTechnician = (order: HomeOrder) => {
    const technician = askForTechnician();
    if (!technician) return;
    const paymentDetails = askPaymentDetailsForDispatch();
    if (!paymentDetails) return;

    const message = [
      'طلب منزل جديد للفني',
      `اسم العميل: ${order.name}`,
      `رقم العميل: ${order.phone}`,
      `الموقع: ${order.location || 'غير متوفر'}`,
      `المبلغ: ${
        paymentDetails.paymentType === 'network'
          ? 'تم الدفع (شبكة)'
          : paymentDetails.paymentType === 'pending'
            ? 'لم يتم الاتفاق بعد'
            : paymentDetails.amount
      }`,
    ]
      .filter(Boolean)
      .join('\n');

    addTechnicianDispatchLog(order.id, order.name, order.phone, message, 'homes');
    createTechnicianJob({
      technician,
      customerId: order.id,
      customerName: order.name,
      customerPhone: order.phone,
      location: order.location,
      source: order.source || 'حراج',
      department: 'homes',
      paymentType: paymentDetails.paymentType,
      amount: paymentDetails.amount,
    });
    setHomeOrders((prev) =>
      prev.map((item) =>
        item.id === order.id
          ? {
              ...item,
              status: 'pending',
              completedAt: '',
            }
          : item,
      ),
    );
    openWhatsAppFast(technician.phone, message);
  };

  const completeHomeOrder = (order: HomeOrder) => {
    const reminderInput = prompt(
      'تذكير مطلوب بعد التنفيذ. اختر عدد الأشهر من 1 إلى 12:',
      String(order.reminderPlanMonths),
    );
    if (reminderInput === null) {
      alert('لازم تحدد مدة التذكير قبل إكمال الطلب.');
      return;
    }

    const reminderMonths = normalizeReminderMonths(reminderInput);
    const paymentDetails = askPaymentDetailsForDispatch();
    if (!paymentDetails) {
      alert('لازم تحدد حالة المبلغ المدفوع قبل إكمال الطلب.');
      return;
    }

    const finalizedAmount = paymentDetails.paymentType === 'cash' ? paymentDetails.amount : 0;
    const reminderDate = getFutureDateStr(reminderMonths);
    const convertedCustomer: Customer = {
      id: crypto.randomUUID(),
      name: order.name,
      phone: order.phone,
      email: order.email,
      location: order.location,
      neighborhood: '',
      notes: `${order.notes ? `${order.notes}\n` : ''}عميل من قسم المنازل - المصدر: ${order.source || 'حراج'}${order.installationType ? ` - الخدمة: ${order.installationType}` : ''}`,
      isInstalled: true,
      serviceType: mapHomeInstallationToServiceType(order.installationType),
      serviceText: order.installationType,
      paymentType: 'unspecified',
      cashPrice: '',
      sparePartType: '',
      appointmentDate: order.appointmentDate,
      appointmentTime: order.appointmentTime,
      reminderDate,
      createdAt: new Date().toISOString(),
    };

    setHomeCustomers((prev) => {
      const phoneKey = normalizePhone(order.phone);
      const existing = prev.find((item) => normalizePhone(item.phone) === phoneKey);
      if (!existing) return [convertedCustomer, ...prev];
      return prev.map((item) =>
        normalizePhone(item.phone) === phoneKey
          ? {
              ...item,
              name: order.name,
              phone: order.phone,
              email: order.email,
              location: order.location,
              appointmentDate: order.appointmentDate,
              appointmentTime: order.appointmentTime,
              reminderDate,
              serviceText: order.installationType || item.serviceText,
              notes: convertedCustomer.notes,
            }
          : item,
      );
    });
    setHomeOrders((prev) =>
      prev.map((item) =>
        item.id === order.id
          ? {
              ...item,
              reminderPlanMonths: reminderMonths,
              status: 'completed',
              completedAt: new Date().toISOString(),
            }
          : item,
      ),
    );
    setTechnicianJobs((prev) => {
      const completedAt = new Date().toISOString();
      let matched = false;
      const next = prev.map((item) => {
        if (item.department !== 'homes' || item.customerId !== order.id) return item;
        matched = true;
        return {
          ...item,
          paymentType: paymentDetails.paymentType,
          amount: finalizedAmount,
          status: 'completed' as const,
          completedAt,
        };
      });
      return matched ? next : prev;
    });

    alert(
      `تم إنهاء الطلب وإضافة التذكير بعد ${formatReminderMonthsLabel(reminderMonths)}. حالة الدفع: ${
        paymentDetails.paymentType === 'network'
          ? 'تم الدفع (شبكة)'
          : paymentDetails.paymentType === 'pending'
            ? 'لم يتم الاتفاق بعد'
            : `كاش ${finalizedAmount}`
      }`,
    );
  };

  const insertBulkToken = (token: string) => {
    setBulkMessageText((prev) => (prev ? `${prev} ${token}` : token));
  };

  const openWhatsAppWeb = (phone?: string, text?: string) => {
    const digits = phone ? normalizeSaudiWhatsappPhone(phone) : '';
    const textQuery = text ? `&text=${encodeURIComponent(text)}` : '';
    const phoneQuery = digits ? `phone=${digits}` : '';
    const url = phoneQuery ? `https://web.whatsapp.com/send?${phoneQuery}${textQuery}` : 'https://web.whatsapp.com';
    window.open(url, '_blank', 'noreferrer');
  };

  const openWhatsAppFast = (phone: string, text?: string) => {
    const digits = normalizeSaudiWhatsappPhone(phone);
    if (!digits) {
      alert('رقم واتساب غير صالح');
      return;
    }

    const encodedText = text ? `&text=${encodeURIComponent(text)}` : '';
    const appUrl = `whatsapp://send?phone=${digits}${encodedText}`;

    // Open the desktop WhatsApp protocol immediately with no fallback delay.
    window.location.href = appUrl;
  };

  const addSentLog = (
    customer: Customer,
    message: string,
    hasImage: boolean,
    source: SentLog['source'],
    department: SentLog['department'] = 'business',
  ) => {
    const entry: SentLog = {
      id: crypto.randomUUID(),
      customerId: customer.id,
      customerName: customer.name,
      customerPhone: customer.phone,
      message,
      hasImage,
      source,
      department,
      createdAt: new Date().toISOString(),
    };
    setSentLog((prev) => [entry, ...prev].slice(0, 300));
    setActivePage('crm');
    setActiveTab('sent');
  };

  const addSentLogForTestAccount = (account: TestAccount, message: string, hasImage: boolean) => {
    const entry: SentLog = {
      id: crypto.randomUUID(),
      customerId: '',
      customerName: `[تجربة] ${account.name}`,
      customerPhone: account.phone,
      message,
      hasImage,
      source: 'bulk',
      department: activeDepartment,
      createdAt: new Date().toISOString(),
    };
    setSentLog((prev) => [entry, ...prev].slice(0, 300));
    setActivePage('crm');
    setActiveTab('sent');
  };

  const addTechnicianDispatchLog = (
    customerId: string,
    customerName: string,
    customerPhone: string,
    message: string,
    department: SentLog['department'],
  ) => {
    const entry: SentLog = {
      id: crypto.randomUUID(),
      customerId,
      customerName,
      customerPhone,
      message,
      hasImage: false,
      source: 'technician',
      department,
      createdAt: new Date().toISOString(),
    };
    setSentLog((prev) => [entry, ...prev].slice(0, 300));
  };

  const deleteSentLogEntry = (id: string) => {
    if (!confirm('هل تريد حذف هذه الرسالة من قائمة تم الإرسال؟')) return;
    setSentLog((prev) => prev.filter((item) => item.id !== id));
  };

  const saveCurrentMessageTemplate = () => {
    const name = templateNameDraft.trim();
    const text = bulkMessageText.trim();
    if (!name) {
      alert('اكتب اسم للقالب أولا.');
      return;
    }
    if (!text) {
      alert('اكتب نص الرسالة قبل الحفظ.');
      return;
    }

    setMessageTemplates((prev) => {
      const existing = prev.find((item) => item.name === name);
      if (existing) {
        return prev.map((item) =>
          item.id === existing.id
            ? {
                ...item,
                text,
              }
            : item,
        );
      }

      return [
        {
          id: crypto.randomUUID(),
          name,
          text,
          createdAt: new Date().toISOString(),
        },
        ...prev,
      ].slice(0, 100);
    });

    alert('تم حفظ القالب بنجاح.');
    setTemplateNameDraft('');
  };

  const deleteMessageTemplate = (id: string) => {
    if (!confirm('هل تريد حذف هذا القالب؟')) return;
    setMessageTemplates((prev) => prev.filter((item) => item.id !== id));
  };

  const tryCopyImageToClipboard = async (file: File) => {
    try {
      if (!navigator.clipboard || !(window as any).ClipboardItem) return false;
      const blob = await file.arrayBuffer().then((data) => new Blob([data], { type: file.type || 'image/png' }));
      const item = new (window as any).ClipboardItem({ [blob.type]: blob });
      await navigator.clipboard.write([item]);
      return true;
    } catch {
      return false;
    }
  };

  const handleCustomerWhatsApp = (customer: Customer) => {
    setMessageTarget({
      id: customer.id,
      name: customer.name,
      phone: customer.phone,
      location: customer.location,
      appointmentDate: customer.appointmentDate,
      appointmentTime: customer.appointmentTime,
      department: 'business',
    });
    setDirectMessageText(
      'السلام عليكم {اسم_العميل}\nموعد الزيارة: {تاريخ_الموعد}\nالساعة: {وقت_الموعد}\nتاريخ اليوم: {التاريخ}',
    );
    setDirectMessageTemplateId('');
    setDirectMessageTemplateNameDraft('');
    setDirectMessageDateDraft(customer.appointmentDate || '');
    setDirectMessageTimeDraft(customer.appointmentTime || '');
    setShowDirectMessageModal(true);
  };

  const handleHomeCustomerWhatsApp = (customer: Customer) => {
    const latestHomeOrder = latestHomeOrderByPhone.get(normalizePhone(customer.phone));
    setMessageTarget({
      id: customer.id,
      name: customer.name,
      phone: customer.phone,
      location: customer.location,
      appointmentDate: customer.appointmentDate || latestHomeOrder?.appointmentDate || '',
      appointmentTime: customer.appointmentTime || latestHomeOrder?.appointmentTime || '',
      department: 'homes',
    });
    setDirectMessageText(
      'السلام عليكم {اسم_العميل}\nموعد الزيارة: {تاريخ_الموعد}\nالساعة: {وقت_الموعد}\nتاريخ اليوم: {التاريخ}',
    );
    setDirectMessageTemplateId('');
    setDirectMessageTemplateNameDraft('');
    setDirectMessageDateDraft(customer.appointmentDate || latestHomeOrder?.appointmentDate || '');
    setDirectMessageTimeDraft(customer.appointmentTime || latestHomeOrder?.appointmentTime || '');
    setShowDirectMessageModal(true);
  };

  const openReminderMessageModal = (customer: Customer, department: 'business' | 'homes') => {
    const latestHomeOrder = department === 'homes' ? latestHomeOrderByPhone.get(normalizePhone(customer.phone)) : undefined;
    const previousInstallationDate = customer.appointmentDate || latestHomeOrder?.appointmentDate || '';
    const reminderDate = customer.reminderDate || previousInstallationDate;

    setMessageTarget({
      id: customer.id,
      name: customer.name,
      phone: customer.phone,
      location: customer.location,
      appointmentDate: previousInstallationDate,
      appointmentTime: customer.appointmentTime || latestHomeOrder?.appointmentTime || '',
      department,
    });
    setDirectMessageText(
      'السلام عليكم {اسم_العميل}\nنحب نذكركم بموعد المتابعة.\nتاريخ التركيب السابق: {تاريخ_التركيب_السابق}\nموعد الزيارة: {تاريخ_الموعد}\nالساعة: {وقت_الموعد}\nتاريخ اليوم: {التاريخ}',
    );
    setDirectMessageTemplateId('');
    setDirectMessageTemplateNameDraft('');
    setDirectMessageDateDraft(reminderDate);
    setDirectMessageTimeDraft(customer.appointmentTime || latestHomeOrder?.appointmentTime || '');
    setShowDirectMessageModal(true);
  };

  const openHarajReviewModal = (payload: {
    id: string;
    name: string;
    phone: string;
    location?: string;
    department: 'business' | 'homes';
  }) => {
    setHarajReviewTarget(payload);
    setSelectedHarajReviewLinkId(harajReviewLinks[0]?.id || '');
    setHarajReviewLinkNameDraft('');
    setHarajReviewLinkUrlDraft('');
    setHarajReviewMessageDraft('شكرا لك {اسم_العميل} على ثقتك بنا.\nيسعدنا تقييمك على حراج عبر الرابط التالي:\n{رابط_حراج}');
    setShowHarajReviewModal(true);
  };

  const saveHarajReviewLink = () => {
    const name = harajReviewLinkNameDraft.trim();
    const url = normalizeLink(harajReviewLinkUrlDraft);
    if (!name || !url) {
      alert('اكتب اسم الرابط والرابط بشكل صحيح.');
      return;
    }

    const newId = crypto.randomUUID();
    setHarajReviewLinks((prev) => {
      const existing = prev.find((item) => item.url === url);
      if (existing) {
        setSelectedHarajReviewLinkId(existing.id);
        return prev.map((item) =>
          item.id === existing.id
            ? {
                ...item,
                name,
              }
            : item,
        );
      }
      return [
        {
          id: newId,
          name,
          url,
          createdAt: new Date().toISOString(),
        },
        ...prev,
      ].slice(0, 100);
    });

    setSelectedHarajReviewLinkId(newId);
    setHarajReviewLinkNameDraft('');
    setHarajReviewLinkUrlDraft('');
  };

  const deleteHarajReviewLink = (id: string) => {
    if (!confirm('هل تريد حذف هذا الرابط؟')) return;
    setHarajReviewLinks((prev) => prev.filter((item) => item.id !== id));
    if (selectedHarajReviewLinkId === id) {
      setSelectedHarajReviewLinkId('');
    }
  };

  const sendHarajReviewMessage = (
    payload: {
      id: string;
      name: string;
      phone: string;
      location?: string;
      department: 'business' | 'homes';
    },
    reviewLink: string,
    messageTemplate: string,
  ) => {
    const message = sanitizeMessageText(
      (messageTemplate || '')
        .replace(/{اسم_العميل}/g, payload.name)
        .replace(/{رابط_حراج}/g, reviewLink),
    );

    if (!message) {
      alert('اكتب رسالة التقييم قبل الإرسال.');
      return;
    }

    const customerLike: Customer = {
      id: payload.id,
      name: payload.name,
      phone: payload.phone,
      email: '',
      location: payload.location || '',
      neighborhood: '',
      notes: '',
      isInstalled: true,
      serviceType: 'none',
      serviceText: '',
      paymentType: 'unspecified',
      cashPrice: '',
      sparePartType: '',
      appointmentDate: '',
      appointmentTime: '',
      reminderDate: '',
      createdAt: new Date().toISOString(),
    };
    addSentLog(customerLike, message, false, 'direct', payload.department);
    openWhatsAppFast(payload.phone, message);
  };

  const confirmSendHarajReviewFromModal = () => {
    if (!harajReviewTarget) return;
    const selectedLink = harajReviewLinks.find((item) => item.id === selectedHarajReviewLinkId);
    const finalLink = normalizeLink(selectedLink?.url || HARAJ_REVIEW_URL);
    sendHarajReviewMessage(harajReviewTarget, finalLink, harajReviewMessageDraft);
    setShowHarajReviewModal(false);
  };

  const applyMessageVariables = (
    text: string,
    target: {
      name: string;
      phone: string;
      location?: string;
      appointmentDate?: string;
      appointmentTime?: string;
    },
    manual?: {
      appointmentDate?: string;
      appointmentTime?: string;
    },
  ) => {
    const today = new Date().toLocaleDateString('ar-SA');
    const appointmentDate = manual?.appointmentDate || target.appointmentDate || '';
    const appointmentTime = manual?.appointmentTime || target.appointmentTime || '';

    return sanitizeMessageText(
      text
        .replace(/{اسم_العميل}/g, target.name)
        .replace(/{رقم_الجوال}/g, target.phone)
        .replace(/{التاريخ}/g, today)
        .replace(/{الموقع}/g, target.location || 'غير متوفر')
        .replace(/{تاريخ_الموعد}/g, appointmentDate || 'غير محدد')
        .replace(/{وقت_الموعد}/g, appointmentTime || 'غير محدد')
        .replace(/{تاريخ_التركيب_السابق}/g, target.appointmentDate || 'غير محدد')
        .replace(/{عدد_الأيام}/g, ''),
    );
  };

  const saveDirectMessageTemplate = () => {
    const name = directMessageTemplateNameDraft.trim();
    const text = directMessageText.trim();
    if (!name) {
      alert('اكتب اسم القالب قبل الحفظ.');
      return;
    }
    if (!text) {
      alert('اكتب نص الرسالة قبل الحفظ.');
      return;
    }

    setMessageTemplates((prev) => {
      const existing = prev.find((item) => item.name === name);
      if (existing) {
        return prev.map((item) => (item.id === existing.id ? { ...item, text } : item));
      }

      return [
        {
          id: crypto.randomUUID(),
          name,
          text,
          createdAt: new Date().toISOString(),
        },
        ...prev,
      ].slice(0, 100);
    });

    setDirectMessageTemplateNameDraft('');
    alert('تم حفظ قالب رسالة التذكير.');
  };

  const sendDirectMessageFromModal = () => {
    if (!messageTarget) return;
    const finalText = applyMessageVariables(directMessageText, messageTarget, {
      appointmentDate: directMessageDateDraft,
      appointmentTime: directMessageTimeDraft,
    });
    const customerLike: Customer = {
      id: messageTarget.id,
      name: messageTarget.name,
      phone: messageTarget.phone,
      email: '',
      location: messageTarget.location || '',
      neighborhood: '',
      notes: '',
      isInstalled: true,
      serviceType: 'none',
      serviceText: '',
      paymentType: 'unspecified',
      cashPrice: '',
      sparePartType: '',
      appointmentDate: '',
      appointmentTime: '',
      reminderDate: '',
      createdAt: new Date().toISOString(),
    };
    addSentLog(customerLike, finalText, false, 'direct', messageTarget.department);
    openWhatsAppFast(messageTarget.phone, finalText || undefined);
    setShowDirectMessageModal(false);
  };

  const composeBulkMessage = (customer: Customer, department: 'business' | 'homes') => {
    const latestHomeOrder = department === 'homes' ? latestHomeOrderByPhone.get(normalizePhone(customer.phone)) : undefined;
    const text = applyMessageVariables(bulkMessageText, {
      name: customer.name,
      phone: customer.phone,
      location: customer.location,
      appointmentDate: customer.appointmentDate || latestHomeOrder?.appointmentDate || '',
      appointmentTime: customer.appointmentTime || latestHomeOrder?.appointmentTime || '',
    }, {
      appointmentDate: bulkMessageDateDraft,
      appointmentTime: bulkMessageTimeDraft,
    });
    const link = normalizeLink(bulkMessageLink);
    if (!text && !link) return '';
    if (text && link) return `${text}\n${link}`;
    return text || link;
  };

  const handleBulkSend = async (customer: Customer, department: 'business' | 'homes' = activeDepartment) => {
    const lock = department === 'business' ? getMessageResendLock(customer.id) : { locked: false, remainingDays: 0, nextAllowedDate: '' };
    if (lock.locked) {
      alert(`تم إرسال رسالة جماعية لهذا العميل مؤخرا. المحاولة القادمة بعد ${lock.remainingDays} يوم (${lock.nextAllowedDate}).`);
      return;
    }

    const finalMessage = composeBulkMessage(customer, department);

    if (!finalMessage) {
      alert('اكتب نص الرسالة أو أضف رابطا قبل الإرسال.');
      return;
    }
    addSentLog(customer, finalMessage, Boolean(bulkImageFile), 'bulk', department);

    if (bulkImageFile) {
      const copied = await tryCopyImageToClipboard(bulkImageFile);
      if (copied) {
        alert('تم تجهيز الصورة في الحافظة. بعد فتح واتساب اضغط Ctrl+V للصق الصورة ثم إرسال.');
      } else {
        alert('المتصفح لا يدعم نسخ الصورة تلقائيا. ارفق الصورة يدويًا داخل واتساب.');
      }
    }

    openWhatsAppFast(customer.phone, finalMessage);

    // Remove sent customer from current bulk selection.
    if (department === 'business') {
      setSelectedCustomers((prev) => {
        const next = new Set(prev);
        next.delete(customer.id);
        return next;
      });
    } else {
      setSelectedHomeCustomerIds((prev) => {
        const next = new Set(prev);
        next.delete(customer.id);
        return next;
      });
    }
  };

  const addTechnician = () => {
    const name = prompt('أدخل اسم الفني:');
    if (name === null) return;
    const trimmedName = name.trim();
    if (!trimmedName) {
      alert('اسم الفني مطلوب.');
      return;
    }

    const phoneInput = prompt('أدخل رقم جوال الفني (مثال: 0552500884):');
    if (phoneInput === null) return;
    const normalizedPhone = normalizeSaudiWhatsappPhone(phoneInput);
    if (!normalizedPhone) {
      alert('رقم الجوال غير صالح.');
      return;
    }

    setTechnicians((prev) => {
      const exists = prev.some((item) => item.phone === normalizedPhone);
      if (exists) {
        return prev.map((item) =>
          item.phone === normalizedPhone
            ? {
                ...item,
                name: trimmedName,
              }
            : item,
        );
      }
      return [
        ...prev,
        {
          id: crypto.randomUUID(),
          name: trimmedName,
          phone: normalizedPhone,
        },
      ];
    });

    alert(`تم حفظ الفني: ${trimmedName} - ${normalizedPhone}`);
  };

  const addTestAccount = () => {
    const name = prompt('أدخل اسم حساب التجربة:');
    if (name === null) return;
    const trimmedName = name.trim();
    if (!trimmedName) {
      alert('اسم الحساب مطلوب.');
      return;
    }

    const phoneInput = prompt('أدخل رقم واتساب للتجربة (مثال: 0552500884):');
    if (phoneInput === null) return;
    const normalizedPhone = normalizeSaudiWhatsappPhone(phoneInput);
    if (!normalizedPhone) {
      alert('رقم الحساب غير صالح.');
      return;
    }

    setTestAccounts((prev) => {
      const exists = prev.some((item) => item.phone === normalizedPhone);
      if (exists) {
        return prev.map((item) =>
          item.phone === normalizedPhone
            ? {
                ...item,
                name: trimmedName,
              }
            : item,
        );
      }
      return [
        ...prev,
        {
          id: crypto.randomUUID(),
          name: trimmedName,
          phone: normalizedPhone,
        },
      ];
    });

    alert(`تم حفظ حساب التجربة: ${trimmedName} - ${normalizedPhone}`);
  };

  const openWhatsAppFromSettings = () => {
    const phoneInput = prompt('اكتب رقم العميل لفتح واتساب مباشرة:');
    if (phoneInput === null) return;
    const normalizedPhone = normalizeSaudiWhatsappPhone(phoneInput);
    if (!normalizedPhone) {
      alert('رقم العميل غير صالح.');
      return;
    }
    const text = prompt('اكتب نص الرسالة (اختياري):') || '';
    openWhatsAppFast(normalizedPhone, text.trim());
  };

  const handleTestAccountSend = async (account: TestAccount) => {
    const text = applyMessageVariables(bulkMessageText, {
      name: account.name,
      phone: account.phone,
      location: '',
      appointmentDate: '',
      appointmentTime: '',
    }, {
      appointmentDate: bulkMessageDateDraft,
      appointmentTime: bulkMessageTimeDraft,
    });
    const link = normalizeLink(bulkMessageLink);
    const finalMessage = text && link ? `${text}\n${link}` : text || link;

    if (!finalMessage) {
      alert('اكتب نص رسالة أو أضف رابط قبل إرسال التجربة.');
      return;
    }

    if (bulkImageFile) {
      const copied = await tryCopyImageToClipboard(bulkImageFile);
      if (copied) {
        alert('تم تجهيز الصورة في الحافظة. بعد فتح واتساب اضغط Ctrl+V للصق الصورة ثم إرسال.');
      } else {
        alert('المتصفح لا يدعم نسخ الصورة تلقائيا. ارفق الصورة يدويًا داخل واتساب.');
      }
    }

    addSentLogForTestAccount(account, finalMessage, Boolean(bulkImageFile));
    openWhatsAppFast(account.phone, finalMessage);
  };

  const askForTechnician = () => {
    if (technicians.length === 0) {
      alert('لا يوجد فنيين. أضف فني من الإعدادات أولا.');
      return null;
    }

    const optionsText = technicians
      .map((item, index) => `${index + 1}) ${item.name} - ${item.phone}`)
      .join('\n');
    const picked = prompt(`اختر الفني بالرقم:\n${optionsText}`, '1');
    if (picked === null) return null;

    const index = Number(picked) - 1;
    if (!Number.isInteger(index) || index < 0 || index >= technicians.length) {
      alert('اختيار الفني غير صحيح.');
      return null;
    }

    return technicians[index];
  };

  const sendRequestToTechnician = (customer: Customer, department: 'business' | 'homes' = 'business') => {
    const technician = askForTechnician();
    if (!technician) return;
    const paymentDetails = askPaymentDetailsForDispatch();
    if (!paymentDetails) return;

    const mapsLink =
      department === 'business'
        ? `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(customer.location)}`
        : '';
    const message = [
      department === 'homes' ? 'طلب متابعة عميل منازل' : 'طلب جديد للفني',
      `اسم العميل / المنشأة: ${customer.name}`,
      `رقم العميل: ${customer.phone}`,
      `الموقع: ${customer.location}`,
      `المبلغ: ${
        paymentDetails.paymentType === 'network'
          ? 'تم الدفع (شبكة)'
          : paymentDetails.paymentType === 'pending'
            ? 'لم يتم الاتفاق بعد'
            : paymentDetails.amount
      }`,
      ...(department === 'business' ? [`رابط الموقع: ${mapsLink}`] : []),
    ]
      .filter(Boolean)
      .join('\n');

    addTechnicianDispatchLog(customer.id, customer.name, customer.phone, message, department);
    createTechnicianJob({
      technician,
      customerId: customer.id,
      customerName: customer.name,
      customerPhone: customer.phone,
      location: customer.location,
      source: department === 'homes' ? 'عميل منازل بعد البيع' : 'قاعدة المطاعم والكافيهات',
      department,
      paymentType: paymentDetails.paymentType,
      amount: paymentDetails.amount,
    });
    openWhatsAppFast(technician.phone, message);
  };

  const askPaymentDetailsForDispatch = (): { paymentType: 'network' | 'cash' | 'pending'; amount: number } | null => {
    const picked = prompt('اختيار حالة الدفع:\n1) شبكة (تم الدفع)\n2) كاش (ادخل المبلغ)\n3) لم يتم الاتفاق بعد', '1');
    if (picked === null) return null;

    if (picked.trim() === '1') return { paymentType: 'network', amount: 0 };

    if (picked.trim() === '2') {
      const amount = prompt('ادخل المبلغ الكاش:');
      if (amount === null) return null;
      const normalizedAmount = amount.trim();
      if (!normalizedAmount) {
        alert('المبلغ مطلوب عند اختيار كاش.');
        return null;
      }
      const amountNumber = Number(normalizedAmount);
      if (!Number.isFinite(amountNumber) || amountNumber <= 0) {
        alert('المبلغ غير صحيح.');
        return null;
      }
      return { paymentType: 'cash', amount: amountNumber };
    }

    if (picked.trim() === '3') {
      return { paymentType: 'pending', amount: 0 };
    }

    alert('اختيار الدفع غير صحيح.');
    return null;
  };

  const createTechnicianJob = (payload: {
    technician: Technician;
    customerId: string;
    customerName: string;
    customerPhone: string;
    location: string;
    source: string;
    department: 'business' | 'homes';
    paymentType: 'network' | 'cash' | 'pending';
    amount: number;
  }) => {
    const job: TechnicianJob = {
      id: crypto.randomUUID(),
      technicianId: payload.technician.id,
      technicianName: payload.technician.name,
      technicianPhone: payload.technician.phone,
      customerId: payload.customerId,
      customerName: payload.customerName,
      customerPhone: payload.customerPhone,
      department: payload.department,
      paymentType: payload.paymentType,
      amount: payload.amount,
      status: 'assigned',
      location: payload.location,
      source: payload.source,
      createdAt: new Date().toISOString(),
      completedAt: '',
    };
    setTechnicianJobs((prev) => [job, ...prev].slice(0, 2000));
    return job;
  };

  const reportByService = useMemo(
    () =>
      serviceOptions
        .filter((s) => s.value !== 'none')
        .map((s) => ({ label: s.label, count: customers.filter((c) => c.serviceType === s.value).length })),
    [customers],
  );

  const reportByReminder = useMemo(
    () =>
      customers
        .filter((c) => c.reminderDate && isReminderDue(c.reminderDate))
        .sort((a, b) => a.reminderDate.localeCompare(b.reminderDate)),
    [customers],
  );

  const reportByAppointments = useMemo(
    () =>
      customers
        .filter((c) => c.appointmentDate)
        .sort((a, b) => `${a.appointmentDate} ${a.appointmentTime}`.localeCompare(`${b.appointmentDate} ${b.appointmentTime}`)),
    [customers],
  );

  const homeOrdersReport = {
    total: homeOrders.length,
    pending: pendingHomeOrdersCount,
    completed: completedHomeOrdersCount,
  };

  const homeReportByReminder = useMemo(
    () =>
      homeCustomers
        .filter((c) => c.reminderDate && isReminderDue(c.reminderDate))
        .sort((a, b) => a.reminderDate.localeCompare(b.reminderDate)),
    [homeCustomers],
  );

  const homeReportByAppointments = useMemo(
    () =>
      homeCustomers
        .filter((c) => c.appointmentDate)
        .sort((a, b) => `${a.appointmentDate} ${a.appointmentTime}`.localeCompare(`${b.appointmentDate} ${b.appointmentTime}`)),
    [homeCustomers],
  );

  const latestCustomerSentAtByCustomer = useMemo(() => {
    const map = new Map<string, number>();
    businessSentLog.forEach((log) => {
      if (!log.customerId || log.source === 'technician') return;
      const createdAt = new Date(log.createdAt).getTime();
      if (Number.isNaN(createdAt)) return;
      const previous = map.get(log.customerId);
      if (!previous || createdAt > previous) {
        map.set(log.customerId, createdAt);
      }
    });
    return map;
  }, [businessSentLog]);

  const getMessageResendLock = (customerId: string) => {
    const lastSentAt = latestCustomerSentAtByCustomer.get(customerId);
    if (!lastSentAt) {
      return { locked: false, remainingDays: 0, nextAllowedDate: '' };
    }

    const nextAllowedAt = lastSentAt + BULK_RESEND_LOCK_MS;
    const now = Date.now();
    if (now >= nextAllowedAt) {
      return {
        locked: false,
        remainingDays: 0,
        nextAllowedDate: new Date(nextAllowedAt).toLocaleDateString('ar-SA'),
      };
    }

    const remainingDays = Math.ceil((nextAllowedAt - now) / (24 * 60 * 60 * 1000));
    return {
      locked: true,
      remainingDays,
      nextAllowedDate: new Date(nextAllowedAt).toLocaleDateString('ar-SA'),
    };
  };

  const deleteCustomerSentHistory = (customerId: string, customerName: string) => {
    if (!confirm(`حذف كل سجل "تم الإرسال" للعميل ${customerName}؟`)) return;
    setSentLog((prev) => prev.filter((item) => !(item.customerId === customerId && item.department === 'business')));
  };

  const sentMessagesReport = (activeDepartment === 'business' ? businessSentLog : homeSentLog).filter(
    (item) => item.source === 'bulk' || item.source === 'direct',
  );
  const sentSourceSummary = useMemo(() => {
    const summary = {
      bulk: 0,
      direct: 0,
      technician: 0,
    };
    const scopedLogs = activeDepartment === 'business' ? businessSentLog : homeSentLog;
    scopedLogs.forEach((item) => {
      summary[item.source] += 1;
    });
    return summary;
  }, [activeDepartment, businessSentLog, homeSentLog]);

  const scopedTechnicianJobs = useMemo(
    () => technicianJobs.filter((item) => item.department === activeDepartment),
    [technicianJobs, activeDepartment],
  );

  const technicianSummary = useMemo(() => {
    const byTechnician = new Map<
      string,
      {
        id: string;
        name: string;
        phone: string;
        assigned: number;
        completed: number;
        cashTotal: number;
        pendingPayments: number;
        uniqueCustomers: Set<string>;
        lastJobAt: string;
      }
    >();

    technicians.forEach((tech) => {
      byTechnician.set(tech.id, {
        id: tech.id,
        name: tech.name,
        phone: tech.phone,
        assigned: 0,
        completed: 0,
        cashTotal: 0,
        pendingPayments: 0,
        uniqueCustomers: new Set(),
        lastJobAt: '',
      });
    });

    scopedTechnicianJobs.forEach((job) => {
      const techId = job.technicianId || `unknown-${job.technicianPhone}`;
      const current = byTechnician.get(techId) || {
        id: techId,
        name: job.technicianName || 'فني غير معروف',
        phone: job.technicianPhone || '',
        assigned: 0,
        completed: 0,
        cashTotal: 0,
        pendingPayments: 0,
        uniqueCustomers: new Set<string>(),
        lastJobAt: '',
      };

      current.assigned += 1;
      if (job.status === 'completed') current.completed += 1;
      if (job.status === 'completed' && job.paymentType === 'cash') current.cashTotal += job.amount;
      if (job.paymentType === 'pending') current.pendingPayments += 1;

      const customerKey = normalizePhone(job.customerPhone) || job.customerId;
      if (customerKey) current.uniqueCustomers.add(customerKey);
      if (!current.lastJobAt || job.createdAt > current.lastJobAt) current.lastJobAt = job.createdAt;

      byTechnician.set(techId, current);
    });

    const rows = Array.from(byTechnician.values())
      .map((item) => ({
        ...item,
        uniqueCustomersCount: item.uniqueCustomers.size,
        completionRate: item.assigned > 0 ? Math.round((item.completed / item.assigned) * 100) : 0,
      }))
      .sort((a, b) => b.completed - a.completed || b.cashTotal - a.cashTotal);

    const completionRanks = new Map(rows.map((item, index) => [item.id, index + 1]));
    const cashRanks = new Map(
      [...rows]
        .sort((a, b) => b.cashTotal - a.cashTotal)
        .map((item, index) => [item.id, index + 1]),
    );

    return rows.map((item) => ({
      ...item,
      completionRank: completionRanks.get(item.id) || 0,
      cashRank: cashRanks.get(item.id) || 0,
    }));
  }, [scopedTechnicianJobs, technicians]);

  const technicianComparisonStats = useMemo(() => {
    const activeRows = technicianSummary.filter((item) => item.assigned > 0);
    if (activeRows.length === 0) {
      return {
        bestByCompleted: null,
        bestByCash: null,
        averageCompletionRate: 0,
      };
    }

    const bestByCompleted = [...activeRows].sort((a, b) => b.completed - a.completed)[0];
    const bestByCash = [...activeRows].sort((a, b) => b.cashTotal - a.cashTotal)[0];
    const averageCompletionRate = Math.round(
      activeRows.reduce((sum, item) => sum + item.completionRate, 0) / activeRows.length,
    );

    return {
      bestByCompleted,
      bestByCash,
      averageCompletionRate,
    };
  }, [technicianSummary]);

  const technicianReportTarget = useMemo(
    () => technicianSummary.find((item) => item.id === technicianReportTargetId) || null,
    [technicianSummary, technicianReportTargetId],
  );

  const technicianReportJobs = useMemo(() => {
    if (!technicianReportTarget) return [];
    return scopedTechnicianJobs
      .filter((job) => {
        if (technicianReportTarget.id.startsWith('unknown-')) {
          return job.technicianPhone === technicianReportTarget.phone;
        }
        return job.technicianId === technicianReportTarget.id;
      })
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  }, [scopedTechnicianJobs, technicianReportTarget]);

  const latestHomeOrderByPhone = useMemo(() => {
    const latestMap = new Map<string, HomeOrder>();
    homeOrders.forEach((order) => {
      const key = normalizePhone(order.phone);
      if (!key) return;
      const current = latestMap.get(key);
      if (!current || new Date(order.createdAt).getTime() > new Date(current.createdAt).getTime()) {
        latestMap.set(key, order);
      }
    });
    return latestMap;
  }, [homeOrders]);

  const homeCustomerReportRows = useMemo(() => {
    return homeCustomers.map((customer) => {
      const latestOrder = latestHomeOrderByPhone.get(normalizePhone(customer.phone));
      return {
        id: customer.id,
        name: customer.name,
        phone: customer.phone,
        installedType: latestOrder?.installationType || customer.serviceText || serviceLabel(customer.serviceType),
        latestOrderAt: latestOrder?.createdAt || customer.createdAt,
        source: latestOrder?.source || 'غير محدد',
      };
    });
  }, [homeCustomers, latestHomeOrderByPhone]);

  const allCustomersByPhone = useMemo(() => {
    const map = new Map<string, Customer>();
    [...customers, ...homeCustomers].forEach((item) => {
      const key = normalizePhone(item.phone);
      if (!key || map.has(key)) return;
      map.set(key, item);
    });
    return map;
  }, [customers, homeCustomers]);

  const customersByPhoneByDepartment = useMemo(() => {
    const businessMap = new Map<string, Customer>();
    const homesMap = new Map<string, Customer>();
    const websiteMap = new Map<string, Customer>();
    customers.forEach((item) => {
      const key = normalizePhone(item.phone);
      if (!key || businessMap.has(key)) return;
      businessMap.set(key, item);
    });
    homeCustomers.forEach((item) => {
      const key = normalizePhone(item.phone);
      if (!key || homesMap.has(key)) return;
      homesMap.set(key, item);
    });
    websiteCustomers.forEach((item) => {
      const key = normalizePhone(item.phone);
      if (!key || websiteMap.has(key)) return;
      websiteMap.set(key, item);
    });
    return { business: businessMap, homes: homesMap, website: websiteMap };
  }, [customers, homeCustomers, websiteCustomers]);

  const matchedInvoiceCustomer = useMemo(() => {
    const key = normalizePhone(invoicePhoneDraft);
    return key ? allCustomersByPhone.get(key) || null : null;
  }, [allCustomersByPhone, invoicePhoneDraft]);

  const matchedOrderCustomer = useMemo(() => {
    const key = normalizePhone(orderPhoneDraft);
    if (!key) return null;
    return customersByPhoneByDepartment[orderDepartmentDraft].get(key) || null;
  }, [customersByPhoneByDepartment, orderDepartmentDraft, orderPhoneDraft]);

  const websiteOrdersView = useMemo(() => {
    const searchKey = normalizeSearchValue(websiteOrderSearchTerm);
    const searchDigits = normalizePhone(searchKey);

    const rows = salesOrders
      .filter((order) => order.department === 'website')
      .filter((order) => {
        if (!searchKey) return true;
        return (
          order.customerName.toLowerCase().includes(searchKey) ||
          order.serviceText.toLowerCase().includes(searchKey) ||
          order.customerLocation.toLowerCase().includes(searchKey) ||
          normalizePhone(order.customerPhone).includes(searchDigits)
        );
      })
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const pending = rows.filter((order) => order.status === 'new').length;
    const completed = rows.filter((order) => order.status === 'completed').length;
    const revenue = rows.filter((order) => order.status === 'completed').reduce((sum, order) => sum + (order.paidAmount || 0), 0);

    return { rows, pending, completed, revenue };
  }, [salesOrders, websiteOrderSearchTerm]);

  const getInvoiceLineBreakdown = (item: InvoiceLine) => {
    const quantity = Math.max(1, toSafeNumber(item.quantity, 1));
    const unitPrice = Math.max(0, toSafeNumber(item.unitPrice, 0));
    const taxRate = Math.max(0, toSafeNumber(item.taxRate, 0));
    const total = unitPrice * quantity;
    if (taxRate === 0) return { subtotal: total, tax: 0, total };
    const subtotal = total / (1 + taxRate / 100);
    return {
      subtotal: Number.isFinite(subtotal) ? subtotal : total,
      tax: Number.isFinite(total - subtotal) ? total - subtotal : 0,
      total,
    };
  };

  const invoiceSummary = useMemo(() => {
    return invoiceItems.reduce(
      (acc, item) => {
        const row = getInvoiceLineBreakdown(item);
        acc.subtotal += row.subtotal;
        acc.taxTotal += row.tax;
        acc.total += row.total;
        return acc;
      },
      { subtotal: 0, taxTotal: 0, total: 0 },
    );
  }, [invoiceItems]);

  const invoiceTypeCounts = useMemo(() => {
    return invoiceItems.reduce(
      (acc, item) => {
        if (item.itemType === 'service') acc.services += 1;
        else acc.products += 1;
        return acc;
      },
      { services: 0, products: 0 },
    );
  }, [invoiceItems]);

  const cashierReport = useMemo(() => {
    const totalSales = invoices.reduce((sum, item) => sum + item.total, 0);
    const totalTax = invoices.reduce((sum, item) => sum + item.taxTotal, 0);
    const completedOrders = salesOrders.filter((order) => order.status === 'completed').length;
    return { totalSales, totalTax, completedOrders };
  }, [invoices, salesOrders]);

  const customerActivityReport = useMemo(() => {
    if (!customerReportTarget) return null;

    const phoneKey = normalizePhone(customerReportTarget.phone);
    const isSamePhone = (value: string) => normalizePhone(value) === phoneKey;

    const sentEntries = sentLog
      .filter(
        (item) =>
          item.department === customerReportTarget.department &&
          (item.customerId === customerReportTarget.id || isSamePhone(item.customerPhone)),
      )
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const technicianEntries = technicianJobs
      .filter(
        (item) =>
          item.department === customerReportTarget.department &&
          (item.customerId === customerReportTarget.id || isSamePhone(item.customerPhone)),
      )
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const invoiceEntries = invoices
      .filter((item) => isSamePhone(item.customerPhone))
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const orderEntries = salesOrders
      .filter((item) => isSamePhone(item.customerPhone))
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const homeOrderEntries = homeOrders
      .filter((item) => isSamePhone(item.phone))
      .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

    const invoicesPaidTotal = invoiceEntries.reduce((sum, item) => sum + item.total, 0);
    const technicianCashTotal = technicianEntries
      .filter((item) => item.status === 'completed' && item.paymentType === 'cash')
      .reduce((sum, item) => sum + item.amount, 0);
    const totalPaid = invoicesPaidTotal + technicianCashTotal;

    const completedVisits = technicianEntries.filter((item) => item.status === 'completed');
    const uniqueTechnicians = Array.from(
      new Set(completedVisits.map((item) => item.technicianName).filter(Boolean)),
    );

    return {
      sentEntries,
      technicianEntries,
      invoiceEntries,
      orderEntries,
      homeOrderEntries,
      totalPaid,
      completedVisitsCount: completedVisits.length,
      uniqueTechnicians,
    };
  }, [customerReportTarget, sentLog, technicianJobs, invoices, salesOrders, homeOrders]);

  const reportCustomerRecord = useMemo(() => {
    if (!customerReportTarget) return null;
    const scopedCustomers = customerReportTarget.department === 'business' ? customers : homeCustomers;
    const byId = scopedCustomers.find((item) => item.id === customerReportTarget.id);
    if (byId) return byId;
    const phoneKey = normalizePhone(customerReportTarget.phone);
    return scopedCustomers.find((item) => normalizePhone(item.phone) === phoneKey) || null;
  }, [customerReportTarget, customers, homeCustomers]);

  useEffect(() => {
    if (!customerReportTarget) return;
    setReportAppointmentDraft(reportCustomerRecord?.appointmentDate || '');
    setReportReminderDateDraft(reportCustomerRecord?.reminderDate || '');

    const latestHomeOrder = customerActivityReport?.homeOrderEntries?.[0];
    if (!latestHomeOrder) {
      setReportHomeOrderIdDraft('');
      setReportHomeOrderAppointmentDraft('');
      setReportHomeOrderReminderMonthsDraft('1');
      return;
    }

    setReportHomeOrderIdDraft(latestHomeOrder.id);
    setReportHomeOrderAppointmentDraft(latestHomeOrder.appointmentDate || '');
    setReportHomeOrderReminderMonthsDraft(String(latestHomeOrder.reminderPlanMonths || 1));
  }, [customerReportTarget, customerActivityReport, reportCustomerRecord]);

  const downloadBlobFile = (blob: Blob, fileName: string) => {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 3000);
  };

  const buildCustomerReportPdf = async () => {
    if (!customerReportTarget || !customerActivityReport) return null;

    const doc = new jsPDF({ unit: 'mm', format: 'a4' });
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const margin = 14;
    const reportDate = new Date().toLocaleString('en-GB');

    const logoDataUrl = await fetchImageAsDataUrl(cashierConfig.logoUrl || APP_LOGO_URL);
    if (logoDataUrl) {
      doc.addImage(logoDataUrl, 'PNG', margin, 12, 32, 32);
    }

    doc.setFontSize(14);
    doc.text(cashierConfig.companyName || 'Customer Statement', pageWidth - margin, 18, { align: 'right' });
    doc.setFontSize(10);
    doc.text(`VAT: ${cashierConfig.taxNumber || '-'}`, pageWidth - margin, 24, { align: 'right' });
    doc.text(`Phone: ${cashierConfig.phone || '-'}`, pageWidth - margin, 30, { align: 'right' });
    doc.text(`Address: ${cashierConfig.address || '-'}`, pageWidth - margin, 36, { align: 'right' });
    doc.text(`Website: ${cashierConfig.website || '-'}`, pageWidth - margin, 42, { align: 'right' });

    doc.setFontSize(13);
    doc.text('Customer Statement', pageWidth / 2, 56, { align: 'center' });
    doc.setFontSize(10);
    doc.text(`Generated: ${reportDate}`, margin, 64);
    doc.text(`Customer: ${customerReportTarget.name}`, margin, 70);
    doc.text(`Mobile: ${customerReportTarget.phone}`, margin, 76);
    doc.text(`Department: ${customerReportTarget.department === 'business' ? 'Business' : 'Homes'}`, margin, 82);

    autoTable(doc, {
      startY: 88,
      head: [['Metric', 'Value']],
      body: [
        ['Total Paid', `${customerActivityReport.totalPaid.toFixed(2)} SAR`],
        ['Invoices Count', String(customerActivityReport.invoiceEntries.length)],
        ['Sales Orders Count', String(customerActivityReport.orderEntries.length)],
        ['Completed Visits', String(customerActivityReport.completedVisitsCount)],
        ['Messages Count', String(customerActivityReport.sentEntries.length)],
      ],
      styles: { fontSize: 9 },
      headStyles: { fillColor: [12, 18, 36] },
    });

    const summaryY = (doc as jsPDF & { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY || 120;

    autoTable(doc, {
      startY: summaryY + 6,
      head: [['Invoice', 'Date', 'Total']],
      body:
        customerActivityReport.invoiceEntries.length > 0
          ? customerActivityReport.invoiceEntries.slice(0, 15).map((item) => [
              item.invoiceNumber,
              new Date(item.createdAt).toLocaleDateString('en-GB'),
              `${item.total.toFixed(2)} SAR`,
            ])
          : [['No invoices', '-', '-']],
      styles: { fontSize: 8.5 },
      headStyles: { fillColor: [22, 101, 52] },
    });

    const invoicesY = (doc as jsPDF & { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY || summaryY + 34;

    autoTable(doc, {
      startY: invoicesY + 6,
      head: [['Technician', 'Status', 'Amount', 'Date']],
      body:
        customerActivityReport.technicianEntries.length > 0
          ? customerActivityReport.technicianEntries.slice(0, 15).map((item) => [
              item.technicianName || '-',
              item.status === 'completed' ? 'Completed' : 'Assigned',
              item.paymentType === 'cash'
                ? `${item.amount.toFixed(2)} SAR`
                : item.paymentType === 'network'
                  ? 'Paid by network'
                  : 'Pending',
              new Date(item.createdAt).toLocaleDateString('en-GB'),
            ])
          : [['No technician visits', '-', '-', '-']],
      styles: { fontSize: 8.5 },
      headStyles: { fillColor: [67, 56, 202] },
    });

    doc.setFontSize(11);
    doc.text(`Final Balance Overview: ${customerActivityReport.totalPaid.toFixed(2)} SAR`, pageWidth / 2, pageHeight - 10, {
      align: 'center',
    });

    const fileName = `statement-${normalizePhone(customerReportTarget.phone) || customerReportTarget.id}.pdf`;
    return { blob: doc.output('blob'), fileName };
  };

  const downloadCustomerReportPdf = async () => {
    const reportPdf = await buildCustomerReportPdf();
    if (!reportPdf) return;
    downloadBlobFile(reportPdf.blob, reportPdf.fileName);
  };

  const shareCustomerReportPdf = async () => {
    if (!customerReportTarget) return;

    setIsPreparingReportPdf(true);
    try {
      const reportPdf = await buildCustomerReportPdf();
      if (!reportPdf) return;

      const file = new File([reportPdf.blob], reportPdf.fileName, { type: 'application/pdf' });
      if (navigator.share && navigator.canShare?.({ files: [file] })) {
        await navigator.share({
          files: [file],
          title: 'Customer Statement',
          text: `Customer Statement - ${customerReportTarget.name}`,
        });
        return;
      }

      downloadBlobFile(reportPdf.blob, reportPdf.fileName);
      openWhatsAppFast(
        customerReportTarget.phone,
        `تم تجهيز كشف الحساب PDF للعميل ${customerReportTarget.name}. الرجاء إرفاق الملف الذي تم تنزيله وإرساله للعميل.`,
      );
    } catch {
      alert('تعذر تجهيز كشف الحساب PDF. حاول مرة أخرى.');
    } finally {
      setIsPreparingReportPdf(false);
    }
  };

  const saveReportCustomerFollowup = () => {
    if (!customerReportTarget) return;
    const updater = (list: Customer[]) =>
      list.map((item) =>
        item.id === customerReportTarget.id || normalizePhone(item.phone) === normalizePhone(customerReportTarget.phone)
          ? {
              ...item,
              appointmentDate: reportAppointmentDraft,
              reminderDate: reportReminderDateDraft,
            }
          : item,
      );

    if (customerReportTarget.department === 'business') {
      setCustomers((prev) => updater(prev));
    } else {
      setHomeCustomers((prev) => updater(prev));
    }
    alert('تم تحديث الموعد والتذكير للعميل.');
  };

  const saveLatestHomeOrderFromReport = () => {
    if (!reportHomeOrderIdDraft) return;
    const reminderMonths = normalizeReminderMonths(reportHomeOrderReminderMonthsDraft);
    setHomeOrders((prev) =>
      prev.map((item) =>
        item.id === reportHomeOrderIdDraft
          ? {
              ...item,
              appointmentDate: reportHomeOrderAppointmentDraft,
              reminderPlanMonths: reminderMonths,
            }
          : item,
      ),
    );
    alert('تم تحديث تفاصيل الطلب الأخير.');
  };

  const openCustomerReport = (customer: Customer, department: 'business' | 'homes') => {
    setCustomerReportTarget({
      id: customer.id,
      name: customer.name,
      phone: customer.phone,
      department,
    });
  };

  const transferCustomerDepartment = (customer: Customer, fromDepartment: 'business' | 'homes') => {
    const targetDepartment = fromDepartment === 'business' ? 'homes' : 'business';
    const targetLabel = targetDepartment === 'business' ? 'المطاعم والكافيهات' : 'قسم المنازل';
    if (!confirm(`هل تريد تحويل العميل ${customer.name} إلى ${targetLabel}؟`)) return;

    const phoneKey = normalizePhone(customer.phone);
    const cleanCustomer: Customer = {
      ...customer,
      id: crypto.randomUUID(),
      notes: `${customer.notes ? `${customer.notes}\n` : ''}تم تحويل العميل من ${
        fromDepartment === 'business' ? 'المطاعم والكافيهات' : 'قسم المنازل'
      } إلى ${targetLabel}`,
    };

    if (targetDepartment === 'business') {
      setHomeCustomers((prev) => prev.filter((item) => item.id !== customer.id));
      setCustomers((prev) => {
        const existingIndex = prev.findIndex((item) => normalizePhone(item.phone) === phoneKey);
        if (existingIndex === -1) return [cleanCustomer, ...prev];
        return prev.map((item, index) => (index === existingIndex ? { ...item, ...cleanCustomer, id: item.id } : item));
      });
    } else {
      setCustomers((prev) => prev.filter((item) => item.id !== customer.id));
      setHomeCustomers((prev) => {
        const existingIndex = prev.findIndex((item) => normalizePhone(item.phone) === phoneKey);
        if (existingIndex === -1) return [cleanCustomer, ...prev];
        return prev.map((item, index) => (index === existingIndex ? { ...item, ...cleanCustomer, id: item.id } : item));
      });
    }

    alert(`تم تحويل العميل بنجاح إلى ${targetLabel}.`);
  };

  const quickTransferCustomerByPhone = () => {
    const phoneInput = prompt('اكتب رقم جوال العميل لتحويله بين قسم المنازل والمطاعم:');
    if (phoneInput === null) return;
    const phoneKey = normalizePhone(phoneInput);
    if (!phoneKey) {
      alert('رقم الجوال غير صالح.');
      return;
    }

    const businessCustomer = customers.find((item) => normalizePhone(item.phone) === phoneKey);
    const homesCustomer = homeCustomers.find((item) => normalizePhone(item.phone) === phoneKey);

    if (!businessCustomer && !homesCustomer) {
      alert('هذا الرقم غير موجود في أي قسم.');
      return;
    }

    if (businessCustomer && homesCustomer) {
      const picked = prompt(
        'العميل موجود في القسمين. اختر اتجاه التحويل:\n1) من المطاعم والكافيهات إلى المنازل\n2) من المنازل إلى المطاعم والكافيهات',
        '2',
      );
      if (picked === null) return;
      if (picked.trim() === '1') {
        transferCustomerDepartment(businessCustomer, 'business');
        return;
      }
      if (picked.trim() === '2') {
        transferCustomerDepartment(homesCustomer, 'homes');
        return;
      }
      alert('الخيار غير صحيح.');
      return;
    }

    if (businessCustomer) {
      transferCustomerDepartment(businessCustomer, 'business');
      return;
    }

    transferCustomerDepartment(homesCustomer as Customer, 'homes');
  };

  const addCatalogItem = () => {
    const name = catalogNameDraft.trim();
    const price = Number(catalogPriceDraft);
    const taxRate = Number(catalogTaxDraft);
    if (!name) return alert('اكتب اسم الخدمة أو المنتج.');
    if (!Number.isFinite(price) || price <= 0) return alert('السعر غير صحيح.');
    if (!Number.isFinite(taxRate) || taxRate < 0) return alert('الضريبة غير صحيحة.');
    setCatalogItems((prev) => [
      { id: crypto.randomUUID(), name, type: catalogTypeDraft, price, taxRate, defaultQty: 1 },
      ...prev,
    ]);
    setCatalogNameDraft('');
    setCatalogPriceDraft('');
    setCatalogTaxDraft('15');
  };

  const downloadCatalogTemplate = () => {
    const template = [
      { name: 'فلتر 10 بوصة', type: 'product', price: 120, taxRate: 15, defaultQty: 1 },
      { name: 'تركيب محطة 7 مراحل', type: 'service', price: 450, taxRate: 15, defaultQty: 1 },
    ];
    const sheet = XLSX.utils.json_to_sheet(template);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Catalog_Template');
    XLSX.writeFile(workbook, 'cashier_catalog_template.xlsx');
  };

  const exportCatalogToExcel = () => {
    const rows = catalogItems.map((item) => ({
      name: item.name,
      type: item.type,
      price: item.price,
      taxRate: item.taxRate,
      defaultQty: item.defaultQty,
    }));
    const sheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Catalog');
    XLSX.writeFile(workbook, 'cashier_catalog.xlsx');
  };

  const importCatalogFromExcelFile = async (file: File): Promise<CatalogItem[]> => {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const firstSheet = workbook.SheetNames[0];
    if (!firstSheet) return [];

    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(workbook.Sheets[firstSheet], {
      defval: '',
      raw: false,
    });

    const getField = (row: Record<string, unknown>, keys: string[]) => {
      for (const key of keys) {
        if (row[key] !== undefined && row[key] !== null) return row[key];
      }
      return '';
    };

    const imported: CatalogItem[] = [];
    rows.forEach((row) => {
      const name = String(getField(row, ['name', 'Name', 'الاسم', 'اسم المنتج', 'اسم الخدمة']) || '').trim();
      if (!name) return;

      const rawType = String(getField(row, ['type', 'Type', 'النوع']) || 'product').trim().toLowerCase();
      const type: CatalogItem['type'] =
        rawType === 'service' || rawType === 'خدمة' ? 'service' : 'product';
      const price = Number(getField(row, ['price', 'Price', 'السعر']) || 0);
      if (!Number.isFinite(price) || price <= 0) return;

      const taxRate = Number(getField(row, ['taxRate', 'TaxRate', 'الضريبة', 'الضريبة %']) || 15);
      const defaultQtyRaw = Number(getField(row, ['defaultQty', 'Qty', 'الكمية']) || 1);

      imported.push({
        id: crypto.randomUUID(),
        name,
        type,
        price,
        taxRate: Number.isFinite(taxRate) && taxRate >= 0 ? taxRate : 15,
        defaultQty: Number.isFinite(defaultQtyRaw) && defaultQtyRaw > 0 ? Math.floor(defaultQtyRaw) : 1,
      });
    });

    return imported;
  };

  const handleCatalogImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const imported = await importCatalogFromExcelFile(file);
      if (imported.length === 0) {
        alert('ما فيه أصناف صالحة في الملف.');
        return;
      }

      setCatalogItems((prev) => {
        const map = new Map<string, CatalogItem>();
        prev.forEach((item) => {
          map.set(`${item.type}::${item.name.trim().toLowerCase()}`, item);
        });

        imported.forEach((item) => {
          const key = `${item.type}::${item.name.trim().toLowerCase()}`;
          const existing = map.get(key);
          if (existing) {
            map.set(key, {
              ...existing,
              price: item.price,
              taxRate: item.taxRate,
              defaultQty: item.defaultQty,
            });
            return;
          }
          map.set(key, item);
        });

        return Array.from(map.values());
      });

      alert(`تم استيراد ${imported.length} صنف من الإكسل بنجاح.`);
    } catch {
      alert('حدث خطأ أثناء استيراد الأصناف من الإكسل.');
    } finally {
      if (catalogImportInputRef.current) catalogImportInputRef.current.value = '';
    }
  };

  const addInvoiceLineFromCatalog = () => {
    const selected = catalogItems.find((item) => item.id === invoiceSelectedCatalogId);
    if (!selected) return;
    setInvoiceItems((prev) => [
      ...prev,
      {
        id: crypto.randomUUID(),
        name: selected.name,
        itemType: selected.type,
        unitPrice: selected.price,
        quantity: Math.max(1, selected.defaultQty || 1),
        taxRate: selected.taxRate,
      },
    ]);
  };

  const updateInvoiceLine = (id: string, key: keyof InvoiceLine, value: string) => {
    setInvoiceItems((prev) =>
      prev.map((item) => {
        if (item.id !== id) return item;
        if (key === 'name') return { ...item, name: value };
        if (key === 'itemType') return { ...item, itemType: value === 'product' ? 'product' : 'service' };
        if (key === 'unitPrice') return { ...item, unitPrice: Math.max(0, Number(value) || 0) };
        if (key === 'quantity') return { ...item, quantity: Math.max(1, Number(value) || 1) };
        if (key === 'taxRate') return { ...item, taxRate: Math.max(0, Number(value) || 0) };
        return item;
      }),
    );
  };

  const ensureCustomerExistsForCashier = (
    name: string,
    phone: string,
    location: string,
    department: 'business' | 'homes' | 'website',
  ) => {
    const normalized = normalizePhone(phone);
    if (!normalized || customersByPhoneByDepartment[department].has(normalized)) return;
    const newCustomer: Customer = {
      id: crypto.randomUUID(),
      name,
      phone,
      email: '',
      location,
      neighborhood: '',
      notes: 'تمت إضافته تلقائيا من نظام الكاشير',
      isInstalled: true,
      serviceType: 'none',
      serviceText: '',
      paymentType: 'unspecified',
      cashPrice: '',
      sparePartType: '',
      appointmentDate: '',
      appointmentTime: '',
      reminderDate: '',
      createdAt: new Date().toISOString(),
    };
    if (department === 'business') {
      setCustomers((prev) => [newCustomer, ...prev]);
      return;
    }
    if (department === 'website') {
      setWebsiteCustomers((prev) => [newCustomer, ...prev]);
      return;
    }
    setHomeCustomers((prev) => [newCustomer, ...prev]);
  };

  const buildInvoiceRecord = (payload: {
    customerName: string;
    customerPhone: string;
    customerLocation: string;
    customerCompanyName?: string;
    customerCompanyContact?: string;
    customerCompanyTaxNumber?: string;
    footerNote?: string;
    items: InvoiceLine[];
  }): InvoiceRecord => {
    const summary = payload.items.reduce(
      (acc, item) => {
        const row = getInvoiceLineBreakdown(item);
        acc.subtotal += row.subtotal;
        acc.taxTotal += row.tax;
        acc.total += row.total;
        return acc;
      },
      { subtotal: 0, taxTotal: 0, total: 0 },
    );

    return {
      id: crypto.randomUUID(),
      invoiceNumber: `INV-${Date.now()}`,
      customerName: payload.customerName,
      customerPhone: payload.customerPhone,
      customerLocation: payload.customerLocation,
      customerCompanyName: (payload.customerCompanyName || '').trim(),
      customerCompanyContact: (payload.customerCompanyContact || '').trim(),
      customerCompanyTaxNumber: (payload.customerCompanyTaxNumber || '').trim(),
      issuerCompanyName: cashierConfig.companyName.trim(),
      issuerTaxNumber: cashierConfig.taxNumber.trim(),
      issuerPhone: cashierConfig.phone.trim(),
      issuerAddress: cashierConfig.address.trim(),
      issuerLogoUrl: cashierConfig.logoUrl.trim(),
      footerNote: (payload.footerNote || '').trim(),
      items: payload.items,
      subtotal: summary.subtotal,
      taxTotal: summary.taxTotal,
      total: summary.total,
      createdAt: new Date().toISOString(),
    };
  };

  const getInvoiceIssuerMeta = (invoice: InvoiceRecord) => {
    return {
      companyName: (invoice.issuerCompanyName || cashierConfig.companyName || '').trim(),
      taxNumber: (invoice.issuerTaxNumber || cashierConfig.taxNumber || '').trim(),
      phone: (invoice.issuerPhone || cashierConfig.phone || '').trim(),
      address: (invoice.issuerAddress || cashierConfig.address || '').trim(),
      logoUrl: (invoice.issuerLogoUrl || cashierConfig.logoUrl || '').trim(),
    };
  };

  const getTaxQrDataUrl = async (invoice: InvoiceRecord) => {
    const issuer = getInvoiceIssuerMeta(invoice);
    if (!issuer.taxNumber) return '';
    const payload = buildZatcaQrPayload({
      sellerName: issuer.companyName || 'Smart CRM',
      vatNumber: issuer.taxNumber,
      timestamp: invoice.createdAt,
      invoiceTotal: invoice.total.toFixed(2),
      vatTotal: invoice.taxTotal.toFixed(2),
    });
    return QRCode.toDataURL(payload, { width: 140, margin: 1 });
  };

  const sendInvoiceToCustomer = (invoice: InvoiceRecord) => {
    const issuer = getInvoiceIssuerMeta(invoice);
    const message = [
      `${issuer.companyName || 'فاتورة ضريبية'}`,
      `رقم الفاتورة: ${invoice.invoiceNumber}`,
      `اسم العميل: ${invoice.customerName}`,
      `الإجمالي شامل الضريبة: ${invoice.total.toFixed(2)} ر.س`,
      `التاريخ: ${new Date(invoice.createdAt).toLocaleString('ar-SA')}`,
    ].join('\n');
    openWhatsAppFast(invoice.customerPhone, message);
  };

  const renderInvoicePdfDocument = async (invoice: InvoiceRecord) => {
    const doc = new jsPDF({ unit: 'mm', format: 'a4' });
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const margin = 14;

    const issuer = getInvoiceIssuerMeta(invoice);
    const logoDataUrl = await fetchImageAsDataUrl(issuer.logoUrl || APP_LOGO_URL);
    if (logoDataUrl) {
      doc.addImage(logoDataUrl, 'PNG', margin, 12, 32, 32);
    }

    doc.setFontSize(14);
    doc.text(issuer.companyName || 'Tax Invoice', pageWidth - margin, 18, { align: 'right' });
    doc.setFontSize(10);
    doc.text(`VAT: ${issuer.taxNumber || '-'}`, pageWidth - margin, 24, { align: 'right' });
    doc.text(`Phone: ${issuer.phone || '-'}`, pageWidth - margin, 30, { align: 'right' });
    doc.text(`Address: ${issuer.address || '-'}`, pageWidth - margin, 36, { align: 'right' });
    doc.text(`Website: ${cashierConfig.website || '-'}`, pageWidth - margin, 42, { align: 'right' });

    doc.setFontSize(13);
    doc.text('Tax Invoice', pageWidth / 2, 56, { align: 'center' });
    doc.setFontSize(10);
    doc.text(`Invoice No: ${invoice.invoiceNumber}`, margin, 64);
    doc.text(`Date: ${new Date(invoice.createdAt).toLocaleString('en-GB')}`, margin, 70);
    doc.text(`Customer: ${invoice.customerName}`, margin, 76);
    doc.text(`Mobile: ${invoice.customerPhone}`, margin, 82);
    let customerMetaRows = 0;
    if (invoice.customerCompanyName) {
      customerMetaRows += 1;
      doc.text(`Customer Company: ${invoice.customerCompanyName}`, pageWidth - margin, 76, { align: 'right' });
    }
    if (invoice.customerCompanyContact) {
      customerMetaRows += 1;
      doc.text(`Customer Contact: ${invoice.customerCompanyContact}`, pageWidth - margin, 82, { align: 'right' });
    }
    if (invoice.customerCompanyTaxNumber) {
      customerMetaRows += 1;
      doc.text(`Customer VAT: ${invoice.customerCompanyTaxNumber}`, pageWidth - margin, 88, { align: 'right' });
    }

    const tableStartY = customerMetaRows > 2 ? 94 : customerMetaRows > 0 ? 92 : 88;

    autoTable(doc, {
      startY: tableStartY,
      head: [['#', 'Name', 'Before VAT', 'VAT', 'Total']],
      body: invoice.items.map((item, index) => {
        const row = getInvoiceLineBreakdown(item);
        return [String(index + 1), item.name, row.subtotal.toFixed(2), row.tax.toFixed(2), row.total.toFixed(2)];
      }),
      styles: { fontSize: 9 },
      headStyles: { fillColor: [12, 18, 36] },
    });

    const tableY = (doc as jsPDF & { lastAutoTable?: { finalY: number } }).lastAutoTable?.finalY || 120;
    const serviceCount = invoice.items.filter((item) => item.itemType === 'service').length;
    const productCount = invoice.items.filter((item) => item.itemType === 'product').length;
    const summaryY = Math.min(tableY + 8, pageHeight - 68);

    doc.setFontSize(11);
    doc.text(`Services Count: ${serviceCount}`, margin, summaryY);
    doc.text(`Products Count: ${productCount}`, margin, summaryY + 6);

    const qrDataUrl = await getTaxQrDataUrl(invoice);
    let qrTop = pageHeight - 60;
    if (qrDataUrl) {
      const qrSize = 38;
      const qrX = (pageWidth - qrSize) / 2;
      const qrY = pageHeight - qrSize - 28;
      qrTop = qrY;
      doc.addImage(qrDataUrl, 'PNG', qrX, qrY, qrSize, qrSize);
    }

    if (invoice.footerNote) {
      doc.setFontSize(9);
      const noteLines = doc.splitTextToSize(invoice.footerNote, pageWidth - margin * 2);
      const noteY = Math.min(pageHeight - 10, qrTop + 44);
      doc.text(noteLines, pageWidth / 2, noteY, { align: 'center' });
    }

    doc.setFontSize(12);
    doc.text(`Total: ${invoice.total.toFixed(2)} SAR`, pageWidth / 2, pageHeight - 8, { align: 'center' });
    return doc;
  };

  const downloadInvoicePdf = async (invoice: InvoiceRecord) => {
    const doc = await renderInvoicePdfDocument(invoice);
    doc.save(`${invoice.invoiceNumber}.pdf`);
  };

  const printInvoice = async (invoice: InvoiceRecord) => {
    const popup = window.open('', '_blank', 'width=900,height=700');
    if (!popup) return;
    const issuer = getInvoiceIssuerMeta(invoice);
    const qrDataUrl = await getTaxQrDataUrl(invoice);
    const safeCompanyName = escapeHtml(issuer.companyName || 'اسم المؤسسة');
    const safeTaxNumber = escapeHtml(issuer.taxNumber || '');
    const safePhone = escapeHtml(issuer.phone || '');
    const safeAddress = escapeHtml(issuer.address || '-');
    const safeWebsite = escapeHtml(cashierConfig.website || '-');
    const safeLogoUrl = escapeHtml(issuer.logoUrl || '');
    const safeInvoiceNumber = escapeHtml(invoice.invoiceNumber);
    const safeCustomerName = escapeHtml(invoice.customerName);
    const safeCustomerPhone = escapeHtml(invoice.customerPhone);
    const safeCustomerCompanyName = escapeHtml(invoice.customerCompanyName || '');
    const safeCustomerCompanyContact = escapeHtml(invoice.customerCompanyContact || '');
    const safeCustomerCompanyTax = escapeHtml(invoice.customerCompanyTaxNumber || '');
    const safeFooterNote = escapeHtml(invoice.footerNote || '');
    const rows = invoice.items
      .map(
        (item, index) => {
          const row = getInvoiceLineBreakdown(item);
          return `<tr><td>${index + 1}</td><td>${escapeHtml(item.name)}</td><td>${row.subtotal.toFixed(2)}</td><td>${row.tax.toFixed(2)}</td><td>${row.total.toFixed(2)}</td></tr>`;
        },
      )
      .join('');
    const serviceCount = invoice.items.filter((item) => item.itemType === 'service').length;
    const productCount = invoice.items.filter((item) => item.itemType === 'product').length;
    popup.document.write(`
      <html dir="rtl">
      <head>
        <meta charset="utf-8" />
        <title>فاتورة ضريبية</title>
      </head>
      <body style="font-family:Arial;padding:20px;margin:0;">
        <div style="min-height:95vh;display:flex;flex-direction:column;">
          <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:20px;">
            <div style="width:170px;min-height:130px;display:flex;align-items:flex-start;justify-content:flex-start;">
              ${safeLogoUrl ? `<img src="${safeLogoUrl}" alt="logo" style="max-width:150px;max-height:120px;object-fit:contain;"/>` : ''}
            </div>
            <div style="text-align:right;line-height:1.7;">
              <h2 style="margin:0 0 6px 0;">${safeCompanyName}</h2>
              ${safeTaxNumber ? `<div>الرقم الضريبي: ${safeTaxNumber}</div>` : ''}
              ${safePhone ? `<div>الجوال: ${safePhone}</div>` : ''}
              <div>العنوان: ${safeAddress}</div>
              <div>الموقع الإلكتروني: ${safeWebsite}</div>
            </div>
          </div>

          <h3 style="margin:10px 0 8px 0;">فاتورة ضريبية</h3>
          <div>رقم الفاتورة: ${safeInvoiceNumber}</div>
          <div>التاريخ: ${new Date(invoice.createdAt).toLocaleString('ar-SA')}</div>
          <div>العميل: ${safeCustomerName} - ${safeCustomerPhone}</div>
          ${safeCustomerCompanyName ? `<div>شركة العميل: ${safeCustomerCompanyName}</div>` : ''}
          ${safeCustomerCompanyContact ? `<div>تواصل العميل: ${safeCustomerCompanyContact}</div>` : ''}
          ${safeCustomerCompanyTax ? `<div>الرقم الضريبي للعميل: ${safeCustomerCompanyTax}</div>` : ''}

          <table border="1" cellspacing="0" cellpadding="8" style="width:100%;margin-top:12px;border-collapse:collapse;">
            <thead><tr><th>رقم</th><th>اسم الخدمة/المنتج</th><th>السعر قبل الضريبة</th><th>الضريبة</th><th>الإجمالي</th></tr></thead>
            <tbody>${rows}</tbody>
          </table>

          <div style="margin-top:12px;">عدد الخدمات: ${serviceCount}</div>
          <div>عدد المنتجات: ${productCount}</div>
          <h3 style="margin-top:8px;">الإجمالي: ${invoice.total.toFixed(2)}</h3>

          <div style="margin-top:auto;padding-top:26px;text-align:center;">
            ${qrDataUrl ? `<img src="${qrDataUrl}" alt="vat-qr" style="height:120px;width:120px;"/>` : ''}
            ${safeFooterNote ? `<div style="margin-top:10px;font-size:13px;font-weight:600;">${safeFooterNote.replace(/\n/g, '<br/>')}</div>` : ''}
          </div>
        </div>
        <script>setTimeout(() => window.print(), 350);</script>
      </body>
      </html>
    `);
    popup.document.close();
  };

  const createInvoice = async () => {
    const phone = invoicePhoneDraft.trim();
    if (!phone) return alert('رقم العميل مطلوب.');
    const name = (matchedInvoiceCustomer?.name || invoiceNameDraft).trim();
    if (!name) return alert('اسم العميل مطلوب.');
    const location = (matchedInvoiceCustomer?.location || invoiceLocationDraft).trim();
    const validItems = invoiceItems.filter((item) => item.name.trim() && item.unitPrice > 0 && item.quantity > 0);
    if (validItems.length === 0) return alert('أضف منتج أو خدمة واحدة على الأقل.');

    ensureCustomerExistsForCashier(name, phone, location, 'business');

    const invoice = buildInvoiceRecord({
      customerName: name,
      customerPhone: phone,
      customerLocation: location,
      customerCompanyName: invoiceCustomerCompanyNameDraft,
      customerCompanyContact: invoiceCustomerCompanyContactDraft,
      customerCompanyTaxNumber: invoiceCustomerCompanyTaxDraft,
      footerNote: invoiceFooterNoteDraft,
      items: validItems,
    });
    setInvoices((prev) => [invoice, ...prev].slice(0, 1000));
    await downloadInvoicePdf(invoice);
    setInvoiceItems([{ id: crypto.randomUUID(), name: '', itemType: 'service', unitPrice: 0, quantity: 1, taxRate: 15 }]);
    setInvoiceNameDraft('');
    setInvoicePhoneDraft('');
    setInvoiceLocationDraft('');
    setInvoiceCustomerCompanyNameDraft('');
    setInvoiceCustomerCompanyContactDraft('');
    setInvoiceCustomerCompanyTaxDraft('');
    setInvoiceFooterNoteDraft('');
  };

  const resetOrderDrafts = () => {
    setOrderPhoneDraft('');
    setOrderNameDraft('');
    setOrderLocationDraft('');
    setOrderServiceDraft('');
    setOrderAmountDraft('');
    setOrderItemTypeDraft('service');
    setOrderPaymentTypeDraft('pending');
    setOrderAppointmentDateDraft('');
    setOrderAppointmentTimeDraft('01:00');
  };

  const sendSalesOrderToTechnician = (order: SalesOrder) => {
    const technician = askForTechnician();
    if (!technician) return false;

    const dispatchDepartment: 'business' | 'homes' = order.department === 'homes' ? 'homes' : 'business';

    const mapsLink =
      order.department === 'business' && order.customerLocation
        ? `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(order.customerLocation)}`
        : 'غير متوفر';
    const paymentLabel =
      order.paymentType === 'network'
        ? 'تم الدفع (شبكة)'
        : order.paymentType === 'cash'
          ? `${order.amount.toFixed(2)} ر.س كاش`
          : 'لم يتم الاتفاق بعد';
    const message = [
      order.department === 'homes'
        ? 'طلب جديد من قسم المنازل'
        : order.department === 'website'
          ? 'طلب جديد من قسم طلبات الموقع الإلكتروني'
          : 'طلب جديد من قسم المطاعم والكافيهات',
      `اسم العميل / المنشأة: ${order.customerName}`,
      `رقم العميل: ${order.customerPhone}`,
      `نوع الخدمة: ${order.serviceText}`,
      `نوع الدفع: ${paymentLabel}`,
      `الموعد: ${order.appointmentDate || 'غير محدد'} ${order.appointmentTime || ''}`,
      `الموقع: ${order.customerLocation || 'غير متوفر'}`,
      ...(order.department === 'business' ? [`رابط الموقع: ${mapsLink}`] : []),
    ].join('\n');

    addTechnicianDispatchLog(order.id, order.customerName, order.customerPhone, message, dispatchDepartment);
    const createdJob = createTechnicianJob({
      technician,
      customerId: order.id,
      customerName: order.customerName,
      customerPhone: order.customerPhone,
      location: order.customerLocation,
      source:
        order.department === 'homes'
          ? 'طلب كاشير - منازل'
          : order.department === 'website'
            ? 'طلب كاشير - موقع إلكتروني'
            : 'طلب كاشير - مطاعم وكافيهات',
      department: dispatchDepartment,
      paymentType: order.paymentType,
      amount: order.paymentType === 'cash' ? order.amount : 0,
    });
    setSalesOrders((prev) => prev.map((item) => (item.id === order.id ? { ...item, technicianJobId: createdJob.id } : item)));
    openWhatsAppFast(technician.phone, message);
    return true;
  };

  const transferTechnicianJob = (job: TechnicianJob) => {
    const availableTechnicians = technicians.filter(
      (tech) => tech.id !== job.technicianId && tech.phone !== job.technicianPhone,
    );
    if (availableTechnicians.length === 0) {
      alert('لا يوجد مندوب آخر للتحويل. أضف مندوب جديد أولاً.');
      return;
    }

    const optionsText = availableTechnicians
      .map((item, index) => `${index + 1}) ${item.name} - ${item.phone}`)
      .join('\n');
    const picked = prompt(`تحويل الطلب إلى مندوب آخر:\n${optionsText}`, '1');
    if (picked === null) return;

    const index = Number(picked) - 1;
    if (!Number.isInteger(index) || index < 0 || index >= availableTechnicians.length) {
      alert('اختيار المندوب غير صحيح.');
      return;
    }

    const nextTechnician = availableTechnicians[index];
    if (!confirm(`تحويل الطلب للعميل ${job.customerName} إلى ${nextTechnician.name}؟`)) return;

    const mapsLink =
      job.department === 'business' && job.location
        ? `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(job.location)}`
        : '';
    const paymentLabel =
      job.paymentType === 'network'
        ? 'تم الدفع (شبكة)'
        : job.paymentType === 'cash'
          ? `${job.amount.toFixed(2)} ر.س كاش`
          : 'لم يتم الاتفاق بعد';
    const dispatchMessage = [
      `تحويل طلب من المندوب ${job.technicianName || 'السابق'}`,
      `اسم العميل / المنشأة: ${job.customerName}`,
      `رقم العميل: ${job.customerPhone}`,
      `الموقع: ${job.location || 'غير متوفر'}`,
      `نوع الدفع: ${paymentLabel}`,
      ...(job.department === 'business' && mapsLink ? [`رابط الموقع: ${mapsLink}`] : []),
    ].join('\n');

    setTechnicianJobs((prev) =>
      prev.map((item) =>
        item.id === job.id
          ? {
              ...item,
              technicianId: nextTechnician.id,
              technicianName: nextTechnician.name,
              technicianPhone: nextTechnician.phone,
              status: 'assigned',
              completedAt: '',
            }
          : item,
      ),
    );

    addTechnicianDispatchLog(job.customerId, job.customerName, job.customerPhone, dispatchMessage, job.department);
    openWhatsAppFast(nextTechnician.phone, dispatchMessage);
    alert(`تم تحويل الطلب إلى ${nextTechnician.name} بنجاح.`);
  };

  const createSalesOrder = (sendToTechnicianNow = false) => {
    const phone = orderPhoneDraft.trim();
    if (!phone) return alert('رقم العميل مطلوب.');
    const name = (matchedOrderCustomer?.name || orderNameDraft).trim();
    if (!name) return alert('اسم العميل مطلوب.');
    const location = (matchedOrderCustomer?.location || orderLocationDraft).trim();
    if (!location) return alert('الموقع مطلوب.');
    const serviceText = orderServiceDraft.trim();
    if (!serviceText) return alert('نوع الخدمة مطلوب.');
    if (!orderAppointmentDateDraft) return alert('اختر تاريخ الموعد.');
    if (!orderAppointmentTimeDraft) return alert('اختر وقت الموعد.');
    const amount = Number(orderAmountDraft || '0');
    if (!Number.isFinite(amount) || amount < 0) return alert('المبلغ غير صحيح.');
    if (orderPaymentTypeDraft === 'cash' && amount <= 0) {
      return alert('عند اختيار الدفع كاش لازم تدخل المبلغ.');
    }

    ensureCustomerExistsForCashier(name, phone, location, orderDepartmentDraft);

    const order: SalesOrder = {
      id: crypto.randomUUID(),
      department: orderDepartmentDraft,
      customerName: name,
      customerPhone: phone,
      customerLocation: location,
      serviceText,
      paymentType: orderPaymentTypeDraft,
      appointmentDate: orderAppointmentDateDraft,
      appointmentTime: orderAppointmentTimeDraft,
      details: serviceText,
      itemType: orderItemTypeDraft,
      amount: Number.isFinite(amount) ? amount : 0,
      paidAmount: 0,
      amountStatus: Number.isFinite(amount) && amount > 0 ? 'set' : 'pending',
      status: 'new',
      createdAt: new Date().toISOString(),
    };
    setSalesOrders((prev) => [order, ...prev].slice(0, 1000));

    if (sendToTechnicianNow) {
      const sent = sendSalesOrderToTechnician(order);
      if (!sent) return;
    }

    resetOrderDrafts();
  };

  const completeSalesOrder = async (order: SalesOrder) => {
    if (order.status === 'completed') return;

    const reminderInput = prompt('حدد مدة التذكير بعد إكمال المهمة (من 1 إلى 12 شهر):', '3');
    if (reminderInput === null) return;
    const reminderMonths = normalizeReminderMonths(reminderInput);

    const paidInput = prompt('كم المبلغ المدفوع عند إكمال الطلب؟', order.amount > 0 ? String(order.amount) : '');
    if (paidInput === null) return;

    const normalizedPaid = paidInput.trim();
    const paidAmount = normalizedPaid ? Number(normalizedPaid) : 0;
    if (!Number.isFinite(paidAmount) || paidAmount < 0) {
      alert('المبلغ غير صحيح.');
      return;
    }

    const defaultUnitPrice = paidAmount > 0 ? paidAmount : order.amount;
    const invoiceUnitPriceInput = prompt('سعر الوحدة في الفاتورة (تقدر تعدله قبل إنشاء الفاتورة):', String(defaultUnitPrice || 0));
    if (invoiceUnitPriceInput === null) return;
    const invoiceUnitPrice = Number(invoiceUnitPriceInput.trim() || '0');
    if (!Number.isFinite(invoiceUnitPrice) || invoiceUnitPrice <= 0) {
      alert('سعر الوحدة غير صحيح.');
      return;
    }

    const invoiceQuantityInput = prompt('الكمية في الفاتورة:', '1');
    if (invoiceQuantityInput === null) return;
    const invoiceQuantity = Number(invoiceQuantityInput.trim() || '1');
    if (!Number.isFinite(invoiceQuantity) || invoiceQuantity <= 0) {
      alert('الكمية غير صحيحة.');
      return;
    }

    const line: InvoiceLine = {
      id: crypto.randomUUID(),
      name: order.serviceText || order.details,
      itemType: order.itemType,
      unitPrice: Math.max(0, invoiceUnitPrice),
      quantity: Math.max(1, Math.floor(invoiceQuantity)),
      taxRate: 15,
    };
    const invoice = buildInvoiceRecord({
      customerName: order.customerName,
      customerPhone: order.customerPhone,
      customerLocation: order.customerLocation,
      items: [line],
    });
    setInvoices((prev) => [invoice, ...prev].slice(0, 1000));
    const reminderDate = getFutureDateStr(reminderMonths);

    const upsertCustomerFromOrder = (prev: Customer[]) => {
      const normalizedPhone = normalizePhone(order.customerPhone);
      const existingIndex = prev.findIndex((item) => normalizePhone(item.phone) === normalizedPhone);
      const existing = existingIndex >= 0 ? prev[existingIndex] : null;
      const nextCustomer: Customer = {
        id: existing?.id || crypto.randomUUID(),
        name: order.customerName,
        phone: order.customerPhone,
        email: existing?.email || '',
        location: order.customerLocation,
        neighborhood: existing?.neighborhood || '',
        notes: existing?.notes || 'تمت إضافته تلقائيا من إتمام الطلب',
        isInstalled: true,
        serviceType: mapHomeInstallationToServiceType(order.serviceText),
        serviceText: order.serviceText,
        paymentType: paidAmount > 0 ? (order.paymentType === 'network' ? 'network' : 'cash') : 'unspecified',
        cashPrice: paidAmount > 0 ? String(paidAmount) : '',
        sparePartType: existing?.sparePartType || '',
        appointmentDate: order.appointmentDate,
        appointmentTime: order.appointmentTime,
        reminderDate,
        createdAt: existing?.createdAt || new Date().toISOString(),
      };

      if (existingIndex === -1) return [nextCustomer, ...prev];
      return prev.map((item, index) => (index === existingIndex ? nextCustomer : item));
    };
    if (order.department === 'business') {
      setCustomers((prev) => upsertCustomerFromOrder(prev));
    } else if (order.department === 'homes') {
      setHomeCustomers((prev) => upsertCustomerFromOrder(prev));
    } else {
      setWebsiteCustomers((prev) => upsertCustomerFromOrder(prev));
    }

    const paymentStatusForJob: TechnicianJob['paymentType'] =
      paidAmount > 0 ? (order.paymentType === 'network' ? 'network' : 'cash') : 'pending';
    setTechnicianJobs((prev) =>
      prev.map((job) =>
        job.department === order.department && job.customerId === order.id && job.status === 'assigned'
          ? {
              ...job,
              status: 'completed',
              amount: paidAmount,
              paymentType: paymentStatusForJob,
              completedAt: new Date().toISOString(),
            }
          : job,
      ),
    );

    setSalesOrders((prev) =>
      prev.map((item) =>
        item.id === order.id
          ? {
              ...item,
              amount: paidAmount,
              paidAmount,
              amountStatus: paidAmount > 0 ? 'set' : 'pending',
              status: 'completed',
              reminderMonths,
              reminderDate,
              invoiceId: invoice.id,
            }
          : item,
      ),
    );
    await downloadInvoicePdf(invoice);
    sendInvoiceToCustomer(invoice);
  };

  const updateCompletedSalesOrderAmount = (order: SalesOrder) => {
    const paidInput = prompt('حدث المبلغ المدفوع:', String(order.paidAmount || order.amount || ''));
    if (paidInput === null) return;
    const nextPaidAmount = Number(paidInput.trim() || '0');
    if (!Number.isFinite(nextPaidAmount) || nextPaidAmount < 0) {
      alert('المبلغ غير صحيح.');
      return;
    }

    const paymentStatusForJob: TechnicianJob['paymentType'] =
      nextPaidAmount > 0 ? (order.paymentType === 'network' ? 'network' : 'cash') : 'pending';

    setSalesOrders((prev) =>
      prev.map((item) =>
        item.id === order.id
          ? {
              ...item,
              amount: nextPaidAmount,
              paidAmount: nextPaidAmount,
              amountStatus: nextPaidAmount > 0 ? 'set' : 'pending',
            }
          : item,
      ),
    );

    setTechnicianJobs((prev) =>
      prev.map((job) =>
        job.department === order.department && job.customerId === order.id
          ? {
              ...job,
              amount: nextPaidAmount,
              paymentType: paymentStatusForJob,
            }
          : job,
      ),
    );

    const nextPaymentType: Customer['paymentType'] =
      nextPaidAmount > 0 ? (order.paymentType === 'network' ? 'network' : 'cash') : 'unspecified';
    const updateCustomerPayment = (prev: Customer[]): Customer[] =>
      prev.map((item) =>
        normalizePhone(item.phone) === normalizePhone(order.customerPhone)
          ? {
              ...item,
              paymentType: nextPaymentType,
              cashPrice: nextPaidAmount > 0 ? String(nextPaidAmount) : '',
            }
          : item,
      );

    if (order.department === 'business') {
      setCustomers((prev) => updateCustomerPayment(prev));
    } else if (order.department === 'homes') {
      setHomeCustomers((prev) => updateCustomerPayment(prev));
    } else {
      setWebsiteCustomers((prev) => updateCustomerPayment(prev));
    }

    if (order.invoiceId) {
      setInvoices((prev) =>
        prev.map((invoice) => {
          if (invoice.id !== order.invoiceId) return invoice;
          const nextItems = invoice.items.map((item, index) =>
            index === 0
              ? {
                  ...item,
                  unitPrice: Math.max(0, nextPaidAmount),
                  quantity: 1,
                }
              : item,
          );
          const totals = nextItems.reduce(
            (acc, item) => {
              const row = getInvoiceLineBreakdown(item);
              acc.subtotal += row.subtotal;
              acc.taxTotal += row.tax;
              acc.total += row.total;
              return acc;
            },
            { subtotal: 0, taxTotal: 0, total: 0 },
          );
          return {
            ...invoice,
            items: nextItems,
            subtotal: totals.subtotal,
            taxTotal: totals.taxTotal,
            total: totals.total,
          };
        }),
      );
    }

    alert('تم تحديث المبلغ المدفوع.');
  };

  const glassPanel = 'border border-white/15 bg-white/[0.08] backdrop-blur-xl shadow-[0_12px_40px_rgba(0,0,0,0.35)]';
  const glassSoft = 'border border-white/10 bg-white/[0.06] backdrop-blur-lg';
  const glassInput = 'w-full rounded-xl border border-white/15 bg-black/30 px-4 py-2 text-sm text-white placeholder:text-slate-400 outline-none focus:border-cyan-300/60 focus:ring-2 focus:ring-cyan-400/25';

  return (
    <div
      className={`min-h-screen bg-[#05070d] pb-12 font-sans text-slate-100 ${resolvedTheme === 'light' ? 'app-theme-light' : 'app-theme-dark'}`}
      dir="rtl"
    >
      <div className="pointer-events-none fixed inset-0 bg-[radial-gradient(circle_at_10%_0%,rgba(56,189,248,0.14),transparent_45%),radial-gradient(circle_at_90%_5%,rgba(147,51,234,0.16),transparent_40%),linear-gradient(180deg,#05070d,#02040a)]" />
      <header className="sticky top-0 z-20 border-b border-white/10 bg-black/40 px-4 py-4 text-white backdrop-blur-2xl">
        <div className="mx-auto flex max-w-[1500px] items-center justify-between">
          <div className="flex items-center gap-3">
            <img
              src={APP_LOGO_URL}
              alt="شعار التطبيق"
              className="h-10 w-10 rounded-xl border border-white/20 bg-white/10 object-contain"
            />
            <div>
              <h1 className="text-2xl font-bold tracking-tight text-white">إدارة العملاء الذكية</h1>
              <p className="text-sm text-slate-300">واجهة أسرع وتنظيم أسهل</p>
            </div>
          </div>
          <div className="text-xs text-slate-400">القوائم والإجراءات السريعة في الشريط الجانبي يمين الشاشة</div>
        </div>
      </header>

      <input type="file" accept=".xlsx,.xls" className="hidden" ref={fileInputRef} onChange={handleImport} />
      <input type="file" accept=".json" className="hidden" ref={backupInputRef} onChange={handleImportBackup} />
      <input type="file" accept=".xlsx,.xls" className="hidden" ref={catalogImportInputRef} onChange={handleCatalogImport} />

      <div className="relative mx-auto mt-4 flex w-full max-w-[1500px] flex-col gap-4 px-4 lg:flex-row">
        <aside className={`h-fit w-full rounded-2xl p-4 lg:sticky lg:top-24 lg:w-72 ${glassPanel}`}>
          <div className="mb-3 grid grid-cols-1 gap-2">
            <button
              onClick={() => {
                if (activePage === 'websiteOrders') {
                  setShowCashier(true);
                  setCashierTab('orders');
                  setOrderDepartmentDraft('website');
                  return;
                }
                if (activeDepartment === 'business') {
                  openCreateForm();
                  return;
                }
                openHomeCreateForm();
              }}
              className="w-full rounded-xl bg-cyan-400/90 px-3 py-2 text-right text-sm font-bold text-slate-900"
            >
              <Plus size={14} className="ml-1 inline" /> {activePage === 'websiteOrders' ? 'إضافة طلب موقع' : activeDepartment === 'business' ? 'إضافة عميل' : 'إضافة عميل منزل'}
            </button>
            <button
              onClick={() => {
                setShowCashier(true);
                setCashierTab('orders');
              }}
              className="w-full rounded-xl border border-emerald-300/40 bg-emerald-500/20 px-3 py-2 text-right text-sm font-bold text-emerald-100"
            >
              <ShoppingCart size={14} className="ml-1 inline" /> إضافة طلب
            </button>
            <button
              onClick={() => {
                setShowCashier(true);
                setCashierTab('invoice');
              }}
              className="w-full rounded-xl border border-cyan-300/40 bg-cyan-500/20 px-3 py-2 text-right text-sm font-bold text-cyan-100"
            >
              <Receipt size={14} className="ml-1 inline" /> نظام الكاشير
            </button>
          </div>

          <div className="mb-4 text-sm font-bold text-cyan-200">القائمة</div>
          <div className="space-y-2">
            <button onClick={() => setActivePage('crm')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activePage === 'crm' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>العملاء</button>
            <button onClick={() => setActivePage('websiteOrders')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activePage === 'websiteOrders' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>طلبات الموقع الإلكتروني</button>
            <button onClick={() => setActivePage('reports')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activePage === 'reports' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>التقارير</button>
            <button onClick={() => setActivePage('reminders')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activePage === 'reminders' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>قائمة التذكير</button>
          </div>

          <div className="my-4 h-px bg-white/10" />
          <div className="mb-2 text-xs font-bold text-slate-300">القسم</div>
          <div className="space-y-2">
            <button onClick={() => setActiveDepartment('business')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activeDepartment === 'business' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>المطاعم والكافيهات</button>
            <button onClick={() => setActiveDepartment('homes')} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${activeDepartment === 'homes' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-100'}`}>قسم المنازل</button>
            <button
              onClick={quickTransferCustomerByPhone}
              className="w-full rounded-xl border border-amber-300/40 bg-amber-500/20 px-3 py-2 text-right text-sm font-bold text-amber-100"
            >
              <Building2 size={14} className="ml-1 inline" /> تحويل عميل بين القسمين
            </button>
          </div>

          <div className="my-4 h-px bg-white/10" />
          <button
            onClick={() => setShowQuickSettings((prev) => !prev)}
            className="mb-2 flex w-full items-center justify-between rounded-xl border border-white/15 bg-white/10 px-3 py-2 text-xs font-bold text-slate-200"
          >
            <span>الإعدادات</span>
            <span>{showQuickSettings ? 'إخفاء' : 'إظهار'}</span>
          </button>
          {showQuickSettings && <div className="space-y-2">
            <div className={`rounded-xl p-2 ${glassSoft}`}>
              <div className="mb-2 text-xs font-bold text-slate-300">المظهر</div>
              <div className="grid grid-cols-3 gap-2">
                <button
                  onClick={() => setThemeMode('system')}
                  className={`rounded-lg px-2 py-1.5 text-xs ${themeMode === 'system' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-200'}`}
                >
                  <Monitor size={12} className="ml-1 inline" /> نظام
                </button>
                <button
                  onClick={() => setThemeMode('dark')}
                  className={`rounded-lg px-2 py-1.5 text-xs ${themeMode === 'dark' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-200'}`}
                >
                  <Moon size={12} className="ml-1 inline" /> داكن
                </button>
                <button
                  onClick={() => setThemeMode('light')}
                  className={`rounded-lg px-2 py-1.5 text-xs ${themeMode === 'light' ? 'bg-cyan-400/90 font-bold text-slate-900' : 'bg-white/10 text-slate-200'}`}
                >
                  <Sun size={12} className="ml-1 inline" /> فاتح
                </button>
              </div>
            </div>
            <button onClick={() => fileInputRef.current?.click()} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${glassSoft}`}><Upload size={14} className="ml-1 inline" /> استيراد</button>
            <button onClick={() => exportToExcel(activeDepartment === 'business' ? customers : homeCustomers)} className={`w-full rounded-xl px-3 py-2 text-right text-sm ${glassSoft}`}><Download size={14} className="ml-1 inline" /> تصدير</button>
            <button onClick={() => setShowWhatsAppWebPopup(true)} className="w-full rounded-xl border border-emerald-300/40 bg-emerald-500/20 px-3 py-2 text-right text-sm text-emerald-100"><QrCode size={14} className="ml-1 inline" /> واتساب ويب QR</button>
            <button onClick={openWhatsAppFromSettings} className="w-full rounded-xl border border-emerald-300/40 bg-emerald-500/15 px-3 py-2 text-right text-sm text-emerald-100"><MessageCircle size={14} className="ml-1 inline" /> مراسلة عميل واتساب</button>
            <button onClick={() => { setShowCashier(true); setCashierTab('invoice'); }} className="w-full rounded-xl bg-cyan-400/90 px-3 py-2 text-right text-sm font-bold text-slate-900"><Receipt size={14} className="ml-1 inline" /> نظام الكاشير</button>
            <div className="relative pt-1">
              <button onClick={() => setShowSettings((p) => !p)} className="w-full rounded-xl border border-white/15 bg-white/10 px-3 py-2 text-right text-sm">
                <Settings size={14} className="ml-1 inline" /> إعدادات متقدمة
              </button>
              {showSettings && (
                <div className={`absolute right-0 top-12 z-30 w-64 rounded-2xl py-2 text-slate-100 ${glassPanel}`}>
                  <button
                    onClick={() => {
                      downloadExcelTemplate();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <FileSpreadsheet size={15} className="text-green-600" /> تحميل قالب إكسيل
                  </button>
                  <button
                    onClick={() => {
                      downloadHomeExcelTemplate();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <FileSpreadsheet size={15} className="text-cyan-400" /> تحميل قالب عملاء المنازل
                  </button>
                  <button
                    onClick={() => {
                      exportFullSystemBackup();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <DatabaseBackup size={15} className="text-blue-600" /> نسخة احتياطية كاملة
                  </button>
                  <button
                    onClick={() => {
                      backupInputRef.current?.click();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <Upload size={15} className="text-orange-600" /> استعادة نسخة احتياطية
                  </button>
                  <button
                    onClick={() => {
                      addTechnician();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <Phone size={15} className="text-purple-600" /> إضافة فني (اسم + جوال)
                  </button>
                  <button
                    onClick={() => {
                      addTestAccount();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <MessageCircle size={15} className="text-emerald-600" /> إضافة حساب تجربة رسائل
                  </button>
                  <button
                    onClick={() => {
                      openWhatsAppFromSettings();
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <MessageCircle size={15} className="text-emerald-300" /> مراسلة عميل واتساب
                  </button>
                  <button
                    onClick={() => {
                      setShowCashier(true);
                      setCashierTab('invoice');
                      setShowSettings(false);
                    }}
                    className="flex w-full items-center gap-2 px-4 py-2 text-right text-sm hover:bg-white/10"
                  >
                    <Receipt size={15} className="text-cyan-300" /> نظام الكاشير والفواتير
                  </button>
                  <div className="px-4 py-2 text-xs text-slate-300">عدد الفنيين المحفوظين: {technicians.length}</div>
                  <div className="px-4 py-2 text-xs text-slate-300">عدد حسابات التجربة: {testAccounts.length}</div>
                </div>
              )}
            </div>
          </div>}
        </aside>

        <div className="min-w-0 flex-1">

      {activePage === 'crm' ? activeDepartment === 'business' ? (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className="mb-6 grid grid-cols-2 gap-3 md:grid-cols-12">
            <button
              onClick={() => setActiveTab('all')}
              className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-2 ${glassPanel} ${activeTab === 'all' ? 'ring-1 ring-cyan-400/70' : ''}`}
            >
              <div className="mb-1 text-xs text-slate-300 md:text-sm">كل العملاء</div>
              <div className="text-xl font-bold text-white md:text-2xl">{customers.length}</div>
            </button>
            <button
              onClick={() => setActiveTab('unsent')}
              className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-4 ${glassPanel} ${activeTab === 'unsent' ? 'ring-1 ring-sky-300/70' : ''}`}
            >
              <div className="mb-1 text-sm text-slate-300">لم يتم الإرسال لهم</div>
              <div className="text-2xl font-bold text-sky-200">{unsentCount}</div>
            </button>
            <button
              onClick={() => setActiveTab('installed')}
                  className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-2 ${glassPanel} ${activeTab === 'installed' ? 'ring-1 ring-emerald-400/70' : ''}`}
            >
              <div className="mb-1 text-sm text-slate-300">تم التركيب</div>
              <div className="text-2xl font-bold text-white">{installedCount}</div>
            </button>
            <button
              onClick={() => setActiveTab('pending')}
                  className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-2 ${glassPanel} ${activeTab === 'pending' ? 'ring-1 ring-amber-400/70' : ''}`}
            >
              <div className="mb-1 text-sm text-slate-300">قيد الانتظار</div>
              <div className="text-2xl font-bold text-white">{pendingCount}</div>
            </button>
            <button
              onClick={() => setActiveTab('reminders')}
                  className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-2 ${glassPanel} ${activeTab === 'reminders' ? 'ring-1 ring-rose-400/70' : ''}`}
            >
              <div className="mb-1 text-sm text-slate-300">تنبيهات مستحقة خلال أسبوع</div>
              <div className="text-2xl font-bold text-red-600">{remindersCount}</div>
            </button>
            <button
              onClick={() => setActiveTab('sent')}
                  className={`rounded-2xl p-4 text-right transition duration-300 hover:-translate-y-0.5 md:col-span-2 ${glassPanel} ${activeTab === 'sent' ? 'ring-1 ring-indigo-400/70' : ''}`}
            >
              <div className="mb-1 text-sm text-slate-300">تم الإرسال</div>
              <div className="text-2xl font-bold text-indigo-700">{businessSentLog.length}</div>
            </button>
          </div>

          {activeTab !== 'sent' && (
            <div className="mb-6 grid grid-cols-1 gap-3 md:grid-cols-4">
              <div className="relative md:col-span-2">
                <input
                  value={searchTerm}
                  onChange={(e) => {
                    handleBusinessSearchInput(e.target.value);
                  }}
                  type="text"
                  placeholder="ابحث بالاسم أو الجوال أو الموقع"
                  className={glassInput}
                />
                <Search className="absolute left-3 top-3.5 text-slate-400" size={19} />
              </div>
              <select
                value={neighborhoodFilter}
                onChange={(e) => setNeighborhoodFilter(e.target.value)}
                className={glassInput}
              >
                <option value="all">كل الأحياء</option>
                {neighborhoods.map((name) => (
                  <option key={name} value={name}>
                    {name}
                  </option>
                ))}
              </select>
              <select
                value={serviceFilter}
                onChange={(e) => setServiceFilter(e.target.value as 'all' | ServiceType)}
                className={glassInput}
              >
                <option value="all">كل أنواع الخدمات</option>
                {serviceOptions
                  .filter((s) => s.value !== 'none')
                  .map((option) => (
                    <option key={option.value} value={option.value}>
                      {option.label}
                    </option>
                  ))}
              </select>
            </div>
          )}

          {isSearchPending && (
            <div className="mb-4 text-xs text-cyan-200">جاري تحديث نتائج البحث...</div>
          )}

          <section className={`mb-6 rounded-2xl p-4 ${glassPanel}`}>
            <div className="mb-2 flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">قائمة التذكير</h3>
              <span className="text-xs text-slate-300">{businessReminderQueue.length} عميل</span>
            </div>
            {businessReminderQueue.length === 0 ? (
              <div className="text-xs text-slate-400">لا توجد مواعيد تذكير مسجلة.</div>
            ) : (
              <div className="space-y-2">
                {businessReminderQueue.slice(0, 8).map((entry) => (
                  <div
                    key={entry.customer.id}
                    className={`rounded-lg px-3 py-2 text-xs ${entry.isUrgent ? 'border border-rose-300/40 bg-rose-500/20 text-rose-100' : 'border border-white/10 bg-white/5 text-slate-200'}`}
                  >
                    <div className="font-bold">{entry.customer.name}</div>
                    <div dir="ltr">{entry.customer.phone}</div>
                    <div>
                      موعد التذكير: {entry.customer.reminderDate} -
                      {entry.daysLeft <= 0 ? ' مستحق الآن' : ` باقي ${entry.daysLeft} يوم`}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>

          {activeTab !== 'sent' && selectedCustomers.size > 0 && (
            <div className={`mb-6 flex flex-wrap items-center justify-between gap-3 rounded-2xl p-4 ${glassPanel}`}>
              <div className="flex items-center gap-3">
                <span className="rounded-lg bg-blue-100 px-3 py-1 text-sm font-bold text-blue-700">
                  تم تحديد {selectedCustomers.size} عميل
                </span>
                <button onClick={toggleSelectAll} className="text-sm text-gray-700">
                  {selectedCustomers.size === filteredCustomers.length ? <CheckSquare size={16} className="inline" /> : <Square size={16} className="inline" />} تحديد الكل
                </button>
              </div>
              <div className="flex items-center gap-2">
                <button onClick={() => setShowBulkMessage(true)} className="rounded-xl bg-emerald-500/90 px-4 py-2 text-sm font-bold text-slate-950">
                  <Send size={16} className="ml-1 inline" /> رسالة جماعية
                </button>
                <button onClick={deleteSelected} className="rounded-xl border border-rose-300/30 bg-rose-500/15 px-4 py-2 text-sm font-bold text-rose-200">
                  <Trash2 size={16} className="ml-1 inline" /> حذف المحدد
                </button>
              </div>
            </div>
          )}

          {activeTab === 'sent' ? (
            <div className="space-y-3">
              {businessSentLog.length === 0 ? (
                <div className={`rounded-2xl py-20 text-center text-slate-400 ${glassPanel}`}>لا توجد رسائل مرسلة بعد</div>
              ) : (
                businessSentLog.map((log) => (
                  <div key={log.id} className={`rounded-2xl p-4 ${glassPanel}`}>
                    <div className="mb-2 flex items-center justify-between gap-2">
                      <div className="text-xs font-bold text-indigo-700">تم الإرسال</div>
                      <div className="flex items-center gap-2">
                        {log.customerId && (
                          <button
                            onClick={() => deleteCustomerSentHistory(log.customerId, log.customerName)}
                            className="rounded-md border border-amber-300/30 bg-amber-500/15 px-2 py-1 text-xs font-bold text-amber-200"
                          >
                            حذف سجل العميل
                          </button>
                        )}
                        <button
                          onClick={() => deleteSentLogEntry(log.id)}
                          className="rounded-md bg-red-50 px-2 py-1 text-xs font-bold text-red-600"
                        >
                          <Trash2 size={12} className="ml-1 inline" /> حذف الرسالة
                        </button>
                      </div>
                    </div>
                    <div className="mb-1 text-sm font-bold text-white">
                      {log.customerName} - <span dir="ltr">{log.customerPhone}</span>
                    </div>
                    <div className="text-xs text-slate-400">{new Date(log.createdAt).toLocaleString('ar-SA')}</div>
                    <div className={`mt-2 whitespace-pre-wrap break-words rounded-xl p-2 text-sm text-slate-200 ${glassSoft}`}>{log.message || 'تم فتح محادثة واتساب بدون نص جاهز'}</div>
                    <div className="mt-2 text-xs text-slate-400">
                      المصدر:{' '}
                      {log.source === 'bulk' ? 'رسالة جماعية' : log.source === 'technician' ? 'إرسال للفني' : 'رسالة فردية'}
                    </div>
                    {log.hasImage && <div className="mt-2 text-xs font-bold text-green-700">مرفق معها صورة</div>}
                  </div>
                ))
              )}
            </div>
          ) : filteredCustomers.length === 0 ? (
            <div className={`rounded-2xl py-20 text-center text-slate-400 ${glassPanel}`}>
              <Users className="mx-auto mb-3" size={44} />
              لا توجد نتائج مطابقة
            </div>
          ) : (
            <>
            <div className="grid grid-cols-1 gap-5 md:grid-cols-2 xl:grid-cols-3">
              {visibleFilteredCustomers.map((customer) => {
                const sendLock = getMessageResendLock(customer.id);
                return (
                <div
                  key={customer.id}
                  className={`rounded-2xl p-5 transition duration-300 hover:-translate-y-0.5 ${glassPanel} ${selectedCustomers.has(customer.id) ? 'ring-1 ring-cyan-400/70' : ''}`}
                >
                  <div className="mb-4 flex items-start justify-between gap-2">
                    <div className="flex items-start gap-3">
                      <button onClick={() => toggleSelection(customer.id)} className="mt-1 text-gray-400">
                        {selectedCustomers.has(customer.id) ? <CheckSquare size={18} className="text-blue-600" /> : <Square size={18} />}
                      </button>
                      <div>
                        <h3 className="text-lg font-bold text-white">{customer.name}</h3>
                        <div className="mt-1 text-xs text-slate-400">{customer.neighborhood || 'بدون حي'}</div>
                      </div>
                    </div>
                    <span className={`rounded-full px-2 py-1 text-xs font-bold ${customer.isInstalled ? 'bg-green-100 text-green-700' : 'bg-yellow-100 text-yellow-700'}`}>
                      {customer.isInstalled ? 'مركب' : 'انتظار'}
                    </span>
                  </div>

                  <div className="space-y-2 text-sm text-slate-300">
                    <div>
                      <Phone size={14} className="ml-1 inline text-gray-400" />
                      <span dir="ltr">{customer.phone}</span>
                    </div>
                    {customer.email && (
                      <div>
                        <Mail size={14} className="ml-1 inline text-gray-400" /> {customer.email}
                      </div>
                    )}
                    {customer.location && (
                      <div>
                        <MapPin size={14} className="ml-1 inline text-gray-400" /> {customer.location}
                      </div>
                    )}
                    <div className="rounded-lg bg-gray-50 px-2 py-1.5">
                      <Wrench size={14} className="ml-1 inline text-blue-600" /> {customer.serviceText || serviceLabel(customer.serviceType)}
                      {customer.sparePartType ? ` - ${customer.sparePartType}` : ''}
                    </div>
                    {!!customer.reminderDate && (
                      <div className={`rounded-lg px-2 py-1.5 font-semibold ${isReminderDue(customer.reminderDate) ? 'bg-red-50 text-red-600' : 'bg-blue-50 text-blue-700'}`}>
                        <Bell size={14} className="ml-1 inline" /> متابعة: {customer.reminderDate}
                      </div>
                    )}
                    {sendLock.locked && (
                      <div className="rounded-lg border border-amber-300/35 bg-amber-500/15 px-2 py-1.5 text-xs font-bold text-amber-200">
                        تم الإرسال خلال آخر أسبوع. متاح بعد {sendLock.remainingDays} يوم ({sendLock.nextAllowedDate})
                      </div>
                    )}
                    {(customer.appointmentDate || customer.appointmentTime) && (
                      <div className="rounded-lg bg-indigo-50 px-2 py-1.5 text-indigo-700">
                        <Calendar size={14} className="ml-1 inline" /> موعد الطلب: {customer.appointmentDate || '-'} {customer.appointmentTime || ''}
                      </div>
                    )}
                    {customer.notes && (
                      <div className="pt-2 text-gray-500">
                        <FileText size={14} className="ml-1 inline text-gray-400" /> {customer.notes}
                      </div>
                    )}
                  </div>

                  <div className="mt-4 grid grid-cols-2 gap-2">
                    <button
                      onClick={() => handleCustomerWhatsApp(customer)}
                      disabled={sendLock.locked}
                      className={`rounded-xl py-2 text-center text-sm font-bold text-white ${sendLock.locked ? 'cursor-not-allowed bg-slate-500/50' : 'bg-green-600'}`}
                    >
                      <MessageCircle size={14} className="ml-1 inline" /> {sendLock.locked ? 'مؤجل أسبوع' : 'واتساب'}
                    </button>
                    <button onClick={() => sendRequestToTechnician(customer)} className="rounded-xl bg-purple-600 py-2 text-sm font-bold text-white">
                      <Send size={14} className="ml-1 inline" /> إرسال للفني
                    </button>
                    <button
                      onClick={() =>
                        openHarajReviewModal({
                          id: customer.id,
                          name: customer.name,
                          phone: customer.phone,
                          location: customer.location,
                          department: 'business',
                        })
                      }
                      className="rounded-xl border border-amber-300/35 bg-amber-500/20 py-2 text-sm font-bold text-amber-100"
                    >
                      <Star size={14} className="ml-1 inline" /> تقييم حراج
                    </button>
                    <button onClick={() => openEditForm(customer)} className="rounded-xl bg-gray-100 py-2 text-sm font-bold text-gray-700">
                      تعديل
                    </button>
                    <button onClick={() => handleDelete(customer.id)} className="rounded-xl bg-red-50 py-2 text-sm font-bold text-red-600">
                      حذف
                    </button>
                    <button
                      onClick={() => openCustomerReport(customer, 'business')}
                      className="col-span-2 rounded-xl border border-cyan-300/35 bg-cyan-500/15 py-2 text-sm font-bold text-cyan-100"
                    >
                      <FileText size={14} className="ml-1 inline" /> تقرير العميل
                    </button>
                    <button
                      onClick={() => transferCustomerDepartment(customer, 'business')}
                      className="col-span-2 rounded-xl border border-amber-300/35 bg-amber-500/20 py-2 text-sm font-bold text-amber-100"
                    >
                      تحويل إلى قسم المنازل
                    </button>
                  </div>
                </div>
              )})}
            </div>
            {filteredCustomers.length > visibleFilteredCustomers.length && (
              <div className="mt-4 text-center">
                <button
                  onClick={() => setVisibleCustomerCount((prev) => prev + 120)}
                  className="rounded-xl border border-white/15 bg-white/10 px-4 py-2 text-sm font-bold text-slate-100"
                >
                  عرض المزيد ({visibleFilteredCustomers.length} / {filteredCustomers.length})
                </button>
              </div>
            )}
            </>
          )}
        </main>
      ) : (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className="mb-3 grid grid-cols-1 gap-3 md:grid-cols-3">
            <button
              onClick={() => {
                setHomeSummaryFocus('pending');
                setHomeStatusFilter('pending');
              }}
              className={`rounded-2xl p-4 text-right ${glassPanel} ${homeSummaryFocus === 'pending' ? 'ring-1 ring-cyan-300/70' : ''}`}
            >
              <div className="text-sm text-slate-300">طلبات المنازل المعلقة</div>
              <div className="text-2xl font-bold text-cyan-200">{pendingHomeOrdersCount}</div>
            </button>
            <button
              onClick={() => {
                setHomeSummaryFocus('completed');
                setHomeStatusFilter('completed');
              }}
              className={`rounded-2xl p-4 text-right ${glassPanel} ${homeSummaryFocus === 'completed' ? 'ring-1 ring-emerald-300/70' : ''}`}
            >
              <div className="text-sm text-slate-300">طلبات مكتملة</div>
              <div className="text-2xl font-bold text-emerald-300">{completedHomeOrdersCount}</div>
            </button>
            <button
              onClick={() => {
                setHomeSummaryFocus('customers');
                setHomeStatusFilter('all');
              }}
              className={`rounded-2xl p-4 text-right ${glassPanel} ${homeSummaryFocus === 'customers' ? 'ring-1 ring-indigo-300/70' : ''}`}
            >
              <div className="text-sm text-slate-300">عملاء مضافين بعد الإكمال</div>
              <div className="text-2xl font-bold text-white">{homeCustomers.length}</div>
            </button>
          </div>

          <div className={`mb-6 rounded-xl p-3 text-sm text-slate-200 ${glassSoft}`}>{homeSummaryHint}</div>

          <div className="mb-6 grid grid-cols-1 gap-3 md:grid-cols-4">
            <input
              value={homeSearchTerm}
              onChange={(e) => handleHomeSearchInput(e.target.value)}
              placeholder="بحث باسم العميل أو الجوال أو المصدر"
              className={`${glassInput} md:col-span-3`}
            />
            <select value={homeStatusFilter} onChange={(e) => setHomeStatusFilter(e.target.value as 'all' | 'pending' | 'completed')} className={glassInput}>
              <option value="pending">المعلقة</option>
              <option value="completed">المكتملة</option>
              <option value="all">الكل</option>
            </select>
          </div>
          {isSearchPending && <div className="mb-4 text-xs text-cyan-200">جاري تحديث نتائج البحث...</div>}

          <section className={`mb-6 rounded-2xl p-4 ${glassPanel}`}>
            <div className="mb-2 flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">قائمة تذكير عملاء المنازل</h3>
              <span className="text-xs text-slate-300">{homeReminderQueue.length} عميل</span>
            </div>
            {homeReminderQueue.length === 0 ? (
              <div className="text-xs text-slate-400">لا توجد متابعات مسجلة حاليا.</div>
            ) : (
              <div className="space-y-2">
                {homeReminderQueue.slice(0, 8).map((entry) => (
                  <div
                    key={entry.customer.id}
                    className={`rounded-lg px-3 py-2 text-xs ${entry.isUrgent ? 'border border-rose-300/40 bg-rose-500/20 text-rose-100' : 'border border-white/10 bg-white/5 text-slate-200'}`}
                  >
                    <div className="font-bold">{entry.customer.name}</div>
                    <div dir="ltr">{entry.customer.phone}</div>
                    <div>
                      موعد التذكير: {entry.customer.reminderDate} -
                      {entry.daysLeft <= 0 ? ' مستحق الآن' : ` باقي ${entry.daysLeft} يوم`}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>

          {filteredHomeOrders.length === 0 ? (
            <div className={`rounded-2xl py-20 text-center text-slate-400 ${glassPanel}`}>لا توجد طلبات في قسم المنازل</div>
          ) : (
            <div className="grid grid-cols-1 gap-5 lg:grid-cols-2">
              {filteredHomeOrders.map((order) => (
                <div key={order.id} className={`rounded-2xl p-5 ${glassPanel}`}>
                  <div className="mb-3 flex items-start justify-between">
                    <div>
                      <h3 className="text-lg font-bold text-white">{order.name}</h3>
                      <div className="text-xs text-slate-400">المصدر: {order.source || 'حراج'}</div>
                    </div>
                    <span className={`rounded-full px-2 py-1 text-xs font-bold ${order.status === 'completed' ? 'bg-emerald-500/20 text-emerald-200' : 'bg-amber-500/20 text-amber-200'}`}>
                      {order.status === 'completed' ? 'مكتمل' : 'معلق'}
                    </span>
                  </div>
                  <div className="space-y-1 text-sm text-slate-300">
                    <div><Phone size={14} className="ml-1 inline" /><span dir="ltr">{order.phone}</span></div>
                    {order.email && <div><Mail size={14} className="ml-1 inline" />{order.email}</div>}
                    {order.location && <div><MapPin size={14} className="ml-1 inline" />{order.location}</div>}
                    {order.installationType && <div className="text-xs text-cyan-200">الخدمة: {order.installationType}</div>}
                    <div className="rounded-lg bg-indigo-500/15 px-2 py-1 text-indigo-200">تذكير ما بعد البيع: بعد {formatReminderMonthsLabel(order.reminderPlanMonths)}</div>
                    {(order.appointmentDate || order.appointmentTime) && <div className="text-xs text-slate-400">الموعد: {order.appointmentDate || '-'} {order.appointmentTime || ''}</div>}
                    {order.notes && <div className="text-xs text-slate-400">{order.notes}</div>}
                  </div>
                  <div className="mt-4 grid grid-cols-2 gap-2">
                    <button onClick={() => sendHomeOrderToTechnician(order)} className="rounded-xl bg-purple-600 py-2 text-sm font-bold text-white">إرسال للفني</button>
                    <button
                      onClick={() => {
                        setMessageTarget({
                          id: order.id,
                          name: order.name,
                          phone: order.phone,
                          location: order.location,
                          appointmentDate: order.appointmentDate,
                          appointmentTime: order.appointmentTime,
                          department: 'homes',
                        });
                        setDirectMessageText(
                          `السلام عليكم {اسم_العميل}\nنود متابعة طلبكم: ${order.installationType || 'طلب خدمة'}\nموعد الزيارة: {تاريخ_الموعد} الساعة {وقت_الموعد}\nالتاريخ: {التاريخ}`,
                        );
                        setDirectMessageTemplateId('');
                        setDirectMessageDateDraft(order.appointmentDate || '');
                        setDirectMessageTimeDraft(order.appointmentTime || '');
                        setShowDirectMessageModal(true);
                      }}
                      className="rounded-xl bg-emerald-500 py-2 text-sm font-bold text-slate-950"
                    >
                      واتساب العميل
                    </button>
                    <button
                      onClick={() =>
                        setCustomerReportTarget({
                          id: order.id,
                          name: order.name,
                          phone: order.phone,
                          department: 'homes',
                        })
                      }
                      className="rounded-xl border border-cyan-300/35 bg-cyan-500/15 py-2 text-sm font-bold text-cyan-100"
                    >
                      تقرير العميل
                    </button>
                    <button
                      onClick={() =>
                        openHarajReviewModal({
                          id: order.id,
                          name: order.name,
                          phone: order.phone,
                          location: order.location,
                          department: 'homes',
                        })
                      }
                      className="rounded-xl border border-amber-300/35 bg-amber-500/20 py-2 text-sm font-bold text-amber-100"
                    >
                      <Star size={14} className="ml-1 inline" /> تقييم حراج
                    </button>
                    <button onClick={() => openHomeEditForm(order)} className="rounded-xl bg-gray-100 py-2 text-sm font-bold text-gray-700">تعديل</button>
                    {order.status === 'pending' ? (
                      <button onClick={() => completeHomeOrder(order)} className="rounded-xl bg-emerald-500 py-2 text-sm font-bold text-slate-950">تم التنفيذ</button>
                    ) : (
                      <button disabled className="cursor-not-allowed rounded-xl bg-emerald-500/30 py-2 text-sm font-bold text-emerald-100">مضاف للعملاء</button>
                    )}
                    <button onClick={() => deleteHomeOrder(order.id)} className="rounded-xl bg-red-50 py-2 text-sm font-bold text-red-600">حذف</button>
                  </div>
                </div>
              ))}
            </div>
          )}

          <section className={`mt-6 rounded-2xl p-5 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">عملاء قسم المنازل</h3>
            {homeCustomers.length === 0 ? (
              <div className="text-sm text-slate-400">لا يوجد عملاء منازل بعد. أكمل أي طلب ليظهر هنا.</div>
            ) : (
              <div className="space-y-2">
                <div className={`mb-2 flex flex-wrap items-center justify-between gap-2 rounded-xl p-3 ${glassSoft}`}>
                  <div className="text-xs text-slate-300">تم تحديد {selectedHomeCustomerIds.size} من {homeCustomers.length} عميل</div>
                  <div className="flex items-center gap-2">
                    <button onClick={toggleSelectAllHomeCustomers} className="rounded-lg border border-white/20 bg-white/10 px-3 py-1.5 text-xs text-slate-100">
                      {selectedHomeCustomerIds.size === homeCustomers.length && homeCustomers.length > 0 ? 'إلغاء تحديد الكل' : 'تحديد الكل'}
                    </button>
                    <button
                      onClick={() => setShowBulkMessage(true)}
                      disabled={selectedHomeCustomerIds.size === 0}
                      className="rounded-lg bg-emerald-500/90 px-3 py-1.5 text-xs font-bold text-slate-900 disabled:cursor-not-allowed disabled:opacity-40"
                    >
                      رسالة جماعية
                    </button>
                    <button onClick={deleteSelectedHomeCustomers} disabled={selectedHomeCustomerIds.size === 0} className="rounded-lg border border-rose-300/30 bg-rose-500/20 px-3 py-1.5 text-xs text-rose-100 disabled:cursor-not-allowed disabled:opacity-40">
                      حذف المحدد
                    </button>
                  </div>
                </div>
                {homeCustomers.map((customer) => (
                  <div key={customer.id} className={`flex items-center justify-between rounded-xl p-3 ${glassSoft}`}>
                    <div className="flex items-start gap-2">
                      <button onClick={() => toggleHomeCustomerSelection(customer.id)} className="mt-1 text-slate-300">
                        {selectedHomeCustomerIds.has(customer.id) ? <CheckSquare size={16} className="text-cyan-300" /> : <Square size={16} />}
                      </button>
                      <div>
                      <div className="font-bold text-white">{customer.name}</div>
                      <div dir="ltr" className="text-xs text-slate-300">{customer.phone}</div>
                      {customer.reminderDate && <div className="text-xs text-cyan-200">المتابعة: {customer.reminderDate}</div>}
                      </div>
                    </div>
                    <div className="flex items-center gap-2">
                      <button onClick={() => handleHomeCustomerWhatsApp(customer)} className="rounded-lg bg-emerald-500 px-3 py-1.5 text-xs font-bold text-slate-950">
                        واتساب
                      </button>
                      <button
                        onClick={() =>
                          openHarajReviewModal({
                            id: customer.id,
                            name: customer.name,
                            phone: customer.phone,
                            location: customer.location,
                            department: 'homes',
                          })
                        }
                        className="rounded-lg border border-amber-300/35 bg-amber-500/20 px-3 py-1.5 text-xs font-bold text-amber-100"
                      >
                        <Star size={12} className="ml-1 inline" /> تقييم حراج
                      </button>
                      <button onClick={() => sendRequestToTechnician(customer, 'homes')} className="rounded-lg bg-purple-600 px-3 py-1.5 text-xs font-bold text-white">
                        إرسال للفني
                      </button>
                      <button
                        onClick={() => openCustomerReport(customer, 'homes')}
                        className="rounded-lg border border-cyan-300/35 bg-cyan-500/15 px-3 py-1.5 text-xs font-bold text-cyan-100"
                      >
                        تقرير
                      </button>
                      <button
                        onClick={() => transferCustomerDepartment(customer, 'homes')}
                        className="rounded-lg border border-amber-300/35 bg-amber-500/20 px-3 py-1.5 text-xs font-bold text-amber-100"
                      >
                        تحويل للمطاعم
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>
        </main>
      ) : activePage === 'websiteOrders' ? (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className={`mb-4 rounded-2xl p-6 ${glassPanel}`}>
            <h2 className="text-2xl font-bold text-white">قسم طلبات الموقع الإلكتروني</h2>
            <p className="mt-1 text-sm text-slate-300">قسم مستقل لإدارة طلبات الموقع بدون دمج مع المنازل أو المطاعم.</p>
          </div>

          <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-4">
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">إجمالي طلبات الموقع</div>
              <div className="text-2xl font-bold text-white">{websiteOrdersView.rows.length}</div>
            </div>
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">طلبات جديدة</div>
              <div className="text-2xl font-bold text-amber-200">{websiteOrdersView.pending}</div>
            </div>
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">طلبات مكتملة</div>
              <div className="text-2xl font-bold text-emerald-200">{websiteOrdersView.completed}</div>
            </div>
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">إجمالي المدفوع</div>
              <div className="text-2xl font-bold text-cyan-200">{websiteOrdersView.revenue.toLocaleString('ar-SA')}</div>
            </div>
          </div>

          <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
            <div className="relative md:col-span-2">
              <input
                value={websiteOrderSearchTerm}
                onChange={(e) => setWebsiteOrderSearchTerm(e.target.value)}
                placeholder="ابحث باسم العميل أو الجوال أو الخدمة"
                className={glassInput}
              />
              <Search className="absolute left-3 top-3.5 text-slate-400" size={18} />
            </div>
            <button
              onClick={() => {
                setShowCashier(true);
                setCashierTab('orders');
                setOrderDepartmentDraft('website');
              }}
              className="rounded-xl bg-cyan-400/90 px-4 py-2 text-sm font-bold text-slate-900"
            >
              <Plus size={14} className="ml-1 inline" /> إضافة طلب موقع
            </button>
          </div>

          <section className={`rounded-2xl p-5 ${glassPanel}`}>
            {websiteOrdersView.rows.length === 0 ? (
              <div className="py-12 text-center text-sm text-slate-400">لا توجد طلبات موقع إلكتروني حاليا.</div>
            ) : (
              <div className="space-y-2">
                {websiteOrdersView.rows.slice(0, 40).map((order) => (
                  <div key={order.id} className={`rounded-xl p-3 ${glassSoft}`}>
                    <div className="mb-1 text-sm font-bold text-white">{order.customerName}</div>
                    <div className="mb-2 text-xs text-slate-300" dir="ltr">{order.customerPhone} | {order.appointmentDate || '-'} {order.appointmentTime || ''}</div>
                    <div className="mb-2 text-xs text-cyan-200">{order.serviceText || order.details}</div>
                    <div className="flex flex-wrap gap-2">
                      <button onClick={() => sendSalesOrderToTechnician(order)} className="rounded-lg bg-purple-500/90 px-2 py-1 text-xs font-bold text-white">إرسال للمندوب</button>
                      <button onClick={() => completeSalesOrder(order)} disabled={order.status === 'completed'} className="rounded-lg bg-white/10 px-2 py-1 text-xs">{order.status === 'completed' ? 'تمت الفاتورة' : 'إتمام الطلب + الفاتورة'}</button>
                      {order.status === 'completed' && (
                        <button onClick={() => updateCompletedSalesOrderAmount(order)} className="rounded-lg border border-amber-300/40 bg-amber-500/20 px-2 py-1 text-xs font-bold text-amber-100">تعديل المبلغ</button>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>
        </main>
      ) : activePage === 'reminders' ? (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className={`mb-4 rounded-2xl p-6 ${glassPanel}`}>
            <h2 className="text-2xl font-bold text-white">قائمة التذكير</h2>
            <p className="mt-1 text-sm text-slate-300">كل تنبيهات العملاء في قسم المطاعم والكافيهات وقسم المنازل</p>
          </div>

          <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">إجمالي التذكيرات</div>
              <div className="text-2xl font-bold text-white">{combinedReminderQueue.length}</div>
            </div>
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">تنبيهات قسم المطاعم والكافيهات</div>
              <div className="text-2xl font-bold text-cyan-200">{businessReminderQueue.length}</div>
            </div>
            <div className={`rounded-xl p-4 ${glassPanel}`}>
              <div className="text-sm text-slate-300">تنبيهات قسم المنازل</div>
              <div className="text-2xl font-bold text-emerald-200">{homeReminderQueue.length}</div>
            </div>
          </div>

          <section className={`rounded-2xl p-5 ${glassPanel}`}>
            {combinedReminderQueue.length === 0 ? (
              <div className="py-10 text-center text-sm text-slate-400">لا توجد تذكيرات مسجلة حاليا.</div>
            ) : (
              <div className="space-y-2">
                {combinedReminderQueue.map((entry) => (
                  <div
                    key={`${entry.department}-${entry.customer.id}`}
                    className={`flex flex-wrap items-center justify-between gap-3 rounded-xl px-4 py-3 ${entry.isUrgent ? 'border border-rose-300/40 bg-rose-500/20' : 'border border-white/10 bg-white/5'}`}
                  >
                    <div>
                      <div className="font-bold text-white">{entry.customer.name}</div>
                      <div className="text-xs text-slate-300" dir="ltr">{entry.customer.phone}</div>
                      <div className="text-xs text-slate-300">{entry.department === 'homes' ? 'قسم المنازل' : 'قسم المطاعم والكافيهات'}</div>
                    </div>
                    <div className="text-left">
                      <div className="text-sm font-bold text-white">{entry.customer.reminderDate}</div>
                      <div className={`text-xs font-bold ${entry.isUrgent ? 'text-rose-200' : 'text-cyan-200'}`}>
                        {entry.daysLeft <= 0 ? 'مستحق الآن' : `متبقي ${entry.daysLeft} يوم`}
                      </div>
                    </div>
                    <div className="flex items-center gap-2">
                      <button
                        onClick={() => openReminderMessageModal(entry.customer, entry.department)}
                        className="rounded-lg border border-emerald-300/35 bg-emerald-500/15 px-3 py-1.5 text-xs font-bold text-emerald-100"
                      >
                        <MessageCircle size={12} className="ml-1 inline" /> واتساب التذكير
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </section>
        </main>
      ) : activeDepartment === 'business' ? (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className={`mb-4 rounded-2xl p-6 ${glassPanel}`}>
            <h2 className="text-2xl font-bold text-white">تقارير المطاعم والكافيهات</h2>
            <p className="mt-1 text-sm text-slate-300">تقارير خاصة بهذا القسم فقط</p>
          </div>

          <div className="mb-6 grid grid-cols-2 gap-3 md:grid-cols-4">
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">إجمالي العملاء</div><div className="text-2xl font-bold text-white">{customers.length}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">طلبات الخدمة</div><div className="text-2xl font-bold text-white">{customers.filter((c) => c.serviceType !== 'none').length}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">تنبيهات خلال أسبوع</div><div className="text-2xl font-bold text-red-600">{remindersCount}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">عملاء بموعد</div><div className="text-2xl font-bold text-indigo-700">{reportByAppointments.length}</div></div>
          </div>

          <section className={`mb-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير الخدمات</h3>
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {reportByService.map((item) => (
                <div key={item.label} className={`rounded-xl p-3 text-sm ${glassSoft}`}>
                  <div className="text-slate-300">{item.label}</div>
                  <div className="text-xl font-bold text-white">{item.count}</div>
                </div>
              ))}
            </div>
          </section>

          <section className={`mb-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير التنبيهات</h3>
            <div className="space-y-2">
              {reportByReminder.length === 0 && <div className="text-sm text-slate-400">لا توجد تنبيهات خلال 7 أيام</div>}
              {reportByReminder.map((c) => <div key={c.id} className="rounded-xl border border-rose-300/30 bg-rose-500/15 px-3 py-2 text-sm text-rose-200">{c.name} - {c.reminderDate} - {c.phone}</div>)}
            </div>
          </section>

          <section className={`rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير الرسائل المرسلة</h3>
            <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">رسائل جماعية</div><div className="text-xl font-bold text-white">{sentSourceSummary.bulk}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">رسائل فردية</div><div className="text-xl font-bold text-white">{sentSourceSummary.direct}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">رسائل للفني</div><div className="text-xl font-bold text-white">{sentSourceSummary.technician}</div></div>
            </div>
            <div className="max-h-96 overflow-auto">
              <table className="w-full text-sm">
                <thead><tr className="border-b border-white/10 text-right text-slate-300"><th className="pb-2">العميل</th><th className="pb-2">نوع الرسالة</th><th className="pb-2">محتوى آخر رسالة</th><th className="pb-2">التاريخ</th></tr></thead>
                <tbody>
                  {sentMessagesReport.length === 0 && <tr><td colSpan={4} className="py-3 text-slate-400">لا توجد رسائل عملاء في السجل بعد</td></tr>}
                  {sentMessagesReport.map((item) => (
                    <tr key={item.id} className="border-b border-white/10 align-top">
                      <td className="py-2"><div className="font-bold text-white">{item.customerName || 'بدون اسم'}</div><div dir="ltr" className="text-xs text-slate-400">{item.customerPhone}</div></td>
                      <td className="py-2">{item.source === 'bulk' ? 'جماعية' : 'فردية'}</td>
                      <td className="max-w-[420px] py-2 text-slate-200"><div className="line-clamp-2 whitespace-pre-wrap break-words">{item.message || 'فتح محادثة بدون نص'}</div></td>
                      <td className="py-2 text-xs text-slate-300">{new Date(item.createdAt).toLocaleString('ar-SA')}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>

          <section className={`mt-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير الفنيين</h3>
            <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">إجمالي الطلبات</div>
                <div className="text-xl font-bold text-white">{scopedTechnicianJobs.length}</div>
              </div>
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">طلبات وصلت</div>
                <div className="text-xl font-bold text-emerald-300">{scopedTechnicianJobs.filter((j) => j.status === 'completed').length}</div>
              </div>
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">مجموع الكاش</div>
                <div className="text-xl font-bold text-amber-200">{scopedTechnicianJobs.filter((j) => j.paymentType === 'cash').reduce((sum, j) => sum + j.amount, 0).toLocaleString('ar-SA')}</div>
              </div>
            </div>
            <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">أفضل فني حسب الإنجاز</div>
                <div className="text-sm font-bold text-cyan-100">
                  {technicianComparisonStats.bestByCompleted ? `${technicianComparisonStats.bestByCompleted.name} (${technicianComparisonStats.bestByCompleted.completed})` : 'لا يوجد'}
                </div>
              </div>
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">أعلى دخل كاش</div>
                <div className="text-sm font-bold text-amber-200">
                  {technicianComparisonStats.bestByCash
                    ? `${technicianComparisonStats.bestByCash.name} (${technicianComparisonStats.bestByCash.cashTotal.toLocaleString('ar-SA')})`
                    : 'لا يوجد'}
                </div>
              </div>
              <div className={`rounded-xl p-3 ${glassSoft}`}>
                <div className="text-xs text-slate-300">متوسط نسبة الإنجاز</div>
                <div className="text-sm font-bold text-emerald-200">{technicianComparisonStats.averageCompletionRate}%</div>
              </div>
            </div>
            <div className="space-y-2">
              {technicianSummary.length === 0 && <div className="text-sm text-slate-400">لا توجد طلبات فنيين في هذا القسم بعد</div>}
              {technicianSummary.map((item) => (
                <div key={item.id} className={`rounded-xl p-3 ${glassSoft}`}>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <div className="font-bold text-white">{item.name}</div>
                      <div className="mt-1 text-xs text-slate-300" dir="ltr">{item.phone || '-'}</div>
                      <div className="mt-1 text-xs text-slate-300">جاه له: {item.assigned} | وصل: {item.completed} | مبلغ الكاش: {item.cashTotal.toLocaleString('ar-SA')}</div>
                      <div className="mt-1 text-[11px] text-slate-400">
                        نسبة الإنجاز: {item.completionRate}% | ترتيب الإنجاز: #{item.completionRank} | ترتيب الدخل: #{item.cashRank}
                      </div>
                    </div>
                    <button
                      onClick={() => setTechnicianReportTargetId(item.id)}
                      className="rounded-lg border border-cyan-300/35 bg-cyan-500/15 px-3 py-1.5 text-xs font-bold text-cyan-100"
                    >
                      تقرير الفني
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </section>
        </main>
      ) : (
        <main className="relative mx-auto mt-7 max-w-7xl px-4">
          <div className={`mb-4 rounded-2xl p-6 ${glassPanel}`}>
            <h2 className="text-2xl font-bold text-white">تقارير قسم المنازل</h2>
            <p className="mt-1 text-sm text-slate-300">تقارير مستقلة بالكامل لقسم المنازل</p>
          </div>

          <div className="mb-6 grid grid-cols-2 gap-3 md:grid-cols-4">
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">عملاء المنازل</div><div className="text-2xl font-bold text-white">{homeCustomers.length}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">طلبات المنازل</div><div className="text-2xl font-bold text-white">{homeOrdersReport.total}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">طلبات معلقة</div><div className="text-2xl font-bold text-amber-200">{homeOrdersReport.pending}</div></div>
            <div className={`rounded-xl p-4 ${glassPanel}`}><div className="text-sm text-slate-300">تنبيهات متابعة</div><div className="text-2xl font-bold text-rose-200">{homeRemindersCount}</div></div>
          </div>

          <section className={`mb-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">متابعات ما بعد البيع</h3>
            <div className="space-y-2">
              {homeReportByReminder.length === 0 && <div className="text-sm text-slate-400">لا توجد متابعات مستحقة الآن</div>}
              {homeReportByReminder.map((c) => <div key={c.id} className="rounded-xl border border-cyan-300/30 bg-cyan-500/10 px-3 py-2 text-sm text-cyan-100">{c.name} - {c.reminderDate} - {c.phone}</div>)}
            </div>
          </section>

          <section className={`mb-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">مواعيد قسم المنازل</h3>
            <div className="space-y-2">
              {homeReportByAppointments.length === 0 && <div className="text-sm text-slate-400">لا توجد مواعيد للعملاء</div>}
              {homeReportByAppointments.map((c) => <div key={c.id} className={`rounded-xl p-3 ${glassSoft}`}><div className="font-bold text-white">{c.name}</div><div className="text-xs text-slate-300">{c.appointmentDate} {c.appointmentTime}</div><div className="text-xs text-slate-300">{c.location}</div></div>)}
            </div>
          </section>

          <section className={`rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">رسائل قسم المنازل</h3>
            <div className="text-sm text-slate-300">إجمالي الرسائل: {(homeSentLog || []).length}</div>
            <div className="mt-3 space-y-2">
              {homeSentLog.length === 0 && <div className="text-sm text-slate-400">لا توجد رسائل في السجل</div>}
              {homeSentLog.slice(0, 20).map((item) => <div key={item.id} className={`rounded-xl p-3 ${glassSoft}`}><div className="font-bold text-white">{item.customerName}</div><div className="text-xs text-slate-300">{new Date(item.createdAt).toLocaleString('ar-SA')}</div></div>)}
            </div>
          </section>

          <section className={`mt-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير الفنيين الكامل</h3>
            <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">كم جاه طلب</div><div className="text-xl font-bold text-white">{scopedTechnicianJobs.length}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">كم وصل</div><div className="text-xl font-bold text-emerald-300">{scopedTechnicianJobs.filter((item) => item.status === 'completed').length}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">مبلغ الكاش الإجمالي</div><div className="text-xl font-bold text-amber-200">{scopedTechnicianJobs.filter((item) => item.paymentType === 'cash').reduce((sum, item) => sum + item.amount, 0).toLocaleString('ar-SA')}</div></div>
            </div>
            <div className="mb-4 space-y-2">
              {technicianSummary.length === 0 && <div className="text-xs text-slate-400">لا يوجد فنيين في هذا القسم حاليا.</div>}
              {technicianSummary.map((item) => (
                <div key={`home-tech-${item.id}`} className={`flex flex-wrap items-center justify-between gap-2 rounded-xl p-3 ${glassSoft}`}>
                  <div>
                    <div className="font-bold text-white">{item.name}</div>
                    <div className="text-xs text-slate-300">طلبات: {item.assigned} | مكتمل: {item.completed} | دخل كاش: {item.cashTotal.toLocaleString('ar-SA')}</div>
                  </div>
                  <button
                    onClick={() => setTechnicianReportTargetId(item.id)}
                    className="rounded-lg border border-cyan-300/35 bg-cyan-500/15 px-3 py-1.5 text-xs font-bold text-cyan-100"
                  >
                    تقرير الفني
                  </button>
                </div>
              ))}
            </div>
            <div className="max-h-80 overflow-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr className="border-b border-white/10 text-right text-slate-300">
                    <th className="pb-2">الفني</th>
                    <th className="pb-2">العميل</th>
                    <th className="pb-2">الدفع</th>
                    <th className="pb-2">الحالة</th>
                    <th className="pb-2">التاريخ</th>
                    <th className="pb-2">الإجراء</th>
                  </tr>
                </thead>
                <tbody>
                  {scopedTechnicianJobs.length === 0 && (
                    <tr>
                      <td colSpan={6} className="py-3 text-slate-400">لا توجد طلبات للفنيين بعد</td>
                    </tr>
                  )}
                  {scopedTechnicianJobs.map((job) => (
                    <tr key={job.id} className="border-b border-white/10 align-top">
                      <td className="py-2"><div className="font-bold text-white">{job.technicianName}</div><div className="text-xs text-slate-400" dir="ltr">{job.technicianPhone}</div></td>
                      <td className="py-2"><div className="font-bold text-white">{job.customerName}</div><div className="text-xs text-slate-400" dir="ltr">{job.customerPhone}</div></td>
                      <td className="py-2 text-slate-200">
                        {job.paymentType === 'network'
                          ? 'تم الدفع (شبكة)'
                          : job.paymentType === 'pending'
                            ? 'لم يتم الاتفاق بعد'
                            : `كاش ${job.amount}`}
                      </td>
                      <td className="py-2 text-slate-200">{job.status === 'completed' ? 'وصل' : 'معلق'}</td>
                      <td className="py-2 text-xs text-slate-300">{new Date(job.createdAt).toLocaleString('ar-SA')}</td>
                      <td className="py-2">
                        <button
                          onClick={() => transferTechnicianJob(job)}
                          className="rounded-md border border-cyan-300/35 bg-cyan-500/15 px-2 py-1 text-xs font-bold text-cyan-100"
                        >
                          تحويل لمندوب آخر
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>

          <section className={`mt-6 rounded-2xl p-6 ${glassPanel}`}>
            <h3 className="mb-3 text-lg font-bold text-white">تقرير عملاء المنازل</h3>
            <div className="max-h-80 overflow-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr className="border-b border-white/10 text-right text-slate-300">
                    <th className="pb-2">العميل</th>
                    <th className="pb-2">ايش ركب</th>
                    <th className="pb-2">آخر طلبية</th>
                    <th className="pb-2">المنصة</th>
                  </tr>
                </thead>
                <tbody>
                  {homeCustomerReportRows.length === 0 && (
                    <tr>
                      <td colSpan={4} className="py-3 text-slate-400">لا توجد بيانات عملاء منازل بعد</td>
                    </tr>
                  )}
                  {homeCustomerReportRows.map((row) => (
                    <tr key={row.id} className="border-b border-white/10 align-top">
                      <td className="py-2"><div className="font-bold text-white">{row.name}</div><div className="text-xs text-slate-400" dir="ltr">{row.phone}</div></td>
                      <td className="py-2 text-slate-200">{row.installedType || 'غير محدد'}</td>
                      <td className="py-2 text-xs text-slate-300">{new Date(row.latestOrderAt).toLocaleDateString('ar-SA')}</td>
                      <td className="py-2 text-slate-200">{row.source}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </main>
      )}

        </div>
      </div>

      {showCashier && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`max-h-[92vh] w-full max-w-6xl overflow-y-auto rounded-2xl p-5 ${glassPanel}`}>
            <div className="mb-4 flex items-center justify-between">
              <div>
                <h3 className="text-xl font-bold text-white">نظام الكاشير والفواتير الضريبية</h3>
                <p className="text-xs text-slate-300">إدارة الشركة - الأصناف - الفواتير - الطلبات - التقارير</p>
              </div>
              <button onClick={() => setShowCashier(false)} className="text-slate-300">
                <XCircle size={24} />
              </button>
            </div>

            <div className="mb-4 flex flex-wrap gap-2">
              <button onClick={() => setCashierTab('invoice')} className={`rounded-xl px-3 py-2 text-sm ${cashierTab === 'invoice' ? 'bg-cyan-400/90 text-slate-900' : 'bg-white/10 text-slate-100'}`}><Receipt size={14} className="ml-1 inline" /> الفاتورة</button>
              <button onClick={() => setCashierTab('orders')} className={`rounded-xl px-3 py-2 text-sm ${cashierTab === 'orders' ? 'bg-cyan-400/90 text-slate-900' : 'bg-white/10 text-slate-100'}`}><ShoppingCart size={14} className="ml-1 inline" /> إضافة طلب</button>
              <button onClick={() => setCashierTab('catalog')} className={`rounded-xl px-3 py-2 text-sm ${cashierTab === 'catalog' ? 'bg-cyan-400/90 text-slate-900' : 'bg-white/10 text-slate-100'}`}>الخدمات والمنتجات</button>
              <button onClick={() => setCashierTab('reports')} className={`rounded-xl px-3 py-2 text-sm ${cashierTab === 'reports' ? 'bg-cyan-400/90 text-slate-900' : 'bg-white/10 text-slate-100'}`}>التقارير</button>
            </div>

            {cashierTab === 'catalog' && (
              <div>
                <div className="mb-3 flex flex-wrap gap-2">
                  <button
                    onClick={downloadCatalogTemplate}
                    className="rounded-xl border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-100"
                  >
                    <FileSpreadsheet size={12} className="ml-1 inline" /> تحميل قالب الأصناف
                  </button>
                  <button
                    onClick={exportCatalogToExcel}
                    className="rounded-xl border border-white/20 bg-white/10 px-3 py-2 text-xs font-bold text-slate-100"
                  >
                    <Download size={12} className="ml-1 inline" /> تصدير الأصناف
                  </button>
                  <button
                    onClick={() => catalogImportInputRef.current?.click()}
                    className="rounded-xl border border-emerald-300/40 bg-emerald-500/20 px-3 py-2 text-xs font-bold text-emerald-100"
                  >
                    <Upload size={12} className="ml-1 inline" /> استيراد الأصناف
                  </button>
                </div>
                <div className="mb-3 grid grid-cols-1 gap-3 md:grid-cols-5">
                  <input value={catalogNameDraft} onChange={(e) => setCatalogNameDraft(e.target.value)} className={`${glassInput} md:col-span-2`} placeholder="اسم المنتج أو الخدمة" />
                  <select value={catalogTypeDraft} onChange={(e) => setCatalogTypeDraft(e.target.value as 'product' | 'service')} className={glassInput}>
                    <option value="product">منتج</option>
                    <option value="service">خدمة</option>
                  </select>
                  <input value={catalogPriceDraft} onChange={(e) => setCatalogPriceDraft(e.target.value)} className={glassInput} type="number" placeholder="السعر" />
                  <input value={catalogTaxDraft} onChange={(e) => setCatalogTaxDraft(e.target.value)} className={glassInput} type="number" placeholder="الضريبة %" />
                </div>
                <button onClick={addCatalogItem} className="mb-4 rounded-xl bg-cyan-400/90 px-4 py-2 text-sm font-bold text-slate-900">إضافة الصنف</button>
                <div className="mb-4 text-xs text-slate-300">
                  ملاحظة: بعد إضافة الصنف للفاتورة تقدر تعدل سعره مباشرة أثناء إنشاء الفاتورة.
                </div>
                <div className="space-y-2">
                  {catalogItems.map((item) => (
                    <div key={item.id} className={`flex items-center justify-between rounded-xl p-3 ${glassSoft}`}>
                      <div className="text-sm text-white">{item.name} - {item.type === 'service' ? 'خدمة' : 'منتج'} - {item.price} ر.س</div>
                      <button onClick={() => setCatalogItems((prev) => prev.filter((x) => x.id !== item.id))} className="rounded-lg bg-red-500/20 px-2 py-1 text-xs text-red-100">حذف</button>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {cashierTab === 'invoice' && (
              <div>
                <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-3">
                  <input value={invoicePhoneDraft} onChange={(e) => setInvoicePhoneDraft(e.target.value)} className={glassInput} placeholder="رقم العميل" dir="ltr" />
                  <input value={matchedInvoiceCustomer?.name || invoiceNameDraft} onChange={(e) => setInvoiceNameDraft(e.target.value)} className={glassInput} placeholder="اسم العميل" />
                  <input value={matchedInvoiceCustomer?.location || invoiceLocationDraft} onChange={(e) => setInvoiceLocationDraft(e.target.value)} className={glassInput} placeholder="الموقع" />
                  <input value={invoiceCustomerCompanyNameDraft} onChange={(e) => setInvoiceCustomerCompanyNameDraft(e.target.value)} className={glassInput} placeholder="شركة العميل / المؤسسة (اختياري)" />
                  <input value={invoiceCustomerCompanyContactDraft} onChange={(e) => setInvoiceCustomerCompanyContactDraft(e.target.value)} className={glassInput} placeholder="رقم تواصل شركة العميل (اختياري)" dir="ltr" />
                  <input value={invoiceCustomerCompanyTaxDraft} onChange={(e) => setInvoiceCustomerCompanyTaxDraft(e.target.value)} className={glassInput} placeholder="الرقم الضريبي لشركة العميل (اختياري)" dir="ltr" />
                </div>

                <div className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
                  <div className="mb-2 flex items-center justify-between">
                    <div className="text-xs font-bold text-slate-300">إعدادات الشركة في الفاتورة</div>
                    {isCompanySettingsHidden ? (
                      <button
                        onClick={() => setIsCompanySettingsHidden(false)}
                        className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-2 py-1 text-xs font-bold text-cyan-100"
                      >
                        تعديل الإعدادات
                      </button>
                    ) : (
                      <button
                        onClick={() => setIsCompanySettingsHidden(true)}
                        className="rounded-lg border border-emerald-300/40 bg-emerald-500/10 px-2 py-1 text-xs font-bold text-emerald-100"
                      >
                        حفظ وإخفاء
                      </button>
                    )}
                  </div>
                  {isCompanySettingsHidden ? (
                    <div className="text-xs text-slate-300">
                      {cashierConfig.companyName || 'بدون اسم شركة'}
                      {cashierConfig.taxNumber ? ` | الرقم الضريبي: ${cashierConfig.taxNumber}` : ''}
                      {cashierConfig.phone ? ` | التواصل: ${cashierConfig.phone}` : ''}
                    </div>
                  ) : (
                    <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
                      <input
                        value={cashierConfig.companyName}
                        onChange={(e) => setCashierConfig((prev) => ({ ...prev, companyName: e.target.value }))}
                        className={glassInput}
                        placeholder="اسم الشركة / المؤسسة في الفاتورة"
                      />
                      <input
                        value={cashierConfig.taxNumber}
                        onChange={(e) => setCashierConfig((prev) => ({ ...prev, taxNumber: e.target.value }))}
                        className={glassInput}
                        placeholder="الرقم الضريبي"
                        dir="ltr"
                      />
                      <input
                        value={cashierConfig.phone}
                        onChange={(e) => setCashierConfig((prev) => ({ ...prev, phone: e.target.value }))}
                        className={glassInput}
                        placeholder="رقم التواصل"
                        dir="ltr"
                      />
                      <input
                        value={cashierConfig.address}
                        onChange={(e) => setCashierConfig((prev) => ({ ...prev, address: e.target.value }))}
                        className={glassInput}
                        placeholder="العنوان"
                      />
                      <input
                        value={cashierConfig.logoUrl}
                        onChange={(e) => setCashierConfig((prev) => ({ ...prev, logoUrl: e.target.value }))}
                        className={glassInput}
                        placeholder="رابط لوقو المتجر"
                        dir="ltr"
                      />
                    </div>
                  )}
                </div>

                <div className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
                  <div className="mb-2 text-xs font-bold text-slate-300">تذييل الفاتورة (اختياري)</div>
                  <textarea
                    value={invoiceFooterNoteDraft}
                    onChange={(e) => setInvoiceFooterNoteDraft(e.target.value)}
                    className={`${glassInput} min-h-[80px] resize-none`}
                    placeholder="اكتب ملاحظات أو نص الضمان. سيظهر أسفل QR في نهاية الفاتورة"
                  />
                </div>

                <div className="mb-3 flex flex-wrap gap-2">
                  <select value={invoiceSelectedCatalogId} onChange={(e) => setInvoiceSelectedCatalogId(e.target.value)} className={`${glassInput} max-w-xs`}>
                    <option value="">اختر من قائمة الخدمات/المنتجات</option>
                    {catalogItems.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
                  </select>
                  <button onClick={addInvoiceLineFromCatalog} className="rounded-xl bg-emerald-500/90 px-3 py-2 text-sm font-bold text-slate-900">إضافة للفاتورة</button>
                  <button
                    onClick={() =>
                      setInvoiceItems((prev) => [
                        ...prev,
                        { id: crypto.randomUUID(), name: '', itemType: 'service', unitPrice: 0, quantity: 1, taxRate: 15 },
                      ])
                    }
                    className="rounded-xl border border-white/15 bg-white/10 px-3 py-2 text-sm"
                  >
                    سطر يدوي
                  </button>
                </div>

                <div className="space-y-2">
                  {invoiceItems.map((line) => (
                    <div key={line.id} className="grid grid-cols-1 gap-2 md:grid-cols-12">
                      <input value={line.name} onChange={(e) => updateInvoiceLine(line.id, 'name', e.target.value)} className={`${glassInput} md:col-span-4`} placeholder="اسم الخدمة أو المنتج" />
                      <select value={line.itemType} onChange={(e) => updateInvoiceLine(line.id, 'itemType', e.target.value)} className={`${glassInput} md:col-span-2`}>
                        <option value="service">خدمة</option>
                        <option value="product">منتج</option>
                      </select>
                      <input value={line.unitPrice} onChange={(e) => updateInvoiceLine(line.id, 'unitPrice', e.target.value)} className={`${glassInput} md:col-span-2`} type="number" min="0" placeholder="سعر الوحدة شامل الضريبة" />
                      <input value={line.quantity} onChange={(e) => updateInvoiceLine(line.id, 'quantity', e.target.value)} className={`${glassInput} md:col-span-1`} type="number" min="1" placeholder="الكمية" />
                      <input value={line.taxRate} onChange={(e) => updateInvoiceLine(line.id, 'taxRate', e.target.value)} className={`${glassInput} md:col-span-1`} type="number" min="0" placeholder="%" />
                      <button onClick={() => setInvoiceItems((prev) => prev.filter((x) => x.id !== line.id))} className="rounded-xl bg-red-500/20 px-2 py-2 text-sm text-red-100 md:col-span-2">حذف</button>
                    </div>
                  ))}
                </div>

                <div className={`mt-4 rounded-xl p-4 ${glassSoft}`}>
                  <div>قبل الضريبة: {invoiceSummary.subtotal.toFixed(2)}</div>
                  <div>الضريبة: {invoiceSummary.taxTotal.toFixed(2)}</div>
                  <div>عدد الخدمات: {invoiceTypeCounts.services}</div>
                  <div>عدد المنتجات: {invoiceTypeCounts.products}</div>
                  <div className="font-bold text-cyan-100">الإجمالي: {invoiceSummary.total.toFixed(2)}</div>
                </div>
                <button onClick={createInvoice} className="mt-4 rounded-xl bg-cyan-400/90 px-4 py-2 font-bold text-slate-900">إنشاء فاتورة PDF جاهزة</button>

                <div className="mt-4 space-y-2">
                  {invoices.slice(0, 8).map((item) => (
                    <div key={item.id} className={`flex items-center justify-between rounded-xl p-3 ${glassSoft}`}>
                      <div className="text-sm">{item.invoiceNumber} - {item.customerName} - {item.total.toFixed(2)}</div>
                      <div className="flex items-center gap-2">
                        <button onClick={() => downloadInvoicePdf(item)} className="rounded-lg border border-white/20 bg-white/10 px-2 py-1 text-xs font-bold text-slate-100">
                          <Download size={12} className="ml-1 inline" /> PDF
                        </button>
                        <button onClick={() => sendInvoiceToCustomer(item)} className="rounded-lg bg-cyan-500/80 px-2 py-1 text-xs font-bold text-slate-900">
                          <Send size={12} className="ml-1 inline" /> إرسال
                        </button>
                        <button onClick={() => printInvoice(item)} className="rounded-lg bg-emerald-500/80 px-2 py-1 text-xs font-bold text-slate-900"><Printer size={12} className="ml-1 inline" /> طباعة</button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {cashierTab === 'orders' && (
              <div>
                <div className="mb-3 grid grid-cols-1 gap-3 md:grid-cols-2">
                  <select
                    value={orderDepartmentDraft}
                    onChange={(e) => setOrderDepartmentDraft(e.target.value as 'business' | 'homes' | 'website')}
                    className={glassInput}
                  >
                    <option value="business">القسم: المطاعم والكافيهات</option>
                    <option value="homes">القسم: المنازل</option>
                    <option value="website">القسم: طلبات الموقع الإلكتروني</option>
                  </select>
                  <input value={orderPhoneDraft} onChange={(e) => setOrderPhoneDraft(e.target.value)} className={glassInput} placeholder="رقم العميل" dir="ltr" />
                  <input value={matchedOrderCustomer?.name || orderNameDraft} onChange={(e) => setOrderNameDraft(e.target.value)} className={glassInput} placeholder="اسم العميل" />
                  <input value={matchedOrderCustomer?.location || orderLocationDraft} onChange={(e) => setOrderLocationDraft(e.target.value)} className={glassInput} placeholder="الموقع" />
                  <input value={orderServiceDraft} onChange={(e) => setOrderServiceDraft(e.target.value)} className={glassInput} placeholder="نوع الخدمة المطلوبة" />
                  <select value={orderItemTypeDraft} onChange={(e) => setOrderItemTypeDraft(e.target.value as 'service' | 'product')} className={glassInput}>
                    <option value="service">نوع العملية: خدمة</option>
                    <option value="product">نوع العملية: منتج</option>
                  </select>
                  <select value={orderPaymentTypeDraft} onChange={(e) => setOrderPaymentTypeDraft(e.target.value as 'network' | 'cash' | 'pending')} className={glassInput}>
                    <option value="pending">نوع الدفع: لم يتم الاتفاق بعد</option>
                    <option value="network">نوع الدفع: شبكة</option>
                    <option value="cash">نوع الدفع: كاش</option>
                  </select>
                  <input value={orderAmountDraft} onChange={(e) => setOrderAmountDraft(e.target.value)} className={glassInput} type="number" placeholder="قيمة الطلب" />
                </div>

                {matchedOrderCustomer ? (
                  <div className={`mb-3 rounded-xl border border-emerald-300/35 bg-emerald-500/10 p-3 text-xs text-emerald-100`}>
                    تم العثور على العميل في {departmentLabel(orderDepartmentDraft)}: {matchedOrderCustomer.name} - <span dir="ltr">{matchedOrderCustomer.phone}</span>
                    <div className="mt-1 text-emerald-200">
                      الحي: {matchedOrderCustomer.neighborhood || 'غير محدد'} | الموقع: {matchedOrderCustomer.location || 'غير محدد'}
                    </div>
                  </div>
                ) : (
                  orderPhoneDraft.trim() && (
                    <div className={`mb-3 rounded-xl border border-amber-300/35 bg-amber-500/10 p-3 text-xs text-amber-100`}>
                      العميل غير موجود حاليا. سيتم إضافته تلقائيا بعد حفظ الطلب.
                    </div>
                  )
                )}

                <div className="mb-3 grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-xs text-slate-300">موعد الزيارة (اليوم + التاريخ)</label>
                    <input type="hidden" value={orderAppointmentDateDraft} />
                    <div className="grid grid-cols-2 gap-2">
                      {weekDayOptions.map((day) => (
                        <button
                          key={`order-day-${day.value}`}
                          type="button"
                          onClick={() => setOrderAppointmentDateDraft(day.value)}
                          className={`rounded-lg border px-2 py-2 text-center ${orderAppointmentDateDraft === day.value ? 'border-cyan-300 bg-cyan-500/20 text-cyan-100' : 'border-white/20 bg-white/5 text-slate-200'}`}
                        >
                          <div className="text-xs font-bold">{day.dayLabel}</div>
                          <div className="text-[11px]">{day.dateLabel}</div>
                        </button>
                      ))}
                    </div>
                  </div>
                  <div>
                    <label className="mb-1 block text-xs text-slate-300">وقت الموعد</label>
                    <select value={orderAppointmentTimeDraft} onChange={(e) => setOrderAppointmentTimeDraft(e.target.value)} className={glassInput}>
                      {appointmentTimeOptions.map((time) => (
                        <option key={`order-time-${time.value}`} value={time.value}>
                          {time.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div className="flex flex-wrap gap-2">
                  <button onClick={() => createSalesOrder(false)} className="rounded-xl bg-cyan-400/90 px-4 py-2 font-bold text-slate-900">حفظ الطلب</button>
                  <button onClick={() => createSalesOrder(true)} className="rounded-xl bg-purple-500/90 px-4 py-2 font-bold text-white">حفظ + إرسال للمندوب</button>
                </div>

                <div className="mt-4 space-y-2">
                  {salesOrders.filter((order) => order.department === orderDepartmentDraft).slice(0, 12).map((order) => (
                    <div key={order.id} className={`rounded-xl p-3 ${glassSoft}`}>
                      <div className="mb-2 text-sm text-white">
                        {order.customerName} - {order.serviceText || order.details} - {order.itemType === 'service' ? 'خدمة' : 'منتج'}
                      </div>
                      <div className="mb-2 text-xs text-cyan-200">القسم: {departmentLabel(order.department)}</div>
                      <div className="mb-2 text-xs text-slate-300" dir="ltr">
                        {order.customerPhone} | {order.appointmentDate || '-'} {order.appointmentTime || ''}
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <button
                          onClick={() => sendSalesOrderToTechnician(order)}
                          className="rounded-lg bg-purple-500/90 px-2 py-1 text-xs font-bold text-white"
                        >
                          إرسال للمندوب
                        </button>
                        <button
                          onClick={() => completeSalesOrder(order)}
                          disabled={order.status === 'completed'}
                          className="rounded-lg bg-white/10 px-2 py-1 text-xs"
                        >
                          {order.status === 'completed' ? 'تمت الفاتورة' : 'إتمام الطلب + الفاتورة'}
                        </button>
                        {order.status === 'completed' && (
                          <button
                            onClick={() => updateCompletedSalesOrderAmount(order)}
                            className="rounded-lg border border-amber-300/40 bg-amber-500/20 px-2 py-1 text-xs font-bold text-amber-100"
                          >
                            تعديل المبلغ
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {cashierTab === 'reports' && (
              <div className="grid grid-cols-1 gap-3 md:grid-cols-4">
                <div className={`rounded-xl p-4 ${glassSoft}`}><div className="text-xs text-slate-300">عدد الفواتير</div><div className="text-xl font-bold text-white">{invoices.length}</div></div>
                <div className={`rounded-xl p-4 ${glassSoft}`}><div className="text-xs text-slate-300">المبيعات</div><div className="text-xl font-bold text-white">{cashierReport.totalSales.toFixed(2)}</div></div>
                <div className={`rounded-xl p-4 ${glassSoft}`}><div className="text-xs text-slate-300">ضريبة القيمة المضافة</div><div className="text-xl font-bold text-amber-200">{cashierReport.totalTax.toFixed(2)}</div></div>
                <div className={`rounded-xl p-4 ${glassSoft}`}><div className="text-xs text-slate-300">طلبات مكتملة</div><div className="text-xl font-bold text-emerald-200">{cashierReport.completedOrders}</div></div>
              </div>
            )}
          </div>
        </div>
      )}

      {technicianReportTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`max-h-[92vh] w-full max-w-5xl overflow-y-auto rounded-2xl p-5 ${glassPanel}`}>
            <div className="mb-4 flex items-center justify-between">
              <div>
                <h3 className="text-xl font-bold text-white">تقرير الفني</h3>
                <div className="text-xs text-slate-300">
                  {technicianReportTarget.name} - <span dir="ltr">{technicianReportTarget.phone || '-'}</span>
                </div>
              </div>
              <button onClick={() => setTechnicianReportTargetId('')} className="text-slate-300">
                <XCircle size={24} />
              </button>
            </div>

            <div className="mb-4 grid grid-cols-2 gap-3 md:grid-cols-5">
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">طلبات مسندة</div><div className="text-lg font-bold text-white">{technicianReportTarget.assigned}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">طلبات مكتملة</div><div className="text-lg font-bold text-emerald-300">{technicianReportTarget.completed}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">دخل الكاش</div><div className="text-lg font-bold text-amber-200">{technicianReportTarget.cashTotal.toLocaleString('ar-SA')}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">نسبة الإنجاز</div><div className="text-lg font-bold text-cyan-100">{technicianReportTarget.completionRate}%</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">عملاء مختلفين</div><div className="text-lg font-bold text-white">{technicianReportTarget.uniqueCustomersCount}</div></div>
            </div>

            <div className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
              <div className="text-xs text-slate-300">
                ترتيب الفني بين الفنيين: الإنجاز #{technicianReportTarget.completionRank} - الدخل #{technicianReportTarget.cashRank}
                {technicianReportTarget.pendingPayments > 0 ? ` - طلبات بدون اتفاق: ${technicianReportTarget.pendingPayments}` : ''}
              </div>
            </div>

            <div className="max-h-[50vh] overflow-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr className="border-b border-white/10 text-right text-slate-300">
                    <th className="pb-2">العميل</th>
                    <th className="pb-2">المصدر</th>
                    <th className="pb-2">الحالة</th>
                    <th className="pb-2">الدفع</th>
                    <th className="pb-2">التاريخ</th>
                    <th className="pb-2">الإجراء</th>
                  </tr>
                </thead>
                <tbody>
                  {technicianReportJobs.length === 0 && (
                    <tr>
                      <td colSpan={6} className="py-3 text-slate-400">لا يوجد سجل حركات لهذا الفني في هذا القسم.</td>
                    </tr>
                  )}
                  {technicianReportJobs.map((job) => (
                    <tr key={job.id} className="border-b border-white/10 align-top">
                      <td className="py-2">
                        <div className="font-bold text-white">{job.customerName}</div>
                        <div dir="ltr" className="text-xs text-slate-400">{job.customerPhone}</div>
                      </td>
                      <td className="py-2 text-slate-200">{job.source || '-'}</td>
                      <td className="py-2 text-slate-200">{job.status === 'completed' ? 'مكتمل' : 'معلق'}</td>
                      <td className="py-2 text-slate-200">
                        {job.paymentType === 'cash' ? `كاش ${job.amount}` : job.paymentType === 'network' ? 'شبكة' : 'لم يتم الاتفاق بعد'}
                      </td>
                      <td className="py-2 text-xs text-slate-300">{new Date(job.createdAt).toLocaleString('ar-SA')}</td>
                      <td className="py-2">
                        <button
                          onClick={() => transferTechnicianJob(job)}
                          className="rounded-md border border-cyan-300/35 bg-cyan-500/15 px-2 py-1 text-xs font-bold text-cyan-100"
                        >
                          تحويل لمندوب آخر
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {customerReportTarget && customerActivityReport && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`max-h-[92vh] w-full max-w-4xl overflow-y-auto rounded-2xl p-5 ${glassPanel}`}>
            <div className="mb-4 flex items-center justify-between">
              <div>
                <h3 className="text-xl font-bold text-white">تقرير حركة العميل</h3>
                <div className="text-xs text-slate-300">
                  {customerReportTarget.name} - <span dir="ltr">{customerReportTarget.phone}</span>
                </div>
              </div>
              <div className="flex items-center gap-2">
                {reportCustomerRecord && (
                  <button
                    onClick={() => transferCustomerDepartment(reportCustomerRecord, customerReportTarget.department)}
                    className="rounded-lg border border-amber-300/40 bg-amber-500/20 px-3 py-1.5 text-xs font-bold text-amber-100"
                  >
                    تحويل العميل
                  </button>
                )}
                <button
                  onClick={downloadCustomerReportPdf}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/15 px-3 py-1.5 text-xs font-bold text-cyan-100"
                >
                  <Download size={12} className="ml-1 inline" /> PDF
                </button>
                <button
                  onClick={shareCustomerReportPdf}
                  disabled={isPreparingReportPdf}
                  className={`rounded-lg px-3 py-1.5 text-xs font-bold ${isPreparingReportPdf ? 'cursor-not-allowed bg-emerald-500/30 text-emerald-100' : 'bg-emerald-500/90 text-slate-950'}`}
                >
                  <Send size={12} className="ml-1 inline" /> {isPreparingReportPdf ? 'جاري تجهيز PDF...' : 'إرسال كشف الحساب'}
                </button>
                <button onClick={() => setCustomerReportTarget(null)} className="text-slate-300">
                  <XCircle size={24} />
                </button>
              </div>
            </div>

            <div className="mb-4 grid grid-cols-2 gap-3 md:grid-cols-5">
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">إجمالي المدفوع</div><div className="text-lg font-bold text-cyan-100">{customerActivityReport.totalPaid.toFixed(2)}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">الفواتير</div><div className="text-lg font-bold text-white">{customerActivityReport.invoiceEntries.length}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">طلبات الكاشير</div><div className="text-lg font-bold text-white">{customerActivityReport.orderEntries.length}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">زيارات المندوب</div><div className="text-lg font-bold text-white">{customerActivityReport.completedVisitsCount}</div></div>
              <div className={`rounded-xl p-3 ${glassSoft}`}><div className="text-xs text-slate-300">الرسائل</div><div className="text-lg font-bold text-white">{customerActivityReport.sentEntries.length}</div></div>
            </div>

            <div className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
              <div className="mb-1 text-xs text-slate-300">المندوبين الذين خدموا العميل</div>
              <div className="text-sm text-white">
                {customerActivityReport.uniqueTechnicians.length > 0
                  ? customerActivityReport.uniqueTechnicians.join(' - ')
                  : 'لا يوجد زيارات مكتملة حتى الآن'}
              </div>
            </div>

            <section className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
              <h4 className="mb-2 text-sm font-bold text-white">تعديل بيانات المتابعة للعميل</h4>
              <div className="grid grid-cols-1 gap-2 md:grid-cols-3">
                <div>
                  <label className="mb-1 block text-xs text-slate-300">الموعد القادم</label>
                  <input
                    type="date"
                    value={reportAppointmentDraft}
                    onChange={(e) => setReportAppointmentDraft(e.target.value)}
                    className={glassInput}
                  />
                </div>
                <div>
                  <label className="mb-1 block text-xs text-slate-300">تاريخ التذكير</label>
                  <input
                    type="date"
                    value={reportReminderDateDraft}
                    onChange={(e) => setReportReminderDateDraft(e.target.value)}
                    className={glassInput}
                  />
                </div>
                <div className="flex items-end">
                  <button
                    onClick={saveReportCustomerFollowup}
                    className="w-full rounded-lg bg-cyan-400/90 px-3 py-2 text-sm font-bold text-slate-900"
                  >
                    حفظ بيانات المتابعة
                  </button>
                </div>
              </div>
            </section>

            {reportHomeOrderIdDraft && (
              <section className={`mb-4 rounded-xl p-3 ${glassSoft}`}>
                <h4 className="mb-2 text-sm font-bold text-white">تعديل آخر طلب منازل</h4>
                <div className="grid grid-cols-1 gap-2 md:grid-cols-3">
                  <div>
                    <label className="mb-1 block text-xs text-slate-300">موعد الطلب</label>
                    <input
                      type="date"
                      value={reportHomeOrderAppointmentDraft}
                      onChange={(e) => setReportHomeOrderAppointmentDraft(e.target.value)}
                      className={glassInput}
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-xs text-slate-300">مدة التذكير بعد التنفيذ</label>
                    <select
                      value={reportHomeOrderReminderMonthsDraft}
                      onChange={(e) => setReportHomeOrderReminderMonthsDraft(e.target.value)}
                      className={glassInput}
                    >
                      {REMINDER_MONTH_OPTIONS.map((months) => (
                        <option key={months} value={months}>
                          {formatReminderMonthsLabel(months)}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="flex items-end">
                    <button
                      onClick={saveLatestHomeOrderFromReport}
                      className="w-full rounded-lg bg-emerald-500/90 px-3 py-2 text-sm font-bold text-slate-900"
                    >
                      حفظ آخر طلب
                    </button>
                  </div>
                </div>
              </section>
            )}

            <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
              <section className={`rounded-xl p-3 ${glassSoft}`}>
                <h4 className="mb-2 text-sm font-bold text-white">آخر الفواتير</h4>
                <div className="space-y-2 text-xs text-slate-200">
                  {customerActivityReport.invoiceEntries.length === 0 && <div className="text-slate-400">لا توجد فواتير.</div>}
                  {customerActivityReport.invoiceEntries.slice(0, 6).map((item) => (
                    <div key={item.id} className="rounded-lg border border-white/10 p-2">
                      <div className="font-bold">{item.invoiceNumber}</div>
                      <div>الإجمالي: {item.total.toFixed(2)} ر.س</div>
                      <div>{new Date(item.createdAt).toLocaleString('ar-SA')}</div>
                    </div>
                  ))}
                </div>
              </section>

              <section className={`rounded-xl p-3 ${glassSoft}`}>
                <h4 className="mb-2 text-sm font-bold text-white">زيارات المندوب</h4>
                <div className="space-y-2 text-xs text-slate-200">
                  {customerActivityReport.technicianEntries.length === 0 && <div className="text-slate-400">لا توجد زيارات.</div>}
                  {customerActivityReport.technicianEntries.slice(0, 6).map((item) => (
                    <div key={item.id} className="rounded-lg border border-white/10 p-2">
                      <div className="font-bold">{item.technicianName || 'بدون اسم مندوب'}</div>
                      <div>الحالة: {item.status === 'completed' ? 'مكتمل' : 'معلق'}</div>
                      <div>الدفع: {item.paymentType === 'cash' ? `كاش ${item.amount}` : item.paymentType === 'network' ? 'شبكة' : 'لم يتم الاتفاق بعد'}</div>
                    </div>
                  ))}
                </div>
              </section>

              <section className={`rounded-xl p-3 ${glassSoft}`}>
                <h4 className="mb-2 text-sm font-bold text-white">سجل الرسائل</h4>
                <div className="space-y-2 text-xs text-slate-200">
                  {customerActivityReport.sentEntries.length === 0 && <div className="text-slate-400">لا توجد رسائل.</div>}
                  {customerActivityReport.sentEntries.slice(0, 6).map((item) => (
                    <div key={item.id} className="rounded-lg border border-white/10 p-2">
                      <div className="font-bold">{item.source === 'bulk' ? 'جماعية' : item.source === 'technician' ? 'إرسال مندوب' : 'فردية'}</div>
                      <div>{new Date(item.createdAt).toLocaleString('ar-SA')}</div>
                    </div>
                  ))}
                </div>
              </section>

              <section className={`rounded-xl p-3 ${glassSoft}`}>
                <h4 className="mb-2 text-sm font-bold text-white">الطلبات المرتبطة</h4>
                <div className="space-y-2 text-xs text-slate-200">
                  {customerActivityReport.orderEntries.length === 0 && customerActivityReport.homeOrderEntries.length === 0 && (
                    <div className="text-slate-400">لا توجد طلبات.</div>
                  )}
                  {customerActivityReport.orderEntries.slice(0, 4).map((item) => (
                    <div key={item.id} className="rounded-lg border border-white/10 p-2">
                      <div className="font-bold">طلب كاشير - {item.itemType === 'service' ? 'خدمة' : 'منتج'}</div>
                      <div>{item.details}</div>
                    </div>
                  ))}
                  {customerActivityReport.homeOrderEntries.slice(0, 4).map((item) => (
                    <div key={item.id} className="rounded-lg border border-white/10 p-2">
                      <div className="font-bold">طلب منازل - {item.status === 'completed' ? 'مكتمل' : 'معلق'}</div>
                      <div>{item.installationType || 'بدون نوع خدمة'}</div>
                    </div>
                  ))}
                </div>
              </section>
            </div>
          </div>
        </div>
      )}

      {showHarajReviewModal && harajReviewTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`w-full max-w-2xl rounded-2xl p-5 ${glassPanel}`}>
            <div className="mb-4 flex items-center justify-between">
              <div>
                <h3 className="text-lg font-bold text-white">إرسال طلب تقييم حراج</h3>
                <div className="text-xs text-slate-300">
                  {harajReviewTarget.name} - {harajReviewTarget.phone}
                </div>
              </div>
              <button onClick={() => setShowHarajReviewModal(false)} className="text-slate-400">
                <XCircle size={22} />
              </button>
            </div>

            <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
              <label className="mb-2 block text-xs font-bold text-slate-100">اختر رابط التقييم المحفوظ</label>
              <select
                value={selectedHarajReviewLinkId}
                onChange={(e) => setSelectedHarajReviewLinkId(e.target.value)}
                className={glassInput}
              >
                <option value="">الرابط الافتراضي (حراج)</option>
                {harajReviewLinks.map((item) => (
                  <option key={item.id} value={item.id}>
                    {item.name}
                  </option>
                ))}
              </select>

              {harajReviewLinks.length > 0 && (
                <div className="mt-2 max-h-36 space-y-2 overflow-auto">
                  {harajReviewLinks.map((item) => (
                    <div key={`review-link-${item.id}`} className={`flex items-center justify-between rounded-lg p-2 ${glassSoft}`}>
                      <div>
                        <div className="text-xs font-bold text-white">{item.name}</div>
                        <div className="text-[11px] text-slate-300" dir="ltr">
                          {item.url}
                        </div>
                      </div>
                      <button
                        onClick={() => deleteHarajReviewLink(item.id)}
                        className="rounded-md border border-rose-300/30 bg-rose-500/20 px-2 py-1 text-xs text-rose-100"
                      >
                        حذف
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
              <div className="mb-2 text-xs font-bold text-cyan-200">حفظ رابط متجر جديد</div>
              <div className="grid grid-cols-1 gap-2 md:grid-cols-3">
                <input
                  value={harajReviewLinkNameDraft}
                  onChange={(e) => setHarajReviewLinkNameDraft(e.target.value)}
                  placeholder="اسم الرابط (مثال: متجر الفرع الرئيسي)"
                  className={`${glassInput} md:col-span-1`}
                />
                <input
                  value={harajReviewLinkUrlDraft}
                  onChange={(e) => setHarajReviewLinkUrlDraft(e.target.value)}
                  placeholder="https://haraj.com.sa/..."
                  className={`${glassInput} md:col-span-2`}
                  dir="ltr"
                />
              </div>
              <button onClick={saveHarajReviewLink} className="mt-2 rounded-lg bg-cyan-400/90 px-3 py-2 text-xs font-bold text-slate-950">
                حفظ الرابط
              </button>
            </div>

            <div className={`rounded-xl p-3 text-xs text-slate-200 ${glassSoft}`}>
              <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-slate-100">قالب رسالة تقييم حراج</div>
                <button
                  onClick={() => setHarajReviewMessageDraft((prev) => `${prev}${prev ? '\n' : ''}{اسم_العميل}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-1.5 text-xs font-bold text-cyan-200"
                >
                  إدراج اسم العميل
                </button>
              </div>
              <textarea
                value={harajReviewMessageDraft}
                onChange={(e) => setHarajReviewMessageDraft(e.target.value)}
                placeholder="اكتب رسالة التقييم هنا"
                className={`${glassInput} min-h-[120px] resize-none`}
              />

              <div className="mt-3 text-[11px] text-slate-300">المتغيرات المتاحة: {'{اسم_العميل}'} و {'{رابط_حراج}'}</div>

              <div className="mt-3 border-t border-white/10 pt-3">معاينة الرسالة:</div>
              <div className="mt-2 whitespace-pre-wrap break-words text-slate-100">
                {sanitizeMessageText(
                  harajReviewMessageDraft
                    .replace(/{اسم_العميل}/g, harajReviewTarget.name)
                    .replace(
                      /{رابط_حراج}/g,
                      harajReviewLinks.find((item) => item.id === selectedHarajReviewLinkId)?.url || HARAJ_REVIEW_URL,
                    ),
                )}
              </div>
            </div>

            <div className="mt-4 flex items-center justify-end gap-2">
              <button onClick={() => setShowHarajReviewModal(false)} className="rounded-lg border border-white/15 bg-white/10 px-4 py-2 text-sm">
                إلغاء
              </button>
              <button onClick={confirmSendHarajReviewFromModal} className="rounded-lg bg-emerald-500 px-4 py-2 text-sm font-bold text-slate-950">
                <Star size={14} className="ml-1 inline" /> إرسال تقييم حراج
              </button>
            </div>
          </div>
        </div>
      )}

      {showDirectMessageModal && messageTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`w-full max-w-2xl rounded-2xl p-5 ${glassPanel}`}>
            <div className="mb-4 flex items-center justify-between">
              <div>
                <h3 className="text-lg font-bold text-white">رسالة واتساب للعميل</h3>
                <div className="text-xs text-slate-300">{messageTarget.name} - {messageTarget.phone}</div>
              </div>
              <button onClick={() => setShowDirectMessageModal(false)} className="text-slate-400">
                <XCircle size={22} />
              </button>
            </div>

            <div className="mb-3 grid grid-cols-1 gap-2 md:grid-cols-2">
              <select
                value={directMessageTemplateId}
                onChange={(e) => {
                  const templateId = e.target.value;
                  setDirectMessageTemplateId(templateId);
                  const selectedTemplate = messageTemplates.find((item) => item.id === templateId);
                  if (selectedTemplate) setDirectMessageText(selectedTemplate.text);
                }}
                className={glassInput}
              >
                <option value="">اختر قالب رسالة جاهز</option>
                {messageTemplates.map((template) => (
                  <option key={template.id} value={template.id}>
                    {template.name}
                  </option>
                ))}
              </select>
              <div className="flex flex-wrap gap-2">
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{اسم_العميل}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  اسم العميل
                </button>
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{رقم_الجوال}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  رقم الجوال
                </button>
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{التاريخ}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  التاريخ
                </button>
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{تاريخ_الموعد}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  تاريخ الموعد
                </button>
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{وقت_الموعد}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  وقت الموعد
                </button>
                <button
                  onClick={() => setDirectMessageText((prev) => `${prev}${prev ? '\n' : ''}{تاريخ_التركيب_السابق}`)}
                  className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-2 text-xs font-bold text-cyan-200"
                >
                  تاريخ التركيب السابق
                </button>
              </div>
            </div>

            <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
              <div className="mb-2 text-xs font-bold text-cyan-200">حفظ قالب رسالة التذكير</div>
              <div className="flex flex-wrap items-center gap-2">
                <input
                  value={directMessageTemplateNameDraft}
                  onChange={(e) => setDirectMessageTemplateNameDraft(e.target.value)}
                  placeholder="اسم القالب مثال: تذكير متابعة قبل الزيارة"
                  className={`${glassInput} min-w-56 flex-1`}
                />
                <button
                  onClick={saveDirectMessageTemplate}
                  className="rounded-lg bg-cyan-400/90 px-3 py-2 text-xs font-bold text-slate-950"
                >
                  حفظ القالب
                </button>
              </div>
            </div>

            <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
              <div className="mb-2 text-xs font-bold text-slate-100">تحديد يدوي للموعد داخل القالب</div>
              <div className="mb-2 flex flex-wrap gap-2">
                <button
                  onClick={() => setDirectMessageDateDraft('')}
                  className={`rounded-lg border px-2 py-1.5 text-xs ${directMessageDateDraft ? 'border-white/20 bg-white/5 text-slate-200' : 'border-cyan-300/50 bg-cyan-500/20 text-cyan-100'}`}
                >
                  اعتماد موعد العميل
                </button>
                {weekDayOptions.map((day) => (
                  <button
                    key={`direct-${day.value}`}
                    onClick={() => setDirectMessageDateDraft(day.value)}
                    className={`rounded-lg border px-2 py-1.5 text-xs ${directMessageDateDraft === day.value ? 'border-cyan-300 bg-cyan-500/20 text-cyan-100' : 'border-white/20 bg-white/5 text-slate-200'}`}
                  >
                    {day.dayLabel} - {day.dateLabel}
                  </button>
                ))}
              </div>
              <select
                value={directMessageTimeDraft}
                onChange={(e) => setDirectMessageTimeDraft(e.target.value)}
                className={glassInput}
              >
                <option value="">اعتماد وقت العميل</option>
                {appointmentTimeOptions.map((time) => (
                  <option key={`direct-time-${time.value}`} value={time.value}>
                    {time.label}
                  </option>
                ))}
              </select>
            </div>

            <textarea
              value={directMessageText}
              onChange={(e) => setDirectMessageText(e.target.value)}
              className={`${glassInput} min-h-[170px] resize-none`}
              placeholder="اكتب الرسالة أو اختر قالب"
            />
            <div className={`mt-3 rounded-xl p-3 text-xs text-slate-200 ${glassSoft}`}>
              معاينة:{' '}
              {applyMessageVariables(directMessageText, messageTarget, {
                appointmentDate: directMessageDateDraft,
                appointmentTime: directMessageTimeDraft,
              }) || 'لا يوجد نص'}
            </div>
            <div className="mt-4 flex items-center justify-end gap-2">
              <button onClick={() => setShowDirectMessageModal(false)} className="rounded-lg border border-white/15 bg-white/10 px-4 py-2 text-sm">إلغاء</button>
              <button onClick={sendDirectMessageFromModal} className="rounded-lg bg-emerald-500 px-4 py-2 text-sm font-bold text-slate-950">
                <MessageCircle size={14} className="ml-1 inline" /> إرسال واتساب
              </button>
            </div>
          </div>
        </div>
      )}

      {showWhatsAppWebPopup && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className={`w-full max-w-lg rounded-2xl p-6 ${glassPanel}`}>
            <div className="mb-3 flex items-center justify-between">
              <h3 className="text-lg font-bold text-white">تسجيل واتساب ويب</h3>
              <button onClick={() => setShowWhatsAppWebPopup(false)} className="text-slate-400">
                <XCircle size={22} />
              </button>
            </div>
            <p className="text-sm text-slate-300">
              افتح واتساب ويب ثم امسح QR بكاميرا الجوال. بسبب حماية واتساب لا يمكن عرض صفحة QR داخل iframe مباشرة داخل التطبيق.
            </p>
            <div className="mt-4 flex gap-2">
              <button
                onClick={() => openWhatsAppWeb()}
                className="rounded-lg bg-emerald-400/90 px-4 py-2 text-sm font-bold text-slate-950"
              >
                فتح WhatsApp Web الآن
              </button>
              <button
                onClick={() => setShowWhatsAppWebPopup(false)}
                className="rounded-lg border border-white/15 bg-white/10 px-4 py-2 text-sm font-bold text-slate-100"
              >
                إغلاق
              </button>
            </div>
          </div>
        </div>
      )}

      {showForm && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-2xl ${glassPanel}`}>
            <form onSubmit={handleSaveCustomer} className="p-6">
              <div className="mb-5 flex items-center justify-between">
                <h2 className="text-xl font-bold text-white">{editingCustomer ? 'تعديل بيانات العميل' : 'إضافة عميل جديد'}</h2>
                <button type="button" onClick={() => setShowForm(false)} className="text-slate-400">
                  <XCircle size={24} />
                </button>
              </div>

              <div className="space-y-4">
                <div>
                  <label className="mb-1 block text-sm font-medium text-slate-200">اسم العميل / المنشأة *</label>
                  <input name="name" required defaultValue={editingCustomer?.name} className={glassInput} />
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">رقم الجوال *</label>
                    <input name="phone" required defaultValue={editingCustomer?.phone} className={glassInput} dir="ltr" />
                  </div>
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">البريد الإلكتروني</label>
                    <input name="email" defaultValue={editingCustomer?.email} className={glassInput} />
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">الموقع الجغرافي *</label>
                    <input
                      name="location"
                      required
                      defaultValue={editingCustomer?.location}
                      placeholder="HQ93+QF العزيزية، الرياض"
                      className={glassInput}
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">اسم الحي *</label>
                    <input
                      name="neighborhood"
                      required
                      defaultValue={editingCustomer?.neighborhood}
                      placeholder="مثال: العزيزية"
                      className={glassInput}
                    />
                  </div>
                </div>

                <div className={`rounded-xl px-3 py-2 text-xs text-slate-300 ${glassSoft}`}>
                  عند الإضافة نطلب: الاسم، رقم الجوال، الموقع الجغرافي، اسم الحي، والإيميل (اختياري).
                </div>
              </div>

              <div className="mt-6 flex gap-3">
                <button type="submit" className="flex-1 rounded-xl bg-blue-600 py-3 font-bold text-white">
                  حفظ البيانات
                </button>
                <button type="button" onClick={() => setShowForm(false)} className="rounded-xl bg-gray-100 px-6 py-3 font-bold text-gray-700">
                  إلغاء
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {showHomeForm && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-2xl ${glassPanel}`}>
            <form onSubmit={handleSaveHomeOrder} className="p-6">
              <div className="mb-5 flex items-center justify-between">
                <h2 className="text-xl font-bold text-white">{editingHomeOrder ? 'تعديل عميل منزل' : 'إضافة عميل منزل جديد'}</h2>
                <button type="button" onClick={() => setShowHomeForm(false)} className="text-slate-400">
                  <XCircle size={24} />
                </button>
              </div>

              <div className="space-y-4">
                {!editingHomeOrder && (
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">نوع العميل</label>
                    <select
                      name="customerType"
                      value={homeCustomerTypeDraft}
                      onChange={(e) => setHomeCustomerTypeDraft(e.target.value as 'homes' | 'business')}
                      className={glassInput}
                    >
                      <option value="homes">عميل منزل</option>
                      <option value="business">عميل مطاعم وكافيهات</option>
                    </select>
                  </div>
                )}
                {editingHomeOrder && <input type="hidden" name="customerType" value="homes" />}

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">اسم العميل *</label>
                    <input name="name" required defaultValue={editingHomeOrder?.name} className={glassInput} />
                  </div>
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">رقم الجوال *</label>
                    <input name="phone" required defaultValue={editingHomeOrder?.phone} className={glassInput} dir="ltr" />
                  </div>
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">البريد الإلكتروني</label>
                    <input name="email" defaultValue={editingHomeOrder?.email} className={glassInput} />
                  </div>
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">مصدر العميل</label>
                    <input name="source" defaultValue={editingHomeOrder?.source || 'حراج'} className={glassInput} placeholder="حراج" />
                  </div>
                </div>

                <div>
                  <label className="mb-1 block text-sm font-medium text-slate-200">نوع التركيب / الطلب</label>
                  <input name="installationType" defaultValue={editingHomeOrder?.installationType} className={glassInput} placeholder="مثال: تركيب محطة 7 مراحل" />
                </div>

                <div>
                  <label className="mb-1 block text-sm font-medium text-slate-200">الموقع</label>
                  <input name="location" defaultValue={editingHomeOrder?.location} className={glassInput} placeholder="HQ93+QF العزيزية، الرياض" />
                </div>

                <div>
                  <label className="mb-1 block text-sm font-medium text-slate-200">تذكير ما بعد البيع</label>
                  <select name="reminderPlanMonths" defaultValue={String(editingHomeOrder?.reminderPlanMonths || 1)} className={glassInput}>
                    {REMINDER_MONTH_OPTIONS.map((months) => (
                      <option key={months} value={months}>
                        بعد {formatReminderMonthsLabel(months)}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">تاريخ الموعد</label>
                    <input type="hidden" name="appointmentDate" value={homeAppointmentDateDraft} />
                    <div className="grid grid-cols-2 gap-2">
                      {weekDayOptions.map((day) => (
                        <button
                          key={day.value}
                          type="button"
                          onClick={() => setHomeAppointmentDateDraft(day.value)}
                          className={`rounded-lg border px-2 py-2 text-center ${homeAppointmentDateDraft === day.value ? 'border-cyan-300 bg-cyan-500/20 text-cyan-100' : 'border-white/20 bg-white/5 text-slate-200'}`}
                        >
                          <div className="text-xs font-bold">{day.dayLabel}</div>
                          <div className="text-[11px]">{day.dateLabel}</div>
                        </button>
                      ))}
                    </div>
                  </div>
                  <div>
                    <label className="mb-1 block text-sm font-medium text-slate-200">وقت الموعد</label>
                    <select name="appointmentTime" value={homeAppointmentTimeDraft} onChange={(e) => setHomeAppointmentTimeDraft(e.target.value)} className={glassInput}>
                      {appointmentTimeOptions.map((time) => (
                        <option key={time.value} value={time.value}>
                          {time.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div>
                  <label className="mb-1 block text-sm font-medium text-slate-200">ملاحظات</label>
                  <textarea name="notes" rows={3} defaultValue={editingHomeOrder?.notes} className={`${glassInput} resize-none`} />
                </div>
              </div>

              <div className="mt-6 flex gap-3">
                <button type="submit" className="flex-1 rounded-xl bg-cyan-500 py-3 font-bold text-slate-950">حفظ الطلب</button>
                <button type="button" onClick={() => setShowHomeForm(false)} className="rounded-xl bg-gray-100 px-6 py-3 font-bold text-gray-700">إلغاء</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {showBulkMessage && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm">
          <div className={`flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl ${glassPanel}`}>
            <div className="flex items-center justify-between border-b border-white/10 bg-white/5 p-5">
              <div>
                <h3 className="text-xl font-bold text-white">رسالة جماعية واتساب</h3>
                <p className="text-sm text-slate-300">إرسال إلى {selectedBulkRecipients.length} عميل</p>
              </div>
              <button onClick={() => setShowBulkMessage(false)} className="text-slate-400">
                <XCircle size={24} />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5">
              <div className="mb-4 flex items-center justify-between">
                <label className="text-sm font-bold text-slate-100">محتوى الرسالة</label>
                <div className="flex items-center gap-2">
                  <input ref={bulkImageInputRef} type="file" accept="image/*" className="hidden" onChange={(e) => {
                    const file = e.target.files?.[0] || null;
                    setBulkImageFile(file);
                    if (file) {
                      if (bulkImagePreview) URL.revokeObjectURL(bulkImagePreview);
                      const url = URL.createObjectURL(file);
                      setBulkImagePreview(url);
                    } else {
                      if (bulkImagePreview) URL.revokeObjectURL(bulkImagePreview);
                      setBulkImagePreview('');
                    }
                  }} />
                  <button onClick={() => bulkImageInputRef.current?.click()} className="rounded-lg border border-emerald-300/40 bg-emerald-500/10 px-3 py-1.5 text-xs font-bold text-emerald-200">
                    <ImagePlus size={13} className="ml-1 inline" /> إرفاق صورة
                  </button>
                  <button onClick={() => insertBulkToken('{اسم_العميل}')} className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-1.5 text-xs font-bold text-cyan-200">
                    اسم العميل
                  </button>
                  <button onClick={() => insertBulkToken('{تاريخ_الموعد}')} className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-1.5 text-xs font-bold text-cyan-200">
                    تاريخ الموعد
                  </button>
                  <button onClick={() => insertBulkToken('{وقت_الموعد}')} className="rounded-lg border border-cyan-300/40 bg-cyan-500/10 px-3 py-1.5 text-xs font-bold text-cyan-200">
                    وقت الموعد
                  </button>
                </div>
              </div>

              <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
                <div className="mb-2 text-xs font-bold text-slate-100">تحديد يدوي للموعد داخل القالب الجماعي</div>
                <div className="mb-2 flex flex-wrap gap-2">
                  <button
                    onClick={() => setBulkMessageDateDraft('')}
                    className={`rounded-lg border px-2 py-1.5 text-xs ${bulkMessageDateDraft ? 'border-white/20 bg-white/5 text-slate-200' : 'border-cyan-300/50 bg-cyan-500/20 text-cyan-100'}`}
                  >
                    اعتماد موعد كل عميل
                  </button>
                  {weekDayOptions.map((day) => (
                    <button
                      key={`bulk-${day.value}`}
                      onClick={() => setBulkMessageDateDraft(day.value)}
                      className={`rounded-lg border px-2 py-1.5 text-xs ${bulkMessageDateDraft === day.value ? 'border-cyan-300 bg-cyan-500/20 text-cyan-100' : 'border-white/20 bg-white/5 text-slate-200'}`}
                    >
                      {day.dayLabel} - {day.dateLabel}
                    </button>
                  ))}
                </div>
                <select
                  value={bulkMessageTimeDraft}
                  onChange={(e) => setBulkMessageTimeDraft(e.target.value)}
                  className={glassInput}
                >
                  <option value="">اعتماد وقت كل عميل</option>
                  {appointmentTimeOptions.map((time) => (
                    <option key={`bulk-time-${time.value}`} value={time.value}>
                      {time.label}
                    </option>
                  ))}
                </select>
              </div>

              <div className={`mb-3 rounded-xl p-3 ${glassSoft}`}>
                <div className="mb-2 text-xs font-bold text-cyan-200">حفظ الرسالة كقالب</div>
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    value={templateNameDraft}
                    onChange={(e) => setTemplateNameDraft(e.target.value)}
                    placeholder="اسم القالب مثال: عروض المطاعم"
                    className={`${glassInput} min-w-56 flex-1`}
                  />
                  <button
                    onClick={saveCurrentMessageTemplate}
                    className="rounded-lg bg-cyan-400/90 px-3 py-2 text-xs font-bold text-slate-950"
                  >
                    حفظ القالب
                  </button>
                </div>
                {messageTemplates.length > 0 && (
                  <div className="mt-3 space-y-2">
                    {messageTemplates.map((template) => (
                      <div key={template.id} className={`flex items-center justify-between rounded-lg px-3 py-2 ${glassSoft}`}>
                        <button
                          onClick={() => setBulkMessageText(template.text)}
                          className="text-sm font-bold text-cyan-200"
                        >
                          {template.name}
                        </button>
                        <button
                          onClick={() => deleteMessageTemplate(template.id)}
                          className="rounded-md bg-red-50 px-2 py-1 text-xs font-bold text-red-600"
                        >
                          حذف
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <textarea
                value={bulkMessageText}
                onChange={(e) => setBulkMessageText(e.target.value)}
                placeholder="مثال: السلام عليكم {اسم_العميل}"
                className={`${glassInput} min-h-[120px] resize-none py-3`}
              />

              <div className="mt-3">
                <label className="mb-1 block text-xs font-bold text-slate-300">إرسال الرابط (اختياري)</label>
                <input
                  value={bulkMessageLink}
                  onChange={(e) => setBulkMessageLink(e.target.value)}
                  placeholder="example.com/menu أو https://example.com/menu"
                  className={glassInput}
                  dir="ltr"
                />
              </div>

              {bulkImageFile && (
                <div className="mt-3 rounded-xl border border-emerald-300/30 bg-emerald-500/10 p-3">
                  <div className="mb-2 flex items-center justify-between text-xs font-bold text-emerald-200">
                    <span>تم اختيار صورة: {bulkImageFile.name}</span>
                    <button
                      onClick={() => {
                        if (bulkImagePreview) URL.revokeObjectURL(bulkImagePreview);
                        setBulkImageFile(null);
                        setBulkImagePreview('');
                        if (bulkImageInputRef.current) bulkImageInputRef.current.value = '';
                      }}
                      className="rounded bg-black/30 px-2 py-1 text-slate-100"
                    >
                      إزالة
                    </button>
                  </div>
                  {bulkImagePreview && <img src={bulkImagePreview} alt="معاينة الصورة" className="max-h-36 rounded-lg border border-emerald-200/30" />}
                  <div className="mt-2 text-xs text-emerald-100">سيتم تجهيز الصورة في الحافظة قبل فتح واتساب.</div>
                </div>
              )}

              <div className="mt-5 space-y-2">
                {testAccounts.length > 0 && (
                  <div className="mb-3 rounded-xl border border-emerald-300/30 bg-emerald-500/10 p-3">
                    <div className="mb-2 text-sm font-bold text-emerald-100">إرسال تجريبي</div>
                    <div className="mb-2 text-xs text-emerald-200">هذه الحسابات للتجربة فقط ولن تؤثر على تحديد العملاء.</div>
                    <div className="space-y-2">
                      {testAccounts.map((account) => (
                        <div key={account.id} className={`flex items-center justify-between rounded-lg p-2 ${glassSoft}`}>
                          <div>
                            <div className="text-sm font-bold text-white">{account.name}</div>
                            <div className="text-xs text-slate-300" dir="ltr">
                              {account.phone}
                            </div>
                          </div>
                          <button
                            onClick={() => handleTestAccountSend(account)}
                            className="rounded-lg bg-emerald-400/90 px-3 py-1.5 text-xs font-bold text-slate-950"
                          >
                            <MessageCircle size={12} className="ml-1 inline" /> إرسال تجربة
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {selectedBulkRecipients.map((c) => {
                    const lock = activeDepartment === 'business' ? getMessageResendLock(c.id) : { locked: false, remainingDays: 0, nextAllowedDate: '' };
                    return (
                      <div key={c.id} className={`flex items-center justify-between rounded-xl p-3 ${glassSoft}`}>
                        <div>
                          <div className="font-bold text-white">{c.name}</div>
                          <div dir="ltr" className="text-xs text-slate-300">
                            {c.phone}
                          </div>
                          {lock.locked && (
                            <div className="mt-1 text-xs font-bold text-amber-700">
                              تم الإرسال مسبقا. متاح بعد {lock.remainingDays} يوم ({lock.nextAllowedDate})
                            </div>
                          )}
                        </div>
                        <button
                          onClick={() => handleBulkSend(c, activeDepartment)}
                          disabled={lock.locked}
                          className={`rounded-lg px-4 py-2 text-sm font-bold text-white ${lock.locked ? 'cursor-not-allowed bg-gray-300' : 'bg-green-600'}`}
                        >
                          <MessageCircle size={14} className="ml-1 inline" /> {lock.locked ? 'مؤجل' : 'إرسال'}
                        </button>
                      </div>
                    );
                  })}
              </div>
            </div>

            <div className="border-t border-white/10 bg-white/5 p-4 text-left">
              <button onClick={() => setShowBulkMessage(false)} className="rounded-xl border border-white/15 bg-white/10 px-5 py-2.5 font-bold text-slate-100">
                إغلاق
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}