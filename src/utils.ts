import * as XLSX from 'xlsx';
import { Customer } from './types';

export const isReminderDue = (dateStr: string): boolean => {
  if (!dateStr) return false;
  const reminderDate = new Date(dateStr);
  const now = new Date();
  
  // Set time components to 0 for pure date comparison
  reminderDate.setHours(0, 0, 0, 0);
  now.setHours(0, 0, 0, 0);
  
  const diffTime = reminderDate.getTime() - now.getTime();
  const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24)); 
  
  // Due if date is past or coming in the next 7 days
  return diffDays <= 7;
};

export const getFutureDateStr = (months: number): string => {
  const date = new Date();
  date.setMonth(date.getMonth() + months);
  return date.toISOString().split('T')[0];
};

export const exportToExcel = (customers: Customer[]) => {
  const worksheet = XLSX.utils.json_to_sheet(customers);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Customers");
  XLSX.writeFile(workbook, "customers.xlsx");
};

export const downloadExcelTemplate = () => {
  const template = [{
    name: "John Doe",
    phone: "0501234567",
    email: "john@example.com",
    location: "Riyadh",
    neighborhood: "Al Olaya",
    notes: "Sample notes",
    isInstalled: true,
    serviceType: "none",
    serviceText: "",
    paymentType: "unspecified",
    cashPrice: "",
    sparePartType: "",
    appointmentDate: "",
    appointmentTime: "",
    reminderDate: "",
  }];
  
  const worksheet = XLSX.utils.json_to_sheet(template);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Template");
  XLSX.writeFile(workbook, "business_customers_template.xlsx");
};

export const downloadHomeExcelTemplate = () => {
  const template = [{
    name: "Jane Smith",
    phone: "0507654321",
    email: "jane@example.com",
    location: "Jeddah",
    neighborhood: "Al Salam",
    notes: "Home sample",
    isInstalled: false,
    serviceType: "station_installation",
    serviceText: "تركيب محطة 7 مراحل",
    paymentType: "cash",
    cashPrice: "500",
    sparePartType: "",
    appointmentDate: "",
    appointmentTime: "",
    reminderDate: "",
  }];
  
  const worksheet = XLSX.utils.json_to_sheet(template);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Home_Template");
  XLSX.writeFile(workbook, "home_customers_template.xlsx");
};

export const exportBackup = async (customers: Customer[]) => {
  const dataStr = JSON.stringify(customers, null, 2);
  const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
  const exportFileDefaultName = 'backup_customers.json';

  const linkElement = document.createElement('a');
  linkElement.setAttribute('href', dataUri);
  linkElement.setAttribute('download', exportFileDefaultName);
  linkElement.click();
};

export const importFromExcel = async (file: File): Promise<Customer[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json<any>(worksheet, {
          defval: '',
          raw: false,
        });

        const getField = (row: Record<string, any>, keys: string[]) => {
          for (const key of keys) {
            if (row[key] !== undefined && row[key] !== null) return row[key];
          }
          return '';
        };

        const normalizePhoneCell = (value: unknown) => {
          const text = String(value || '')
            .replace(/[\u200E\u200F\u202A-\u202E]/g, '')
            .replace(/\.0$/, '')
            .trim();
          return text;
        };

        const normalizeDateCell = (value: unknown) => {
          const text = String(value || '').trim();
          if (!text) return '';
          const parsed = new Date(text);
          if (Number.isNaN(parsed.getTime())) return text;
          const year = parsed.getFullYear();
          const month = String(parsed.getMonth() + 1).padStart(2, '0');
          const day = String(parsed.getDate()).padStart(2, '0');
          return `${year}-${month}-${day}`;
        };

        const parseInstalled = (value: unknown) => {
          const text = String(value || '').trim().toLowerCase();
          return ['true', '1', 'yes', 'y', 'تم', 'مركب', 'installed'].includes(text);
        };

        const imported: Customer[] = [];
        const seenPhones = new Set<string>();

        json.forEach((row) => {
          const name = String(getField(row, ['name', 'Name', 'الاسم', 'اسم العميل', 'اسم العميل / المنشأة']) || '').trim();
          const phone = normalizePhoneCell(getField(row, ['phone', 'Phone', 'الجوال', 'رقم الجوال', 'رقم العميل']));

          // Skip invalid rows to avoid importing empty records.
          if (!name || !phone) return;

          const phoneKey = phone.replace(/\D/g, '');
          if (seenPhones.has(phoneKey)) return;
          seenPhones.add(phoneKey);

          const rawServiceType = String(getField(row, ['serviceType', 'نوع الخدمة', 'service_type']) || 'none').trim();
          const serviceType: Customer['serviceType'] =
            rawServiceType === 'station_installation' ||
            rawServiceType === 'filter_change' ||
            rawServiceType === 'spare_parts_change'
              ? rawServiceType
              : 'none';
          const serviceText = String(getField(row, ['serviceText', 'اسم الخدمة', 'الخدمة']) || '').trim();
          const rawPaymentType = String(getField(row, ['paymentType', 'طريقة الدفع']) || 'unspecified').trim();
          const paymentType: Customer['paymentType'] =
            rawPaymentType === 'cash' || rawPaymentType === 'network' || rawPaymentType === 'transfer'
              ? rawPaymentType
              : 'unspecified';

          imported.push({
            id: crypto.randomUUID(),
            name,
            phone,
            email: String(getField(row, ['email', 'Email', 'البريد الإلكتروني']) || '').trim(),
            location: String(getField(row, ['location', 'Location', 'الموقع']) || '').trim(),
            neighborhood: String(getField(row, ['neighborhood', 'Neighborhood', 'الحي']) || '').trim(),
            notes: String(getField(row, ['notes', 'Notes', 'ملاحظات']) || '').trim(),
            isInstalled: parseInstalled(getField(row, ['isInstalled', 'حالة التركيب'])),
            serviceType,
            serviceText,
            paymentType,
            cashPrice: String(getField(row, ['cashPrice', 'سعر الكاش']) || '').trim(),
            sparePartType: String(getField(row, ['sparePartType', 'نوع قطعة الغيار']) || '').trim(),
            appointmentDate: normalizeDateCell(getField(row, ['appointmentDate', 'تاريخ الموعد'])),
            appointmentTime: String(getField(row, ['appointmentTime', 'وقت الموعد']) || '').trim(),
            reminderDate: normalizeDateCell(getField(row, ['reminderDate', 'تاريخ التذكير'])),
            createdAt: new Date().toISOString(),
          });
        });

        resolve(imported);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsArrayBuffer(file);
  });
};

export const importBackup = async (file: File): Promise<Customer[]> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = JSON.parse(e.target?.result as string);

        const normalizeCustomer = (item: any): Customer => {
          const serviceType: Customer['serviceType'] =
            item?.serviceType === 'station_installation' ||
            item?.serviceType === 'filter_change' ||
            item?.serviceType === 'spare_parts_change'
              ? item.serviceType
              : 'none';

          const paymentType: Customer['paymentType'] =
            item?.paymentType === 'cash' || item?.paymentType === 'network' || item?.paymentType === 'transfer'
              ? item.paymentType
              : 'unspecified';

          return {
            id: String(item?.id || crypto.randomUUID()),
            name: String(item?.name || '').trim(),
            phone: String(item?.phone || '').trim(),
            email: String(item?.email || '').trim(),
            location: String(item?.location || '').trim(),
            neighborhood: String(item?.neighborhood || '').trim(),
            notes: String(item?.notes || '').trim(),
            isInstalled: Boolean(item?.isInstalled),
            serviceType,
            serviceText: String(item?.serviceText || '').trim(),
            paymentType,
            cashPrice: String(item?.cashPrice || '').trim(),
            sparePartType: String(item?.sparePartType || '').trim(),
            appointmentDate: String(item?.appointmentDate || '').trim(),
            appointmentTime: String(item?.appointmentTime || '').trim(),
            reminderDate: String(item?.reminderDate || '').trim(),
            createdAt: String(item?.createdAt || new Date().toISOString()),
          };
        };

        if (Array.isArray(data)) {
          resolve(data.map((item) => normalizeCustomer(item)));
        } else {
          reject(new Error("Invalid backup format"));
        }
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsText(file);
  });
};