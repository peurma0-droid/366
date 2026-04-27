export type PaymentType = 'unspecified' | 'cash' | 'network' | 'transfer';
export type ServiceType = 'none' | 'station_installation' | 'filter_change' | 'spare_parts_change';
export type TabType = 'all' | 'unsent' | 'installed' | 'pending' | 'reminders' | 'sent';

export type Customer = {
  id: string;
  name: string;
  phone: string;
  email: string;
  location: string;
  neighborhood: string;
  notes: string;
  isInstalled: boolean;
  serviceType: ServiceType;
  serviceText: string;
  paymentType: PaymentType;
  cashPrice: string;
  sparePartType: string;
  appointmentDate: string;
  appointmentTime: string;
  reminderDate: string;
  createdAt: string;
};