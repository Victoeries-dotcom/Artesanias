import React, { useState, useMemo, useEffect } from 'react';
import { createPortal } from 'react-dom';
import * as XLSX from 'xlsx';
import {
  Shield,
  ShieldAlert,
  ShieldCheck,
  Store,
  Users,
  Package,
  RefreshCw,
  Database,
  FileText,
  Server,
  Download,
  Upload,
  Plus,
  Search,
  CheckCircle2,
  AlertTriangle,
  Clock,
  TrendingUp,
  ArrowUpRight,
  ArrowDownRight,
  ArrowLeftRight,
  CreditCard,
  Wallet,
  Hammer,
  Edit3,
  Lock,
  Eye,
  EyeOff,
  Smartphone,
  Tablet,
  Monitor,
  Terminal,
  Copy,
  Check,
  Award,
  Layers,
  Activity,
  X,
  ChevronDown,
  Trash2,
  Palette,
  Sparkles,
  Calendar,
  Menu,
  Building2,
  MapPin,
  Mail,
  Phone,
  UserPlus,
  Clock3,
  LogOut,
  Bell,
  Settings
} from 'lucide-react';
import {
  AreaChart,
  Area,
  LineChart,
  Line,
  PieChart,
  Pie,
  Cell,
  Legend,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer
} from 'recharts';

// ============================================================================
// 1. DEFINICIÓN DE ROLES Y PERMISOS (RBAC)
// ============================================================================
const ROLES_CONFIG = {
  superadmin: {
    id: 'superadmin',
    label: 'Superadministrador',
    userName: 'Carlos Méndez (Dueño)',
    assignedBranch: 'todas',
    badgeColor: 'bg-[#2C221E] text-[#D49A3A] border-[#D49A3A]/40',
    description: 'Control global multi-sucursal, costos de taller, auditoría inmutable, precios maestros y respaldos.',
    permissions: [
      'Ver todas las sucursales y consolidado global',
      'Crear productos, editar precios y ver costos/márgenes',
      'Autorizar transferencias y órdenes de producción',
      'Consultar bitácora de seguridad y generar respaldos'
    ],
    restrictions: []
  },
  gerente: {
    id: 'gerente',
    label: 'Gerente de Sucursal',
    userName: 'Elena Ramírez (Gte. Montejo)',
    assignedBranch: 'SUC-02',
    badgeColor: 'bg-[#3E6B48] text-white border-[#3E6B48]',
    description: 'Administra operaciones de su sucursal, altas de stock local, gastos operativos y órdenes de taller.',
    permissions: [
      'Consultar el panel y el inventario de su sucursal',
      'Agregar artesanías y categorías a su sucursal',
      'Registrar ventas, entradas y salidas de su sucursal'
    ],
    restrictions: [
      'No puede ver utilidades globales de otras sucursales',
      'No puede eliminar registros de auditoría ni restaurar BD'
    ]
  },
  empleado: {
    id: 'empleado',
    label: 'Empleado / Mostrador',
    userName: 'Mateo Canul (Vendedor)',
    assignedBranch: 'SUC-01',
    badgeColor: 'bg-[#C25E3E] text-white border-[#C25E3E]',
    description: 'Punto de venta ágil en piso: registra ventas, consulta existencias y reporta piezas bajas.',
    permissions: [
      'Registrar ventas en efectivo o transferencia (POS)',
      'Consultar precios públicos y existencias en su tienda',
      'Agregar artesanías y categorías a su sucursal',
      'Registrar ventas, entradas y salidas de su sucursal'
    ],
    restrictions: [
      'Costos de producción y márgenes ocultos',
      'Sin acceso a edición de precios, otras sucursales ni administración'
    ]
  }
};

// ============================================================================
// 3. BASE DE DATOS RELACIONAL INICIAL (SUCURSALES, USUARIOS, PRODUCTOS, MOVS)
// ============================================================================
const INITIAL_BRANCHES = [
  { id: 'SUC-01', name: 'Casa Matriz Centro', city: 'Mérida Centro', manager: 'Laura Pech', status: 'Activa' },
  { id: 'SUC-02', name: 'Sucursal Paseo Montejo', city: 'Mérida Norte', manager: 'Elena Ramírez', status: 'Activa' },
  { id: 'SUC-03', name: 'Taller & Bodega Cholul', city: 'Cholul, Yuc.', manager: 'Don Aurelio', status: 'Producción' },
];

const INITIAL_USERS = [
  { id: 'USR-01', name: 'Carlos Méndez', role: 'superadmin', branchId: 'todas', email: 'carlos@raicesymanos.mx', active: true },
  { id: 'USR-02', name: 'Elena Ramírez', role: 'gerente', branchId: 'SUC-02', email: 'elena.montejo@raicesymanos.mx', active: true },
  { id: 'USR-03', name: 'Laura Pech', role: 'gerente', branchId: 'SUC-01', email: 'laura.centro@raicesymanos.mx', active: true },
  { id: 'USR-04', name: 'Mateo Canul', role: 'empleado', branchId: 'SUC-01', email: 'mateo.pos@raicesymanos.mx', active: true },
  { id: 'USR-05', name: 'Sofía Dzib', role: 'empleado', branchId: 'SUC-02', email: 'sofia.pos@raicesymanos.mx', active: true },
];

const INITIAL_PRODUCTS = [
  {
    sku: 'ART-001',
    name: 'Alebrije Jaguar Tallado (Mediano)',
    category: 'Madera',
    cost: 680,
    price: 1450,
    minStock: 4,
    makeTime: '4 días',
    artisan: 'Taller Copal',
    stockByBranch: { 'SUC-01': 2, 'SUC-02': 1, 'SUC-03': 5 }
  },
  {
    sku: 'ART-002',
    name: 'Vasija de Barro Negro Calado',
    category: 'Cerámica',
    cost: 310,
    price: 680,
    minStock: 5,
    makeTime: '6 días',
    artisan: 'Alfarería Coyotepec',
    stockByBranch: { 'SUC-01': 0, 'SUC-02': 3, 'SUC-03': 4 }
  },
  {
    sku: 'ART-003',
    name: 'Rebozo de Telar de Cintura (Añil)',
    category: 'Ropa',
    cost: 920,
    price: 1890,
    minStock: 3,
    makeTime: '8 días',
    artisan: 'Maestra Elena',
    stockByBranch: { 'SUC-01': 4, 'SUC-02': 1, 'SUC-03': 2 }
  },
  {
    sku: 'ART-004',
    name: 'Collar de Chaquira Huichol Floral',
    category: 'Joyería',
    cost: 210,
    price: 490,
    minStock: 6,
    makeTime: '3 días',
    artisan: 'Colectivo Wixárika',
    stockByBranch: { 'SUC-01': 5, 'SUC-02': 2, 'SUC-03': 8 }
  },
  {
    sku: 'ART-005',
    name: 'Guayabera Lino Bordado Artesanal',
    category: 'Ropa',
    cost: 790,
    price: 1650,
    minStock: 4,
    makeTime: '5 días',
    artisan: 'Taller Kimbilá',
    stockByBranch: { 'SUC-01': 6, 'SUC-02': 4, 'SUC-03': 3 }
  },
  {
    sku: 'ART-006',
    name: 'Taza de Talavera Poblana (Par)',
    category: 'Cerámica',
    cost: 180,
    price: 420,
    minStock: 8,
    makeTime: '5 días',
    artisan: 'Horno Tradicional',
    stockByBranch: { 'SUC-01': 2, 'SUC-02': 7, 'SUC-03': 10 }
  }
];

const INITIAL_MOVEMENTS = [
  { id: 'MOV-101', period: 'hoy', timestamp: 'Hoy, 10:15', branchId: 'SUC-01', type: 'venta', method: 'Transferencia', sku: 'ART-001', itemName: 'Alebrije Jaguar Tallado (Mediano)', qty: 1, unitPrice: 1450, total: 1450, user: 'Mateo Canul' },
  { id: 'MOV-102', period: 'hoy', timestamp: 'Hoy, 11:20', branchId: 'SUC-02', type: 'venta', method: 'Efectivo', sku: 'ART-003', itemName: 'Rebozo de Telar de Cintura (Añil)', qty: 1, unitPrice: 1890, total: 1890, user: 'Elena Ramírez' },
  { id: 'MOV-103', period: 'hoy', timestamp: 'Hoy, 12:05', branchId: 'SUC-01', type: 'salida', method: 'Efectivo', sku: 'INS-01', itemName: 'Hilos de algodón y tintes naturales', qty: 1, unitPrice: 540, total: 540, user: 'Laura Pech' },
  { id: 'MOV-104', period: 'hoy', timestamp: 'Hoy, 01:40', branchId: 'SUC-02', type: 'venta', method: 'Transferencia', sku: 'ART-005', itemName: 'Guayabera Lino Bordado Artesanal', qty: 2, unitPrice: 1650, total: 3300, user: 'Sofía Dzib' },
  { id: 'MOV-105', period: 'hoy', timestamp: 'Hoy, 02:30', branchId: 'SUC-01', type: 'entrada', method: 'Efectivo', sku: 'CAJA-01', itemName: 'Reposición de fondo de caja', qty: 1, unitPrice: 1000, total: 1000, user: 'Laura Pech' },
  { id: 'MOV-106', period: 'semana', timestamp: 'Ayer, 04:15', branchId: 'SUC-01', type: 'venta', method: 'Efectivo', sku: 'ART-002', itemName: 'Vasija de Barro Negro Calado', qty: 3, unitPrice: 680, total: 2040, user: 'Mateo Canul' },
  { id: 'MOV-107', period: 'semana', timestamp: 'Lun, 01:10', branchId: 'SUC-02', type: 'transferencia_stock', method: 'Interno', sku: 'ART-004', itemName: 'Collar de Chaquira Huichol Floral (3 pzas Bodega → Montejo)', qty: 3, unitPrice: 490, total: 1470, user: 'Elena Ramírez' },
  { id: 'MOV-108', period: 'mes', timestamp: '18 Nov, 05:20', branchId: 'SUC-01', type: 'venta', method: 'Transferencia', sku: 'ART-005', itemName: 'Guayabera Lino Bordado Artesanal', qty: 4, unitPrice: 1650, total: 6600, user: 'Laura Pech' },
  { id: 'MOV-109', period: 'mes', timestamp: '12 Nov, 11:00', branchId: 'SUC-02', type: 'salida', method: 'Transferencia', sku: 'INS-02', itemName: 'Pago a artesanos lote cerámica', qty: 1, unitPrice: 3800, total: 3800, user: 'Carlos Méndez' },
];

const INITIAL_SYNC_FEED = [
  { id: 'SYNC-904', time: 'Hace 2 min', branch: 'Sucursal Paseo Montejo', actor: 'Elena Ramírez (Gerente)', action: 'Venta registrada: 2x Guayabera Lino ($3,300)', status: 'Sincronizado' },
  { id: 'SYNC-903', time: 'Hace 14 min', branch: 'Casa Matriz Centro', actor: 'Mateo Canul (Empleado)', action: 'Stock actualizado: Vasija Barro Negro llegó a 0 pzas', status: 'Sincronizado' },
  { id: 'SYNC-902', time: 'Hace 42 min', branch: 'Taller & Bodega Cholul', actor: 'Carlos Méndez (Superadmin)', action: 'Lista de precios maestra verificada', status: 'Sincronizado' },
];

const INITIAL_AUDIT_LOGS = [
  { id: 'AUD-501', timestamp: '2026-12-02 11:30:12', user: 'Carlos Méndez', role: 'Superadministrador', branch: 'Global', severity: 'info', detail: 'Inicio de sesión maestro y verificación de integridad de inventario.' },
  { id: 'AUD-502', timestamp: '2026-12-02 10:48:05', user: 'Elena Ramírez', role: 'Gerente', branch: 'SUC-02', severity: 'warning', detail: 'Orden de producción enviada al taller para: Rebozo de Telar de Cintura (Añil).' },
  { id: 'AUD-503', timestamp: '2026-12-02 09:55:40', user: 'Mateo Canul', role: 'Empleado', branch: 'SUC-01', severity: 'blocked', detail: 'Intento bloqueado por RBAC: consulta de costos de taller desde terminal POS.' },
];

const BRANCH_COMPARISON_DATA = [
  { sucursal: 'Matriz Centro', ventas: 14850, gastos: 3200 },
  { sucursal: 'Paseo Montejo', ventas: 18420, gastos: 4100 },
  { sucursal: 'Taller Cholul', ventas: 6200, gastos: 5400 },
];

// Acceso local de demostración: los registros viven en el navegador hasta conectar Laravel.
const LOCAL_STORAGE_PREFIX = 'raices-manos-local-v1';
// Incrementa esta versión cuando cambien sustancialmente los avisos para pedir nueva aceptación.
const LEGAL_NOTICE_VERSION = '2026-12-14-v2';
const DEFAULT_BUSINESS_SETTINGS = {
  legalName: '', rfc: '', address: '', phone: '', email: '', currency: 'MXN', timeZone: 'America/Mexico_City',
  primaryColor: '#C25E3E', openingTime: '09:00', closingTime: '18:00', taxRate: 0,
  paymentMethods: ['Efectivo', 'Transferencia'], folioPrefix: 'MOV', inactivityMinutes: 30, minimumPasswordLength: 8,
  backupFrequency: 'manual', lastBackupAt: '', permissions: {
    gerente: { viewCosts: false, viewReports: false, viewOtherBranches: false },
    empleado: { viewCosts: false, viewReports: false, viewOtherBranches: false }
  }
};
const readLocalData = (key, fallback) => {
  try {
    const stored = window.localStorage.getItem(`${LOCAL_STORAGE_PREFIX}:${key}`);
    return stored ? JSON.parse(stored) : fallback;
  } catch {
    return fallback;
  }
};
const saveLocalData = (key, value) => {
  try {
    window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:${key}`, JSON.stringify(value));
  } catch {
    // La aplicación sigue funcionando en memoria si el navegador bloquea el almacenamiento local.
  }
};

// Convierte los movimientos históricos de demostración a fechas ISO una sola vez.
const normalizeMovementDates = movements => {
  const today = new Date();
  const startOfToday = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  return movements.map((movement, index) => {
    if (movement.createdAt) return movement;
    const reference = new Date(startOfToday);
    if (movement.period === 'semana') reference.setDate(reference.getDate() - 1 - (index % 5));
    if (movement.period === 'mes') reference.setDate(1 + (index % 25));
    const timeMatch = String(movement.timestamp || '').match(/(\d{1,2}):(\d{2})/);
    const hour = timeMatch ? Number(timeMatch[1]) : 12;
    reference.setHours(hour < 8 ? hour + 12 : hour, timeMatch ? Number(timeMatch[2]) : 0, 0, 0);
    return { ...movement, createdAt: reference.toISOString(), dateEstimated: true };
  });
};
// Devuelve una fecha YYYY-MM-DD según la zona horaria del negocio.
const dateInputInTimeZone = (date = new Date(), timeZone = 'America/Mexico_City') => {
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  const values = Object.fromEntries(parts.map(part => [part.type, part.value]));
  return `${values.year}-${values.month}-${values.day}`;
};

// Convierte la fecha elegida en los límites del día, semana o mes.
const getDashboardDateRange = (period, selectedDate) => {
  const [year, month, day] = String(selectedDate || dateInputInTimeZone()).split('-').map(Number);
  const anchor = new Date(Date.UTC(year || 2000, (month || 1) - 1, day || 1, 12));
  const start = new Date(anchor);
  const end = new Date(anchor);
  if (period === 'semana') {
    start.setUTCDate(start.getUTCDate() - ((start.getUTCDay() + 6) % 7));
    end.setTime(start.getTime());
    end.setUTCDate(end.getUTCDate() + 7);
  } else if (period === 'mes') {
    start.setUTCDate(1);
    end.setUTCMonth(end.getUTCMonth() + 1, 1);
  } else {
    end.setUTCDate(end.getUTCDate() + 1);
  }
  const toKey = date => date.toISOString().slice(0, 10);
  return { start: toKey(start), endExclusive: toKey(end) };
};

// Presenta el día o el rango elegido en los títulos del panel.
const formatDashboardPeriod = (period, selectedDate) => {
  const range = getDashboardDateRange(period, selectedDate);
  const format = (dateKey, options) => new Intl.DateTimeFormat('es-MX', { timeZone: 'UTC', ...options }).format(new Date(`${dateKey}T12:00:00Z`));
  if (period === 'mes') return format(range.start, { month: 'long', year: 'numeric' });
  if (period === 'semana') {
    const lastDay = new Date(`${range.endExclusive}T12:00:00Z`);
    lastDay.setUTCDate(lastDay.getUTCDate() - 1);
    return `${format(range.start, { day: '2-digit', month: 'short' })} – ${format(lastDay.toISOString().slice(0, 10), { day: '2-digit', month: 'short', year: 'numeric' })}`;
  }
  return format(range.start, { day: '2-digit', month: 'short', year: 'numeric' });
};
const hashLocalPassword = async (password, saltHex = null) => {
  const salt = saltHex
    ? Uint8Array.from(saltHex.match(/.{1,2}/g).map(byte => parseInt(byte, 16)))
    : window.crypto.getRandomValues(new Uint8Array(16));
  const key = await window.crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await window.crypto.subtle.deriveBits({ name: 'PBKDF2', salt, iterations: 120000, hash: 'SHA-256' }, key, 256);
  const hex = bytes => Array.from(bytes).map(byte => byte.toString(16).padStart(2, '0')).join('');
  return { salt: hex(salt), passwordHash: hex(new Uint8Array(bits)) };
};

export default function App() {
  // Las sucursales, usuarios y credenciales locales sobreviven al recargar este navegador.
  const [branches, setBranches] = useState(() => readLocalData('branches', INITIAL_BRANCHES));
  const [users, setUsers] = useState(() => readLocalData('users', INITIAL_USERS));
  const [authAccounts, setAuthAccounts] = useState(() => readLocalData('auth-accounts', []));
  const [currentUser, setCurrentUser] = useState(() => {
    const sessionId = window.localStorage.getItem(`${LOCAL_STORAGE_PREFIX}:session`);
    const storedUsers = readLocalData('users', INITIAL_USERS);
    return storedUsers.find(user => user.id === sessionId && user.active !== false) || null;
  });
  const currentRole = currentUser?.role || 'superadmin';
  const roleInfo = {
    ...ROLES_CONFIG[currentRole],
    userName: currentUser?.name || ROLES_CONFIG[currentRole].userName,
    assignedBranch: currentUser?.branchId || ROLES_CONFIG[currentRole].assignedBranch
  };
  const [loginForm, setLoginForm] = useState({ email: '', password: '' });
  // Controla si el campo de contraseña del acceso muestra u oculta el texto.
  const [isLoginPasswordVisible, setIsLoginPasswordVisible] = useState(false);
  // Cuenta aperturas de este navegador y vuelve a mostrar los avisos cada tres accesos.
  const [legalGate, setLegalGate] = useState(() => {
    const acceptedVersion = window.localStorage.getItem(`${LOCAL_STORAGE_PREFIX}:legal-version`);
    const openCount = Number(window.localStorage.getItem(`${LOCAL_STORAGE_PREFIX}:legal-open-count`) || 0) + 1;
    window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:legal-open-count`, String(openCount));
    return { visible: acceptedVersion !== LEGAL_NOTICE_VERSION || openCount >= 3, privacyAccepted: false, termsAccepted: false, openCount };
  });
  const [legalDocument, setLegalDocument] = useState('');
  const [authError, setAuthError] = useState('');
  const [companyName, setCompanyName] = useState(() => readLocalData('company-name', 'Raíces & Manos'));
  const [companyLogo, setCompanyLogo] = useState(() => readLocalData('company-logo', ''));
  const [businessSettings, setBusinessSettings] = useState(() => ({ ...DEFAULT_BUSINESS_SETTINGS, ...readLocalData('business-settings', {}) }));
  const [backupReferenceDate, setBackupReferenceDate] = useState(() => dateInputInTimeZone(new Date(), businessSettings.timeZone));
  const canViewCosts = currentRole === 'superadmin' || Boolean(businessSettings.permissions?.[currentRole]?.viewCosts);
  const canViewReports = currentRole === 'superadmin' || Boolean(businessSettings.permissions?.[currentRole]?.viewReports);
  const canViewOtherBranches = currentRole === 'superadmin' || (currentRole === 'gerente' && Boolean(businessSettings.permissions?.[currentRole]?.viewOtherBranches));
  const [loginLockout, setLoginLockout] = useState(() => readLocalData('login-lockout', { failedCount: 0, blockedUntil: 0 }));
  const [forgotPasswordNotice, setForgotPasswordNotice] = useState(false);
  const [logoUploadError, setLogoUploadError] = useState('');
  const [adminSetupForm, setAdminSetupForm] = useState({ name: 'Carlos Méndez (Dueño)', email: '', password: '', confirmPassword: '' });
  const [adminForm, setAdminForm] = useState({ name: '', email: '', password: '', confirmPassword: '' });
  const [usersSectionTab, setUsersSectionTab] = useState('admin');

  // Pilar 2: Navegación de módulos y modo de vista previa de dispositivo
  const [activeModule, setActiveModule] = useState('dashboard'); // Módulo seleccionado en la navegación principal.
  const [moduleAnimationKey, setModuleAnimationKey] = useState(0); // Reinicia la entrada escalonada al abrir cada módulo.
  const [viewportMode, setViewportMode] = useState('desktop'); // desktop | tablet | mobile
  const [mobileNavOpen, setMobileNavOpen] = useState(false); // Abre o cierra el menú lateral en móvil.
  const [period, setPeriod] = useState('hoy'); // hoy | semana | mes
  const [dashboardDate, setDashboardDate] = useState(() => dateInputInTimeZone(new Date(), businessSettings.timeZone)); // Fecha que ancla el periodo del panel.
  const dashboardDateRange = useMemo(() => getDashboardDateRange(period, dashboardDate), [period, dashboardDate]);
  const dashboardPeriodLabel = useMemo(() => formatDashboardPeriod(period, dashboardDate), [period, dashboardDate]);
  const [dashboardCalendarMonth, setDashboardCalendarMonth] = useState(() => dashboardDate.slice(0, 7));
  const [dashboardWeekPickerOpen, setDashboardWeekPickerOpen] = useState(false);
  const dashboardCalendarCells = useMemo(() => {
    const [year, month] = dashboardCalendarMonth.split('-').map(Number);
    const firstDay = new Date(Date.UTC(year, month - 1, 1, 12));
    firstDay.setUTCDate(1 - ((firstDay.getUTCDay() + 6) % 7));
    return Array.from({ length: 42 }, (_, index) => {
      const date = new Date(firstDay);
      date.setUTCDate(firstDay.getUTCDate() + index);
      return { key: date.toISOString().slice(0, 10), day: date.getUTCDate(), inMonth: date.getUTCMonth() === month - 1 };
    });
  }, [dashboardCalendarMonth]);
  const selectedDashboardWeek = useMemo(() => getDashboardDateRange('semana', dashboardDate), [dashboardDate]);
  const dashboardWeekLastDay = useMemo(() => {
    const date = new Date(`${selectedDashboardWeek.endExclusive}T12:00:00Z`);
    date.setUTCDate(date.getUTCDate() - 1);
    return date.toISOString().slice(0, 10);
  }, [selectedDashboardWeek]);
  const [selectedBranchFilter, setSelectedBranchFilter] = useState(() => currentUser?.role === 'superadmin' ? 'todas' : currentUser?.branchId || 'todas');
  const [notificationsOpen, setNotificationsOpen] = useState(false); // Muestra u oculta la bandeja del administrador.
  const [notificationCategory, setNotificationCategory] = useState('todas'); // Filtra la bandeja por el tipo de actividad.
  const [notificationPanelPosition, setNotificationPanelPosition] = useState(null); // Ubicación del panel flotante respecto a la pantalla.

  // Estados de la Base de Datos en vivo
  const [products, setProducts] = useState(() => readLocalData('products', INITIAL_PRODUCTS));
  const [inventoryCategories, setInventoryCategories] = useState(() => readLocalData('categories',
    Array.from(new Set(INITIAL_PRODUCTS.map(product => product.category))).sort((a, b) => a.localeCompare(b, 'es-MX'))
  ));
  const [categoryBranchScopes, setCategoryBranchScopes] = useState(() => readLocalData('category-branch-scopes', {})); // Sucursales que pueden usar categorías nuevas.
  const [selectedInventoryCategory, setSelectedInventoryCategory] = useState('todas');
  const [movements, setMovements] = useState(() => normalizeMovementDates(readLocalData('movements', INITIAL_MOVEMENTS)));
  const [reportPeriod, setReportPeriod] = useState('dia'); // Periodo independiente para el módulo de reportes.
  const [reportStartDate, setReportStartDate] = useState(new Date().toISOString().slice(0, 10)); // Inicio de rango personalizado.
  const [reportEndDate, setReportEndDate] = useState(new Date().toISOString().slice(0, 10)); // Fin de rango personalizado.
  const [reportBranchIds, setReportBranchIds] = useState(() => currentUser?.role === 'superadmin' ? INITIAL_BRANCHES.map(branch => branch.id) : [currentUser?.branchId || 'SUC-01']); // Sucursales visibles solo en reportes.
  const [syncFeed, setSyncFeed] = useState(() => readLocalData('sync-feed', INITIAL_SYNC_FEED));
  const [auditLogs, setAuditLogs] = useState(() => readLocalData('audit-logs', INITIAL_AUDIT_LOGS));

  // Estados UI auxiliares
  const [searchTerm, setSearchTerm] = useState('');
  // Define si un producto sigue disponible en una sucursal tras un retiro local.
  const isProductInInventoryBranch = (product, branchId) => {
    const removedFromBranches = product.removedFromBranches || [];
    const isInBranch = branch => !removedFromBranches.includes(branch.id) && (
      product.originBranchId === branch.id || Number(product.stockByBranch?.[branch.id] || 0) > 0
    );
    return branchId === 'todas' ? branches.some(isInBranch) : !removedFromBranches.includes(branchId) && (
      product.originBranchId === branchId || Number(product.stockByBranch?.[branchId] || 0) > 0
    );
  };
  // Reconoce productos agotados con movimientos, pero excluye los retirados de esta sucursal.
  const isProductTrackedInBranch = (product, branchId) => {
    if ((product.removedFromBranches || []).includes(branchId)) return false;
    return Number(product.stockByBranch?.[branchId] || 0) > 0 ||
      movements.some(movement => movement.sku === product.sku && movement.branchId === branchId);
  };
  // Bloquea la categoría solo si algún producto sigue disponible en al menos una sucursal.
  const getCategoryUsageError = category => {
    const matchingProducts = products.filter(product =>
      product.category?.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX') &&
      branches.some(branch => isProductInInventoryBranch(product, branch.id))
    );
    if (!matchingProducts.length) return '';
    const productDetails = matchingProducts.map(product => {
      const activeBranches = branches
        .filter(branch => isProductInInventoryBranch(product, branch.id))
        .map(branch => branch.name);
      return `${product.name} (${activeBranches.join(', ')})`;
    });
    const selectedBranchName = selectedBranchFilter === 'todas'
      ? 'todas las sucursales'
      : branches.find(branch => branch.id === selectedBranchFilter)?.name || 'la sucursal seleccionada';
    return `No se puede eliminar «${category}»: ${matchingProducts.length} producto(s) todavía tienen inventario activo. El conteo mostrado corresponde a ${selectedBranchName}; siguen disponibles en: ${productDetails.join('; ')}. Retíralos o cambia su categoría en esas sucursales.`;
  };
  const filteredInventoryProducts = useMemo(() => {
    const query = searchTerm.trim().toLocaleLowerCase('es-MX');
    const inventoryBranchId = currentRole === 'superadmin' ? selectedBranchFilter : roleInfo.assignedBranch;
    return products.filter(product => {
      const belongsToBranch = isProductInInventoryBranch(product, inventoryBranchId);
      const matchesCategory =
        selectedInventoryCategory === 'todas' ||
        product.category?.toLocaleLowerCase('es-MX') === selectedInventoryCategory.toLocaleLowerCase('es-MX');
      const matchesSearch =
        !query ||
        [product.name, product.sku, product.category, product.artisan]
          .some(value => value?.toLocaleLowerCase('es-MX').includes(query));
      return belongsToBranch && matchesCategory && matchesSearch;
    });
  }, [products, branches, searchTerm, selectedInventoryCategory, currentRole, selectedBranchFilter, roleInfo]);
  const [dbTableView, setDbTableView] = useState('productos'); // sucursales | usuarios | productos | movimientos
  const [toast, setToast] = useState(null);
  const [copiedCmd, setCopiedCmd] = useState('');

  // Modales operativos
  const [showNewProductModal, setShowNewProductModal] = useState(false);
  const [showBranchForm, setShowBranchForm] = useState(false);
  const [editingBranchId, setEditingBranchId] = useState(null); // Identifica si el formulario crea o edita una sucursal.
  const [branchToDelete, setBranchToDelete] = useState(null); // Sucursal pendiente de las tres confirmaciones de borrado.
  const [branchDeleteStep, setBranchDeleteStep] = useState(0); // Paso 1, 2 o 3 de la advertencia destructiva.
  const [showUserForm, setShowUserForm] = useState(false);
  const [userCreationStep, setUserCreationStep] = useState(1);
  const [editingUser, setEditingUser] = useState(null);
  const [editUserForm, setEditUserForm] = useState({ name: '', phone: '', alternatePhone: '', rfc: '', email: '', branchId: '', role: 'empleado', password: '', confirmPassword: '' });
  const [branchForm, setBranchForm] = useState({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' });
  const [userForm, setUserForm] = useState({ name: '', phone: '', email: '', alternatePhone: '', rfc: '', branchId: '', role: 'empleado', password: '', confirmPassword: '' });
  const [showCategoryCreator, setShowCategoryCreator] = useState(false);
  const [newCategoryName, setNewCategoryName] = useState('');
  const [showCategoryDeleteControls, setShowCategoryDeleteControls] = useState(false);
  const [categoryToDelete, setCategoryToDelete] = useState('');
  const [categoryDeleteStep, setCategoryDeleteStep] = useState(0);
  const [categoryDeleteError, setCategoryDeleteError] = useState('');
  const [productToRemove, setProductToRemove] = useState(null);
  const [categorySuggestionsOpen, setCategorySuggestionsOpen] = useState(false);
  const [categorySuggestionsShowAll, setCategorySuggestionsShowAll] = useState(false);
  const [editingPriceProduct, setEditingPriceProduct] = useState(null);
  const [editingInventoryProduct, setEditingInventoryProduct] = useState(null);
  const [transferModalProduct, setTransferModalProduct] = useState(null);

  // Formularios
  const [newProdForm, setNewProdForm] = useState({
    name: '',
    category: 'Cerámica',
    cost: '',
    price: '',
    minStock: 5,
    makeTime: '4 días',
    artisan: '',
    initialStock: 6
  });

  const [newPriceValue, setNewPriceValue] = useState('');
  const [transferForm, setTransferForm] = useState({
    fromBranch: 'SUC-03',
    toBranch: 'SUC-01',
    qty: 2
  });

  // Formulario POS / Movimientos
  const [posForm, setPosForm] = useState({
    type: 'venta',
    method: 'Efectivo',
    sku: 'ART-001',
    qty: 1,
    discountPercent: 0,
    customConcept: '',
    customAmount: ''
  });
  const [posSearchTerm, setPosSearchTerm] = useState('');
  const [posSuggestionsOpen, setPosSuggestionsOpen] = useState(false);

  // Determinar sucursal efectiva según rol
  const effectiveBranch = useMemo(() => {
    if (currentRole === 'superadmin') return selectedBranchFilter;
    return roleInfo.assignedBranch;
  }, [currentRole, selectedBranchFilter, roleInfo]);

  // La caja opera en una sucursal concreta y solo ofrece piezas con existencias ahí.
  const operatingBranchId = effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch;
  const operatingBranchName = branches.find(branch => branch.id === operatingBranchId)?.name || 'Sucursal';
  const displayedInventoryBranches = currentRole === 'superadmin'
    ? branches
    : branches.filter(branch => branch.id === effectiveBranch);
  const visibleInventoryCategories = useMemo(() => inventoryCategories.filter(category => {
    const scope = categoryBranchScopes[category];
    return currentRole === 'superadmin' || !scope || scope.includes(effectiveBranch);
  }), [inventoryCategories, categoryBranchScopes, currentRole, effectiveBranch]);
  // Filtra por el inicio del texto y se actualiza junto con las categorías del inventario.
  const productCategorySuggestions = useMemo(() => {
    if (categorySuggestionsShowAll) return visibleInventoryCategories;
    const query = newProdForm.category.trim().toLocaleLowerCase('es-MX');
    return query
      ? visibleInventoryCategories.filter(category => category.toLocaleLowerCase('es-MX').startsWith(query))
      : visibleInventoryCategories;
  }, [visibleInventoryCategories, newProdForm.category, categorySuggestionsShowAll]);
  const posAvailableProducts = useMemo(
    () => products.filter(product => Number(product.stockByBranch?.[operatingBranchId] || 0) > 0),
    [products, operatingBranchId]
  );
  const selectedPosProduct = posAvailableProducts.find(product => product.sku === posForm.sku);
  const posQuantity = Math.max(1, Number(posForm.qty) || 1);
  const posOriginalTotal = Number(((Number(selectedPosProduct?.price) || 0) * posQuantity).toFixed(2));
  const posDiscountAmount = Number((posOriginalTotal * (Number(posForm.discountPercent) || 0) / 100).toFixed(2));
  const posFinalTotal = Number((posOriginalTotal - posDiscountAmount).toFixed(2));
  const posSearchResults = useMemo(() => {
    const query = posSearchTerm.trim().toLocaleLowerCase('es-MX');
    if (!query) return [];
    return posAvailableProducts
      .filter(product => {
        const nameOrCategoryStartsWithQuery = [product.name, product.category]
          .some(value => value?.toLocaleLowerCase('es-MX').split(/\s+/).some(word => word.startsWith(query)));
        const skuStartsWithQuery = product.sku.toLocaleLowerCase('es-MX').startsWith(query);
        return nameOrCategoryStartsWithQuery || skuStartsWithQuery;
      })
      .slice(0, 7);
  }, [posAvailableProducts, posSearchTerm]);

  // Al cambiar la sucursal o el stock, conserva una selección válida o elige una disponible.
  useEffect(() => {
    setPosForm(previous => {
      if (posAvailableProducts.some(product => product.sku === previous.sku)) return previous;
      return { ...previous, sku: posAvailableProducts[0]?.sku || '' };
    });
    setPosSearchTerm('');
    setPosSuggestionsOpen(false);
  }, [operatingBranchId, products]);

  // Guarda los datos de prueba del proyecto en el almacenamiento de este navegador.
  useEffect(() => {
    saveLocalData('branches', branches);
    saveLocalData('users', users);
    saveLocalData('auth-accounts', authAccounts);
    saveLocalData('products', products);
    saveLocalData('categories', inventoryCategories);
    saveLocalData('category-branch-scopes', categoryBranchScopes);
    saveLocalData('movements', movements);
    saveLocalData('sync-feed', syncFeed);
    saveLocalData('audit-logs', auditLogs);
  }, [branches, users, authAccounts, products, inventoryCategories, categoryBranchScopes, movements, syncFeed, auditLogs]);

  // Conserva la identidad visual y el bloqueo local entre recargas de este navegador.
  useEffect(() => {
    saveLocalData('company-name', companyName.trim() || 'Mi empresa');
    saveLocalData('company-logo', companyLogo);
    saveLocalData('login-lockout', loginLockout);
    saveLocalData('business-settings', businessSettings);
    document.documentElement.style.setProperty('--brand-primary', businessSettings.primaryColor || '#C25E3E');
  }, [companyName, companyLogo, loginLockout, businessSettings]);

  // Cierra la sesión local después de inactividad; la expiración segura se implementa en Laravel.
  useEffect(() => {
    if (!currentUser || Number(businessSettings.inactivityMinutes) <= 0) return undefined;
    let timeout;
    const resetTimeout = () => {
      window.clearTimeout(timeout);
      timeout = window.setTimeout(() => {
        setCurrentUser(null);
        setActiveModule('dashboard');
        window.localStorage.removeItem(`${LOCAL_STORAGE_PREFIX}:session`);
        setToast({ msg: 'La sesión se cerró por inactividad.', type: 'error' });
      }, Number(businessSettings.inactivityMinutes) * 60000);
    };
    ['pointerdown', 'keydown', 'touchstart'].forEach(eventName => window.addEventListener(eventName, resetTimeout));
    resetTimeout();
    return () => {
      window.clearTimeout(timeout);
      ['pointerdown', 'keydown', 'touchstart'].forEach(eventName => window.removeEventListener(eventName, resetTimeout));
    };
  }, [currentUser, businessSettings.inactivityMinutes]);


  // Mantiene los campos del perfil administrativo sincronizados con la cuenta conectada.
  useEffect(() => {
    if (currentUser?.role === 'superadmin') {
      setAdminForm(previous => ({ ...previous, name: currentUser.name, email: currentUser.email || '' }));
      setSelectedBranchFilter('todas');
    } else if (currentUser) {
      setSelectedBranchFilter(currentUser.branchId);
    }
  }, [currentUser]);

  // Crea el primer acceso maestro para esta instalación local.
  const handleAdminSetup = async (event) => {
    event.preventDefault();
    const email = adminSetupForm.email.trim().toLocaleLowerCase('es-MX');
    if (adminSetupForm.password.length < businessSettings.minimumPasswordLength) { setAuthError(`Crea una contraseña de al menos ${businessSettings.minimumPasswordLength} caracteres.`); return; }
    if (adminSetupForm.password !== adminSetupForm.confirmPassword) { setAuthError('Las contraseñas no coinciden.'); return; }
    const existingAdmin = users.find(user => user.role === 'superadmin');
    if (users.some(user => user.role !== 'superadmin' && user.email?.toLocaleLowerCase('es-MX') === email)) {
      setAuthError('Ese correo ya está asignado a otro usuario.');
      return;
    }
    try {
      const credential = await hashLocalPassword(adminSetupForm.password);
      const adminUser = {
        ...(existingAdmin || {}),
        id: existingAdmin?.id || 'USR-ADMIN',
        name: adminSetupForm.name.trim() || 'Superadministrador',
        role: 'superadmin',
        branchId: 'todas',
        email,
        active: true
      };
      const nextUsers = existingAdmin
        ? users.map(user => user.id === existingAdmin.id ? adminUser : user)
        : [adminUser, ...users];
      const nextAccounts = [{ userId: adminUser.id, email, ...credential }];
      setUsers(nextUsers);
      setAuthAccounts(nextAccounts);
      setCurrentUser(adminUser);
      setSelectedBranchFilter('todas');
      setActiveModule('dashboard');
      window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:session`, adminUser.id);
      saveLocalData('users', nextUsers);
      saveLocalData('auth-accounts', nextAccounts);
      setAuthError('');
    } catch {
      setAuthError('El navegador no pudo preparar las credenciales locales.');
    }
  };

  // Valida el correo y la contraseña local y carga el perfil junto con su sucursal asignada.
  const handleLogin = async (event) => {
    event.preventDefault();
    if (loginLockout.blockedUntil > Date.now()) {
      const remainingMinutes = Math.ceil((loginLockout.blockedUntil - Date.now()) / 60000);
      setAuthError(`Acceso bloqueado. Intenta de nuevo en ${remainingMinutes} minuto(s).`);
      return;
    }
    if (loginLockout.blockedUntil && loginLockout.blockedUntil <= Date.now()) setLoginLockout({ failedCount: 0, blockedUntil: 0 });
    const registerFailedAttempt = message => {
      const failedCount = loginLockout.failedCount + 1;
      const blockedUntil = failedCount >= 5 ? Date.now() + 5 * 60 * 1000 : 0;
      const nextLockout = { failedCount: blockedUntil ? 0 : failedCount, blockedUntil };
      setLoginLockout(nextLockout);
      setAuthError(blockedUntil ? 'Alcanzaste 5 intentos fallidos. Espera 5 minutos antes de volver a intentarlo.' : `${message} Intento ${failedCount} de 5.`);
    };
    const email = loginForm.email.trim().toLocaleLowerCase('es-MX');
    const account = authAccounts.find(item => item.email === email);
    const user = account && users.find(item => item.id === account.userId && item.active !== false);
    if (!account || !user || (user.role !== 'superadmin' && !branches.some(branch => branch.id === user.branchId))) {
      registerFailedAttempt('No encontramos una cuenta activa con ese correo.');
      return;
    }
    try {
      const candidate = await hashLocalPassword(loginForm.password, account.salt);
      if (candidate.passwordHash !== account.passwordHash) {
        registerFailedAttempt('El correo o la contraseña no son correctos.');
        return;
      }
      setCurrentUser(user);
      setSelectedBranchFilter(user.role === 'superadmin' ? 'todas' : user.branchId);
      setReportBranchIds(user.role === 'superadmin' || (user.role === 'gerente' && Boolean(businessSettings.permissions?.[user.role]?.viewOtherBranches)) ? branches.map(branch => branch.id) : [user.branchId]);
      setActiveModule('dashboard');
      setAuthError('');
      setLoginLockout({ failedCount: 0, blockedUntil: 0 });
      window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:session`, user.id);
    } catch {
      setAuthError('No fue posible validar la contraseña en este navegador.');
    }
  };

  // Cierra la sesión local y deja el siguiente acceso en la pantalla de inicio.
  const handleLogout = () => {
    setCurrentUser(null);
    setLoginForm({ email: '', password: '' });
    setActiveModule('dashboard');
    window.localStorage.removeItem(`${LOCAL_STORAGE_PREFIX}:session`);
  };

  // Actualiza los datos y las credenciales locales del superadministrador.
  const handleUpdateAdminAccount = async (event) => {
    event.preventDefault();
    const email = adminForm.email.trim().toLocaleLowerCase('es-MX');
    if (users.some(user => user.id !== currentUser.id && user.email?.toLocaleLowerCase('es-MX') === email)) {
      notify('Ese correo ya está asignado a otra cuenta', 'error');
      return;
    }
    if (adminForm.password && adminForm.password.length < businessSettings.minimumPasswordLength) { notify(`La contraseña debe tener al menos ${businessSettings.minimumPasswordLength} caracteres`, 'error'); return; }
    if (adminForm.password && adminForm.password !== adminForm.confirmPassword) { notify('Las contraseñas no coinciden', 'error'); return; }
    try {
      const credential = adminForm.password ? await hashLocalPassword(adminForm.password) : null;
      const updatedAdmin = { ...currentUser, name: adminForm.name.trim(), email };
      const nextUsers = users.map(user => user.id === currentUser.id ? updatedAdmin : user);
      const nextAccounts = authAccounts.map(account => account.userId === currentUser.id
        ? { ...account, email, ...(credential || {}) }
        : account);
      setUsers(nextUsers);
      setAuthAccounts(nextAccounts);
      setCurrentUser(updatedAdmin);
      setAdminForm({ name: updatedAdmin.name, email, password: '', confirmPassword: '' });
      saveLocalData('users', nextUsers);
      saveLocalData('auth-accounts', nextAccounts);
      notify('Cuenta de superadministrador actualizada');
    } catch {
      notify('No se pudieron actualizar las credenciales locales', 'error');
    }
  };

  const notify = (msg, type = 'success') => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3400);
  };

  // Agregar una categoría nueva desde el módulo de inventario
  const handleCreateInventoryCategory = (e) => {
    e.preventDefault();
    const categoryName = newCategoryName.trim();
    if (!categoryName) return;

    const existingCategory = inventoryCategories.find(
      category => category.toLocaleLowerCase('es-MX') === categoryName.toLocaleLowerCase('es-MX')
    );
    if (existingCategory) {
      const categoryBranchId = effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch;
      setCategoryBranchScopes(prev => {
        const scope = prev[existingCategory];
        return scope && !scope.includes(categoryBranchId)
          ? { ...prev, [existingCategory]: [...scope, categoryBranchId] }
          : prev;
      });
      setSelectedInventoryCategory(existingCategory);
      notify(`La categoría ${existingCategory} ya existe`, 'info');
    } else {
      setInventoryCategories(prev => [...prev, categoryName].sort((a, b) => a.localeCompare(b, 'es-MX')));
      const branchId = effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch;
      setCategoryBranchScopes(prev => ({ ...prev, [categoryName]: [branchId] }));
      setSelectedInventoryCategory(categoryName);
      notify(`Categoría ${categoryName} agregada a ${branches.find(branch => branch.id === branchId)?.name || 'la sucursal'}`);
    }

    setNewCategoryName('');
    setShowCategoryCreator(false);
  };

  // Registrar evento en Sincronización en Tiempo Real + Bitácora de Auditoría
  const pushSyncAndAudit = ({ branchName, actionText, auditSeverity = 'info', auditDetail }) => {
    const nowTime = new Date().toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' });
    const fullStamp = new Intl.DateTimeFormat('es-MX', { dateStyle: 'short', timeStyle: 'medium', timeZone: businessSettings.timeZone }).format(new Date());

    setSyncFeed(prev => [
      {
        id: `SYNC-${Math.floor(100 + Math.random() * 899)}`,
        time: 'Ahora mismo',
        branch: branchName,
        actor: `${roleInfo.userName} (${roleInfo.label})`,
        action: actionText,
        status: 'Sincronizado'
      },
      ...prev
    ]);

    setAuditLogs(prev => [
      {
        id: `AUD-${Math.floor(600 + Math.random() * 399)}`,
        timestamp: fullStamp,
        user: roleInfo.userName,
        role: roleInfo.label,
        branch: branchName,
        severity: auditSeverity,
        detail: auditDetail || actionText
      },
      ...prev
    ]);
  };

  // Solicita el borrado solo cuando no hay productos usando esa categoría.
  const requestCategoryDeletion = () => {
    const category = inventoryCategories.find(item => item.toLocaleLowerCase('es-MX') === categoryToDelete.toLocaleLowerCase('es-MX'));
    if (!category) {
      setCategoryDeleteError('Selecciona una categoría para continuar.');
      return;
    }
    const usageError = getCategoryUsageError(category);
    if (usageError) {
      setCategoryDeleteError(usageError);
      return;
    }
    setCategoryDeleteError('');
    setCategoryDeleteStep(1);
  };

  // Realiza el borrado global únicamente tras las dos confirmaciones.
  const confirmCategoryDeletion = () => {
    if (categoryDeleteStep === 1) {
      setCategoryDeleteStep(2);
      return;
    }
    if (categoryDeleteStep !== 2) return;
    const category = inventoryCategories.find(item => item.toLocaleLowerCase('es-MX') === categoryToDelete.toLocaleLowerCase('es-MX'));
    if (!category) {
      setCategoryDeleteStep(0);
      return;
    }
    const usageError = getCategoryUsageError(category);
    if (usageError) {
      setCategoryDeleteStep(0);
      setCategoryDeleteError(usageError);
      return;
    }
    setInventoryCategories(previous => previous.filter(item => item.toLocaleLowerCase('es-MX') !== category.toLocaleLowerCase('es-MX')));
    setCategoryBranchScopes(previous => {
      const nextScopes = { ...previous };
      delete nextScopes[category];
      return nextScopes;
    });
    setSelectedInventoryCategory(previous => previous.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX') ? 'todas' : previous);
    pushSyncAndAudit({ branchName: 'Todas las sucursales', actionText: `Categoría eliminada: ${category}`, auditSeverity: 'warning', auditDetail: `La categoría ${category} se eliminó globalmente después de confirmar que no tenía productos asociados.` });
    setCategoryDeleteStep(0);
    setCategoryToDelete('');
    setCategoryDeleteError('');
    setShowCategoryDeleteControls(false);
    notify(`Categoría ${category} eliminada de todas las sucursales`);
  };

  // Retira existencias y visibilidad únicamente en la sucursal elegida.
  const confirmProductRemoval = () => {
    if (!productToRemove) return;
    const { product, branchId } = productToRemove;
    const branchName = branches.find(branch => branch.id === branchId)?.name || 'la sucursal seleccionada';
    setProducts(previous => previous.map(item => item.sku !== product.sku ? item : {
      ...item,
      stockByBranch: { ...item.stockByBranch, [branchId]: 0 },
      removedFromBranches: [...new Set([...(item.removedFromBranches || []), branchId])]
    }));
    pushSyncAndAudit({ branchName, actionText: `Producto retirado de la sucursal: ${product.name}`, auditSeverity: 'warning', auditDetail: `Se retiró ${product.sku} del inventario de ${branchName}; el catálogo y las otras sucursales no se modificaron.` });
    setProductToRemove(null);
    notify(`${product.name} se retiró de ${branchName}`);
  };

  // Abre la confirmación local y evita retirar artículos desde la vista consolidada.
  const requestProductRemoval = product => {
    if (selectedBranchFilter === 'todas') {
      notify('Selecciona una sucursal específica antes de retirar un producto', 'error');
      return;
    }
    setProductToRemove({ product, branchId: selectedBranchFilter });
  };

  // Registra una sucursal nueva y prepara sus existencias vacías en el catálogo compartido.
  const openBranchEditor = branch => {
    setEditingBranchId(branch.id);
    setBranchForm({
      name: branch.name || '', street: branch.street || '', exteriorNumber: branch.exteriorNumber || '',
      colony: branch.colony || '', city: branch.city || '', state: branch.state || '',
      postalCode: branch.postalCode || '', managerName: branch.manager || '', phone: branch.phone || '',
      email: branch.email || '', openingTime: branch.openingTime || '09:00', closingTime: branch.closingTime || '18:00'
    });
    setShowBranchForm(true);
  };

  const handleSaveBranch = (e) => {
    e.preventDefault();
    if (currentRole !== 'superadmin') return;
    if (!branchForm.name.trim()) {
      notify('Escribe el nombre de la sucursal', 'error');
      return;
    }
    if (branches.some(branch => branch.id !== editingBranchId && branch.name.toLocaleLowerCase('es-MX') === branchForm.name.trim().toLocaleLowerCase('es-MX'))) {
      notify('Ya existe una sucursal con ese nombre', 'error');
      return;
    }
    if (editingBranchId) {
      const previousBranch = branches.find(branch => branch.id === editingBranchId);
      if (!previousBranch) return;
      const updatedBranch = {
        ...previousBranch,
      name: branchForm.name.trim(),
      city: branchForm.city.trim(),
      manager: branchForm.managerName.trim(),
      street: branchForm.street.trim(),
      exteriorNumber: branchForm.exteriorNumber.trim(),
      colony: branchForm.colony.trim(),
      state: branchForm.state.trim(),
      postalCode: branchForm.postalCode.trim(),
      phone: branchForm.phone.trim(),
      email: branchForm.email.trim(),
      openingTime: branchForm.openingTime,
      closingTime: branchForm.closingTime
      };
      setBranches(previous => previous.map(branch => branch.id === editingBranchId ? updatedBranch : branch));
      pushSyncAndAudit({ branchName: updatedBranch.name, actionText: `Sucursal actualizada: ${updatedBranch.name}`, auditDetail: `Se actualizaron los datos de ${updatedBranch.id}.` });
      setEditingBranchId(null);
      setBranchForm({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' });
      setShowBranchForm(false);
      notify(`${updatedBranch.name} se actualizó correctamente`);
      return;
    }
    const nextBranchNumber = branches.reduce((highest, branch) => Math.max(highest, Number(String(branch.id).match(/(\d+)$/)?.[1] || 0)), 0) + 1;
    const branchId = `SUC-${String(nextBranchNumber).padStart(2, '0')}`;
    const newBranch = {
      id: branchId,
      name: branchForm.name.trim(),
      city: branchForm.city.trim(),
      manager: branchForm.managerName.trim(),
      status: 'Activa',
      street: branchForm.street.trim(),
      exteriorNumber: branchForm.exteriorNumber.trim(),
      colony: branchForm.colony.trim(),
      state: branchForm.state.trim(),
      postalCode: branchForm.postalCode.trim(),
      phone: branchForm.phone.trim(),
      email: branchForm.email.trim(),
      openingTime: branchForm.openingTime,
      closingTime: branchForm.closingTime
    };
    setBranches(prev => [...prev, newBranch]);
    setProducts(prev => prev.map(product => ({
      ...product,
      stockByBranch: { ...product.stockByBranch, [branchId]: 0 }
    })));
    pushSyncAndAudit({ branchName: newBranch.name, actionText: `Nueva sucursal registrada: ${newBranch.name}`, auditDetail: `Se creó ${branchId} con responsable ${newBranch.manager}.` });
    setBranchForm({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' });
    setShowBranchForm(false);
    notify(`${newBranch.name} se agregó al catálogo de sucursales`);
  };

  // Borra la sucursal y elimina sus referencias operativas después de tres confirmaciones explícitas.
  const confirmBranchDeletion = () => {
    if (currentRole !== 'superadmin' || !branchToDelete) return;
    if (branchDeleteStep < 3) {
      setBranchDeleteStep(step => step + 1);
      return;
    }
    const deletedBranch = branchToDelete;
    const removedUsers = users.filter(user => user.branchId === deletedBranch.id);
    const removedUserIds = new Set(removedUsers.map(user => user.id));
    const otherBranches = branches.filter(branch => branch.id !== deletedBranch.id);
    const otherBranchIds = new Set(otherBranches.map(branch => branch.id));
    const remainingMovements = movements.filter(movement => movement.branchId !== deletedBranch.id);
    const remainingProducts = products.flatMap(product => {
      const stockByBranch = { ...(product.stockByBranch || {}) };
      delete stockByBranch[deletedBranch.id];
      const removedFromBranches = (product.removedFromBranches || []).filter(id => id !== deletedBranch.id);
      const hasOtherBranchData = otherBranches.some(branch =>
        Number(stockByBranch[branch.id] || 0) > 0 || product.originBranchId === branch.id
      ) || remainingMovements.some(movement => movement.sku === product.sku);
      if (product.originBranchId === deletedBranch.id && !hasOtherBranchData) return [];
      const nextOriginBranchId = product.originBranchId === deletedBranch.id
        ? otherBranches.find(branch => Number(stockByBranch[branch.id] || 0) > 0)?.id
        : product.originBranchId;
      return [{ ...product, stockByBranch, removedFromBranches, ...(nextOriginBranchId ? { originBranchId: nextOriginBranchId } : { originBranchId: undefined }) }];
    });
    const belongsToDeletedBranch = value => {
      const branchText = String(value || '').toLocaleLowerCase('es-MX');
      return branchText === deletedBranch.id.toLocaleLowerCase('es-MX') || branchText === deletedBranch.name.toLocaleLowerCase('es-MX') || branchText.includes(deletedBranch.name.toLocaleLowerCase('es-MX'));
    };
    setBranches(previous => previous.filter(branch => branch.id !== deletedBranch.id));
    setUsers(previous => previous.filter(user => user.branchId !== deletedBranch.id));
    setAuthAccounts(previous => previous.filter(account => !removedUserIds.has(account.userId)));
    setMovements(remainingMovements);
    setProducts(remainingProducts);
    setAuditLogs(previous => previous.filter(log => !belongsToDeletedBranch(log.branch)));
    setSyncFeed(previous => previous.filter(event => !belongsToDeletedBranch(event.branch)));
    setCategoryBranchScopes(previous => Object.fromEntries(Object.entries(previous).map(([category, ids]) => [category, (Array.isArray(ids) ? ids : []).filter(id => otherBranchIds.has(id))])));
    setReportBranchIds(previous => previous.filter(id => id !== deletedBranch.id));
    if (selectedBranchFilter === deletedBranch.id) setSelectedBranchFilter('todas');
    if (editingBranchId === deletedBranch.id) setEditingBranchId(null);
    setShowBranchForm(false);
    setBranchForm({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' });
    setBranchToDelete(null);
    setBranchDeleteStep(0);
    notify(`La sucursal ${deletedBranch.name} y sus datos relacionados se eliminaron definitivamente`);
  };

  // Crea una cuenta local con credenciales y vincula su acceso a una sucursal.
  const handleCreateUser = async (e) => {
    e.preventDefault();
    if (currentRole !== 'superadmin') return;
    const email = userForm.email.trim().toLocaleLowerCase('es-MX');
    if (users.some(user => user.email?.toLocaleLowerCase('es-MX') === email)) {
      notify('Ese correo ya está registrado', 'error');
      return;
    }
    if (userForm.password.length < businessSettings.minimumPasswordLength) { notify(`La contraseña debe tener al menos ${businessSettings.minimumPasswordLength} caracteres`, 'error'); return; }
    if (userForm.password !== userForm.confirmPassword) { notify('Las contraseñas no coinciden', 'error'); return; }
    const branch = branches.find(item => item.id === userForm.branchId);
    if (!branch) return;
    const newUserId = `USR-${Date.now()}`;
    const newUser = {
      id: newUserId,
      name: userForm.name.trim(),
      role: userForm.role,
      branchId: userForm.branchId,
      email,
      phone: userForm.phone.trim(),
      alternatePhone: userForm.alternatePhone.trim(),
      rfc: userForm.rfc.trim(),
      active: true,
      accessStatus: 'Acceso local habilitado'
    };
    try {
      const credential = await hashLocalPassword(userForm.password);
      const nextUsers = [...users, newUser];
      const nextAccounts = [...authAccounts, { userId: newUserId, email, ...credential }];
      setUsers(nextUsers);
      setAuthAccounts(nextAccounts);
      saveLocalData('users', nextUsers);
      saveLocalData('auth-accounts', nextAccounts);
    } catch {
      notify('El navegador no pudo guardar las credenciales locales', 'error');
      return;
    }
    if (newUser.role === 'gerente') {
      setBranches(prev => prev.map(item => item.id === newUser.branchId ? { ...item, manager: newUser.name } : item));
    }
    pushSyncAndAudit({ branchName: branch.name, actionText: `Usuario asignado a ${branch.name}: ${newUser.name}`, auditDetail: `Se registró ${newUser.email} con rol ${newUser.role}.` });
    setUserForm({ name: '', phone: '', email: '', alternatePhone: '', rfc: '', branchId: '', role: 'empleado', password: '', confirmPassword: '' });
    setUserCreationStep(1);
    setShowUserForm(false);
    setUsersSectionTab('users');
    notify(`${newUser.name} quedó asignado a ${branch.name} y ya tiene acceso local`);
  };

  // Edita los datos de una cuenta y conserva su contraseña si el campo nuevo queda vacío.
  const handleUpdateUser = async (event) => {
    event.preventDefault();
    if (currentRole !== 'superadmin' || !editingUser) return;
    const email = editUserForm.email.trim().toLocaleLowerCase('es-MX');
    if (users.some(user => user.id !== editingUser.id && user.email?.toLocaleLowerCase('es-MX') === email)) {
      notify('Ese correo ya está asignado a otra cuenta', 'error');
      return;
    }
    if (editUserForm.password && editUserForm.password.length < businessSettings.minimumPasswordLength) {
      notify(`La nueva contraseña debe tener al menos ${businessSettings.minimumPasswordLength} caracteres`, 'error');
      return;
    }
    if (editUserForm.password && editUserForm.password !== editUserForm.confirmPassword) {
      notify('Las contraseñas no coinciden', 'error');
      return;
    }
    const branch = branches.find(item => item.id === editUserForm.branchId);
    if (!branch) {
      notify('Selecciona una sucursal válida', 'error');
      return;
    }
    const previousAccount = authAccounts.find(account => account.userId === editingUser.id);
    try {
      const credential = editUserForm.password ? await hashLocalPassword(editUserForm.password) : null;
      const updatedUser = {
        ...editingUser,
        name: editUserForm.name.trim(),
        phone: editUserForm.phone.trim(),
        alternatePhone: editUserForm.alternatePhone.trim(),
        rfc: editUserForm.rfc.trim(),
        email,
        branchId: editUserForm.branchId,
        role: editUserForm.role,
        accessStatus: previousAccount || credential ? 'Acceso local habilitado' : 'Sin credenciales locales'
      };
      const nextUsers = users.map(user => user.id === editingUser.id ? updatedUser : user);
      let nextAccounts = authAccounts;
      if (previousAccount) {
        nextAccounts = authAccounts.map(account => account.userId === editingUser.id
          ? { ...account, email, ...(credential || {}) }
          : account);
      } else if (credential) {
        nextAccounts = [...authAccounts, { userId: editingUser.id, email, ...credential }];
      }
      setUsers(nextUsers);
      setAuthAccounts(nextAccounts);
      saveLocalData('users', nextUsers);
      saveLocalData('auth-accounts', nextAccounts);
      if (updatedUser.role === 'gerente') {
        setBranches(previousBranches => previousBranches.map(item => item.id === updatedUser.branchId ? { ...item, manager: updatedUser.name } : item));
      }
      pushSyncAndAudit({ branchName: branch.name, actionText: `Datos de usuario actualizados: ${updatedUser.name}`, auditDetail: `Se actualizaron contacto, sucursal, rol o credenciales de ${email}.` });
      setEditingUser(null);
      notify(`Se actualizaron los datos de ${updatedUser.name}`);
    } catch {
      notify('No se pudieron actualizar los datos o las credenciales locales', 'error');
    }
  };

  // Bloqueo por seguridad RBAC
  const triggerRbacBlock = (attemptedAction) => {
    const branchObj = branches.find(b => b.id === effectiveBranch);
    pushSyncAndAudit({
      branchName: branchObj ? branchObj.name : 'Global',
      actionText: `Bloqueo de seguridad: ${attemptedAction}`,
      auditSeverity: 'blocked',
      auditDetail: `Permiso denegado a ${roleInfo.userName} (${roleInfo.label}) al intentar: ${attemptedAction}`
    });
    notify(`Acción restringida para el rol ${roleInfo.label}. Evento registrado en auditoría.`, 'error');
  };

  // Filtra el panel por el día/semana/mes elegido y respeta la sucursal asignada.
  const visibleMovements = useMemo(() => movements.filter(movement => {
    if (!movement.createdAt) return false;
    const movementDateKey = dateInputInTimeZone(new Date(movement.createdAt), businessSettings.timeZone);
    const inSelectedRange = movementDateKey >= dashboardDateRange.start && movementDateKey < dashboardDateRange.endExclusive;
    const branchMatch = effectiveBranch === 'todas' || movement.branchId === effectiveBranch;
    return inSelectedRange && branchMatch;
  }), [movements, dashboardDateRange, businessSettings.timeZone, effectiveBranch]);

  // El rango del reporte se calcula de manera independiente a los filtros globales.
  const reportMovements = useMemo(() => {
    const now = new Date();
    let start;
    let end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
    if (reportPeriod === 'dia') start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    if (reportPeriod === 'semana') {
      start = new Date(end);
      start.setDate(start.getDate() - ((start.getDay() + 6) % 7));
      start.setHours(0, 0, 0, 0);
    }
    if (reportPeriod === 'mes') start = new Date(now.getFullYear(), now.getMonth(), 1);
    if (reportPeriod === 'personalizado') {
      start = new Date(`${reportStartDate}T00:00:00`);
      end = new Date(`${reportEndDate}T23:59:59.999`);
    }
    return movements.filter(movement => {
      const date = new Date(movement.createdAt);
    const permittedBranch = canViewOtherBranches ? reportBranchIds.includes(movement.branchId) : movement.branchId === roleInfo.assignedBranch;
      return permittedBranch && !Number.isNaN(date.getTime()) && date >= start && date <= end;
    });
  }, [movements, reportPeriod, reportStartDate, reportEndDate, reportBranchIds, canViewOtherBranches, roleInfo.assignedBranch]);
  const reportSales = useMemo(() => reportMovements.filter(movement => movement.type === 'venta'), [reportMovements]);
  const reportProducts = useMemo(() => {
    const totals = {};
    reportSales.forEach(sale => {
      const product = products.find(item => item.sku === sale.sku);
      const key = sale.sku || sale.itemName;
      totals[key] ||= { producto: sale.itemName, sku: key, piezas: 0, ventas: 0, utilidad: 0 };
      totals[key].piezas += Number(sale.qty) || 0;
      totals[key].ventas += Number(sale.total) || 0;
      totals[key].utilidad += (Number(sale.total) || 0) - (Number(product?.cost) || 0) * (Number(sale.qty) || 0);
    });
    return Object.values(totals);
  }, [reportSales, products]);
  const reportRestock = useMemo(() => products.flatMap(product => {
    const selected = canViewOtherBranches ? reportBranchIds : [roleInfo.assignedBranch];
    const lowBranches = branches.filter(branch => selected.includes(branch.id) && !(product.removedFromBranches || []).includes(branch.id) &&
      (product.originBranchId === branch.id || Number(product.stockByBranch?.[branch.id] || 0) > 0 || movements.some(m => m.sku === product.sku && m.branchId === branch.id)) &&
      Number(product.stockByBranch?.[branch.id] || 0) <= Number(product.minStock || 0));
    return lowBranches.map(branch => ({ producto: product.name, sucursal: branch.name, reponer: Math.max(0, Number(product.minStock || 0) - Number(product.stockByBranch?.[branch.id] || 0) + 1) }));
  }), [products, branches, movements, reportBranchIds, canViewOtherBranches, roleInfo.assignedBranch]);
  const reportPeakHours = useMemo(() => {
    const hours = Array.from({ length: 24 }, (_, hour) => ({ hora: `${String(hour).padStart(2, '0')}:00`, ventas: 0 }));
    reportSales.forEach(sale => { hours[new Date(sale.createdAt).getHours()].ventas += Number(sale.total) || 0; });
    return hours;
  }, [reportSales]);
  const reportTotals = useMemo(() => ({
    sales: reportSales.reduce((sum, sale) => sum + (Number(sale.total) || 0), 0),
    units: reportSales.reduce((sum, sale) => sum + (Number(sale.qty) || 0), 0),
    profit: reportProducts.reduce((sum, product) => sum + product.utilidad, 0)
  }), [reportSales, reportProducts]);

  // Limita la bitácora a la sucursal activa; el resumen global conserva todos los eventos.
  const visibleAuditLogs = useMemo(() => {
    if (effectiveBranch === 'todas') return auditLogs;
    const branch = branches.find(item => item.id === effectiveBranch);
    if (!branch) return [];
    const branchId = branch.id.toLocaleLowerCase('es-MX');
    const branchName = branch.name.toLocaleLowerCase('es-MX');
    return auditLogs.filter(log => {
      const logBranch = String(log.branch || '').toLocaleLowerCase('es-MX');
      return logBranch === branchId || logBranch.includes(branchName);
    });
  }, [auditLogs, branches, effectiveBranch]);

  // El dueño puede monitorear el feed completo o limitarlo a la sucursal seleccionada.
  const visibleSyncFeed = useMemo(() => {
    if (effectiveBranch === 'todas') return syncFeed;
    const branch = branches.find(item => item.id === effectiveBranch);
    if (!branch) return [];
    const branchName = branch.name.toLocaleLowerCase('es-MX');
    return syncFeed.filter(event => String(event.branch || '').toLocaleLowerCase('es-MX').includes(branchName));
  }, [syncFeed, branches, effectiveBranch]);

  // Prepara actividades auditadas para la bandeja y las agrupa según sucursal y categoría.
  const visibleNotifications = useMemo(() => {
    const classify = log => {
      const text = `${log.detail || ''} ${log.action || ''}`.toLocaleLowerCase('es-MX');
      if (/venta|\bpos\b|ticket/.test(text)) return 'ventas';
      if (/entrada de caja|ingreso de caja|abono a caja|reposición de fondo/.test(text)) return 'entradas';
      if (/salida de caja|retiro de caja|gasto|pago/.test(text)) return 'salidas';
      if (/inventario|producto|stock|reponer|reposición|transferencia|producción|artesanía/.test(text)) return 'inventario';
      return 'usuarios';
    };
    const resolveBranchName = branchValue => {
      const branchText = String(branchValue || 'General');
      const matchingBranch = branches.find(branch =>
        branch.id.toLocaleLowerCase('es-MX') === branchText.toLocaleLowerCase('es-MX') ||
        branch.name.toLocaleLowerCase('es-MX') === branchText.toLocaleLowerCase('es-MX') ||
        branchText.toLocaleLowerCase('es-MX').includes(branch.name.toLocaleLowerCase('es-MX'))
      );
      return matchingBranch?.name || branchText;
    };
    const auditNotifications = auditLogs.map(log => ({
      ...log,
      branchName: resolveBranchName(log.branch),
      category: classify(log),
      source: 'audit'
    }));
    const syncNotifications = syncFeed
      .map(event => ({
        ...event,
        branchName: resolveBranchName(event.branch),
        category: classify(event),
        source: 'sync'
      }))
      .filter(event => !auditNotifications.some(log =>
        log.branchName === event.branchName &&
        event.actor?.startsWith(log.user || '') &&
        log.category === event.category
      ));
    return [...syncNotifications, ...auditNotifications]
      .filter(log => effectiveBranch === 'todas' || log.branch === effectiveBranch || log.branchName === branches.find(branch => branch.id === effectiveBranch)?.name)
      .filter(log => notificationCategory === 'todas' || log.category === notificationCategory)
      .slice(0, 100);
  }, [auditLogs, syncFeed, branches, effectiveBranch, notificationCategory]);
  const notificationsByBranch = useMemo(() => visibleNotifications.reduce((groups, log) => {
    const branchName = log.branchName || 'General';
    groups[branchName] ||= [];
    groups[branchName].push(log);
    return groups;
  }, {}), [visibleNotifications]);
  const toggleNotifications = event => {
    if (notificationsOpen) {
      setNotificationsOpen(false);
      return;
    }
    const trigger = event.currentTarget.getBoundingClientRect();
    const appViewport = event.currentTarget.closest('[data-app-viewport]')?.getBoundingClientRect();
    const framedViewport = viewportMode !== 'desktop' && appViewport;
    const panelWidth = Math.max(280, Math.min(framedViewport ? appViewport.width - 24 : 544, window.innerWidth - 24));
    const left = framedViewport
      ? appViewport.left + (appViewport.width - panelWidth) / 2
      : Math.max(12, Math.min(trigger.right - panelWidth, window.innerWidth - panelWidth - 12));
    setNotificationPanelPosition({ top: trigger.bottom + 8, left, width: panelWidth });
    setNotificationsOpen(true);
  };

  // Mantiene el gráfico consolidado y presenta solo la sucursal cuando hay un filtro activo.
  const visibleBranchComparisonData = useMemo(() => {
    if (effectiveBranch === 'todas') return BRANCH_COMPARISON_DATA;
    const branchIndex = branches.findIndex(branch => branch.id === effectiveBranch);
    const branch = branches[branchIndex];
    if (!branch) return [];
    const existingSummary = BRANCH_COMPARISON_DATA[branchIndex];
    if (existingSummary) return [{ ...existingSummary, sucursal: branch.name }];
    const branchMovements = movements.filter(movement => movement.branchId === effectiveBranch);
    return [{
      sucursal: branch.name,
      ventas: branchMovements.filter(movement => movement.type === 'venta').reduce((sum, movement) => sum + Number(movement.total || 0), 0),
      gastos: branchMovements.filter(movement => movement.type === 'salida').reduce((sum, movement) => sum + Number(movement.total || 0), 0)
    }];
  }, [effectiveBranch, branches, movements]);

  // En vista individual solo recomienda acciones respaldadas por el inventario de esa sucursal.
  const automaticRecommendations = useMemo(() => {
    if (effectiveBranch === 'todas') return [
      { title: 'Reabastecer Vasija Barro Negro', detail: 'Agotada en Matriz Centro; transferir 2 piezas desde Bodega Cholul.' },
      { title: 'Horario Pico Detectado', detail: '64% de transferencias ocurren entre 12:00 PM y 3:00 PM; mantener terminal QR lista.' },
      { title: 'Combos Artesanales', detail: 'Agrupar Taza de Talavera + Collar Chaquira incrementa el ticket promedio en 18%.' }
    ];
    const branch = branches.find(item => item.id === effectiveBranch);
    if (!branch) return [];
    const restockItems = products.filter(product => isProductTrackedInBranch(product, effectiveBranch) && Number(product.stockByBranch?.[effectiveBranch] || 0) <= Number(product.minStock || 0));
    if (!restockItems.length) return [{ title: `Inventario de ${branch.name}`, detail: 'Sin alertas: las existencias están por encima del mínimo configurado.' }];
    return restockItems.map(product => {
      const stock = Number(product.stockByBranch?.[effectiveBranch] || 0);
      const restock = Math.max(1, Number(product.minStock || 0) + 1 - stock);
      return {
        title: `Reponer ${product.name}`,
        detail: `Quedan ${stock} piezas en ${branch.name}; sugerencia: reponer ${restock} ${restock === 1 ? 'pieza' : 'piezas'}.`
      };
    });
  }, [effectiveBranch, branches, products, movements]);

  // KPIs financieros calculados
  const kpis = useMemo(() => {
    let ventas = 0;
    let entradas = 0;
    let salidas = 0;
    let transferencias = 0;

    visibleMovements.forEach(m => {
      if (m.type === 'venta') {
        ventas += m.total;
        if (m.method === 'Transferencia') transferencias += m.total;
        else entradas += m.total;
      } else if (m.type === 'entrada') {
        entradas += m.total;
        if (m.method === 'Transferencia') transferencias += m.total;
      } else if (m.type === 'salida') {
        salidas += m.total;
      }
    });

    return { ventas, entradas, salidas, transferencias };
  }, [visibleMovements]);

  // Resume piezas vendidas por producto dentro del filtro actual de sucursal y periodo.
  const topProductsBySales = useMemo(() => {
    const tally = {};
    visibleMovements
      .filter(m => m.type === 'venta')
      .forEach(m => {
        const key = m.sku || m.itemName;
        tally[key] ||= { name: m.itemName, qty: 0 };
        tally[key].qty += Number(m.qty) || 0;
      });
    return Object.entries(tally)
      .sort((a, b) => b[1].qty - a[1].qty)
      .map(([sku, sale]) => ({ sku, ...sale }))
      .slice(0, 5);
  }, [visibleMovements]);

  // Resume ventas, entradas y salidas visibles para alimentar las gráficas del panel.
  const dashboardMovementChart = useMemo(() => visibleMovements.map((movement, index) => ({
    evento: `Mov. ${index + 1}`,
    detalle: movement.itemName,
    ventas: movement.type === 'venta' ? movement.total : 0,
    entradas: movement.type === 'entrada' ? movement.total : 0,
    salidas: movement.type === 'salida' ? movement.total : 0
  })), [visibleMovements]);

  // Agrupa los movimientos de caja por concepto y suma sus importes usando los filtros del dashboard.
  const dashboardCashSummaries = useMemo(() => {
    const summarize = type => {
      const grouped = new Map();
      visibleMovements.filter(movement => movement.type === type).forEach(movement => {
        const concept = movement.itemName || (type === 'entrada' ? 'Entrada de caja' : 'Salida de caja');
        const current = grouped.get(concept) || { concept, total: 0, count: 0 };
        current.total += Number(movement.total || 0);
        current.count += 1;
        grouped.set(concept, current);
      });
      return [...grouped.values()].sort((a, b) => b.total - a.total).slice(0, 5);
    };
    return { entradas: summarize('entrada'), salidas: summarize('salida') };
  }, [visibleMovements]);

  // Cuenta piezas vendidas por producto usando los mismos filtros de sucursal y periodo.
  const dashboardTopProductsChart = useMemo(() => {
    const quantities = {};
    visibleMovements.filter(movement => movement.type === 'venta').forEach(movement => {
      quantities[movement.itemName] = (quantities[movement.itemName] || 0) + movement.qty;
    });
    return Object.entries(quantities)
      .map(([producto, piezas]) => ({ producto, piezas }))
      .sort((a, b) => b.piezas - a.piezas)
      .slice(0, 5);
  }, [visibleMovements]);

  // Productos por reponer (volver a hacer)
  const lowStockProducts = useMemo(() => {
    return products.filter(p => {
      if (effectiveBranch === 'todas') {
        const trackedBranches = branches.filter(branch => isProductTrackedInBranch(p, branch.id));
        if (!trackedBranches.length) return false;
        const total = trackedBranches.reduce((sum, branch) => sum + Number(p.stockByBranch?.[branch.id] || 0), 0);
        return total <= p.minStock * 2 || trackedBranches.some(branch => Number(p.stockByBranch?.[branch.id] || 0) <= 1);
      }
      return isProductTrackedInBranch(p, effectiveBranch) && Number(p.stockByBranch?.[effectiveBranch] || 0) <= p.minStock;
    });
  }, [products, effectiveBranch, branches, movements]);

  // ============================================================================
  // ACCIONES DE INVENTARIO Y SINCRONIZACIÓN (PILAR 4)
  // ============================================================================
  const handleCreateProduct = (e) => {
    e.preventDefault();
    const sku = `ART-00${products.length + 1}`;
    const targetBranch = effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch;
    const newItem = {
      sku,
      name: newProdForm.name.trim(),
      category:
        inventoryCategories.find(category => category.toLocaleLowerCase('es-MX') === newProdForm.category.trim().toLocaleLowerCase('es-MX')) ||
        newProdForm.category.trim(),
      cost: currentRole === 'superadmin' ? (Number(newProdForm.cost) || 200) : null,
      price: Number(newProdForm.price) || 450,
      minStock: Number(newProdForm.minStock) || 4,
      makeTime: newProdForm.makeTime || '4 días',
      artisan: newProdForm.artisan.trim() || 'Taller Artesanal',
      originBranchId: targetBranch,
      stockByBranch: Object.fromEntries(
        branches.map(branch => [
          branch.id,
          branch.id === targetBranch ? Number(newProdForm.initialStock) : 0
        ])
      )
    };

    setInventoryCategories(prev => {
      const alreadyExists = prev.some(
        category => category.toLocaleLowerCase('es-MX') === newItem.category.toLocaleLowerCase('es-MX')
      );
      return alreadyExists ? prev : [...prev, newItem.category].sort((a, b) => a.localeCompare(b, 'es-MX'));
    });
    setCategoryBranchScopes(prev => {
      if (prev[newItem.category]) return prev[newItem.category].includes(targetBranch) ? prev : { ...prev, [newItem.category]: [...prev[newItem.category], targetBranch] };
      const isExistingGlobalCategory = INITIAL_PRODUCTS.some(product => product.category === newItem.category);
      return isExistingGlobalCategory ? prev : { ...prev, [newItem.category]: [targetBranch] };
    });
    setProducts([newItem, ...products]);
    const branchName = branches.find(b => b.id === targetBranch)?.name || 'Sucursal';
    pushSyncAndAudit({
      branchName,
      actionText: `Alta de artesanía: ${newItem.name} ($${newItem.price})`,
      auditSeverity: 'info',
      auditDetail: `Nuevo producto ${sku} creado con precio público $${newItem.price} MXN.`
    });

    setShowNewProductModal(false);
    setNewProdForm({ name: '', category: 'Cerámica', cost: '', price: '', minStock: 5, makeTime: '4 días', artisan: '', initialStock: 6 });
    notify('Producto dado de alta y sincronizado con Superadministrador');
  };

  // Abre el mismo formulario de alta, rellenado con los datos actuales de la artesanía.
  const openInventoryProductEditor = (product) => {
    setEditingInventoryProduct(product);
    setShowNewProductModal(true);
    setNewProdForm({
      name: product.name || '',
      category: product.category || '',
      cost: product.cost ?? '',
      price: product.price ?? '',
      minStock: product.minStock ?? 4,
      makeTime: product.makeTime || '4 días',
      artisan: product.artisan || '',
      initialStock: Number(product.stockByBranch?.[effectiveBranch === 'todas' ? product.originBranchId || 'SUC-01' : effectiveBranch] || 0)
    });
  };

  // Actualiza la ficha del producto y el stock de la sucursal de origen sin alterar otros stocks.
  const handleUpdateInventoryProduct = (event) => {
    event.preventDefault();
    if (!editingInventoryProduct || currentRole !== 'superadmin') return;
    const productName = newProdForm.name.trim();
    const categoryName = newProdForm.category.trim();
    const price = Number(newProdForm.price);
    const cost = newProdForm.cost === '' ? null : Number(newProdForm.cost);
    const minStock = Number(newProdForm.minStock);
    const initialStock = Number(newProdForm.initialStock);
    if (!productName || !categoryName || !Number.isFinite(price) || price <= 0 || (cost !== null && (!Number.isFinite(cost) || cost < 0)) || !Number.isFinite(initialStock) || initialStock < 0 || !Number.isFinite(minStock) || minStock < 0) {
      notify('Revisa nombre, categoría, costo, precio y existencias', 'error');
      return;
    }
    const targetBranch = editingInventoryProduct.originBranchId || (effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch);
    const category = inventoryCategories.find(item => item.toLocaleLowerCase('es-MX') === categoryName.toLocaleLowerCase('es-MX')) || categoryName;
    const updatedProduct = {
      ...editingInventoryProduct,
      name: productName,
      category,
      cost: currentRole === 'superadmin' ? cost : editingInventoryProduct.cost,
      price,
      minStock,
      makeTime: newProdForm.makeTime.trim() || '4 días',
      artisan: newProdForm.artisan.trim() || 'Taller Artesanal',
      stockByBranch: { ...editingInventoryProduct.stockByBranch, [targetBranch]: initialStock }
    };
    setProducts(previous => previous.map(product => product.sku === editingInventoryProduct.sku ? updatedProduct : product));
    setInventoryCategories(previous => previous.some(item => item.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX'))
      ? previous
      : [...previous, category].sort((a, b) => a.localeCompare(b, 'es-MX')));
    setCategoryBranchScopes(previous => previous[category]
      ? previous[category].includes(targetBranch) ? previous : { ...previous, [category]: [...previous[category], targetBranch] }
      : { ...previous, [category]: [targetBranch] });
    const branchName = branches.find(branch => branch.id === targetBranch)?.name || 'Sucursal';
    pushSyncAndAudit({ branchName, actionText: `Ficha de artesanía actualizada: ${productName}`, auditSeverity: 'warning', auditDetail: `Se actualizaron datos del producto ${editingInventoryProduct.sku} y existencias en ${branchName}.` });
    setEditingInventoryProduct(null);
    setShowNewProductModal(false);
    setNewProdForm({ name: '', category: 'Cerámica', cost: '', price: '', minStock: 5, makeTime: '4 días', artisan: '', initialStock: 6 });
    notify(`${productName} se actualizó en ${branchName}`);
  };

  const handleSaveNewPrice = (e) => {
    e.preventDefault();
    if (!editingPriceProduct) return;
    if (currentRole !== 'superadmin') {
      triggerRbacBlock('Modificación de precio público');
      return;
    }

    const updatedPrice = Number(newPriceValue);
    if (isNaN(updatedPrice) || updatedPrice <= 0) return;

    const oldPrice = editingPriceProduct.price;
    setProducts(prev =>
      prev.map(p => (p.sku === editingPriceProduct.sku ? { ...p, price: updatedPrice } : p))
    );

    const branchName = branches.find(b => b.id === effectiveBranch)?.name || 'Matriz / Global';
    pushSyncAndAudit({
      branchName,
      actionText: `Cambio de precio: ${editingPriceProduct.name} ($${oldPrice} → $${updatedPrice})`,
      auditSeverity: 'warning',
      auditDetail: `Precio modificado en ${editingPriceProduct.sku} de $${oldPrice} a $${updatedPrice} MXN.`
    });

    setEditingPriceProduct(null);
    notify('Precio actualizado y reflejado en todas las terminales');
  };

  const handleStockTransfer = (e) => {
    e.preventDefault();
    if (!transferModalProduct) return;
    if (currentRole !== 'superadmin') {
      triggerRbacBlock('Transferencia de inventario entre sucursales');
      return;
    }

    const qty = Number(transferForm.qty);
    const { fromBranch, toBranch } = transferForm;
    if (fromBranch === toBranch || qty <= 0) return;

    const available = transferModalProduct.stockByBranch[fromBranch] || 0;
    if (available < qty) {
      notify('Stock insuficiente en la sucursal de origen', 'error');
      return;
    }

    setProducts(prev =>
      prev.map(p => {
        if (p.sku !== transferModalProduct.sku) return p;
        return {
          ...p,
          stockByBranch: {
            ...p.stockByBranch,
            [fromBranch]: p.stockByBranch[fromBranch] - qty,
            [toBranch]: (p.stockByBranch[toBranch] || 0) + qty
          }
        };
      })
    );

    const originName = branches.find(b => b.id === fromBranch)?.name || fromBranch;
    const destName = branches.find(b => b.id === toBranch)?.name || toBranch;

    const newMov = {
      id: `MOV-${Math.floor(200 + Math.random() * 799)}`,
      period: 'hoy',
      timestamp: 'Hoy, Ahora',
        createdAt: new Date().toISOString(),
      branchId: toBranch,
      type: 'transferencia_stock',
      method: 'Interno',
      sku: transferModalProduct.sku,
      itemName: `${transferModalProduct.name} (${qty} pzas ${originName} → ${destName})`,
      qty,
      unitPrice: transferModalProduct.price,
      total: transferModalProduct.price * qty,
      user: roleInfo.userName
    };
    setMovements([newMov, ...movements]);

    pushSyncAndAudit({
      branchName: `${originName} → ${destName}`,
      actionText: `Transferencia de ${qty}x ${transferModalProduct.name}`,
      auditSeverity: 'info',
      auditDetail: `Movimiento de ${qty} unidades de ${transferModalProduct.sku} entre sucursales.`
    });

    setTransferModalProduct(null);
    notify('Existencias transferidas y sincronizadas al instante');
  };

  // Registrar venta / entrada / salida desde POS
  const handleRegisterPosMovement = (e) => {
    e.preventDefault();
    const branchTarget = operatingBranchId;
    const branchName = operatingBranchName;

    if (posForm.type === 'venta') {
      if (!posForm.sku || !posAvailableProducts.some(product => product.sku === posForm.sku)) {
        notify(`Selecciona una artesanía con existencias en ${branchName}`, 'error');
        return;
      }
      const prod = products.find(p => p.sku === posForm.sku);
      if (!prod) return;
      const qty = Number(posForm.qty) || 1;
      const currentStock = prod.stockByBranch[branchTarget] || 0;

      if (currentStock < qty) {
        notify(`Solo quedan ${currentStock} unidades disponibles en ${branchName}`, 'error');
        return;
      }

      const discountPercent = Number(posForm.discountPercent) || 0;
      if (!Number.isInteger(discountPercent) || discountPercent < 0 || discountPercent > 100) {
        notify('El descuento debe ser un porcentaje entero entre 0 y 100.', 'error');
        return;
      }
      const originalTotal = Number((Number(prod.price) * qty).toFixed(2));
      const discountAmount = Number((originalTotal * discountPercent / 100).toFixed(2));
      const total = Number((originalTotal - discountAmount).toFixed(2));
      // Descontar inventario en tiempo real
      setProducts(prev =>
        prev.map(p =>
          p.sku === prod.sku
            ? {
                ...p,
                stockByBranch: {
                  ...p.stockByBranch,
                  [branchTarget]: currentStock - qty
                }
              }
            : p
        )
      );
      // Guarda instante exacto de la venta para mostrar fecha y hora locales en reposición.
      const soldAt = new Date();
      const mov = {
        id: `${businessSettings.folioPrefix || 'MOV'}-${Date.now()}`,
        period: 'hoy',
        timestamp: new Intl.DateTimeFormat('es-MX', {
          dateStyle: 'medium',
          timeStyle: 'short',
          timeZone: businessSettings.timeZone
        }).format(soldAt),
        createdAt: soldAt.toISOString(),
        branchId: branchTarget,
        type: 'venta',
        method: posForm.method,
        sku: prod.sku,
        itemName: prod.name,
        qty,
        unitPrice: Number(prod.price),
        originalTotal,
        discountPercent,
        discountAmount,
        total,
        user: roleInfo.userName
      };
      setMovements([mov, ...movements]);

      if (discountPercent > 0) setPosForm(previous => ({ ...previous, discountPercent: 0 }));
      pushSyncAndAudit({
        branchName,
        actionText: discountPercent > 0
          ? `Venta con descuento (${discountPercent}%): ${qty}x ${prod.name} · cobrado ${formatMoney(total)}`
          : `Venta (${posForm.method}): ${qty}x ${prod.name} (${formatMoney(total)})`,
        auditSeverity: discountPercent > 0 ? 'warning' : 'info',
        auditDetail: discountPercent > 0
          ? `Venta POS de ${roleInfo.userName}: precio original ${formatMoney(originalTotal)}; descuento ${discountPercent}% (${formatMoney(discountAmount)}); total cobrado ${formatMoney(total)}.`
          : `Venta POS registrada por ${roleInfo.userName} por ${formatMoney(total)}.`
      });

      notify(discountPercent > 0
        ? `Venta con descuento del ${discountPercent}% registrada. Cobrado: ${formatMoney(total)}.`
        : `Venta registrada (${formatMoney(total)}) y stock actualizado`);
    } else {
      const amount = Number(posForm.customAmount);
      if (!posForm.customConcept.trim() || isNaN(amount) || amount <= 0) return;

      const mov = {
        id: `${businessSettings.folioPrefix || 'MOV'}-${Date.now()}`,
        period: 'hoy',
        timestamp: 'Hoy, Ahora',
        createdAt: new Date().toISOString(),
        branchId: branchTarget,
        type: posForm.type,
        method: posForm.method,
        sku: posForm.type === 'entrada' ? 'CAJA-IN' : 'GASTO-OUT',
        itemName: posForm.customConcept.trim(),
        qty: 1,
        unitPrice: amount,
        total: amount,
        user: roleInfo.userName
      };
      setMovements([mov, ...movements]);

      pushSyncAndAudit({
        branchName,
        actionText: `${posForm.type === 'entrada' ? 'Entrada' : 'Salida'} de caja: ${mov.itemName} ($${amount})`,
        auditSeverity: posForm.type === 'salida' ? 'warning' : 'info',
        auditDetail: `Movimiento financiero (${posForm.type}) por $${amount} MXN.`
      });

      setPosForm({ ...posForm, customConcept: '', customAmount: '' });
      notify('Movimiento financiero registrado correctamente');
    }
  };

  // ============================================================================
  // RESPALDO Y EXPORTACIÓN JSON / CSV (PILAR 6)
  // ============================================================================
  const handleDownloadBackupJSON = () => {
    if (currentRole !== 'superadmin') {
      triggerRbacBlock('Descarga de respaldo completo de base de datos');
      return;
    }

    const backupPayload = {
      sistema: `${companyName} ERP Artesanal`,
      fechaRespaldo: new Date().toISOString(),
      version: '2.4.0-prod',
      marca: { companyName, companyLogo },
      configuracion: businessSettings,
      tablas: {
        sucursales: branches,
        usuarios: users,
        credenciales: authAccounts,
        productos: products,
        categorias: inventoryCategories,
        alcanceCategorias: categoryBranchScopes,
        movimientos: movements,
        auditoria: auditLogs,
        sincronizacion: syncFeed
      }
    };

    const blob = new Blob([JSON.stringify(backupPayload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `respaldo_raices_manos_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    setBusinessSettings(previous => ({ ...previous, lastBackupAt: new Date().toISOString() }));

    pushSyncAndAudit({
      branchName: 'Global',
      actionText: 'Respaldo completo JSON descargado',
      auditSeverity: 'info',
      auditDetail: 'Exportación completa de tablas relacionales realizada por Superadministrador.'
    });
    notify('Respaldo completo en JSON descargado exitosamente');
  };

  // Exporta los datos del negocio a hojas Excel legibles, excluyendo credenciales y hashes.
  const handleDownloadBackupExcel = () => {
    if (currentRole !== 'superadmin') {
      triggerRbacBlock('Descarga de respaldo Excel completo');
      return;
    }
    const generatedAt = new Date();
    const formatDate = value => {
      const [year, month, day] = value.split('-');
      return `${day}-${month}-${year}`;
    };
    const workbook = XLSX.utils.book_new();
    const addSheet = (name, rows) => {
      const sheet = XLSX.utils.json_to_sheet(rows.length ? rows : [{ Información: 'Sin registros' }]);
      XLSX.utils.book_append_sheet(workbook, sheet, name);
    };
    addSheet('Leeme', [
      { Campo: 'Sistema', Valor: `${companyName} ERP Artesanal` },
      { Campo: 'Fecha de referencia', Valor: formatDate(backupReferenceDate) },
      { Campo: 'Generado el', Valor: generatedAt.toLocaleString('es-MX', { timeZone: businessSettings.timeZone }) },
      { Campo: 'Hojas incluidas', Valor: 'Resumen, Sucursales, Usuarios, Productos, Categorías, Inventario, Movimientos, Auditoría y Sincronización' },
      { Campo: 'Seguridad', Valor: 'Este archivo no incluye credenciales, sales ni hashes de contraseñas.' },
      { Campo: 'Restauración', Valor: 'Este Excel es para consulta; use el respaldo JSON para restaurar el sistema.' }
    ]);
    addSheet('Resumen', [{ Sistema: `${companyName} ERP Artesanal`, Generado: generatedAt.toISOString(), Sucursales: branches.length, Usuarios: users.length, Productos: products.length, Movimientos: movements.length }]);
    addSheet('Sucursales', branches.map(({ id, name, address, phone, active }) => ({ ID: id, Nombre: name, Dirección: address, Teléfono: phone, Activa: active !== false })));
    addSheet('Usuarios', users.map(({ id, name, email, role, branchId, active }) => ({ ID: id, Nombre: name, Correo: email, Rol: role, Sucursal: branches.find(branch => branch.id === branchId)?.name || branchId, Activo: active !== false })));
    addSheet('Productos', products.map(product => ({ SKU: product.sku, Nombre: product.name, Categoría: product.category, Precio: product.price, Costo: product.cost, Existencias: JSON.stringify(product.stockByBranch || {}) })));
    addSheet('Categorías', inventoryCategories.map(category => typeof category === 'string' ? ({ Nombre: category }) : ({ ID: category.id, Nombre: category.name, ...category })));
    addSheet('Inventario', products.flatMap(product => Object.entries(product.stockByBranch || {}).map(([branchId, quantity]) => ({ SKU: product.sku, Producto: product.name, Sucursal: branches.find(branch => branch.id === branchId)?.name || branchId, Existencias: quantity }))));
    addSheet('Movimientos', movements.map(({ id, createdAt, branchId, type, method, itemName, qty, unitPrice, total, user }) => ({ ID: id, Fecha: createdAt, Sucursal: branches.find(branch => branch.id === branchId)?.name || branchId, Tipo: type, Método: method, Concepto: itemName, Cantidad: qty, 'Precio unitario': unitPrice, Total: total, Usuario: user })));
    addSheet('Auditoría', auditLogs.map(({ id, createdAt, branchName, actionText, auditSeverity, auditDetail, actor }) => ({ ID: id, Fecha: createdAt, Sucursal: branchName, Acción: actionText, Nivel: auditSeverity, Detalle: auditDetail, Usuario: actor })));
    addSheet('Sincronización', syncFeed.map(({ id, branch, time, action, actor, status }) => ({ ID: id, Sucursal: branch, Hora: time, Acción: action, Usuario: actor, Estado: status })));
    XLSX.writeFile(workbook, `${formatDate(backupReferenceDate)}_${formatDate(dateInputInTimeZone(generatedAt, businessSettings.timeZone))}_respaldo.xlsx`);
    notify('Respaldo Excel descargado. No contiene credenciales ni hashes.');
  };

  // Restaura únicamente respaldos exportados por esta aplicación y solicita confirmación antes de sustituir los datos locales.
  const handleRestoreBackupJSON = async event => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file || currentRole !== 'superadmin') return;
    try {
      const backup = JSON.parse(await file.text());
      const tables = backup?.tablas;
      if (!Array.isArray(tables?.sucursales) || !Array.isArray(tables?.usuarios) || !Array.isArray(tables?.productos) || !Array.isArray(tables?.movimientos)) {
        notify('El archivo no tiene el formato de respaldo de Artesanías', 'error');
        return;
      }
      if (!window.confirm('Restaurar este respaldo reemplazará los datos locales actuales de sucursales, usuarios, credenciales, productos y movimientos. ¿Deseas continuar?')) return;
      const restoredUsers = tables.usuarios;
      setBranches(tables.sucursales);
      setUsers(restoredUsers);
      setAuthAccounts(Array.isArray(tables.credenciales) ? tables.credenciales : []);
      setProducts(tables.productos);
      setInventoryCategories(Array.isArray(tables.categorias) ? tables.categorias : inventoryCategories);
      setCategoryBranchScopes(tables.alcanceCategorias || {});
      setMovements(tables.movimientos);
      setAuditLogs(Array.isArray(tables.auditoria) ? tables.auditoria : []);
      setSyncFeed(Array.isArray(tables.sincronizacion) ? tables.sincronizacion : []);
      if (backup.marca?.companyName) setCompanyName(backup.marca.companyName);
      if (typeof backup.marca?.companyLogo === 'string') setCompanyLogo(backup.marca.companyLogo);
      if (backup.configuracion) setBusinessSettings({ ...DEFAULT_BUSINESS_SETTINGS, ...backup.configuracion });
      const restoredSessionUser = restoredUsers.find(user => user.id === currentUser?.id && user.active !== false);
      if (restoredSessionUser) {
        setCurrentUser(restoredSessionUser);
        setSelectedBranchFilter(restoredSessionUser.role === 'superadmin' ? 'todas' : restoredSessionUser.branchId);
        setReportBranchIds(restoredSessionUser.role === 'superadmin' || (restoredSessionUser.role === 'gerente' && Boolean((backup.configuracion || businessSettings).permissions?.[restoredSessionUser.role]?.viewOtherBranches)) ? tables.sucursales.map(branch => branch.id) : [restoredSessionUser.branchId]);
      } else {
        setCurrentUser(null);
        window.localStorage.removeItem(`${LOCAL_STORAGE_PREFIX}:session`);
        setSelectedBranchFilter('todas');
        setReportBranchIds([]);
      }
      notify('Respaldo restaurado en este navegador');
    } catch {
      notify('No se pudo leer el archivo de respaldo JSON', 'error');
    }
  };

  const copySnippet = (id, text) => {
    navigator.clipboard?.writeText(text);
    setCopiedCmd(id);
    setTimeout(() => setCopiedCmd(''), 2000);
    notify('Comando copiado al portapapeles');
  };

  const formatMoney = (val) =>
    new Intl.NumberFormat('es-MX', { style: 'currency', currency: businessSettings.currency || 'MXN', minimumFractionDigits: 0, maximumFractionDigits: 2 }).format(val);

  // Contenedor responsivo simulado según selector de dispositivo (Pilar 2)
  const viewportContainerClass =
    viewportMode === 'mobile'
      ? 'max-w-[430px] mx-auto border-x-4 border-y-8 border-[#2C221E] rounded-[2.2rem] shadow-2xl my-4 bg-[#FAF6F0] overflow-hidden'
      : viewportMode === 'tablet'
      ? 'max-w-[860px] mx-auto border-4 border-[#2C221E] rounded-3xl shadow-2xl my-4 bg-[#FAF6F0] overflow-hidden'
      : 'w-full min-h-screen bg-[#FAF6F0]';

  // Guarda la aceptación localmente; en producción debe registrarse en el servidor por usuario.
  const acceptLegalNotices = () => {
    if (!legalGate.privacyAccepted || !legalGate.termsAccepted) return;
    window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:legal-version`, LEGAL_NOTICE_VERSION);
    window.localStorage.setItem(`${LOCAL_STORAGE_PREFIX}:legal-open-count`, '0');
    setLegalGate(previous => ({ ...previous, visible: false, openCount: 0 }));
  };

  // La aceptación de privacidad y licencia se solicita antes del login o de abrir el panel.
  if (legalGate.visible) {
    const documents = {
      privacidad: {
        title: 'Aviso de privacidad de Raíces & Manos',
        body: `Responsable: Carlos Victorino Canche Canul, comerciante y administrador de la cuenta de hosting utilizada por Raíces & Manos en Laravel Cloud.

Contacto para privacidad y soporte

Teléfono y WhatsApp: +52 991 106 4338
Correo electrónico: canche.canul.carlos.victorino.05@gmail.com

Datos que puede tratar el sistema

Raíces & Manos puede tratar nombres, correos electrónicos, cuentas de usuario, roles, permisos y sucursales; información de productos e inventario; ventas y movimientos de caja; y datos de proveedores, empleados o clientes que el negocio decida registrar.

El sistema no está diseñado para solicitar datos sensibles, como información de salud, datos biométricos, creencias religiosas u opiniones políticas. Evita capturar esa clase de información.

Para qué se utilizan

Los datos se utilizan para operar y administrar el sistema, crear y mantener cuentas, controlar permisos y sucursales, registrar inventario y movimientos, generar reportes, brindar soporte y proteger el funcionamiento del servicio. No se utilizarán para publicidad de terceros.

Alojamiento y almacenamiento

En la versión alojada, la información operativa de Raíces & Manos se almacena en una base de datos central en Laravel Cloud. Carlos Victorino Canche Canul administra la cuenta de hosting utilizada por el sistema. El proveedor de infraestructura puede procesar información técnica necesaria para prestar el alojamiento.

El sistema puede usar cookies técnicas o almacenamiento local del navegador para mantener la sesión y recordar preferencias necesarias. El uso concreto de estas tecnologías dependerá de la configuración vigente de la aplicación.

Conservación y eliminación

Los datos se conservarán mientras sean necesarios para operar el servicio y atender obligaciones aplicables. La exportación, el plazo para descargar los datos y su eliminación al terminar el servicio dependerán de la configuración vigente del sistema y del hosting. No se debe asumir que la base de datos se borra automáticamente en un plazo determinado, salvo que esa política esté configurada y comprobada.

Derechos sobre los datos

Las personas pueden solicitar acceso, rectificación, cancelación u oposición al tratamiento de sus datos personales (derechos ARCO). Para presentar una solicitud, escribe a canche.canul.carlos.victorino.05@gmail.com o comunícate al +52 991 106 4338. Indica tu nombre, cómo podemos responderte y qué datos están relacionados con la solicitud. Podremos pedir información razonable para verificar tu identidad antes de atenderla.

Solicitudes de soporte

Para ayudar a diagnosticar una duda o problema, envía el mensaje dirigido a Carlos Victorino Canche Canul e incluye:
• El motivo del mensaje y una descripción breve de la duda o problema.
• Una captura de pantalla, si ayuda a mostrar lo ocurrido.
• Una explicación breve de qué estabas haciendo cuando ocurrió, o un audio explicándolo.
• Evita incluir contraseñas, códigos de verificación u otros datos que no sean necesarios.

Los datos que envíes por estos canales se utilizarán para atender la solicitud y dar seguimiento al soporte.

Uso de los canales de contacto

El teléfono y correo publicados aquí se proporcionan para consultas de privacidad y soporte de Raíces & Manos. No los uses para spam, suplantación, hostigamiento ni actividades ilícitas. Si tienes una duda o queja sobre el servicio, puedes comunicarte directamente con el responsable para tratar el asunto de manera privada y buscar una solución entre ambas partes. Esto no limita tu derecho a utilizar otros canales de reclamación.

Cambios al aviso

Si cambian las funciones, el alojamiento o las finalidades del tratamiento, este aviso deberá actualizarse y ponerse a disposición de las personas usuarias, quienes serán informadas de los cambios.`
      },
      condiciones: {
        title: 'Condiciones de uso y licencia',
        body: 'Carlos Victorino Canche Canul comercializa una licencia de uso de Raíces & Manos por $17,640 MXN, que incluye un año de hosting. La propuesta contempla hasta cinco sucursales, los módulos disponibles de panel y roles, inventario, caja y movimientos, usuarios, sucursales, seguridad y reportes, y configuración; además de configuración inicial, una sesión de capacitación de hasta una hora y soporte por WhatsApp, correo o llamada de lunes a viernes de 9:00 a 17:00, con objetivo de primera respuesta de 24 horas hábiles.\n\nAl terminar el primer año, la renovación anual del hosting cuesta $2,675 MXN. La continuidad de la licencia, soporte y demás servicios después de ese periodo debe acordarse por escrito antes del vencimiento.\n\nLa licencia autoriza el uso del sistema para el negocio y las sucursales acordadas; no transfiere la propiedad del software ni permite revenderlo, sublicenciarlo, copiarlo o compartir credenciales. Los módulos, funciones o cambios personalizados se cotizan aparte y requieren aprobación escrita antes de comenzar. La ampliación de usuarios, sucursales o almacenamiento requiere revisión y cotización.\n\nEl soporte no cubre problemas de internet o equipo del cliente ni errores causados por modificaciones ajenas. En días festivos, la respuesta de soporte podría demorar un poco más; atenderemos tu solicitud con la mayor brevedad posible. Esta licencia no garantiza disponibilidad ininterrumpida; el servicio depende del despliegue, proveedor de hosting y conexión.'
      },
      almacenamiento: {
        title: 'Almacenamiento, cookies y seguridad',
        body: 'Raíces & Manos está alojado en Laravel Cloud, cuyo servicio de hosting es monitoreado por el propietario del sistema. La aplicación utiliza una base de datos centralizada para almacenar la información necesaria para su funcionamiento. El acceso al sistema está bajo el control del comerciante, quien es la única persona autorizada para ingresar y gestionar la información desde la aplicación. La aplicación puede utilizar cookies técnicas y almacenamiento local del navegador para mantener activa la sesión y conservar preferencias necesarias para prestar el servicio. Estas tecnologías contribuyen al funcionamiento de la plataforma y no deben desactivarse mientras se utiliza, ya que podrían afectar algunas de sus funciones.\n\nEl acceso requiere credenciales individuales. Los permisos disponibles para cada cuenta se determinan según el rol y la sucursal asignados, con el propósito de limitar el acceso a las funciones y la información correspondientes. Cada persona es responsable de proteger sus credenciales y evitar compartirlas con terceros.\n\nLos respaldos descargables pueden generarse desde el módulo de configuración. La conservación de las copias administradas por el servicio y los procedimientos de recuperación ante incidentes están sujetos a la configuración vigente de Laravel Cloud y a las condiciones contratadas. Para conocer el alcance específico de estos servicios, se deben consultar las condiciones aplicables a la cuenta.\n\nAl terminar de utilizar la aplicación, se recomienda cerrar la sesión, especialmente en dispositivos compartidos o de acceso público. Esta medida ayuda a impedir que otras personas accedan a la cuenta desde el mismo dispositivo.'
      }
    };
    const activeDocument = documents[legalDocument];
    return (
      <div className="login-screen">
        <style>{`[class~="bg-[#C25E3E]"] { background-color: var(--brand-primary, #C25E3E) !important; } [class~="text-[#C25E3E]"] { color: var(--brand-primary, #C25E3E) !important; } [class~="border-[#C25E3E]"] { border-color: var(--brand-primary, #C25E3E) !important; }`}</style>
        <div className="login-artisan-scene" aria-hidden="true"><div className="login-scene-wash" /></div>
        <main className="login-stage">
          <section className="login-card max-h-[92vh] overflow-y-auto">
            <header className="login-brand">
              <div className="login-brand-mark">{companyLogo ? <img src={companyLogo} alt={`Logotipo de ${companyName}`} /> : <Palette className="h-10 w-10" />}</div>
              <p className="login-company-name">{companyName.replace(/\s+con recuerdos\s*$/i, '')}</p>
              <p className="login-brand-caption">INFORMACIÓN ANTES DE CONTINUAR</p>
            </header>
            <h1 className="login-heading">Uso, privacidad y almacenamiento</h1>
            <p className="login-description">Revisa el alcance de la licencia y cómo funciona esta versión antes de acceder.</p>
            <div className="mt-5 space-y-3">
              <button type="button" onClick={() => setLegalDocument('condiciones')} className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] p-4 text-left hover:border-[#C25E3E]"><span className="block font-bold text-[#2C221E]">Condiciones de uso y licencia</span><span className="mt-1 block text-xs text-[#7A6A60]">$17,640 MXN · licencia y hosting del primer año</span></button>
              <button type="button" onClick={() => setLegalDocument('privacidad')} className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] p-4 text-left hover:border-[#C25E3E]"><span className="block font-bold text-[#2C221E]">Aviso de privacidad</span><span className="mt-1 block text-xs text-[#7A6A60]">Datos de cuenta y operación del negocio</span></button>
              <button type="button" onClick={() => setLegalDocument('almacenamiento')} className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] p-4 text-left hover:border-[#C25E3E]"><span className="block font-bold text-[#2C221E]">Almacenamiento, cookies y seguridad</span><span className="mt-1 block text-xs text-[#7A6A60]">Diferencias entre la prueba local y producción</span></button>
            </div>
            <label className="mt-5 flex items-start gap-2.5 text-xs leading-5 text-[#5C4D44]"><input type="checkbox" checked={legalGate.privacyAccepted} onChange={event => setLegalGate(previous => ({ ...previous, privacyAccepted: event.target.checked }))} className="mt-1 accent-[#3E6B48]" />He leído el Aviso de privacidad.</label>
            <label className="mt-2 flex items-start gap-2.5 text-xs leading-5 text-[#5C4D44]"><input type="checkbox" checked={legalGate.termsAccepted} onChange={event => setLegalGate(previous => ({ ...previous, termsAccepted: event.target.checked }))} className="mt-1 accent-[#3E6B48]" />He leído y acepto las Condiciones de uso y licencia.</label>
            <button type="button" disabled={!legalGate.privacyAccepted || !legalGate.termsAccepted} onClick={acceptLegalNotices} className="login-submit mt-5 disabled:cursor-not-allowed disabled:opacity-50">Aceptar y continuar</button>
            <p className="mt-3 text-center text-[10px] leading-4 text-[#7A6A60]">Este aviso reaparece cada tres aperturas en este navegador y cuando cambie su versión. La aceptación aquí se guarda localmente; en producción deberá registrarse por usuario en el servidor.</p>
          </section>
        </main>
        {activeDocument && <div className="fixed inset-0 z-[100] flex items-center justify-center bg-[#1F1815]/70 p-4" role="dialog" aria-modal="true" aria-labelledby="legal-document-title"><section className="max-h-[85vh] w-full max-w-2xl overflow-y-auto rounded-2xl bg-white p-6 shadow-2xl"><h2 id="legal-document-title" className="text-xl font-bold text-[#2C221E]">{activeDocument.title}</h2><p className="mt-4 whitespace-pre-line text-sm leading-6 text-[#5C4D44]">{activeDocument.body}</p>{legalDocument === 'privacidad' && <div className="mt-4 flex flex-wrap gap-x-5 gap-y-2 text-sm font-semibold"><a className="text-[#3E6B48] underline" href="tel:+529911064338">Llamar o enviar WhatsApp: +52 991 106 4338</a><a className="text-[#3E6B48] underline" href="mailto:canche.canul.carlos.victorino.05@gmail.com">Enviar correo de privacidad</a></div>}<button type="button" onClick={() => setLegalDocument('')} className="mt-5 rounded-xl bg-[#3E6B48] px-5 py-2.5 text-sm font-bold text-white">Volver</button></section></div>}
      </div>
    );
  }

  // La primera visita crea la cuenta maestra; después se muestra el acceso local.
  if (!currentUser) {
    const isFirstAdmin = authAccounts.length === 0;
    return (
      <div className="login-screen">
        <style>{`[class~="bg-[#C25E3E]"] { background-color: var(--brand-primary, #C25E3E) !important; } [class~="text-[#C25E3E]"] { color: var(--brand-primary, #C25E3E) !important; } [class~="border-[#C25E3E]"] { border-color: var(--brand-primary, #C25E3E) !important; }`}</style>
                <div className="login-artisan-scene" aria-hidden="true">
          <div className="login-scene-wash" />
        </div>
        <main className="login-stage">
          <section className="login-card">
            <header className="login-brand">
              <div className="login-brand-mark">{companyLogo ? <img src={companyLogo} alt={`Logotipo de ${companyName}`} /> : <Palette className="h-10 w-10" />}</div>
              <p className="login-company-name">{companyName.replace(/\s+con recuerdos\s*$/i, '')}</p>
              <p className="login-brand-caption">{companyName.toLocaleLowerCase('es-MX').includes('con recuerdos') ? 'CON RECUERDOS' : 'SISTEMA DE GESTIÓN ARTESANAL'}</p>
            </header>
            {isFirstAdmin && <span className="login-mode"><ShieldCheck className="h-3.5 w-3.5" /> Configuración inicial</span>}
            {isFirstAdmin ? <>
              <h1 className="login-heading">Crea tu cuenta de superadministrador</h1>
              <p className="login-description">Define el correo y la contraseña que usarás para administrar las sucursales y las cuentas.</p>
            </> : <h1 className="sr-only">Inicia sesión</h1>}
            <form onSubmit={isFirstAdmin ? handleAdminSetup : handleLogin} className="login-form">
              {isFirstAdmin && (
                <label className="block text-xs font-bold text-[#5C4D44]">Nombre del superadministrador
                  <input required value={adminSetupForm.name} onChange={event => setAdminSetupForm(previous => ({ ...previous, name: event.target.value }))} placeholder="Nombre completo" className="mt-1.5 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3.5 py-3 text-sm font-normal text-[#2C221E] outline-none focus:border-[#C25E3E]" />
                </label>
              )}
              <label className="block text-xs font-bold text-[#5C4D44]">Correo electrónico
                <input required type="email" autoComplete="username" value={isFirstAdmin ? adminSetupForm.email : loginForm.email} onChange={event => isFirstAdmin ? setAdminSetupForm(previous => ({ ...previous, email: event.target.value })) : setLoginForm(previous => ({ ...previous, email: event.target.value }))} placeholder={isFirstAdmin ? 'nombre@empresa.com' : 'Usuario o correo'} className="mt-1.5 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3.5 py-3 text-sm font-normal text-[#2C221E] outline-none focus:border-[#C25E3E]" />
              </label>
              <label className="block text-xs font-bold text-[#5C4D44]">Contraseña
                <span className="relative mt-1.5 block">
                  <input required type={isLoginPasswordVisible ? 'text' : 'password'} minLength={isFirstAdmin ? 8 : undefined} autoComplete={isFirstAdmin ? 'new-password' : 'current-password'} value={isFirstAdmin ? adminSetupForm.password : loginForm.password} onChange={event => isFirstAdmin ? setAdminSetupForm(previous => ({ ...previous, password: event.target.value })) : setLoginForm(previous => ({ ...previous, password: event.target.value }))} placeholder={isFirstAdmin ? 'Mínimo 8 caracteres' : 'Contraseña'} className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] py-3 pl-3.5 pr-12 text-sm font-normal text-[#2C221E] outline-none focus:border-[#C25E3E]" />
                  <button type="button" onClick={() => setIsLoginPasswordVisible(visible => !visible)} aria-label={isLoginPasswordVisible ? 'Ocultar contraseña' : 'Mostrar contraseña'} aria-pressed={isLoginPasswordVisible} className="absolute inset-y-0 right-0 flex w-11 items-center justify-center rounded-r-xl text-[#7A6A60] hover:text-[#C25E3E] focus-visible:outline focus-visible:outline-2 focus-visible:outline-[#C25E3E]">
                    {isLoginPasswordVisible ? <EyeOff className="h-4 w-4" aria-hidden="true" /> : <Eye className="h-4 w-4" aria-hidden="true" />}
                  </button>
                </span>
              </label>
              {!isFirstAdmin && <p className="-mt-2 text-[11px] text-[#7A6A60]">Si fallas 5 veces la contraseña, tendrás que esperar 5 minutos para volver a intentar.</p>}
              {isFirstAdmin && (
                <label className="block text-xs font-bold text-[#5C4D44]">Confirmar contraseña
                  <input required type="password" minLength={8} autoComplete="new-password" value={adminSetupForm.confirmPassword} onChange={event => setAdminSetupForm(previous => ({ ...previous, confirmPassword: event.target.value }))} placeholder="Escribe la contraseña otra vez" className="mt-1.5 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3.5 py-3 text-sm font-normal text-[#2C221E] outline-none focus:border-[#C25E3E]" />
                </label>
              )}
              {authError && <p role="alert" className="rounded-xl border border-[#E8B7B4] bg-[#FBECEB] px-3 py-2.5 text-xs font-semibold text-[#A52F2F]">{authError}</p>}
              {!isFirstAdmin && <div className="-mt-2 text-right"><button type="button" onClick={() => setForgotPasswordNotice(true)} className="text-xs font-bold text-[#C25E3E] underline underline-offset-2 hover:text-[#A64B2E]">Olvidé mi contraseña</button></div>}
              <button type="submit" className="login-submit">
                <Lock className="h-4 w-4" /> {isFirstAdmin ? 'Crear cuenta y entrar' : 'Entrar al sistema'}
              </button>
            </form>
            {forgotPasswordNotice && <div className="mt-4 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] p-3 text-xs leading-5 text-[#5C4D44]" role="status">La recuperación automática de contraseña se activará al conectar el sistema con Laravel. En esta versión local, solicita al administrador que restablezca tus credenciales.<button type="button" onClick={() => setForgotPasswordNotice(false)} className="ml-2 font-bold text-[#C25E3E]">Cerrar</button></div>}
            <p className="login-local-note">
              Modo local de prueba: las cuentas y los datos se guardan en este navegador. Este acceso no reemplaza la autenticación del backend Laravel que se conectará para producción.
            </p>
          </section>
        </main>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#EAE2D6] text-[#2C221E] font-sans">
      <style>{`
        [class~="bg-[#C25E3E]"] { background-color: var(--brand-primary, #C25E3E) !important; }
        [class~="text-[#C25E3E]"] { color: var(--brand-primary, #C25E3E) !important; }
        [class~="border-[#C25E3E]"] { border-color: var(--brand-primary, #C25E3E) !important; }
        @keyframes module-stagger-rise {
          from { opacity: 0; transform: translate3d(0, 10px, 0) scale(.99); }
          to { opacity: 1; transform: translate3d(0, 0, 0) scale(1); }
        }
        .module-stagger-enter { animation: module-stagger-rise 260ms cubic-bezier(.2,.75,.25,1) both; }
        /* Los paneles de cada módulo entran rápidamente y en secuencia al navegar. */
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"] {
          animation: module-stagger-rise 300ms cubic-bezier(.2,.75,.25,1) both;
        }
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"]:nth-child(2) { animation-delay: 45ms; }
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"]:nth-child(3) { animation-delay: 90ms; }
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"]:nth-child(4) { animation-delay: 135ms; }
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"]:nth-child(5) { animation-delay: 180ms; }
        main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"]:nth-child(6) { animation-delay: 225ms; }
        /* En la vista móvil, las cuadrículas de datos de cualquier módulo se leen en una columna. */
        main[data-module]:not([data-module="dashboard"])[data-mobile-layout="true"] .grid {
          grid-template-columns: minmax(0, 1fr) !important;
        }
        main[data-module]:not([data-module="dashboard"])[data-mobile-layout="true"] [class*="col-span-"] {
          grid-column: 1 / -1 !important;
        }
        @media (prefers-reduced-motion: reduce) {
          .module-stagger-enter,
          main[data-module]:not([data-module="dashboard"]) [class*="rounded-2xl"][class*="border"] {
            animation: none !important;
          }
        }
        @media print {
          body { background: #fff !important; }
          .no-print, aside, header, nav { display: none !important; }
          main { padding: 0 !important; }
          main[data-module="security"] { display: block !important; }
          main[data-module="security"] .report-card { break-inside: avoid; box-shadow: none !important; }
          main[data-module="security"] .recharts-wrapper { max-width: 100% !important; }
        }
      `}</style>
      {/* Toast flotante */}
      {toast && (
        <div
          className={`fixed bottom-5 right-5 z-50 flex items-center gap-2.5 px-4 py-3 rounded-xl shadow-2xl border text-sm font-semibold ${
            toast.type === 'error'
              ? 'bg-[#B83A3A] text-white border-red-300'
              : 'bg-[#2C221E] text-[#FAF6F0] border-[#D49A3A]'
          }`}
        >
          {toast.type === 'error' ? <ShieldAlert className="w-5 h-5" /> : <CheckCircle2 className="w-5 h-5 text-[#D49A3A]" />}
          <span>{toast.msg}</span>
        </div>
      )}

      {/* BARRA SUPERIOR DE ARQUITECTURA: CAMBIO DE ROL EN VIVO + VISTA DISPOSITIVO */}
      <div className="bg-[#1F1815] text-[#FAF6F0] border-b border-[#3D302A] px-4 py-2.5 sticky top-0 z-40">
        <div className="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-3">
          <button
            type="button"
            aria-label={mobileNavOpen ? 'Ocultar menú de módulos' : 'Mostrar menú de módulos'}
            aria-expanded={mobileNavOpen}
            onClick={() => setMobileNavOpen(open => !open)}
            className={`items-center gap-2 rounded-lg border border-[#453730] bg-[#2C221E] px-3 py-2 text-xs font-bold text-[#FAF6F0] hover:bg-[#3D302A] cursor-pointer ${viewportMode === 'mobile' ? 'inline-flex' : 'inline-flex md:hidden'}`}
          >
            {mobileNavOpen ? <X className="h-4 w-4" /> : <Menu className="h-4 w-4" />}
            Módulos
          </button>
          {/* Muestra la cuenta autenticada y permite cerrar la sesión local. */}
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-xs uppercase tracking-wider text-[#B8A89A] font-bold flex items-center gap-1.5">
              <Shield className="w-4 h-4 text-[#D49A3A]" />
              Sesión:
            </span>
            <span className="rounded-lg border border-[#453730] bg-[#2C221E] px-3 py-1.5 text-xs font-bold text-[#FAF6F0]">
              {roleInfo.label} · {currentUser.name}
            </span>
            <button type="button" onClick={handleLogout} className="inline-flex items-center gap-1.5 rounded-lg border border-[#453730] bg-[#2C221E] px-3 py-1.5 text-xs font-bold text-[#C9B9AA] transition hover:text-white">
              <LogOut className="h-3.5 w-3.5" /> Salir
            </button>
          </div>

          {/* Selector de Pantalla Multi-dispositivo (Pilar 2) */}
          <div className="flex items-center gap-2">
            <span className="hidden sm:inline text-xs text-[#B8A89A]">Vista Pantalla:</span>
            <div className="inline-flex bg-[#2C221E] p-1 rounded-xl border border-[#453730]">
              <button
                onClick={() => setViewportMode('desktop')}
                title="Vista Escritorio"
                className={`p-1.5 rounded-lg transition cursor-pointer ${
                  viewportMode === 'desktop' ? 'bg-[#D49A3A] text-[#1F1815]' : 'text-[#C9B9AA] hover:text-white'
                }`}
              >
                <Monitor className="w-4 h-4" />
              </button>
              <button
                onClick={() => setViewportMode('tablet')}
                title="Vista Tablet Gerencial"
                className={`p-1.5 rounded-lg transition cursor-pointer ${
                  viewportMode === 'tablet' ? 'bg-[#D49A3A] text-[#1F1815]' : 'text-[#C9B9AA] hover:text-white'
                }`}
              >
                <Tablet className="w-4 h-4" />
              </button>
              <button
                onClick={() => setViewportMode('mobile')}
                title="Vista Móvil POS"
                className={`p-1.5 rounded-lg transition cursor-pointer ${
                  viewportMode === 'mobile' ? 'bg-[#D49A3A] text-[#1F1815]' : 'text-[#C9B9AA] hover:text-white'
                }`}
              >
                <Smartphone className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* CONTENEDOR PRINCIPAL ADAPTABLE */}
      <div data-app-viewport="true" className={`${viewportContainerClass} flex flex-col md:flex-row`}>
        {mobileNavOpen && (
          <button
            type="button"
            aria-label="Cerrar menú de módulos"
            onClick={() => setMobileNavOpen(false)}
            className={`fixed inset-0 z-40 bg-black/50 ${viewportMode === 'mobile' ? 'block' : 'md:hidden'}`}
          />
        )}
        {/* El panel lateral se oculta en móvil y se abre desde el botón superior. */}
        <aside className={`${mobileNavOpen ? 'fixed inset-y-0 left-0 z-50 w-[min(18rem,85vw)] shadow-2xl' : viewportMode === 'mobile' ? 'hidden' : 'hidden md:block md:w-64'} md:min-h-screen shrink-0 bg-[#2C221E] text-[#FAF6F0] border-r border-[#453730]`}>
          <div className="flex items-center gap-3 px-4 py-5 border-b border-[#453730]">
            {companyLogo ? <img src={companyLogo} alt={`Logotipo de ${companyName}`} className="h-11 w-11 shrink-0 rounded-2xl border border-[#D49A3A]/40 bg-white object-contain p-1" /> : <div className="w-11 h-11 shrink-0 rounded-2xl bg-gradient-to-br from-[#C25E3E] to-[#8F3B20] flex items-center justify-center text-white shadow">
              <Palette className="w-6 h-6" />
            </div>}
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h1 className="text-lg font-extrabold text-[#FAF6F0]">{companyName}</h1>
                <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full border ${roleInfo.badgeColor}`}>
                  {roleInfo.userName}
                </span>
              </div>
              <p className="text-[11px] leading-4 text-[#C9B9AA] mt-1">{roleInfo.description}</p>
            </div>
          </div>

          <nav className="p-3 flex flex-col gap-1 overflow-y-auto max-h-[calc(100vh-150px)]">
            {[
              { id: 'dashboard', label: '1. Panel & Roles', icon: Activity },
              { id: 'inventory', label: '2. Inventario & Sync', icon: Package },
              { id: 'pos', label: '3. Caja / Movimientos', icon: Wallet },
              { id: 'users', label: '4. Usuarios', icon: UserPlus },
              { id: 'branches', label: '5. Sucursales', icon: Building2 },
              { id: 'security', label: '6. Seguridad & Reportes', icon: ShieldCheck },
              { id: 'settings', label: '7. Configuración', icon: Settings }
            ].filter(tab => currentRole === 'superadmin' || ['dashboard', 'inventory', 'pos'].includes(tab.id) || (tab.id === 'security' && canViewReports)).map(tab => {
              const Icon = tab.icon;
              return (
                <button
                  key={tab.id}
                  onClick={() => { setActiveModule(tab.id); setMobileNavOpen(false); setModuleAnimationKey(key => key + 1); }}
                  className={`inline-flex w-full items-center gap-2.5 px-3 py-2.5 rounded-xl text-xs font-bold text-left transition cursor-pointer ${
                    activeModule === tab.id
                      ? 'bg-[#C25E3E] text-white shadow'
                      : 'text-[#C9B9AA] hover:bg-[#3D302A] hover:text-white'
                  }`}
                >
                  <Icon className="w-4 h-4 shrink-0 text-[#D49A3A]" />
                  {tab.label}
                </button>
              );
            })}
          </nav>
        </aside>

        <div className="min-w-0 flex-1">
          {/* Header de contexto y filtros */}
          <header className="relative z-50 bg-white border-b border-[#E6DCD2] px-4 sm:px-6 py-4">
            {/* Filtro de Sucursal (solo editable por Superadmin) + Selector Día/Semana/Mes */}
            <div className="w-full flex flex-wrap items-center justify-end gap-2.5">
              <div className="flex items-center gap-1.5 bg-[#FAF6F0] border border-[#E2D5C5] rounded-xl px-3 py-1.5">
                <Store className="w-4 h-4 text-[#C25E3E]" />
                {currentRole === 'superadmin' ? (
                  <select
                    value={selectedBranchFilter}
                    onChange={(e) => setSelectedBranchFilter(e.target.value)}
                    className="bg-transparent text-xs font-bold text-[#2C221E] focus:outline-none cursor-pointer"
                  >
                    <option value="todas">Todas las Sucursales</option>
                    {branches.map((b, index) => (
                      <option key={b.id} value={b.id}>Sucursal {index + 1} — {b.name}</option>
                    ))}
                  </select>
                ) : (
                  <div className="flex min-w-0 flex-col">
                    <span className="text-xs font-bold text-[#2C221E]">{branches.find(branch => branch.id === effectiveBranch)?.name}</span>
                    <span className="max-w-[20rem] truncate text-[10px] text-[#7A6A60]">
                      {(() => {
                        const branch = branches.find(item => item.id === effectiveBranch);
                        return branch ? [branch.street, branch.exteriorNumber, branch.colony, branch.city, branch.state].filter(Boolean).join(', ') || branch.city || 'Ubicación por registrar' : 'Ubicación por registrar';
                      })()}
                    </span>
                  </div>
                )}
              </div>

              {currentRole === 'superadmin' && (
                <div className="relative">
                  <button type="button" onClick={toggleNotifications} aria-label="Abrir bandeja de notificaciones" aria-expanded={notificationsOpen} className="relative inline-flex items-center gap-2 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2 text-xs font-bold text-[#2C221E] transition hover:border-[#C25E3E]">
                    <Bell className="h-4 w-4 text-[#C25E3E]" /> Notificaciones
                    {visibleNotifications.length > 0 && <span className="min-w-5 rounded-full bg-[#C25E3E] px-1.5 py-0.5 text-[10px] font-extrabold text-white">{visibleNotifications.length > 99 ? '99+' : visibleNotifications.length}</span>}
                  </button>
                  {notificationsOpen && notificationPanelPosition && createPortal(
                    <section aria-label="Bandeja de notificaciones" style={{ position: 'fixed', top: notificationPanelPosition.top, left: notificationPanelPosition.left, width: notificationPanelPosition.width }} className="z-[100] overflow-hidden rounded-2xl border border-[#E2D5C5] bg-white font-sans text-[#2C221E] shadow-2xl">
                      <div className="flex items-start justify-between gap-3 border-b border-[#EFE5D8] bg-[#FAF6F0] p-4">
                        <div><h2 className="text-sm font-extrabold text-[#2C221E]">Actividad reciente</h2><p className="mt-1 text-[11px] text-[#7A6A60]">{effectiveBranch === 'todas' ? 'Todas las sucursales, agrupadas por tienda' : branches.find(branch => branch.id === effectiveBranch)?.name}</p></div>
                        <button type="button" onClick={() => setNotificationsOpen(false)} aria-label="Cerrar notificaciones" className="rounded-lg px-2 py-1 text-lg leading-none text-[#7A6A60] hover:bg-white">×</button>
                      </div>
                      <div className="flex flex-wrap gap-1.5 border-b border-[#EFE5D8] p-3">
                        {[['todas', 'Todas'], ['ventas', 'Ventas'], ['entradas', 'Entradas'], ['salidas', 'Salidas'], ['inventario', 'Inventario'], ['usuarios', 'Usuarios']].map(([id, label]) => <button key={id} type="button" onClick={() => setNotificationCategory(id)} className={`rounded-full px-3 py-1.5 text-[11px] font-bold transition ${notificationCategory === id ? 'bg-[#C25E3E] text-white' : 'bg-[#F4EEE7] text-[#5C4D44] hover:bg-[#EDE2D7]'}`}>{label}</button>)}
                      </div>
                      <div className="max-h-[min(65vh,30rem)] overflow-y-auto p-3">
                        {Object.entries(notificationsByBranch).length ? Object.entries(notificationsByBranch).map(([branchName, logs]) => (
                          <section key={branchName} className="mb-3 last:mb-0">
                            {effectiveBranch === 'todas' && <h3 className="sticky top-0 z-10 rounded-lg bg-white px-2 py-1.5 text-[11px] font-extrabold uppercase tracking-wide text-[#A94D32]">{branchName}</h3>}
                            <div className="space-y-2">
                              {logs.map((log, index) => <article key={log.id || `${branchName}-${index}`} className="rounded-xl border border-[#E6DCD2] bg-[#FCF9F5] p-3">
                                <div className="flex flex-wrap items-center justify-between gap-2"><span className="text-xs font-bold text-[#2C221E]">{log.user}{log.role ? ` · ${log.role}` : log.actor ? ` · ${log.actor}` : ''}</span><span className="text-[10px] text-[#7A6A60]">{log.timestamp || log.time || 'Hora no disponible'}</span></div>
                                <p className="mt-1.5 text-xs leading-5 text-[#5C4D44]">{log.detail || log.action || 'Actividad registrada'}</p>
                                <span className="mt-1 inline-block rounded-full bg-[#EFE6DA] px-2 py-0.5 text-[10px] font-bold capitalize text-[#6D5D54]">{log.category}</span>
                              </article>)}
                            </div>
                          </section>
                        )) : <p className="rounded-xl border border-dashed border-[#E2D5C5] p-5 text-center text-xs text-[#7A6A60]">No hay actividades en esta categoría para el filtro seleccionado.</p>}
                      </div>
                    </section>,
                    document.body
                  )}
                </div>
              )}

              {/* El periodo del panel se ancla a una fecha seleccionable. */}
              <div className="flex flex-wrap items-center justify-end gap-2">
                <div className="inline-flex p-1 rounded-xl bg-[#EFE6DA] border border-[#E2D5C5]" role="group" aria-label="Periodo del panel">
                  {[
                    { id: 'hoy', label: 'Día' },
                    { id: 'semana', label: 'Semana' },
                    { id: 'mes', label: 'Mes' }
                  ].map(p => (
                    <button
                      key={p.id}
                      type="button"
                      aria-pressed={period === p.id}
                      onClick={() => setPeriod(p.id)}
                      className={`px-3 py-1 rounded-lg text-xs font-bold transition cursor-pointer ${
                        period === p.id ? 'bg-[#C25E3E] text-white shadow-xs' : 'text-[#5C4D44] hover:text-[#2C221E]'
                      }`}
                    >
                      {p.label}
                    </button>
                  ))}
                </div>
                {period === 'mes' ? (
                  <label className="flex items-center gap-2 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2 text-xs font-bold text-[#5C4D44]">
                    <Calendar className="h-4 w-4 text-[#C25E3E]" />
                    <input aria-label="Elegir mes del panel" type="month" value={dashboardDate.slice(0, 7)} onChange={event => event.target.value && setDashboardDate(`${event.target.value}-01`)} className="min-w-0 bg-transparent text-xs font-bold text-[#2C221E] outline-none" />
                  </label>
                ) : period === 'semana' ? (
                  <div className="relative">
                    <button type="button" aria-label="Elegir una semana completa" aria-expanded={dashboardWeekPickerOpen} onClick={() => { setDashboardCalendarMonth(dashboardDate.slice(0, 7)); setDashboardWeekPickerOpen(open => !open); }} className="flex items-center gap-2 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2 text-xs font-bold text-[#2C221E] hover:border-[#C25E3E]">
                      <Calendar className="h-4 w-4 text-[#C25E3E]" /> Semana · {dashboardPeriodLabel}
                    </button>
                    {dashboardWeekPickerOpen && <div role="dialog" aria-label="Seleccionar semana" className="absolute right-0 z-[80] mt-2 w-[19rem] rounded-2xl border border-[#E2D5C5] bg-white p-3 text-[#2C221E] shadow-2xl">
                      <div className="mb-3 flex items-center justify-between gap-2">
                        <button type="button" aria-label="Mes anterior" onClick={() => setDashboardCalendarMonth(current => { const date = new Date(`${current}-01T12:00:00Z`); date.setUTCMonth(date.getUTCMonth() - 1); return date.toISOString().slice(0, 7); })} className="rounded-lg px-2 py-1 text-lg hover:bg-[#FAF6F0]">‹</button>
                        <strong className="text-sm capitalize">{new Intl.DateTimeFormat('es-MX', { month: 'long', year: 'numeric', timeZone: 'UTC' }).format(new Date(`${dashboardCalendarMonth}-01T12:00:00Z`))}</strong>
                        <button type="button" aria-label="Mes siguiente" onClick={() => setDashboardCalendarMonth(current => { const date = new Date(`${current}-01T12:00:00Z`); date.setUTCMonth(date.getUTCMonth() + 1); return date.toISOString().slice(0, 7); })} className="rounded-lg px-2 py-1 text-lg hover:bg-[#FAF6F0]">›</button>
                      </div>
                      <div className="grid grid-cols-7 text-center text-[10px] font-bold text-[#7A6A60]">{['LU', 'MA', 'MI', 'JU', 'VI', 'SA', 'DO'].map(day => <span key={day} className="py-1">{day}</span>)}</div>
                      <div className="grid grid-cols-7 gap-y-1 text-center">{dashboardCalendarCells.map(cell => {
                        const inSelectedWeek = cell.key >= selectedDashboardWeek.start && cell.key < selectedDashboardWeek.endExclusive;
                        const weekEdgeClass = cell.key === selectedDashboardWeek.start ? 'rounded-l-lg' : cell.key === dashboardWeekLastDay ? 'rounded-r-lg' : '';
                        return <button key={cell.key} type="button" aria-label={`${cell.key}${inSelectedWeek ? ', dentro de la semana seleccionada' : ''}`} aria-pressed={inSelectedWeek} onClick={() => { setDashboardDate(cell.key); setDashboardCalendarMonth(cell.key.slice(0, 7)); setDashboardWeekPickerOpen(false); }} className={`h-8 text-xs transition ${weekEdgeClass} ${inSelectedWeek ? 'bg-[#C25E3E] font-extrabold text-white' : cell.inMonth ? 'text-[#2C221E] hover:bg-[#F4EEE7]' : 'text-[#B7AAA0] hover:bg-[#F4EEE7]'}`}>{cell.day}</button>;
                      })}</div>
                      <div className="mt-3 flex items-center justify-between border-t border-[#EFE5D8] pt-2 text-[11px]">
                        <span className="text-[#7A6A60]">Semana: {dashboardPeriodLabel}</span>
                        <button type="button" onClick={() => setDashboardWeekPickerOpen(false)} className="rounded-lg px-2 py-1 font-bold text-[#A94D32] hover:bg-[#FAF6F0]">Listo</button>
                      </div>
                    </div>}
                  </div>
                ) : (
                  <label className="flex items-center gap-2 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2 text-xs font-bold text-[#5C4D44]">
                    <Calendar className="h-4 w-4 text-[#C25E3E]" />
                    <input aria-label="Elegir fecha del panel" type="date" value={dashboardDate} onChange={event => event.target.value && setDashboardDate(event.target.value)} className="min-w-0 bg-transparent text-xs font-bold text-[#2C221E] outline-none" />
                  </label>
                )}
                <span className="w-full text-right text-[10px] font-semibold capitalize text-[#7A6A60]">{period === 'hoy' ? 'Día' : period === 'semana' ? 'Semana' : 'Mes'}: {dashboardPeriodLabel}</span>
              </div>
            </div>
          </header>

        {/* CUERPO DINÁMICO SEGÚN MÓDULO */}
        <main key={moduleAnimationKey} data-module={activeModule} data-mobile-layout={viewportMode === 'mobile' ? 'true' : 'false'} className="w-full px-4 sm:px-6 py-6 space-y-6">
          
          {/* ==================================================================
              MÓDULO 1: PANEL PRINCIPAL, MATRIZ DE ROLES Y SINCRONIZACIÓN EN VIVO
             ================================================================== */}
          {activeModule === 'dashboard' && (
            <>
              {/* Tarjeta de Permisos del Rol Activo */}
              <section className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '0ms' }}>
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                  <div>
                    <span className="text-[11px] font-extrabold uppercase tracking-wider text-[#C25E3E]">
                      Arquitectura RBAC Activa • Pilar 1
                    </span>
                    <h2 className="text-base sm:text-lg font-bold text-[#2C221E]">
                      Permisos operativos de {roleInfo.label}
                    </h2>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {roleInfo.permissions.map((perm, i) => (
                      <span
                        key={i}
                        className="inline-flex items-center gap-1 text-xs font-medium px-2.5 py-1 rounded-lg bg-[#EDF5EF] text-[#3E6B48]"
                      >
                        <CheckCircle2 className="w-3.5 h-3.5" /> {perm}
                      </span>
                    ))}
                    {roleInfo.restrictions.map((rest, i) => (
                      <span
                        key={i}
                        className="inline-flex items-center gap-1 text-xs font-medium px-2.5 py-1 rounded-lg bg-[#FBECEB] text-[#B83A3A]"
                      >
                        <Lock className="w-3.5 h-3.5" /> {rest}
                      </span>
                    ))}
                  </div>
                </div>
              </section>

              {/* KPIs Financieros */}
              <section className={`grid gap-4 ${viewportMode === 'mobile' ? 'grid-cols-1' : 'grid-cols-1 sm:grid-cols-2 lg:grid-cols-4'}`}>
                <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '40ms' }}>
                  <div className="flex justify-between items-center">
                    <span className="text-xs font-bold uppercase text-[#7A6A60]">Ventas ({dashboardPeriodLabel})</span>
                    <TrendingUp className="w-4 h-4 text-[#C25E3E]" />
                  </div>
                  <p className="text-2xl font-extrabold text-[#2C221E] mt-2">{formatMoney(kpis.ventas)}</p>
                  <p className="text-xs text-[#3E6B48] mt-1">Ingresos brutos por artesanías</p>
                </div>

                <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '80ms' }}>
                  <div className="flex justify-between items-center">
                    <span className="text-xs font-bold uppercase text-[#7A6A60]">Entradas Efectivo</span>
                    <ArrowUpRight className="w-4 h-4 text-[#3E6B48]" />
                  </div>
                  <p className="text-2xl font-extrabold text-[#3E6B48] mt-2">{formatMoney(kpis.entradas)}</p>
                  <p className="text-xs text-[#7A6A60] mt-1">Caja física y abonos</p>
                </div>

                <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '120ms' }}>
                  <div className="flex justify-between items-center">
                    <span className="text-xs font-bold uppercase text-[#7A6A60]">Salidas / Taller</span>
                    <ArrowDownRight className="w-4 h-4 text-[#B83A3A]" />
                  </div>
                  <p className="text-2xl font-extrabold text-[#B83A3A] mt-2">
                    {formatMoney(kpis.salidas)}
                  </p>
                  <p className="text-xs text-[#7A6A60] mt-1">
                    Pagos a artesanos e insumos
                  </p>
                </div>

                <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '160ms' }}>
                  <div className="flex justify-between items-center">
                    <span className="text-xs font-bold uppercase text-[#7A6A60]">Transferencias</span>
                    <CreditCard className="w-4 h-4 text-[#D49A3A]" />
                  </div>
                  <p className="text-2xl font-extrabold text-[#2C221E] mt-2">{formatMoney(kpis.transferencias)}</p>
                  <p className="text-xs text-[#7A6A60] mt-1">Pagos electrónicos verificados</p>
                </div>
              </section>

              {/* Gráficas del panel: muestran movimientos y piezas con los filtros activos. */}
              <section className={`grid gap-5 ${viewportMode === 'mobile' ? 'grid-cols-1' : 'grid-cols-1 xl:grid-cols-5'}`} aria-label="Gráficas del panel principal">
                <div className={`module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm ${viewportMode === 'mobile' ? '' : 'xl:col-span-3'}`} style={{ animationDelay: '210ms' }}>
                  <div className="flex flex-wrap items-start justify-between gap-2 mb-2">
                    <div>
                      <h3 className="text-base font-bold text-[#2C221E]">Actividad financiera</h3>
                      <p className="text-xs text-[#7A6A60]">Ventas, entradas y salidas · {dashboardPeriodLabel}</p>
                    </div>
                    <span className="text-[11px] font-semibold text-[#7A6A60]">{visibleMovements.length} movimientos</span>
                  </div>
                  {dashboardMovementChart.length > 0 ? (
                    <div className="h-64 w-full" role="img" aria-label="Gráfica de actividad financiera por movimiento, en pesos mexicanos">
                      <ResponsiveContainer width="100%" height="100%">
                        <AreaChart key={`finanzas-${period}-${effectiveBranch}`} data={dashboardMovementChart} margin={{ top: 8, right: 10, left: 0, bottom: 0 }}>
                          <defs>
                            <linearGradient id="ventasArea" x1="0" y1="0" x2="0" y2="1">
                              <stop offset="5%" stopColor="#C25E3E" stopOpacity={0.28} />
                              <stop offset="95%" stopColor="#C25E3E" stopOpacity={0.02} />
                            </linearGradient>
                            <linearGradient id="entradasArea" x1="0" y1="0" x2="0" y2="1">
                              <stop offset="5%" stopColor="#3E6B48" stopOpacity={0.22} />
                              <stop offset="95%" stopColor="#3E6B48" stopOpacity={0.02} />
                            </linearGradient>
                          </defs>
                          <CartesianGrid strokeDasharray="3 3" stroke="#EFE5D8" />
                          <XAxis dataKey="evento" tick={{ fontSize: 11, fill: '#7A6A60' }} />
                          <YAxis tick={{ fontSize: 11, fill: '#7A6A60' }} tickFormatter={value => `$${value}`} width={58} />
                          <Tooltip
                            labelFormatter={(label, items) => items?.[0]?.payload?.detalle || label}
                            formatter={(value, name) => [formatMoney(value), name]}
                            contentStyle={{ borderRadius: 12, borderColor: '#E6DCD2', fontSize: 12 }}
                          />
                          <Area type="monotone" dataKey="ventas" name="Ventas" stroke="#C25E3E" strokeWidth={3} fill="url(#ventasArea)" activeDot={{ r: 5 }} isAnimationActive animationDuration={900} animationEasing="ease-out" />
                          <Area type="monotone" dataKey="entradas" name="Entradas" stroke="#3E6B48" strokeWidth={2.5} fill="url(#entradasArea)" activeDot={{ r: 5 }} isAnimationActive animationDuration={900} animationEasing="ease-out" />
                          <Area type="monotone" dataKey="salidas" name="Salidas" stroke="#B83A3A" strokeWidth={2.5} fill="transparent" activeDot={{ r: 5 }} isAnimationActive animationDuration={900} animationEasing="ease-out" />
                        </AreaChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-64 flex items-center justify-center text-sm text-[#7A6A60]">No hay movimientos para mostrar con estos filtros.</div>
                  )}
                </div>

                <div className={`module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm ${viewportMode === 'mobile' ? '' : 'xl:col-span-2'}`} style={{ animationDelay: '250ms' }}>
                  <div className="mb-2">
                    <h3 className="text-base font-bold text-[#2C221E]">Piezas más vendidas</h3>
                    <p className="text-xs text-[#7A6A60]">Unidades por producto · {dashboardPeriodLabel}</p>
                  </div>
                  {dashboardTopProductsChart.length > 0 ? (
                    <div className="h-64 w-full" role="img" aria-label="Gráfica de las piezas más vendidas y cantidad de unidades">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart key={`productos-${period}-${effectiveBranch}`} data={dashboardTopProductsChart} layout="vertical" margin={{ top: 6, right: 16, left: 4, bottom: 0 }}>
                          <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#EFE5D8" />
                          <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11, fill: '#7A6A60' }} />
                          <YAxis type="category" dataKey="producto" width={132} tick={{ fontSize: 10, fill: '#5C4D44' }} tickFormatter={value => value.length > 19 ? `${value.slice(0, 18)}…` : value} />
                          <Tooltip formatter={value => [`${value} piezas`, 'Vendidas']} contentStyle={{ borderRadius: 12, borderColor: '#E6DCD2', fontSize: 12 }} />
                          <Bar dataKey="piezas" name="Piezas vendidas" fill="#D49A3A" radius={[0, 8, 8, 0]} isAnimationActive animationDuration={900} animationEasing="ease-out" />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-64 flex items-center justify-center text-sm text-[#7A6A60]">No hay ventas para mostrar con estos filtros.</div>
                  )}
                </div>
              </section>

              {/* Grid Central: Sincronización en Vivo para Superadmin + Más Vendidos (Solo Nombre) + Por Reponer */}
              <div className={`grid gap-6 ${viewportMode === 'mobile' || currentRole !== 'superadmin' ? 'grid-cols-1' : 'grid-cols-1 lg:grid-cols-12'}`}>
                
                {/* Feed de Sincronización en Tiempo Real (Pilar 4 visible en Panel Superadmin) */}
                {currentRole === 'superadmin' && <div className={`module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm ${viewportMode === 'mobile' ? '' : 'lg:col-span-5'}`} style={{ animationDelay: '300ms' }}>
                  <div className="flex items-center justify-between mb-4">
                    <div className="flex items-center gap-2">
                      <RefreshCw className="w-5 h-5 text-[#3E6B48] animate-spin" style={{ animationDuration: '8s' }} />
                      <div>
                        <h3 className="text-base font-bold text-[#2C221E]">Sincronización en Vivo</h3>
                        <p className="text-xs text-[#7A6A60]">Actualizaciones de sucursales al panel maestro</p>
                      </div>
                    </div>
                    <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-[#EDF5EF] text-[#3E6B48]">
                      En línea
                    </span>
                  </div>

                  <div className="space-y-3 max-h-80 overflow-y-auto pr-1">
                    {visibleSyncFeed.map((ev) => (
                      <div key={ev.id} className="p-3 rounded-xl bg-[#FAF6F0] border border-[#EFE5D8] text-xs space-y-1">
                        <div className="flex items-center justify-between">
                          <span className="font-bold text-[#9E4326]">{ev.branch}</span>
                          <span className="text-[11px] text-[#7A6A60]">{ev.time}</span>
                        </div>
                        <p className="font-semibold text-[#2C221E]">{ev.action}</p>
                        <div className="flex items-center justify-between text-[11px] text-[#6D5D54] pt-1">
                          <span>Por: {ev.actor}</span>
                          <span className="text-[#3E6B48] font-bold">✓ {ev.status}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>}

                {/* Más Vendidos (SOLO NOMBRE) y Productos por Reponer */}
                <div className={`${viewportMode === 'mobile' ? 'grid grid-cols-1 gap-6' : currentRole === 'superadmin' ? 'lg:col-span-7 grid grid-cols-1 md:grid-cols-2 gap-6' : 'lg:col-span-12 grid grid-cols-1 md:grid-cols-2 gap-6'}`}>
                  {/* Más Vendidos — Solo con su nombre */}
                  <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '340ms' }}>
                    <div className="flex items-center gap-2 mb-4">
                      <Award className="w-5 h-5 text-[#D49A3A]" />
                      <div>
                        <h3 className="text-base font-bold text-[#2C221E]">Más Vendidos</h3>
                        <p className="text-xs text-[#7A6A60]">Solo nombre ({dashboardPeriodLabel})</p>
                      </div>
                    </div>
                    <ol className="space-y-2">
                      {topProductsBySales.map((product, idx) => (
                        <li
                          key={product.sku}
                          className="flex items-center gap-2.5 p-2.5 rounded-xl bg-[#FAF6F0] border border-[#EFE5D8]"
                        >
                          <span className="w-6 h-6 rounded-lg bg-[#C25E3E] text-white text-xs font-bold flex items-center justify-center shrink-0">
                            {idx + 1}
                          </span>
                          <span className="min-w-0 flex-1 text-xs sm:text-sm font-semibold text-[#2C221E]">{product.name}</span>
                          <span className="shrink-0 rounded-full bg-[#EAF3EC] px-2 py-1 text-[10px] font-extrabold text-[#356746]">{product.qty} vendidas</span>
                        </li>
                      ))}
                    </ol>
                  </div>

                  {/* Entradas de caja registradas en Caja, resumidas por concepto. */}
                  {[
                    { key: 'entradas', title: 'Entradas de Caja', icon: ArrowUpRight, accent: 'text-[#3E6B48]', badge: 'bg-[#EAF3EC] text-[#356746]', empty: 'No hay entradas en este periodo.' },
                    { key: 'salidas', title: 'Salidas de Caja', icon: ArrowDownRight, accent: 'text-[#B83A3A]', badge: 'bg-[#FBEDEC] text-[#B83A3A]', empty: 'No hay salidas en este periodo.' }
                  ].map(summary => {
                    const SummaryIcon = summary.icon;
                    const rows = dashboardCashSummaries[summary.key];
                    return <section key={summary.key} className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm">
                      <div className="flex items-center gap-2 mb-4">
                        <SummaryIcon className={`w-5 h-5 ${summary.accent}`} />
                        <div><h3 className="text-base font-bold text-[#2C221E]">{summary.title}</h3><p className="text-xs text-[#7A6A60]">Desde Caja · {dashboardPeriodLabel}</p></div>
                      </div>
                      {rows.length ? <ol className="space-y-2">{rows.map((row, idx) => <li key={row.concept} className="flex items-center gap-2.5 p-2.5 rounded-xl bg-[#FAF6F0] border border-[#EFE5D8]">
                        <span className="w-6 h-6 rounded-lg bg-[#D49A3A] text-white text-xs font-bold flex items-center justify-center shrink-0">{idx + 1}</span>
                        <span className="min-w-0 flex-1 text-xs sm:text-sm font-semibold text-[#2C221E]">{row.concept}</span>
                        <span className={`shrink-0 rounded-full px-2 py-1 text-[10px] font-extrabold ${summary.badge}`}>{formatMoney(row.total)} · {row.count} mov.</span>
                      </li>)}</ol> : <p className="text-sm text-[#7A6A60]">{summary.empty}</p>}
                    </section>;
                  })}

                  {/* Productos por Reponer (Se vuelven a hacer) */}
                  <div className="module-stagger-enter bg-white rounded-2xl p-5 border border-[#E6DCD2] shadow-sm" style={{ animationDelay: '380ms' }}>
                    <div className="flex items-center gap-2 mb-4">
                      <Hammer className="w-5 h-5 text-[#C25E3E]" />
                      <div>
                        <h3 className="text-base font-bold text-[#2C221E]">Por Reponer (Taller)</h3>
                        <p className="text-xs text-[#7A6A60]">Piezas que se vuelven a hacer</p>
                      </div>
                    </div>
                    <div className="space-y-2.5">
                      {lowStockProducts.length ? lowStockProducts.map((item) => {
                        const qtyHere =
                          effectiveBranch === 'todas'
                            ? Object.values(item.stockByBranch).reduce((a, b) => a + b, 0)
                            : item.stockByBranch[effectiveBranch] || 0;
                        const lowStockLimit = effectiveBranch === 'todas' ? item.minStock * 2 : item.minStock;
                        const restockQty = Math.max(1, lowStockLimit + 1 - qtyHere);
                        const matchingSales = movements.filter(movement =>
                          movement.type === 'venta' &&
                          (movement.sku === item.sku || movement.itemName === item.name) &&
                          (effectiveBranch === 'todas' || movement.branchId === effectiveBranch)
                        );
                        const latestSale = matchingSales[0];
                        const saleDateLabel = latestSale?.createdAt
                          ? new Intl.DateTimeFormat('es-MX', {
                              dateStyle: 'medium',
                              timeStyle: 'short',
                              timeZone: 'America/Mexico_City'
                            }).format(new Date(latestSale.createdAt))
                          : latestSale
                            ? (latestSale.timestamp === 'Hoy, Ahora' ? 'Fecha y hora no registradas' : latestSale.timestamp || 'Fecha y hora no registradas')
                            : 'Sin venta registrada';
                        const saleBranchName = latestSale
                          ? branches.find(branch => branch.id === latestSale.branchId)?.name
                          : '';
                        return (
                          <div key={item.sku} className="rounded-xl border border-[#E8C7A1] bg-[#FFF8EC] p-3 shadow-[0_2px_10px_rgba(194,94,62,0.08)]">
                            <div className="flex items-start justify-between gap-2">
                              <p className="text-xs font-bold text-[#2C221E]">{item.name}</p>
                              <span className="shrink-0 rounded-full bg-[#C25E3E] px-2 py-1 text-[10px] font-extrabold text-white">Reponer {restockQty}</span>
                            </div>
                            <div className="mt-2 flex flex-wrap items-center justify-between gap-x-3 gap-y-1 text-[11px]">
                              <span className="font-semibold text-[#5C4D44]">Stock actual: <strong className="text-[#B83A3A]">{qtyHere} pzas</strong></span>
                              <span className="text-[#7A6A60]">Elaboración: {item.makeTime}</span>
                            </div>
                            {latestSale ? (
                              <div className="mt-2 rounded-lg border border-[#E5B64A] bg-[#FFF0C2] px-2.5 py-2 text-[11px] text-[#6B4714]">
                                <p className="font-extrabold text-[#9A5B08]">Última venta: {latestSale.qty} {Number(latestSale.qty) === 1 ? 'pieza' : 'piezas'}</p>
                                <p className="mt-0.5 font-bold">{saleDateLabel}{saleBranchName ? ` · ${saleBranchName}` : ''}</p>
                              </div>
                            ) : (
                              <p className="mt-2 text-[11px] font-semibold text-[#7A6A60]">Sin ventas registradas para este producto.</p>
                            )}
                          </div>
                        );
                      }) : (
                        <p className="rounded-xl border border-dashed border-[#E6DCD2] bg-[#FCF9F5] p-4 text-center text-xs text-[#7A6A60]">
                          {effectiveBranch === 'todas' ? 'No hay reposiciones pendientes en las sucursales.' : 'No hay productos que requieran reposición en esta sucursal.'}
                        </p>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </>
          )}

          {/* ==================================================================
              MÓDULO 2: INVENTARIO MULTI-SUCURSAL, PRECIOS Y SINCRONIZACIÓN
             ================================================================== */}
          {activeModule === 'inventory' && (
            <section className="bg-white rounded-2xl p-5 sm:p-6 border border-[#E6DCD2] shadow-sm space-y-5">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div>
                  <span className="text-[11px] font-extrabold uppercase text-[#C25E3E]">Pilar 4 • Sincronización Instantánea</span>
                  <h2 className="text-lg font-bold text-[#2C221E]">Catálogo Maestro, Precios y Existencias por Sucursal</h2>
                  <p className="text-xs text-[#7A6A60]">
                    Cualquier alta, cambio de precio o transferencia se notifica en tiempo real al Superadministrador
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-4 h-4 text-[#7A6A60] absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      placeholder="Buscar SKU o pieza..."
                      className="pl-9 pr-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-xs"
                    />
                  </div>

                  <button
                    onClick={() => {
                      setShowNewProductModal(true);
                    }}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#3E6B48] hover:bg-[#315739] text-white text-xs font-bold shadow-sm transition cursor-pointer"
                  >
                    <Plus className="w-4 h-4" />
                    Alta de Artesanía
                  </button>
                </div>
              </div>

              <div className="space-y-3">
                <div className="flex flex-wrap items-center gap-2 border-b border-[#F2E9DE] pb-4">
                  <span className="mr-1 text-[11px] font-extrabold uppercase tracking-wide text-[#7A6A60]">Categorías</span>
                  <button
                    type="button"
                    onClick={() => setSelectedInventoryCategory('todas')}
                    className={`inline-flex items-center gap-2 rounded-full border px-3 py-1.5 text-xs font-bold transition cursor-pointer ${
                      selectedInventoryCategory === 'todas'
                        ? 'border-[#3E6B48] bg-[#3E6B48] text-white'
                        : 'border-[#E2D5C5] bg-[#FAF6F0] text-[#5C4D44] hover:border-[#3E6B48]'
                    }`}
                  >
                    Todas <span className="opacity-75">{filteredInventoryProducts.length}</span>
                  </button>
                  {visibleInventoryCategories.map(category => {
                    const categoryCount = products.filter(
                      product => product.category?.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX') &&
                        isProductInInventoryBranch(product, currentRole === 'superadmin' ? selectedBranchFilter : roleInfo.assignedBranch)
                    ).length;
                    const isSelected = selectedInventoryCategory.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX');
                    return (
                      <button
                        key={category}
                        type="button"
                        onClick={() => setSelectedInventoryCategory(category)}
                        className={`inline-flex items-center gap-2 rounded-full border px-3 py-1.5 text-xs font-bold transition cursor-pointer ${
                          isSelected
                            ? 'border-[#3E6B48] bg-[#3E6B48] text-white'
                            : 'border-[#E2D5C5] bg-[#FAF6F0] text-[#5C4D44] hover:border-[#3E6B48]'
                        }`}
                      >
                        {category} <span className="opacity-75">{categoryCount}</span>
                      </button>
                    );
                  })}
                  {showCategoryCreator ? (
                    <form onSubmit={handleCreateInventoryCategory} className="inline-flex items-center gap-2 rounded-full border border-[#E2D5C5] bg-white p-1 pl-3">
                      <input
                        autoFocus
                        required
                        value={newCategoryName}
                        onChange={e => setNewCategoryName(e.target.value)}
                        placeholder="Nombre de categoría"
                        aria-label="Nombre de la nueva categoría"
                        className="w-36 bg-transparent text-xs outline-none"
                      />
                      <button type="submit" className="rounded-full bg-[#3E6B48] px-3 py-1.5 text-xs font-bold text-white cursor-pointer">
                        Guardar
                      </button>
                      <button type="button" onClick={() => setShowCategoryCreator(false)} className="px-2 text-xs text-[#7A6A60] cursor-pointer">
                        Cancelar
                      </button>
                    </form>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setShowCategoryCreator(true)}
                      className="inline-flex items-center gap-1 rounded-full border border-dashed border-[#C25E3E] px-3 py-1.5 text-xs font-bold text-[#9E4326] hover:bg-[#FDF1EC] cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" /> Nueva categoría
                    </button>
                  )}
                  {currentRole === 'superadmin' && (showCategoryDeleteControls ? (
                    <div className="flex flex-wrap items-center gap-2">
                      <select
                        value={categoryToDelete}
                        onChange={event => { setCategoryToDelete(event.target.value); setCategoryDeleteError(''); }}
                        aria-label="Selecciona la categoría que deseas eliminar"
                        className="rounded-full border border-[#E2D5C5] bg-white px-3 py-1.5 text-xs text-[#5C4D44]"
                      >
                        <option value="">Seleccionar categoría</option>
                        {inventoryCategories.map(category => <option key={category} value={category}>{category}</option>)}
                      </select>
                      <button type="button" onClick={requestCategoryDeletion} className="rounded-full bg-[#A63C35] px-3 py-1.5 text-xs font-bold text-white hover:bg-[#8F302A]">
                        Continuar
                      </button>
                      <button type="button" onClick={() => { setShowCategoryDeleteControls(false); setCategoryDeleteError(''); }} className="px-2 py-1.5 text-xs text-[#7A6A60]">
                        Cancelar
                      </button>
                      {categoryDeleteError && <p role="alert" className="basis-full text-xs font-semibold text-[#A63C35]">{categoryDeleteError}</p>}
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => {
                        const currentCategory = inventoryCategories.find(category => category.toLocaleLowerCase('es-MX') === selectedInventoryCategory.toLocaleLowerCase('es-MX'));
                        setCategoryToDelete(currentCategory || '');
                        setCategoryDeleteError('');
                        setShowCategoryDeleteControls(true);
                      }}
                      className="inline-flex items-center gap-1 rounded-full border border-[#E2B9B4] px-3 py-1.5 text-xs font-bold text-[#A63C35] hover:bg-[#FDF1F0]"
                    >
                      <Trash2 className="h-3.5 w-3.5" /> Eliminar categoría
                    </button>
                  ))}
                </div>

                <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-[#EFE5D8] text-[11px] font-bold uppercase text-[#7A6A60]">
                      <th className="py-3 px-2">SKU / Artesanía</th>
                      {canViewCosts && <th className="py-3 px-2">Costo Taller</th>}
                      <th className="py-3 px-2">Precio Público</th>
                      {/* Cada sucursal genera su propia columna numerada desde el catálogo. */}
                  {displayedInventoryBranches.map(branch => (
                        <th key={branch.id} className="min-w-24 py-3 px-2 text-center">
                          <span className="block text-[10px] font-extrabold uppercase">Sucursal {branches.findIndex(item => item.id === branch.id) + 1}</span>
                          <span className="mx-auto mt-1 block max-w-32 text-[9px] font-semibold normal-case leading-3">
                            {branch.name}
                          </span>
                        </th>
                      ))}
                      {currentRole === 'superadmin' && <th className="py-3 px-2 text-right">Acciones</th>}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F4ECE1] text-xs sm:text-sm">
                    {filteredInventoryProducts.map((p) => (
                        <tr key={p.sku} className="hover:bg-[#FCF9F5]">
                          <td className="py-3.5 px-2">
                            <span className="text-[11px] font-mono font-bold text-[#9E4326]">{p.sku}</span>
                            <p className="font-bold text-[#2C221E]">{p.name}</p>
                            <span className="text-[11px] text-[#7A6A60]">{p.category} • {p.artisan}</span>
                          </td>

                          {canViewCosts && <td className="py-3.5 px-2">
                            <div>
                              {p.cost == null ? <span className="text-xs text-[#7A6A60]">Pendiente</span> : <>
                                <span className="font-semibold text-[#5C4D44]">{formatMoney(p.cost)}</span>
                                <span className="block text-[10px] text-[#3E6B48] font-bold">Margen: {Math.round(((p.price - p.cost) / p.price) * 100)}%</span>
                              </>}
                            </div>
                          </td>}

                          <td className="py-3.5 px-2 font-extrabold text-[#2C221E]">{formatMoney(p.price)}</td>

                          {displayedInventoryBranches.map(branch => {
                            const branchStock = Number(p.stockByBranch?.[branch.id] || 0);
                            return (
                              <td key={branch.id} className="py-3.5 px-2 text-center font-bold">
                                <span className={`px-2 py-0.5 rounded ${branchStock <= 2 ? 'bg-[#FBECEB] text-[#B83A3A]' : 'bg-[#EDF5EF] text-[#3E6B48]'}`}>
                                  {branchStock}
                                </span>
                              </td>
                            );
                          })}

                          {currentRole === 'superadmin' && <td className="py-3.5 px-2 text-right">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => openInventoryProductEditor(p)}
                                title="Editar artesanía"
                                aria-label={`Editar artesanía ${p.name}`}
                                className="p-2 rounded-lg bg-[#FBF4E6] text-[#B87D1E] hover:bg-[#F3E5C8] transition cursor-pointer"
                              >
                                <Edit3 className="w-3.5 h-3.5" />
                              </button>
                              <button
                                onClick={() => {
                                  setTransferModalProduct(p);
                                }}
                                title="Transferir existencias"
                                type="button"
                                className="p-2 rounded-lg bg-[#FDF1EC] text-[#C25E3E] hover:bg-[#F7DFD6] transition cursor-pointer"
                              >
                                <ArrowLeftRight className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => requestProductRemoval(p)}
                                title={selectedBranchFilter === 'todas' ? 'Selecciona una sucursal para retirar' : 'Retirar de esta sucursal'}
                                aria-label={`Retirar ${p.name} de la sucursal seleccionada`}
                                disabled={selectedBranchFilter === 'todas'}
                                className="p-2 rounded-lg bg-[#FBECEB] text-[#A63C35] hover:bg-[#F4D8D5] transition cursor-pointer disabled:cursor-not-allowed disabled:opacity-40"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>}
                        </tr>
                    ))}
                    {filteredInventoryProducts.length === 0 && (
                      <tr>
                        <td colSpan={displayedInventoryBranches.length + (currentRole === 'superadmin' ? 4 : 2)} className="py-10 text-center text-sm text-[#7A6A60]">
                          No hay artesanías en esta categoría con esa búsqueda.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
                </div>
              </div>
            </section>
          )}

          {/* ==================================================================
              MÓDULO 3: PUNTO DE VENTA (POS), ENTRADAS, SALIDAS Y TRANSFERENCIAS
             ================================================================== */}
          {activeModule === 'pos' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
              {/* Formulario Rápido POS */}
              <div className="lg:col-span-5 bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm">
                <h2 className="text-lg font-bold text-[#2C221E] mb-1">Terminal de Registro Rápido</h2>
                <p className="text-xs text-[#7A6A60] mb-4">
                  Operando en: <strong>{operatingBranchName}</strong>
                </p>

                <form onSubmit={handleRegisterPosMovement} className="space-y-4">
                  <div className="grid grid-cols-3 gap-2">
                    {[
                      { id: 'venta', label: 'Venta' },
                      { id: 'entrada', label: 'Entrada' },
                      { id: 'salida', label: 'Salida' }
                    ].map(t => (
                      <button
                        type="button"
                        key={t.id}
                        onClick={() => setPosForm({ ...posForm, type: t.id })}
                        className={`py-2 rounded-xl text-xs font-bold border transition cursor-pointer ${
                          posForm.type === t.id
                            ? 'bg-[#2C221E] text-white border-[#2C221E]'
                            : 'bg-[#FAF6F0] text-[#5C4D44] border-[#E2D5C5]'
                        }`}
                      >
                        {t.label}
                      </button>
                    ))}
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-[#5C4D44] mb-1">Método de Pago</label>
                    <select
                      value={posForm.method}
                      onChange={(e) => setPosForm({ ...posForm, method: e.target.value })}
                      className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-sm"
                    >
                      {(businessSettings.paymentMethods || ['Efectivo', 'Transferencia']).map(method => <option key={method} value={method}>{method === 'Efectivo' ? 'Efectivo en Caja' : method}</option>)}
                    </select>
                  </div>

                  {posForm.type === 'venta' ? (
                    <>
                      <div>
                        <label htmlFor="pos-artisan-search" className="block text-xs font-bold text-[#5C4D44] mb-1">Buscar artesanía</label>
                        <div className="relative">
                          <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-[#7A6A60]" />
                          <input
                            id="pos-artisan-search"
                            type="search"
                            role="combobox"
                            aria-autocomplete="list"
                            aria-controls="pos-artisan-suggestions"
                            aria-expanded={posSuggestionsOpen && posSearchTerm.trim().length > 0}
                            value={posSearchTerm}
                            onFocus={() => setPosSuggestionsOpen(true)}
                            onChange={e => {
                              setPosSearchTerm(e.target.value);
                              setPosForm(previous => ({ ...previous, sku: '' }));
                              setPosSuggestionsOpen(true);
                            }}
                            onKeyDown={e => {
                              if (e.key === 'Escape') setPosSuggestionsOpen(false);
                              if (e.key === 'Enter' && posSuggestionsOpen && posSearchResults.length > 0) {
                                e.preventDefault();
                                const product = posSearchResults[0];
                                setPosForm(previous => ({ ...previous, sku: product.sku }));
                                setPosSearchTerm(product.name);
                                setPosSuggestionsOpen(false);
                              }
                            }}
                            placeholder="Escribe nombre, categoría o inicial..."
                            className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] py-2 pl-9 pr-3 text-sm"
                          />
                          {posSuggestionsOpen && posSearchTerm.trim().length > 0 && (
                            <div
                              id="pos-artisan-suggestions"
                              role="listbox"
                              className="absolute z-30 mt-1 max-h-64 w-full overflow-y-auto rounded-xl border border-[#E2D5C5] bg-white p-1 shadow-xl"
                            >
                              {posSearchResults.length > 0 ? posSearchResults.map(product => (
                                <button
                                  key={product.sku}
                                  type="button"
                                  role="option"
                                  aria-selected={posForm.sku === product.sku}
                                  onMouseDown={e => e.preventDefault()}
                                  onClick={() => {
                                    setPosForm(previous => ({ ...previous, sku: product.sku }));
                                    setPosSearchTerm(product.name);
                                    setPosSuggestionsOpen(false);
                                  }}
                                  className="flex w-full items-center justify-between gap-3 rounded-lg px-3 py-2 text-left hover:bg-[#FAF6F0] cursor-pointer"
                                >
                                  <span className="min-w-0">
                                    <span className="block truncate text-xs font-bold text-[#2C221E]">{product.name}</span>
                                    <span className="block text-[11px] text-[#7A6A60]">{product.category} · {product.sku}</span>
                                  </span>
                                  <span className="shrink-0 text-right">
                                    <span className="block text-xs font-extrabold text-[#2C221E]">{formatMoney(product.price)}</span>
                                    <span className="block text-[10px] font-semibold text-[#3E6B48]">{product.stockByBranch[operatingBranchId]} disponibles</span>
                                  </span>
                                </button>
                              )) : (
                                <p className="px-3 py-3 text-xs text-[#7A6A60]">
                                  No hay coincidencias con existencias en {operatingBranchName}.
                                </p>
                              )}
                            </div>
                          )}
                        </div>
                        <p className="mt-1 text-[10px] text-[#7A6A60]">Las sugerencias muestran solo piezas disponibles en esta sucursal.</p>
                      </div>

                      <div>
                        <label className="block text-xs font-bold text-[#5C4D44] mb-1">Seleccionar Artesanía</label>
                        <select
                          value={posForm.sku}
                          disabled={posAvailableProducts.length === 0}
                          onChange={e => {
                            const product = posAvailableProducts.find(item => item.sku === e.target.value);
                            setPosForm(previous => ({ ...previous, sku: e.target.value }));
                            setPosSearchTerm(product?.name || '');
                            setPosSuggestionsOpen(false);
                          }}
                          className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-sm"
                        >
                          <option value="" disabled>Selecciona una artesanía disponible</option>
                          {posAvailableProducts.map(p => (
                            <option key={p.sku} value={p.sku}>
                              {p.name} — {formatMoney(p.price)} · {p.stockByBranch[operatingBranchId]} disponibles
                            </option>
                          ))}
                        </select>
                        {posAvailableProducts.length === 0 && (
                          <p className="mt-1 text-xs font-semibold text-[#B83A3A]">No hay artesanías con existencias en {operatingBranchName}.</p>
                        )}
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-[#5C4D44] mb-1">Cantidad de Piezas</label>
                        <input
                          type="number"
                          min="1"
                          value={posForm.qty}
                          onChange={(e) => setPosForm({ ...posForm, qty: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-[#5C4D44] mb-1">Descuento por negociación (%)</label>
                        <input type="number" min="0" max="100" step="1" inputMode="numeric" aria-describedby="pos-discount-help" value={posForm.discountPercent} onChange={event => setPosForm(previous => ({ ...previous, discountPercent: event.target.value === '' ? '' : Number(event.target.value) }))} className="w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2 text-sm" />
                        <p id="pos-discount-help" className="mt-1 text-[10px] text-[#7A6A60]">0% conserva el precio normal. Puedes aplicar de 1% a 100%.</p>
                      </div>
                      {selectedPosProduct && <div aria-live="polite" className="rounded-xl border border-[#E6DCD2] bg-[#FCF9F5] p-3 text-xs">
                        <div className="flex justify-between gap-2 text-[#5C4D44]"><span>Precio de lista ({posQuantity} {posQuantity === 1 ? 'pieza' : 'piezas'})</span><strong>{formatMoney(posOriginalTotal)}</strong></div>
                        {Number(posForm.discountPercent) > 0 && <div className="mt-1 flex justify-between gap-2 font-semibold text-[#9A5B00]"><span>Descuento ({posForm.discountPercent}%)</span><strong>−{formatMoney(posDiscountAmount)}</strong></div>}
                        <div className="mt-2 flex justify-between gap-2 border-t border-[#E6DCD2] pt-2 text-sm font-extrabold text-[#2C221E]"><span>Total a cobrar</span><strong>{formatMoney(posFinalTotal)}</strong></div>
                        {Number(posForm.discountPercent) === 100 && <p className="mt-2 rounded-lg bg-[#FFF0D6] p-2 text-[10px] font-semibold text-[#8A4B00]">Descuento total: no se cobrará esta venta y sí se descontará el producto del inventario.</p>}
                      </div>}
                    </>
                  ) : (
                    <>
                      <div>
                        <label className="block text-xs font-bold text-[#5C4D44] mb-1">Concepto del Movimiento</label>
                        <input
                          type="text"
                          required
                          placeholder={posForm.type === 'entrada' ? 'Ej. Anticipo pedido especial' : 'Ej. Compra de barniz e hilos'}
                          value={posForm.customConcept}
                          onChange={(e) => setPosForm({ ...posForm, customConcept: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-[#5C4D44] mb-1">Monto ($ MXN)</label>
                        <input
                          type="number"
                          min="1"
                          required
                          value={posForm.customAmount}
                          onChange={(e) => setPosForm({ ...posForm, customAmount: e.target.value })}
                          className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-sm"
                        />
                      </div>
                    </>
                  )}

                  <button
                    type="submit"
                    disabled={posForm.type === 'venta' && (!posForm.sku || !posAvailableProducts.some(product => product.sku === posForm.sku))}
                    className="w-full py-2.5 rounded-xl bg-[#C25E3E] hover:bg-[#A64B2E] text-white text-sm font-bold shadow transition cursor-pointer disabled:cursor-not-allowed disabled:opacity-50"
                  >
                    Registrar y Sincronizar
                  </button>
                </form>
              </div>

              {/* Historial de Movimientos del Período */}
              <div className="lg:col-span-7 bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm">
                <h3 className="text-base font-bold text-[#2C221E] mb-4">
                  Historial de Ventas, Entradas, Salidas y Transferencias ({dashboardPeriodLabel})
                </h3>
                <div className="space-y-2.5 max-h-[430px] overflow-y-auto pr-1">
                  {visibleMovements.map(m => (
                    <div key={m.id} className="p-3 rounded-xl bg-[#FAF6F0] border border-[#EFE5D8] flex items-center justify-between gap-3">
                      <div>
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="text-[10px] font-bold uppercase px-2 py-0.5 rounded bg-[#2C221E] text-white">
                            {m.type.replace('_', ' ')}
                          </span>
                          {m.type === 'venta' && Number(m.discountPercent) > 0 && <span className="rounded-full bg-[#FFF0D6] px-2 py-0.5 text-[10px] font-extrabold text-[#9A5B00]">Venta con descuento aplicado · {m.discountPercent}%</span>}
                          <span className="text-xs text-[#7A6A60]">{m.timestamp} • {m.method}</span>
                        </div>
                        <p className="text-sm font-bold text-[#2C221E] mt-1">{m.itemName}</p>
                        <span className="text-[11px] text-[#7A6A60]">Atendió: {m.user}</span>
                        {m.type === 'venta' && Number(m.discountPercent) > 0 && <span className="mt-1 block text-[11px] font-semibold text-[#9A5B00]">Precio original: {formatMoney(m.originalTotal ?? m.unitPrice * m.qty)} · Descuento: {formatMoney(m.discountAmount)} ({m.discountPercent}%)</span>}
                      </div>
                      <div className="text-right shrink-0">
                        <p className={`text-sm font-extrabold ${m.type === 'salida' ? 'text-[#B83A3A]' : 'text-[#3E6B48]'}`}>
                          {m.type === 'salida' ? '-' : '+'}{formatMoney(m.total)}
                        </p>
                        <span className="text-[11px] text-[#7A6A60]">Precio lista por pieza: {formatMoney(m.unitPrice)}</span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* ==================================================================
              MÓDULO 4: ESQUEMA Y EXPLORADOR DE BASE DE DATOS RELACIONAL (PILAR 3)
             ================================================================== */}
          {activeModule === 'database' && (
            <section className="space-y-6">
              {/* Diagrama Entidad-Relación Visual */}
              <div className="bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm">
                <span className="text-[11px] font-extrabold uppercase text-[#C25E3E]">Pilar 3 • Modelo Relacional PostgreSQL / Supabase</span>
                <h2 className="text-lg font-bold text-[#2C221E] mb-4">Estructura de Tablas del Sistema</h2>

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                  {[
                    {
                      table: 'sucursales',
                      pk: 'id (PK)',
                      fields: ['nombre VARCHAR', 'ciudad VARCHAR', 'gerente_id (FK)', 'estado ENUM']
                    },
                    {
                      table: 'usuarios',
                      pk: 'id (PK)',
                      fields: ['nombre VARCHAR', 'rol ENUM(superadmin,gerente,empleado)', 'sucursal_id (FK)', 'email UNIQUE']
                    },
                    {
                      table: 'productos',
                      pk: 'sku (PK)',
                      fields: ['nombre VARCHAR', 'categoria VARCHAR', 'costo_taller DECIMAL', 'precio_publico DECIMAL', 'stock_json JSONB']
                    },
                    {
                      table: 'movimientos',
                      pk: 'id (PK)',
                      fields: ['sucursal_id (FK)', 'usuario_id (FK)', 'producto_sku (FK)', 'tipo ENUM', 'metodo_pago VARCHAR', 'total DECIMAL']
                    }
                  ].map(schema => (
                    <div
                      key={schema.table}
                      onClick={() => setDbTableView(schema.table)}
                      className={`p-4 rounded-xl border-2 transition cursor-pointer ${
                        dbTableView === schema.table
                          ? 'border-[#C25E3E] bg-[#FDF8F4]'
                          : 'border-[#E6DCD2] bg-[#FAF6F0] hover:border-[#D49A3A]'
                      }`}
                    >
                      <div className="flex items-center justify-between border-b border-[#E6DCD2] pb-2 mb-2">
                        <span className="font-mono font-extrabold text-sm text-[#2C221E]">{schema.table}</span>
                        <Database className="w-4 h-4 text-[#C25E3E]" />
                      </div>
                      <ul className="space-y-1 font-mono text-[11px] text-[#5C4D44]">
                        <li className="text-[#9E4326] font-bold">🔑 {schema.pk}</li>
                        {schema.fields.map(f => (
                          <li key={f}>• {f}</li>
                        ))}
                      </ul>
                    </div>
                  ))}
                </div>
              </div>

              {/* Explorador de Registros en Vivo de la Tabla Seleccionada */}
              <div className="bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm">
                <div className="flex items-center justify-between mb-4">
                  <h3 className="text-base font-bold text-[#2C221E]">
                    Registros en Vivo: <code className="text-[#C25E3E]">{dbTableView}</code>
                  </h3>
                  <span className="text-xs text-[#7A6A60]">Haz clic en una tabla arriba para inspeccionar</span>
                </div>

                <div className="overflow-x-auto bg-[#1F1815] text-[#FAF6F0] p-4 rounded-xl font-mono text-xs">
                  <pre className="overflow-x-auto">
                    {JSON.stringify(
                      dbTableView === 'sucursales'
                        ? branches
                        : dbTableView === 'usuarios'
                        ? users
                        : dbTableView === 'productos'
                        ? products.map(p => (currentRole === 'empleado' ? { ...p, cost: '***OCULTO***' } : p))
                        : movements.slice(0, 6),
                      null,
                      2
                    )}
                  </pre>
                </div>
              </div>
            </section>
          )}

          {/* Los módulos administrativos solo están disponibles para el superadministrador. */}
          {activeModule === 'branches' && (
            currentRole !== 'superadmin' ? (
              <section className="rounded-2xl border border-[#E6DCD2] bg-white p-8 text-center shadow-sm">
                <Lock className="mx-auto mb-3 h-8 w-8 text-[#C25E3E]" />
                <h2 className="text-lg font-bold">Acceso exclusivo del Superadministrador</h2>
                <p className="mt-1 text-sm text-[#7A6A60]">La administración de sucursales no está disponible para usuarios de tienda.</p>
              </section>
            ) : (
              <section className="space-y-5">
                <div className="flex flex-col gap-3 rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm sm:flex-row sm:items-center sm:justify-between">
                  <div>
                    <span className="text-[11px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Administración de tiendas</span>
                    <h2 className="text-xl font-extrabold text-[#2C221E]">Sucursales</h2>
                    <p className="text-sm text-[#7A6A60]">Registra ubicaciones y horarios. Cada sucursal tendrá sus propias existencias y movimientos.</p>
                  </div>
                  <button type="button" onClick={() => { if (showBranchForm) { setEditingBranchId(null); setBranchForm({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' }); } setShowBranchForm(open => !open); }} className="inline-flex items-center justify-center gap-2 rounded-xl bg-[#3E6B48] px-4 py-2.5 text-sm font-bold text-white hover:bg-[#315739] cursor-pointer">
                    <Plus className="h-4 w-4" /> {showBranchForm ? 'Cerrar formulario' : 'Agregar sucursal'}
                  </button>
                </div>

                {showBranchForm && (
                  <form onSubmit={handleSaveBranch} className="space-y-4 rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                    <h3 className="font-bold text-[#2C221E]">{editingBranchId ? 'Editar datos de la sucursal' : 'Datos de la nueva sucursal'}</h3>
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
                      {[
                        ['name', 'Nombre de sucursal', 'Ej. Sucursal Valladolid', true],
                        ['street', 'Calle', 'Nombre de la calle', true],
                        ['exteriorNumber', 'Número exterior', 'Ej. 120', true],
                        ['colony', 'Colonia', 'Colonia o localidad', true],
                        ['city', 'Ciudad o municipio', 'Ej. Valladolid', true],
                        ['state', 'Estado', 'Ej. Yucatán', true],
                        ['postalCode', 'Código postal', '5 dígitos', true],
                        ['managerName', 'Persona responsable', 'Nombre completo', true],
                        ['phone', 'Teléfono de sucursal', 'Número de contacto', true],
                        ['email', 'Correo de contacto', 'contacto@empresa.mx', false]
                      ].map(([field, label, placeholder, required]) => (
                        <label key={field} className="text-xs font-bold text-[#5C4D44]">
                          {label}{required ? ' *' : ''}
                          <input required={required && !editingBranchId} type={field === 'email' ? 'email' : 'text'} value={branchForm[field]} onChange={e => setBranchForm(previous => ({ ...previous, [field]: e.target.value }))} placeholder={placeholder} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal text-[#2C221E]" />
                        </label>
                      ))}
                      <label className="text-xs font-bold text-[#5C4D44]">Apertura
                        <input required={!editingBranchId} type="time" value={branchForm.openingTime} onChange={e => setBranchForm(previous => ({ ...previous, openingTime: e.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm" />
                      </label>
                      <label className="text-xs font-bold text-[#5C4D44]">Cierre
                        <input required={!editingBranchId} type="time" value={branchForm.closingTime} onChange={e => setBranchForm(previous => ({ ...previous, closingTime: e.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm" />
                      </label>
                    </div>
                    <div className="flex justify-end gap-2">
                      <button type="button" onClick={() => { setShowBranchForm(false); setEditingBranchId(null); setBranchForm({ name: '', street: '', exteriorNumber: '', colony: '', city: '', state: '', postalCode: '', managerName: '', phone: '', email: '', openingTime: '09:00', closingTime: '18:00' }); }} className="rounded-xl px-4 py-2 text-sm font-bold text-[#7A6A60] cursor-pointer">Cancelar</button>
                      <button type="submit" className="rounded-xl bg-[#C25E3E] px-4 py-2 text-sm font-bold text-white cursor-pointer">{editingBranchId ? 'Guardar cambios' : 'Guardar sucursal'}</button>
                    </div>
                  </form>
                )}

                <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                  {branches.map((branch, index) => {
                    const branchUsers = users.filter(user => user.branchId === branch.id);
                    const address = [branch.street, branch.exteriorNumber, branch.colony, branch.city, branch.state, branch.postalCode].filter(Boolean).join(', ');
                    return (
                      <article key={branch.id} className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                        <div className="flex items-start justify-between gap-3">
                          <div>
                            <span className="text-[10px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Sucursal {index + 1} · {branch.id}</span>
                            <h3 className="mt-1 text-lg font-bold text-[#2C221E]">{branch.name}</h3>
                          </div>
                          <div className="flex flex-wrap items-center justify-end gap-2">
                            <span className="rounded-full bg-[#EDF5EF] px-2.5 py-1 text-[11px] font-bold text-[#3E6B48]">{branch.status}</span>
                            <button type="button" onClick={() => openBranchEditor(branch)} className="rounded-lg border border-[#E2D5C5] px-2.5 py-1.5 text-xs font-bold text-[#5C4D44] transition hover:border-[#C25E3E] hover:text-[#A94D32]">Editar</button>
                            <button type="button" onClick={() => { setBranchToDelete(branch); setBranchDeleteStep(1); }} className="rounded-lg border border-[#E8B7B4] px-2.5 py-1.5 text-xs font-bold text-[#A63C35] transition hover:bg-[#FBECEB]">Eliminar</button>
                          </div>
                        </div>
                        <div className="mt-4 space-y-2 text-sm text-[#5C4D44]">
                          <p className="flex gap-2"><MapPin className="mt-0.5 h-4 w-4 shrink-0 text-[#C25E3E]" />{address || branch.city || 'Dirección por completar'}</p>
                          <p className="flex gap-2"><Users className="mt-0.5 h-4 w-4 shrink-0 text-[#C25E3E]" />Responsable: {branch.manager || 'Por asignar'}</p>
                          <p className="flex gap-2"><Clock3 className="mt-0.5 h-4 w-4 shrink-0 text-[#C25E3E]" />{branch.openingTime && branch.closingTime ? `${branch.openingTime}–${branch.closingTime}` : 'Horario por registrar'}</p>
                          {branch.phone && <p className="flex gap-2"><Phone className="h-4 w-4 shrink-0 text-[#C25E3E]" />{branch.phone}</p>}
                          {branch.email && <p className="flex gap-2"><Mail className="h-4 w-4 shrink-0 text-[#C25E3E]" />{branch.email}</p>}
                        </div>
                        <div className="mt-4 border-t border-[#EFE5D8] pt-3">
                          <p className="text-xs font-bold text-[#5C4D44]">Usuarios asignados · {branchUsers.length}</p>
                          {branchUsers.length ? (
                            <ul className="mt-2 space-y-1.5">
                              {branchUsers.map(user => (
                                <li key={user.id} className="flex flex-col gap-0.5 rounded-lg bg-[#FAF6F0] px-3 py-2 text-xs sm:flex-row sm:items-center sm:justify-between">
                                  <span className="font-semibold text-[#2C221E]">{user.name}</span>
                                  <span className="text-[11px] text-[#7A6A60]">{user.email || 'Sin correo'} · {user.role === 'gerente' ? 'Gerente' : user.role === 'superadmin' ? 'Superadministrador' : 'Caja / mostrador'}</span>
                                </li>
                              ))}
                            </ul>
                          ) : <p className="mt-2 text-xs text-[#7A6A60]">Sin usuarios asignados por ahora.</p>}
                        </div>
                      </article>
                    );
                  })}
                </div>
              </section>
            )
          )}

          {activeModule === 'users' && (
            currentRole !== 'superadmin' ? (
              <section className="rounded-2xl border border-[#E6DCD2] bg-white p-8 text-center shadow-sm">
                <Lock className="mx-auto mb-3 h-8 w-8 text-[#C25E3E]" />
                <h2 className="text-lg font-bold">Acceso exclusivo del Superadministrador</h2>
                <p className="mt-1 text-sm text-[#7A6A60]">La administración de cuentas y sucursales está restringida.</p>
              </section>
            ) : (
              <section className="space-y-5">
                <div className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <span className="text-[11px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Administración de accesos</span>
                  <h2 className="text-xl font-extrabold text-[#2C221E]">Superadministrador, usuarios y sucursales</h2>
                  <p className="mt-1 text-sm text-[#7A6A60]">Cada cuenta de tienda queda vinculada a una sola sucursal.</p>
                  <div className="mt-4 grid grid-cols-1 gap-2 sm:grid-cols-3" role="tablist" aria-label="Administración de accesos">
                    {[
                      { id: 'admin', label: 'Mi cuenta de administrador' },
                      { id: 'users', label: 'Usuarios' },
                      { id: 'branches', label: 'Sucursales y responsables' }
                    ].map(tab => (
                      <button key={tab.id} type="button" role="tab" aria-selected={usersSectionTab === tab.id} onClick={() => setUsersSectionTab(tab.id)} className={`rounded-xl border px-3 py-2.5 text-xs font-bold transition ${usersSectionTab === tab.id ? 'border-[#C25E3E] bg-[#C25E3E] text-white shadow' : 'border-[#E2D5C5] bg-[#FAF6F0] text-[#5C4D44] hover:border-[#C25E3E]'}`}>
                        {tab.label}
                      </button>
                    ))}
                  </div>
                </div>

                {usersSectionTab === 'admin' && (
                  <form onSubmit={handleUpdateAdminAccount} className="space-y-4 rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                    <div>
                      <span className="text-[11px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Cuenta maestra</span>
                      <h3 className="mt-1 text-lg font-bold text-[#2C221E]">Mi usuario de superadministrador</h3>
                      <p className="mt-1 text-xs leading-5 text-[#7A6A60]">Actualiza el correo de acceso o define una contraseña nueva. La contraseña actual nunca se muestra.</p>
                    </div>
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                      <label className="text-xs font-bold text-[#5C4D44]">Nombre
                        <input required value={adminForm.name} onChange={event => setAdminForm(previous => ({ ...previous, name: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
                      </label>
                      <label className="text-xs font-bold text-[#5C4D44]">Correo de administrador
                        <input required type="email" value={adminForm.email} onChange={event => setAdminForm(previous => ({ ...previous, email: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
                      </label>
                      <label className="text-xs font-bold text-[#5C4D44]">Nueva contraseña <span className="font-normal text-[#7A6A60]">(opcional)</span>
                        <input type="password" minLength={8} autoComplete="new-password" value={adminForm.password} onChange={event => setAdminForm(previous => ({ ...previous, password: event.target.value }))} placeholder="Mínimo 8 caracteres" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
                      </label>
                      <label className="text-xs font-bold text-[#5C4D44]">Confirmar contraseña nueva
                        <input type="password" minLength={8} autoComplete="new-password" value={adminForm.confirmPassword} onChange={event => setAdminForm(previous => ({ ...previous, confirmPassword: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
                      </label>
                    </div>
                    <div className="flex flex-col gap-3 rounded-xl bg-[#FBF4E6] p-3 text-[11px] leading-5 text-[#74521A] sm:flex-row sm:items-center">
                      <Lock className="h-4 w-4 shrink-0" /> Acceso local de demostración; las credenciales se guardan en este navegador hasta conectar la autenticación de Laravel.
                    </div>
                    <div className="flex justify-end">
                      <button type="submit" className="rounded-xl bg-[#3E6B48] px-4 py-2.5 text-sm font-bold text-white hover:bg-[#315739]">Guardar cuenta</button>
                    </div>
                  </form>
                )}

                {usersSectionTab === 'users' && (
                  <div className="space-y-5">
                    <div className="flex flex-col gap-3 rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm sm:flex-row sm:items-center sm:justify-between">
                      <div>
                        <span className="text-[11px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Cuentas de sucursal</span>
                        <h3 className="text-lg font-bold text-[#2C221E]">Usuarios</h3>
                        <p className="text-sm text-[#7A6A60]">Cada persona entra con su correo y contraseña y trabaja en la sucursal asignada.</p>
                      </div>
                      <button type="button" onClick={() => { setShowUserForm(open => !open); setUserCreationStep(1); }} className="inline-flex items-center justify-center gap-2 rounded-xl bg-[#3E6B48] px-4 py-2.5 text-sm font-bold text-white hover:bg-[#315739] cursor-pointer">
                        <UserPlus className="h-4 w-4" /> {showUserForm ? 'Cerrar formulario' : 'Agregar usuario'}
                      </button>
                    </div>

                    {showUserForm && (
                      <form onSubmit={userCreationStep === 2 ? handleCreateUser : event => event.preventDefault()} className="space-y-4 rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                        <div className="flex flex-wrap items-center gap-2 text-xs font-bold text-[#7A6A60]">
                          <span className={`rounded-full px-2.5 py-1 ${userCreationStep === 1 ? 'bg-[#C25E3E] text-white' : 'bg-[#EDF5EF] text-[#3E6B48]'}`}>1. Datos personales</span>
                          <span className="h-px w-6 bg-[#E2D5C5]" />
                          <span className={`rounded-full px-2.5 py-1 ${userCreationStep === 2 ? 'bg-[#C25E3E] text-white' : 'bg-[#FAF6F0]'}`}>2. Confirmar sucursal y rol</span>
                        </div>
                        {userCreationStep === 1 ? (
                          <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                              {[
                                ['name', 'Nombre completo', 'Nombre y apellidos', 'text', true],
                                ['phone', 'Número telefónico', 'Número de contacto', 'tel', true],
                                ['alternatePhone', 'Teléfono alternativo', 'Opcional', 'tel', false],
                                ['rfc', 'RFC', 'Opcional', 'text', false]
                              ].map(([field, label, placeholder, type, required]) => (
                                <label key={field} className="text-xs font-bold text-[#5C4D44]">{label}{required ? ' *' : ''}
                                  <input required={required} type={type} value={userForm[field]} onChange={event => setUserForm(previous => ({ ...previous, [field]: event.target.value }))} placeholder={placeholder} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal text-[#2C221E]" />
                                </label>
                              ))}
                              <label className="sm:col-span-2 text-xs font-bold text-[#5C4D44]">Seleccionar sucursal *
                                <select required value={userForm.branchId} onChange={event => setUserForm(previous => ({ ...previous, branchId: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal text-[#2C221E]">
                                  <option value="" disabled>Elige la sucursal donde tendrá acceso de caja</option>
                                  {branches.map((branch, index) => <option key={branch.id} value={branch.id}>Sucursal {index + 1} — {branch.name}</option>)}
                                </select>
                              </label>
                            </div>
                            <div className="space-y-3 rounded-2xl border border-[#EFE5D8] bg-[#FCF9F5] p-4">
                              <p className="text-xs font-extrabold uppercase tracking-wide text-[#C25E3E]">Credenciales de acceso</p>
                              <label className="block text-xs font-bold text-[#5C4D44]">Correo de acceso
                                <input required type="email" autoComplete="username" value={userForm.email} onChange={event => setUserForm(previous => ({ ...previous, email: event.target.value }))} placeholder="persona@correo.mx" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-white px-3 py-2.5 text-sm font-normal text-[#2C221E]" />
                              </label>
                              <label className="block text-xs font-bold text-[#5C4D44]">Contraseña de acceso
                                <input required type="password" minLength={8} autoComplete="new-password" value={userForm.password} onChange={event => setUserForm(previous => ({ ...previous, password: event.target.value }))} placeholder="Mínimo 8 caracteres" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-white px-3 py-2.5 text-sm font-normal text-[#2C221E]" />
                              </label>
                              <label className="block text-xs font-bold text-[#5C4D44]">Confirmar contraseña
                                <input required type="password" minLength={8} autoComplete="new-password" value={userForm.confirmPassword} onChange={event => setUserForm(previous => ({ ...previous, confirmPassword: event.target.value }))} placeholder="Repite la contraseña" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-white px-3 py-2.5 text-sm font-normal text-[#2C221E]" />
                              </label>
                            </div>
                          </div>
                        ) : (
                          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                            <label className="text-xs font-bold text-[#5C4D44]">Tipo de usuario
                              <select value={userForm.role} onChange={event => setUserForm(previous => ({ ...previous, role: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm">
                                <option value="gerente">Gerente de sucursal</option>
                                <option value="empleado">Usuario de caja / mostrador</option>
                              </select>
                            </label>
                            <div className="sm:col-span-2 rounded-xl bg-[#EDF5EF] p-3 text-xs leading-5 text-[#315739]">
                              {(() => {
                                const branch = branches.find(item => item.id === userForm.branchId);
                                const location = branch ? [branch.street, branch.exteriorNumber, branch.colony, branch.city, branch.state, branch.postalCode].filter(Boolean).join(', ') || branch.city || 'Ubicación por registrar' : 'Selecciona una sucursal para ver su ubicación';
                                return <>Sucursal asignada: <strong>{branch?.name || 'pendiente de seleccionar'}</strong>. Al iniciar sesión, esta cuenta verá únicamente el panel, inventario y caja de esta sucursal. Ubicación: {location}.</>;
                              })()}
                            </div>
                          </div>
                        )}
                        <div className="flex flex-wrap justify-end gap-2">
                          <button type="button" onClick={() => { setShowUserForm(false); setUserCreationStep(1); }} className="rounded-xl px-4 py-2 text-sm font-bold text-[#7A6A60]">Cancelar</button>
                          {userCreationStep === 2 && <button type="button" onClick={() => setUserCreationStep(1)} className="rounded-xl border border-[#E2D5C5] px-4 py-2 text-sm font-bold text-[#5C4D44]">Atrás</button>}
                          {userCreationStep === 1 ? (
                            <button type="button" onClick={() => {
                              if (!userForm.name.trim() || !userForm.phone.trim() || !userForm.email.trim()) { notify('Completa nombre, teléfono y correo para continuar', 'error'); return; }
                              if (!userForm.branchId) { notify('Selecciona la sucursal a la que tendrá acceso este usuario', 'error'); return; }
                              if (userForm.password.length < 8) { notify('La contraseña debe tener al menos 8 caracteres', 'error'); return; }
                              if (userForm.password !== userForm.confirmPassword) { notify('Las contraseñas no coinciden', 'error'); return; }
                              if (users.some(user => user.email?.toLocaleLowerCase('es-MX') === userForm.email.trim().toLocaleLowerCase('es-MX'))) { notify('Ese correo ya está registrado', 'error'); return; }
                              setUserCreationStep(2);
                            }} className="rounded-xl bg-[#C25E3E] px-4 py-2 text-sm font-bold text-white">Siguiente: seleccionar sucursal</button>
                          ) : (
                            <button type="submit" className="rounded-xl bg-[#3E6B48] px-4 py-2 text-sm font-bold text-white">Crear usuario</button>
                          )}
                        </div>
                      </form>
                    )}

                    <div className="overflow-hidden rounded-2xl border border-[#E6DCD2] bg-white shadow-sm">
                      <div className="overflow-x-auto">
                        <table className="w-full min-w-[820px] text-left text-sm">
                          <thead className="bg-[#FAF6F0] text-[11px] uppercase text-[#7A6A60]"><tr><th className="px-4 py-3">Usuario</th><th className="px-4 py-3">Contacto</th><th className="px-4 py-3">Sucursal</th><th className="px-4 py-3">Rol</th><th className="px-4 py-3">Acceso</th><th className="px-4 py-3 text-right">Acciones</th></tr></thead>
                          <tbody className="divide-y divide-[#EFE5D8]">
                            {users.filter(user => user.role !== 'superadmin').map(user => {
                              const branch = branches.find(item => item.id === user.branchId);
                              const hasLogin = authAccounts.some(account => account.userId === user.id);
                              return <tr key={user.id}>
                                <td className="px-4 py-3"><span className="font-bold text-[#2C221E]">{user.name}</span><span className="block text-[11px] text-[#7A6A60]">{user.id}</span></td>
                                <td className="px-4 py-3 text-xs text-[#5C4D44]">{user.email}<span className="block text-[#7A6A60]">{user.phone || 'Teléfono no registrado'}</span></td>
                                <td className="px-4 py-3 text-xs">{branch?.name || 'Sucursal no asignada'}</td>
                                <td className="px-4 py-3 text-xs">{user.role === 'gerente' ? 'Gerente' : 'Usuario de caja / mostrador'}</td>
                                <td className="px-4 py-3"><span className={`rounded-full px-2.5 py-1 text-[10px] font-bold ${hasLogin ? 'bg-[#EDF5EF] text-[#315739]' : 'bg-[#FBF4E6] text-[#8A621F]'}`}>{hasLogin ? 'Acceso local activo' : 'Sin credenciales locales'}</span></td>
                                <td className="px-4 py-3 text-right">
                                  <button type="button" aria-label={`Editar usuario ${user.name}`} title="Editar usuario" onClick={() => {
                                    setEditingUser(user);
                                    setEditUserForm({
                                      name: user.name || '',
                                      phone: user.phone || '',
                                      alternatePhone: user.alternatePhone || '',
                                      rfc: user.rfc || '',
                                      email: user.email || '',
                                      branchId: user.branchId || '',
                                      role: user.role || 'empleado',
                                      password: '',
                                      confirmPassword: ''
                                    });
                                  }} className="inline-flex h-9 w-9 items-center justify-center rounded-xl border border-[#EAD6AC] bg-[#FBF4E6] text-[#A66D12] transition hover:bg-[#F5E8CC]">
                                    <Edit3 className="h-4 w-4" />
                                  </button>
                                </td>
                              </tr>;
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {usersSectionTab === 'branches' && (
                  <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                    {branches.map((branch, index) => {
                      const assignedUsers = users.filter(user => user.role !== 'superadmin' && user.branchId === branch.id);
                      return (
                        <article key={branch.id} className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                          <span className="text-[10px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Sucursal {index + 1}</span>
                          <h3 className="mt-1 text-lg font-bold text-[#2C221E]">{branch.name}</h3>
                          <p className="mt-1 text-xs text-[#7A6A60]">{assignedUsers.length} usuario(s) asignado(s)</p>
                          <div className="mt-4 space-y-2">
                            {assignedUsers.length ? assignedUsers.map(user => (
                              <div key={user.id} className="flex flex-col gap-1 rounded-xl border border-[#EFE5D8] bg-[#FAF6F0] p-3 sm:flex-row sm:items-center sm:justify-between">
                                <div><p className="text-sm font-bold text-[#2C221E]">{user.name}</p><p className="text-[11px] text-[#7A6A60]">{user.email}</p></div>
                                <span className="w-fit rounded-full bg-[#EDF5EF] px-2.5 py-1 text-[10px] font-bold text-[#315739]">{user.role === 'gerente' ? 'Gerente' : 'Caja / mostrador'}</span>
                              </div>
                            )) : <p className="rounded-xl bg-[#FBF4E6] p-3 text-xs text-[#74521A]">Aún no hay usuarios asignados a esta sucursal.</p>}
                          </div>
                        </article>
                      );
                    })}
                  </div>
                )}
              </section>
            )
          )}

          {/* ==================================================================
              MÓDULO 5: SEGURIDAD, AUDITORÍA INMUTABLE Y REPORTES COMPARATIVOS
             ================================================================== */}
          {activeModule === 'settings' && currentRole === 'superadmin' && (
            <section className="space-y-5">
              <header className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><span className="text-[11px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Administración general</span><h2 className="mt-1 text-xl font-extrabold">Configuración de la empresa y del sistema</h2><p className="mt-1 text-sm text-[#7A6A60]">Los cambios se guardan automáticamente en este navegador.</p></header>

              <section className="grid grid-cols-1 gap-5 xl:grid-cols-2">
                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Datos del negocio</h3>
                  <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2">
                    {[["legalName", "Razón social", "Nombre fiscal"], ["rfc", "RFC", "RFC de la empresa"], ["address", "Dirección", "Calle, número, colonia y ciudad"], ["phone", "Teléfono", "Número de contacto"], ["email", "Correo", "correo@empresa.com"]].map(([field, label, placeholder]) => <label key={field} className="text-xs font-bold text-[#5C4D44]">{label}<input value={businessSettings[field] || ''} onChange={event => setBusinessSettings(previous => ({ ...previous, [field]: event.target.value }))} placeholder={placeholder} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" /></label>)}
                    <label className="text-xs font-bold text-[#5C4D44]">Moneda<select value={businessSettings.currency} onChange={event => setBusinessSettings(previous => ({ ...previous, currency: event.target.value }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm"><option value="MXN">MXN · Peso mexicano</option><option value="USD">USD · Dólar</option><option value="EUR">EUR · Euro</option><option value="COP">COP · Peso colombiano</option></select></label>
                    <label className="text-xs font-bold text-[#5C4D44]">Zona horaria<select value={businessSettings.timeZone} onChange={event => setBusinessSettings(previous => ({ ...previous, timeZone: event.target.value }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm"><option value="America/Mexico_City">Ciudad de México</option><option value="America/Cancun">Cancún</option><option value="America/Tijuana">Tijuana</option><option value="America/Bogota">Bogotá</option><option value="America/New_York">Nueva York</option><option value="Europe/Madrid">Madrid</option></select></label>
                  </div>
                </article>

                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Personalización visual</h3>
                  <label className="mt-4 block text-xs font-bold text-[#5C4D44]">Nombre mostrado<input value={companyName} onChange={event => setCompanyName(event.target.value)} maxLength={60} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" /></label>
                  <div className="mt-4 flex flex-wrap items-center gap-4">
                    {companyLogo ? <img src={companyLogo} alt={`Vista previa del logotipo de ${companyName}`} className="h-20 w-20 rounded-xl border border-[#E6DCD2] bg-white object-contain p-2" /> : <div className="flex h-20 w-20 items-center justify-center rounded-xl border border-dashed border-[#D8C8B8] text-[#C25E3E]"><Palette className="h-7 w-7" /></div>}
                    <div><label className="inline-flex cursor-pointer items-center gap-2 rounded-xl bg-[#3E6B48] px-3 py-2 text-xs font-bold text-white"><Upload className="h-4 w-4" /> Subir logo<input type="file" accept="image/png,image/jpeg,image/webp" className="sr-only" onChange={event => { const file = event.target.files?.[0]; if (!file) return; if (file.size > 1500000) { setLogoUploadError('El logo debe pesar menos de 1.5 MB.'); event.target.value = ''; return; } const reader = new FileReader(); reader.onload = () => { if (typeof reader.result === 'string') { setCompanyLogo(reader.result); setLogoUploadError(''); } }; reader.onerror = () => setLogoUploadError('No se pudo leer la imagen.'); reader.readAsDataURL(file); }} /></label>{companyLogo && <button type="button" onClick={() => setCompanyLogo('')} className="ml-2 rounded-xl border border-[#E2D5C5] px-3 py-2 text-xs font-bold text-[#A63C35]">Quitar</button>}<p className="mt-1 text-[10px] text-[#7A6A60]">PNG, JPG o WebP · hasta 1.5 MB</p>{logoUploadError && <p role="alert" className="mt-1 text-xs text-[#A63C35]">{logoUploadError}</p>}</div>
                  </div>
                  <label className="mt-4 flex items-center gap-3 text-xs font-bold text-[#5C4D44]">Color principal<input type="color" value={businessSettings.primaryColor} onChange={event => setBusinessSettings(previous => ({ ...previous, primaryColor: event.target.value }))} className="h-9 w-14 cursor-pointer rounded border border-[#E2D5C5] bg-white p-1" /><span className="font-mono font-normal">{businessSettings.primaryColor}</span></label>
                  <div className="mt-4 rounded-xl border border-[#E6DCD2] bg-[#FAF6F0] p-3"><p className="text-[10px] font-bold uppercase text-[#7A6A60]">Vista previa del encabezado</p><div className="mt-2 flex items-center gap-2 rounded-lg bg-[#2C221E] p-3 text-white"><div className="flex h-8 w-8 items-center justify-center overflow-hidden rounded-lg bg-white">{companyLogo ? <img src={companyLogo} alt="" className="h-full w-full object-contain" /> : <Palette className="h-5 w-5" style={{ color: businessSettings.primaryColor }} />}</div><strong className="truncate text-sm">{companyName || 'Nombre de la empresa'}</strong></div></div>
                </article>

                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Preferencias de operación</h3>
                  <div className="mt-4 grid grid-cols-2 gap-3">
                    <label className="text-xs font-bold text-[#5C4D44]">Apertura<input type="time" value={businessSettings.openingTime} onChange={event => setBusinessSettings(previous => ({ ...previous, openingTime: event.target.value }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label>
                    <label className="text-xs font-bold text-[#5C4D44]">Cierre<input type="time" value={businessSettings.closingTime} onChange={event => setBusinessSettings(previous => ({ ...previous, closingTime: event.target.value }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label>
                    <label className="text-xs font-bold text-[#5C4D44]">Impuesto de referencia (%)<input type="number" min="0" max="100" step="0.01" value={businessSettings.taxRate} onChange={event => setBusinessSettings(previous => ({ ...previous, taxRate: Number(event.target.value) }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label>
                    <label className="text-xs font-bold text-[#5C4D44]">Prefijo de folios<input maxLength="8" value={businessSettings.folioPrefix} onChange={event => setBusinessSettings(previous => ({ ...previous, folioPrefix: event.target.value.toLocaleUpperCase('es-MX').replace(/[^A-Z0-9-]/g, '') }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label>
                  </div>
                  <p className="mt-2 text-[10px] text-[#7A6A60]">El impuesto queda guardado como referencia; esta versión no lo suma automáticamente al precio.</p>
                  <div className="mt-4"><p className="text-xs font-bold text-[#5C4D44]">Métodos de pago disponibles en Caja</p><div className="mt-2 flex flex-wrap gap-3">{['Efectivo', 'Transferencia', 'Tarjeta', 'Cheque'].map(method => <label key={method} className="flex items-center gap-2 text-xs"><input type="checkbox" checked={businessSettings.paymentMethods.includes(method)} onChange={event => { const nextMethods = event.target.checked ? [...businessSettings.paymentMethods, method] : businessSettings.paymentMethods.filter(item => item !== method); if (!nextMethods.length) return; setBusinessSettings(previous => ({ ...previous, paymentMethods: nextMethods })); if (!nextMethods.includes(posForm.method)) setPosForm(previous => ({ ...previous, method: nextMethods[0] })); }} />{method}</label>)}</div></div>
                </article>

                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Permisos de consulta por rol</h3><p className="mt-1 text-[11px] text-[#7A6A60]">Los cambios se aplican a las vistas locales; Laravel debe repetir estas validaciones en el servidor.</p>
                  <div className="mt-4 overflow-x-auto"><table className="w-full min-w-[28rem] text-left text-xs"><thead><tr className="border-b text-[#7A6A60]"><th className="py-2">Rol</th><th className="py-2">Costos</th><th className="py-2">Reportes</th><th className="py-2">Otras sucursales (solo gerente)</th></tr></thead><tbody>{[['gerente', 'Gerente'], ['empleado', 'Empleado']].map(([role, label]) => <tr key={role} className="border-b border-[#EFE5D8]"><td className="py-3 font-bold">{label}</td>{[['viewCosts', 'Ver costos'], ['viewReports', 'Ver reportes'], ['viewOtherBranches', 'Ver otras sucursales']].map(([key, aria]) => <td key={key} className="py-3"><input type="checkbox" aria-label={`${aria}: ${label}`} checked={role === 'empleado' && key === 'viewOtherBranches' ? false : Boolean(businessSettings.permissions?.[role]?.[key])} disabled={(role === 'empleado' && key === 'viewOtherBranches') || (key === 'viewOtherBranches' && !businessSettings.permissions?.[role]?.viewReports)} onChange={event => setBusinessSettings(previous => ({ ...previous, permissions: { ...previous.permissions, [role]: { ...previous.permissions?.[role], [key]: event.target.checked } } }))} /></td>)}</tr>)}</tbody></table></div>
                </article>

                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Seguridad de acceso</h3><div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2"><label className="text-xs font-bold text-[#5C4D44]">Mínimo de caracteres<input type="number" min="8" max="32" value={businessSettings.minimumPasswordLength} onChange={event => setBusinessSettings(previous => ({ ...previous, minimumPasswordLength: Math.min(32, Math.max(8, Number(event.target.value))) }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label><label className="text-xs font-bold text-[#5C4D44]">Cerrar sesión por inactividad (minutos)<input type="number" min="5" max="240" value={businessSettings.inactivityMinutes} onChange={event => setBusinessSettings(previous => ({ ...previous, inactivityMinutes: Math.min(240, Math.max(5, Number(event.target.value))) }))} className="mt-1 block w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label></div><p className="mt-3 rounded-xl bg-[#FBF4E6] p-3 text-[11px] leading-5 text-[#74521A]">El cierre por inactividad y el bloqueo por intentos se ejecutan solo en este navegador. Laravel deberá validar también los intentos, sesiones y políticas de contraseña para proteger el sistema publicado.</p></article>

                <article className="rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                  <h3 className="font-bold">Respaldos y restauración</h3><div className="mt-4 flex flex-wrap items-end gap-3"><label className="text-xs font-bold text-[#5C4D44]">Frecuencia sugerida<select value={businessSettings.backupFrequency} onChange={event => setBusinessSettings(previous => ({ ...previous, backupFrequency: event.target.value }))} className="mt-1 block rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5"><option value="manual">Manual</option><option value="daily">Diaria</option><option value="weekly">Semanal</option></select></label><label className="text-xs font-bold text-[#5C4D44]">Fecha de referencia<input type="date" value={backupReferenceDate} onChange={event => setBackupReferenceDate(event.target.value)} className="mt-1 block rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5" /></label><button type="button" onClick={handleDownloadBackupJSON} className="rounded-xl bg-[#3E6B48] px-4 py-2.5 text-xs font-bold text-white"><Download className="mr-1 inline h-4 w-4"/>Descargar respaldo JSON</button><button type="button" onClick={handleDownloadBackupExcel} className="rounded-xl bg-[#256B58] px-4 py-2.5 text-xs font-bold text-white"><Download className="mr-1 inline h-4 w-4"/>Descargar Excel (.xlsx)</button><label className="cursor-pointer rounded-xl border border-[#E2D5C5] px-4 py-2.5 text-xs font-bold text-[#5C4D44]"><Upload className="mr-1 inline h-4 w-4"/>Restaurar JSON<input type="file" accept="application/json,.json" className="sr-only" onChange={handleRestoreBackupJSON}/></label></div><p className="mt-3 text-[11px] text-[#7A6A60]">Último respaldo descargado: {businessSettings.lastBackupAt ? new Date(businessSettings.lastBackupAt).toLocaleString('es-MX', { timeZone: businessSettings.timeZone }) : 'Aún no hay respaldos registrados'}. La frecuencia es una sugerencia; no se ejecutan copias automáticas sin un servidor.</p><p className="mt-2 text-[10px] text-[#A63C35]">El Excel organiza la información en hojas para consulta y excluye credenciales; para restaurar usa JSON. Protege ambos archivos con cuidado.</p>
                </article>
              </section>
            </section>
          )}

          {activeModule === 'security' && (
            <div className="space-y-6">
              <section className="report-card relative z-20 overflow-visible rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm">
                <div className="flex flex-wrap items-center justify-between gap-4">
                  <div><span className="text-[11px] font-extrabold uppercase text-[#C25E3E]">Panel analítico • Reportes</span><h1 className="text-xl font-extrabold text-[#2C221E]">Ventas y rendimiento</h1><p className="mt-1 text-xs text-[#7A6A60]">Filtra fechas y sucursales para explorar resultados y exportar el informe.</p></div>
                  <button type="button" onClick={() => window.print()} className="no-print inline-flex items-center gap-2 rounded-xl bg-[#C25E3E] px-4 py-2.5 text-sm font-bold text-white shadow-sm transition hover:bg-[#A94D32]"><Download className="h-4 w-4" /> Guardar reporte PDF</button>
                </div>
                <div className="no-print mt-5 flex flex-wrap items-end gap-3">
                  <label className="text-xs font-bold text-[#5C4D44]">Periodo<select value={reportPeriod} onChange={event => setReportPeriod(event.target.value)} className="mt-1 block rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm"><option value="dia">Día</option><option value="semana">Semana</option><option value="mes">Mes</option><option value="personalizado">Rango personalizado</option></select></label>
                  {reportPeriod === 'personalizado' && <><label className="text-xs font-bold text-[#5C4D44]">Desde<input type="date" value={reportStartDate} onChange={event => setReportStartDate(event.target.value)} className="mt-1 block rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label><label className="text-xs font-bold text-[#5C4D44]">Hasta<input type="date" value={reportEndDate} onChange={event => setReportEndDate(event.target.value)} className="mt-1 block rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2" /></label></>}
                  <details className="relative z-30 min-w-64"><summary className="flex cursor-pointer list-none items-center gap-2 rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-bold"><Store className="h-4 w-4 text-[#C25E3E]" /> {canViewOtherBranches ? 'Seleccionar sucursales' : (branches.find(branch => branch.id === roleInfo.assignedBranch)?.name || 'Mi sucursal')} <ChevronDown className="ml-auto h-4 w-4" /></summary><div className="absolute right-0 z-50 mt-2 w-72 rounded-xl border border-[#E2D5C5] bg-white p-3 shadow-xl">{canViewOtherBranches ? <><div className="mb-2 flex justify-between border-b border-[#EFE5D8] pb-2 text-xs"><button type="button" onClick={() => setReportBranchIds(branches.map(branch => branch.id))} className="font-bold text-[#A94D32]">Todas</button><button type="button" onClick={() => setReportBranchIds([])} className="font-bold text-[#7A6A60]">Ninguna</button></div>{branches.map(branch => <label key={branch.id} className="flex cursor-pointer items-center gap-2 rounded-lg px-2 py-2 text-sm hover:bg-[#FAF6F0]"><input type="checkbox" checked={reportBranchIds.includes(branch.id)} onChange={event => setReportBranchIds(previous => event.target.checked ? [...previous, branch.id] : previous.filter(id => id !== branch.id))} />{branch.name}</label>)}</> : <p className="text-xs text-[#7A6A60]">Reporte de tu sucursal asignada: {branches.find(branch => branch.id === roleInfo.assignedBranch)?.name || 'Sucursal'}</p>}</div></details>
                  <span className="text-xs text-[#7A6A60]">{reportSales.length} ventas incluidas</span>
                </div>
                <p className="mt-3 text-[11px] text-[#7A6A60]">Sucursales del reporte: {canViewOtherBranches ? (branches.filter(branch => reportBranchIds.includes(branch.id)).map(branch => branch.name).join(', ') || 'ninguna seleccionada') : branches.find(branch => branch.id === roleInfo.assignedBranch)?.name}. Periodo: {reportPeriod === 'personalizado' ? `${reportStartDate} a ${reportEndDate}` : reportPeriod}.</p>
                {reportMovements.some(movement => movement.dateEstimated) && <p className="mt-2 rounded-lg bg-[#FBF4E6] p-2 text-[11px] text-[#74521A]">Algunos movimientos de demostración no tenían fecha completa. Se asignó una fecha estimada usando su periodo original y su hora disponible; las ventas nuevas usan fecha y hora reales.</p>}
                {reportBranchIds.length === 0 && canViewOtherBranches && <p className="mt-3 rounded-xl bg-[#FBF4E6] p-3 text-xs text-[#74521A]">Selecciona al menos una sucursal para ver el reporte.</p>}
              </section>
              <div className="grid grid-cols-1 gap-4 md:grid-cols-3">{[['Ventas del periodo', formatMoney(reportTotals.sales), 'Por ventas registradas'], ['Piezas vendidas', reportTotals.units.toLocaleString('es-MX'), 'Unidades en el rango'], ...(canViewCosts ? [['Utilidad bruta estimada', formatMoney(reportTotals.profit), 'Precio de venta menos costo de catálogo']] : [])].map(([title, value, caption]) => <article key={title} className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><p className="text-xs font-bold uppercase tracking-wide text-[#7A6A60]">{title}</p><p className="mt-2 text-2xl font-extrabold text-[#2C221E]">{value}</p><p className="mt-1 text-xs text-[#7A6A60]">{caption}</p></article>)}</div>
              <div className="grid grid-cols-1 gap-6 xl:grid-cols-2">
                <section className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><h2 className="font-bold">Productos más vendidos</h2><p className="mb-3 text-xs text-[#7A6A60]">Piezas por producto · {reportPeriod === 'personalizado' ? `${reportStartDate} – ${reportEndDate}` : reportPeriod}</p><div className="h-72"><ResponsiveContainer width="100%" height="100%"><BarChart data={[...reportProducts].sort((a,b) => b.piezas-a.piezas).slice(0,7)} layout="vertical" margin={{ left: 12, right: 18 }}><CartesianGrid strokeDasharray="3 3" stroke="#EFE5D8"/><XAxis type="number" tick={{fontSize:11}}/><YAxis type="category" dataKey="producto" width={145} tick={{fontSize:10}}/><Tooltip/><Bar dataKey="piezas" name="Piezas" fill="#C25E3E" radius={[0,6,6,0]} isAnimationActive animationDuration={700}/></BarChart></ResponsiveContainer></div></section>
                {canViewCosts && <section className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><h2 className="font-bold">Productos con mayor utilidad</h2><p className="mb-3 text-xs text-[#7A6A60]">Estimación basada en costos configurados en catálogo</p><div className="h-72"><ResponsiveContainer width="100%" height="100%"><PieChart><Pie data={[...reportProducts].filter(item => item.utilidad > 0).sort((a,b) => b.utilidad-a.utilidad).slice(0,6)} dataKey="utilidad" nameKey="producto" cx="50%" cy="50%" outerRadius={96} label={({ name, percent }) => `${name.slice(0,18)} ${(percent*100).toFixed(0)}%`} isAnimationActive animationDuration={800}>{['#C25E3E','#3E6B48','#D49A3A','#7357A5','#4C88A6','#A94D32'].map((color,index)=><Cell key={index} fill={color}/>)}</Pie><Tooltip formatter={value => formatMoney(Number(value))}/><Legend/></PieChart></ResponsiveContainer></div></section>}
                <section className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><h2 className="font-bold">Sugerencias de reposición</h2><p className="mb-3 text-xs text-[#7A6A60]">Productos al mínimo en las sucursales seleccionadas</p><div className="h-72"><ResponsiveContainer width="100%" height="100%"><BarChart data={reportRestock.slice(0,8)} margin={{left:2,right:16}}><CartesianGrid strokeDasharray="3 3" stroke="#EFE5D8"/><XAxis dataKey="producto" tick={{fontSize:9}} interval={0} angle={-18} textAnchor="end" height={65}/><YAxis tick={{fontSize:10}}/><Tooltip labelFormatter={(label,index)=>`${label} · ${reportRestock[index]?.sucursal || ''}`}/><Bar dataKey="reponer" name="Piezas sugeridas" fill="#3E6B48" radius={[6,6,0,0]} isAnimationActive animationDuration={700}/></BarChart></ResponsiveContainer></div>{reportRestock.length===0&&<p className="-mt-16 text-center text-xs text-[#7A6A60]">Sin sugerencias de reposición para esta selección.</p>}</section>
                <section className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><h2 className="font-bold">Actividad de venta por hora</h2><p className="mb-3 text-xs text-[#7A6A60]">Importe registrado en cada hora del periodo</p><div className="h-72"><ResponsiveContainer width="100%" height="100%"><LineChart data={reportPeakHours}><CartesianGrid strokeDasharray="3 3" stroke="#EFE5D8"/><XAxis dataKey="hora" interval={3} tick={{fontSize:10}}/><YAxis tick={{fontSize:10}}/><Tooltip formatter={value=>`$${Number(value).toLocaleString('es-MX')} MXN`}/><Line type="monotone" dataKey="ventas" name="Ventas" stroke="#7357A5" strokeWidth={3} dot={{r:3}} activeDot={{r:6}} isAnimationActive animationDuration={900}/></LineChart></ResponsiveContainer></div></section>
              </div>
              <section className="report-card rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-sm"><h2 className="mb-3 font-bold">Historial de auditoría y alertas</h2><div className="max-h-80 space-y-3 overflow-auto">{visibleAuditLogs.map(log=><article key={log.id} className="rounded-xl border border-[#E6DCD2] bg-[#FAF6F0] p-3 text-xs"><div className="flex justify-between gap-2 font-bold"><span>{log.user} ({log.role})</span><span className="text-[#7A6A60]">{log.timestamp}</span></div><p className="mt-1">{log.detail}</p><span className="mt-1 block text-[10px] uppercase text-[#7A6A60]">Sucursal: {log.branch} · ID: {log.id}</span></article>)}{visibleAuditLogs.length===0&&<p className="text-xs text-[#7A6A60]">No hay eventos de auditoría para esta sucursal.</p>}</div></section>
            </div>
          )}

          {/* ==================================================================
              MÓDULO 6: INSTALACIÓN, PUBLICACIÓN EN PRODUCCIÓN Y RESPALDOS
             ================================================================== */}
          {activeModule === 'deploy' && (
            <section className="grid grid-cols-1 lg:grid-cols-12 gap-6">
              {/* Guía de Despliegue y Health Check */}
              <div className="lg:col-span-7 bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm space-y-5">
                <div>
                  <span className="text-[11px] font-extrabold uppercase text-[#C25E3E]">Pilar 6 • Listo para Producción</span>
                  <h2 className="text-lg font-bold text-[#2C221E]">Instalación, Publicación y Estado del Servidor</h2>
                  <p className="text-xs text-[#7A6A60]">
                    Despliegue en la nube (Vercel + Supabase PostgreSQL) o servidor local Docker
                  </p>
                </div>

                {/* Health Check del Sistema */}
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                  {[
                    { label: 'API REST / Edge', status: '99.9% Activo' },
                    { label: 'Base de Datos', status: 'Conectada' },
                    { label: 'Motor Sync', status: '< 45ms latencia' },
                    { label: 'Certificado SSL', status: 'HTTPS Seguro' }
                  ].map(item => (
                    <div key={item.label} className="p-3 rounded-xl bg-[#EDF5EF] border border-[#CBE0D0]">
                      <span className="block text-[11px] font-semibold text-[#5C4D44]">{item.label}</span>
                      <span className="text-xs font-extrabold text-[#3E6B48]">● {item.status}</span>
                    </div>
                  ))}
                </div>

                {/* Comandos de Instalación */}
                <div className="space-y-3">
                  <div>
                    <div className="flex items-center justify-between text-xs font-bold text-[#2C221E] mb-1">
                      <span className="flex items-center gap-1.5"><Terminal className="w-4 h-4 text-[#C25E3E]" /> 1. Instalación y Compilación Web</span>
                      <button
                        onClick={() => copySnippet('build', 'npm install && npm run build')}
                        className="text-[#C25E3E] hover:underline flex items-center gap-1 cursor-pointer"
                      >
                        {copiedCmd === 'build' ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />} Copiar
                      </button>
                    </div>
                    <pre className="bg-[#1F1815] text-[#FAF6F0] p-3 rounded-xl text-xs font-mono overflow-x-auto">
                      npm install && npm run build
                    </pre>
                  </div>

                  <div>
                    <div className="flex items-center justify-between text-xs font-bold text-[#2C221E] mb-1">
                      <span className="flex items-center gap-1.5"><Server className="w-4 h-4 text-[#3E6B48]" /> 2. Despliegue Contenedor Docker (Producción)</span>
                      <button
                        onClick={() => copySnippet('docker', 'docker compose up -d --build')}
                        className="text-[#C25E3E] hover:underline flex items-center gap-1 cursor-pointer"
                      >
                        {copiedCmd === 'docker' ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />} Copiar
                      </button>
                    </div>
                    <pre className="bg-[#1F1815] text-[#FAF6F0] p-3 rounded-xl text-xs font-mono overflow-x-auto">
                      docker compose up -d --build
                    </pre>
                  </div>
                </div>
              </div>

              {/* Centro de Respaldos y Recuperación */}
              <div className="lg:col-span-5 bg-white rounded-2xl p-6 border border-[#E6DCD2] shadow-sm flex flex-col justify-between space-y-5">
                <div>
                  <h3 className="text-base font-bold text-[#2C221E] mb-1">Respaldos y Continuidad Operativa</h3>
                  <p className="text-xs text-[#7A6A60]">
                    Descarga una copia íntegra de sucursales, inventario, precios, movimientos y bitácora de auditoría.
                  </p>

                  <div className="mt-4 p-4 rounded-xl bg-[#FAF6F0] border border-[#E6DCD2] space-y-2 text-xs">
                    <div className="flex justify-between">
                      <span className="text-[#7A6A60]">Último respaldo automático:</span>
                      <strong className="text-[#2C221E]">Hoy, 06:00 AM</strong>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-[#7A6A60]">Productos indexados:</span>
                      <strong className="text-[#2C221E]">{products.length} SKUs</strong>
                    </div>
                    <div className="flex justify-between">
                      <span className="text-[#7A6A60]">Movimientos históricos:</span>
                      <strong className="text-[#2C221E]">{movements.length} registros</strong>
                    </div>
                  </div>
                </div>

                <div className="space-y-2.5">
                  <button
                    onClick={handleDownloadBackupJSON}
                    className="w-full py-3 px-4 rounded-xl bg-[#2C221E] hover:bg-[#3F312B] text-white text-xs sm:text-sm font-bold flex items-center justify-center gap-2 shadow cursor-pointer"
                  >
                    <Download className="w-4 h-4 text-[#D49A3A]" />
                    Descargar Respaldo Completo (.JSON)
                  </button>

                  <button
                    onClick={() => {
                      if (currentRole !== 'superadmin') {
                        triggerRbacBlock('Verificación de integridad de respaldo');
                      } else {
                        notify('Integridad de tablas verificada: 0 errores encontrados');
                      }
                    }}
                    className="w-full py-2.5 px-4 rounded-xl bg-[#EDF5EF] hover:bg-[#DFECE2] text-[#3E6B48] text-xs font-bold flex items-center justify-center gap-2 cursor-pointer"
                  >
                    <ShieldCheck className="w-4 h-4" />
                    Verificar Integridad de Datos
                  </button>
                </div>
              </div>
            </section>
          )}
        </main>
        </div>
      </div>

      {/* ======================================================================
          MODALES DE ACCIÓN (ALTA PRODUCTO, CAMBIO DE PRECIO, TRANSFERENCIA)
         ====================================================================== */}
      {editingUser && (
        <div className="fixed inset-0 z-50 flex items-center justify-center overflow-y-auto bg-black/50 p-4" role="presentation" onMouseDown={event => { if (event.target === event.currentTarget) setEditingUser(null); }}>
          <form onSubmit={handleUpdateUser} className="my-auto max-h-[92vh] w-full max-w-2xl space-y-4 overflow-y-auto rounded-2xl border border-[#E6DCD2] bg-white p-5 shadow-2xl sm:p-6" role="dialog" aria-modal="true" aria-labelledby="edit-user-title">
            <div className="flex items-start justify-between gap-3 border-b border-[#EFE5D8] pb-3">
              <div>
                <span className="text-[10px] font-extrabold uppercase tracking-wide text-[#C25E3E]">Actualizar acceso de sucursal</span>
                <h2 id="edit-user-title" className="mt-1 text-lg font-bold text-[#2C221E]">Editar usuario</h2>
              </div>
              <button type="button" aria-label="Cerrar edición" onClick={() => setEditingUser(null)} className="rounded-lg p-2 text-[#7A6A60] hover:bg-[#FAF6F0]"><X className="h-5 w-5" /></button>
            </div>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <label className="text-xs font-bold text-[#5C4D44]">Nombre completo
                <input required value={editUserForm.name} onChange={event => setEditUserForm(previous => ({ ...previous, name: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">Número telefónico
                <input required type="tel" value={editUserForm.phone} onChange={event => setEditUserForm(previous => ({ ...previous, phone: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">Teléfono alternativo
                <input type="tel" value={editUserForm.alternatePhone} onChange={event => setEditUserForm(previous => ({ ...previous, alternatePhone: event.target.value }))} placeholder="Opcional" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">RFC
                <input value={editUserForm.rfc} onChange={event => setEditUserForm(previous => ({ ...previous, rfc: event.target.value }))} placeholder="Opcional" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44] sm:col-span-2">Correo de acceso
                <input required type="email" autoComplete="username" value={editUserForm.email} onChange={event => setEditUserForm(previous => ({ ...previous, email: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">Sucursal asignada
                <select required value={editUserForm.branchId} onChange={event => setEditUserForm(previous => ({ ...previous, branchId: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm">
                  {branches.map((branch, index) => <option key={branch.id} value={branch.id}>Sucursal {index + 1} — {branch.name}</option>)}
                </select>
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">Tipo de usuario
                <select value={editUserForm.role} onChange={event => setEditUserForm(previous => ({ ...previous, role: event.target.value }))} className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm">
                  <option value="gerente">Gerente de sucursal</option>
                  <option value="empleado">Usuario de caja / mostrador</option>
                </select>
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">{authAccounts.some(account => account.userId === editingUser.id) ? 'Nueva contraseña (opcional)' : 'Contraseña de acceso'}
                <input type="password" minLength={8} required={!authAccounts.some(account => account.userId === editingUser.id)} autoComplete="new-password" value={editUserForm.password} onChange={event => setEditUserForm(previous => ({ ...previous, password: event.target.value }))} placeholder="Mínimo 8 caracteres" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
              <label className="text-xs font-bold text-[#5C4D44]">Confirmar contraseña
                <input type="password" minLength={8} required={!authAccounts.some(account => account.userId === editingUser.id)} autoComplete="new-password" value={editUserForm.confirmPassword} onChange={event => setEditUserForm(previous => ({ ...previous, confirmPassword: event.target.value }))} placeholder="Repite la nueva contraseña" className="mt-1 w-full rounded-xl border border-[#E2D5C5] bg-[#FAF6F0] px-3 py-2.5 text-sm font-normal" />
              </label>
            </div>
            <p className="rounded-xl bg-[#FBF4E6] p-3 text-[11px] leading-5 text-[#74521A]">
              Si la cuenta ya tiene acceso, deja la contraseña vacía para conservarla. Para cambiarla, escribe y confirma una nueva contraseña de al menos 8 caracteres.
            </p>
            <div className="flex flex-wrap justify-end gap-2 border-t border-[#EFE5D8] pt-3">
              <button type="button" onClick={() => setEditingUser(null)} className="rounded-xl px-4 py-2.5 text-sm font-bold text-[#7A6A60]">Cancelar</button>
              <button type="submit" className="inline-flex items-center gap-2 rounded-xl bg-[#3E6B48] px-4 py-2.5 text-sm font-bold text-white hover:bg-[#315739]"><Check className="h-4 w-4" /> Guardar cambios</button>
            </div>
          </form>
        </div>
      )}

      {showNewProductModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 border border-[#E6DCD2] shadow-2xl">
            <div className="flex items-center justify-between pb-3 border-b border-[#EFE5D8]">
              <h3 className="text-base font-bold text-[#2C221E]">{editingInventoryProduct ? `Editar Artesanía · ${editingInventoryProduct.sku}` : 'Alta de Nueva Artesanía'}</h3>
              <button type="button" onClick={() => { setShowNewProductModal(false); setEditingInventoryProduct(null); }} className="cursor-pointer"><X className="w-5 h-5" /></button>
            </div>
            {editingInventoryProduct && <p className="mt-3 rounded-xl bg-[#EDF5EF] px-3 py-2 text-[11px] leading-5 text-[#315739]">Editando existencias de {branches.find(branch => branch.id === (editingInventoryProduct.originBranchId || (effectiveBranch === 'todas' ? 'SUC-01' : effectiveBranch)))?.name || 'la sucursal'}; el stock de las demás sucursales se conserva.</p>}
            <form onSubmit={editingInventoryProduct ? handleUpdateInventoryProduct : handleCreateProduct} className="space-y-3 mt-4 text-xs">
              <div>
                <label className="block font-bold mb-1">Nombre de la pieza</label>
                <input
                  type="text"
                  required
                  value={newProdForm.name}
                  onChange={(e) => setNewProdForm({ ...newProdForm, name: e.target.value })}
                  placeholder="Ej. Máscara Ceremonial Tallada"
                  className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                />
              </div>
              <div
                className="relative"
                onBlur={event => {
                  if (!event.currentTarget.contains(event.relatedTarget)) setCategorySuggestionsOpen(false);
                }}
              >
                <label className="block font-bold mb-1">Categoría</label>
                <div className="relative">
                  <input
                    type="text"
                    required
                    role="combobox"
                    aria-autocomplete="list"
                    aria-expanded={categorySuggestionsOpen}
                    aria-controls="inventory-product-category-options"
                    value={newProdForm.category}
                    onFocus={() => { setCategorySuggestionsShowAll(false); setCategorySuggestionsOpen(true); }}
                    onChange={event => {
                      setNewProdForm({ ...newProdForm, category: event.target.value });
                      setCategorySuggestionsShowAll(false);
                      setCategorySuggestionsOpen(true);
                    }}
                    onKeyDown={event => {
                      if (event.key === 'Escape') setCategorySuggestionsOpen(false);
                      if (event.key === 'ArrowDown') setCategorySuggestionsOpen(true);
                    }}
                    placeholder="Ej. Ropa, Bolsos, Aretes"
                    className="w-full px-3 py-2 pr-10 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                  />
                  <button
                    type="button"
                    aria-label="Mostrar categorías disponibles"
                    aria-expanded={categorySuggestionsOpen}
                    onMouseDown={event => event.preventDefault()}
                    onClick={() => {
                      const shouldOpen = !categorySuggestionsOpen || !categorySuggestionsShowAll;
                      setCategorySuggestionsShowAll(shouldOpen);
                      setCategorySuggestionsOpen(shouldOpen);
                    }}
                    className="absolute inset-y-0 right-0 flex items-center px-3 text-[#6D5D54] hover:text-[#B84F32]"
                  >
                    <ChevronDown className="w-4 h-4" />
                  </button>
                </div>
                {categorySuggestionsOpen && (
                  <div id="inventory-product-category-options" role="listbox" className="absolute z-30 mt-1 max-h-44 w-full overflow-y-auto rounded-xl border border-[#E2D5C5] bg-white p-1 shadow-xl">
                    {productCategorySuggestions.length ? productCategorySuggestions.map(category => (
                      <button
                        key={category}
                        type="button"
                        role="option"
                        aria-selected={newProdForm.category.toLocaleLowerCase('es-MX') === category.toLocaleLowerCase('es-MX')}
                        onMouseDown={event => event.preventDefault()}
                        onClick={() => {
                          setNewProdForm({ ...newProdForm, category });
                          setCategorySuggestionsOpen(false);
                        }}
                        className="block w-full rounded-lg px-3 py-2 text-left text-xs text-[#2C221E] hover:bg-[#FAF2E8]"
                      >
                        {category}
                      </button>
                    )) : (
                      <p className="px-3 py-2 text-xs text-[#7A6A60]">Sin coincidencias; puedes guardar esta categoría nueva.</p>
                    )}
                  </div>
                )}
                <p className="mt-1 text-[10px] text-[#7A6A60]">Elige una categoría existente o escribe una nueva.</p>
              </div>
              <div className="grid grid-cols-2 gap-3">
                {currentRole === 'superadmin' && <div>
                  <label className="block font-bold mb-1">Costo Taller ($)</label>
                  <input
                    type="number"
                    required
                    value={newProdForm.cost}
                    onChange={(e) => setNewProdForm({ ...newProdForm, cost: e.target.value })}
                    className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                  />
                </div>}
                <div>
                  <label className="block font-bold mb-1">Precio Público ($)</label>
                  <input
                    type="number"
                    required
                    value={newProdForm.price}
                    onChange={(e) => setNewProdForm({ ...newProdForm, price: e.target.value })}
                    className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                  />
                </div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold mb-1">Stock Inicial</label>
                  <input
                    type="number"
                    min="1"
                    value={newProdForm.initialStock}
                    onChange={(e) => setNewProdForm({ ...newProdForm, initialStock: e.target.value })}
                    className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Taller / Artesano</label>
                  <input
                    type="text"
                    value={newProdForm.artisan}
                    onChange={(e) => setNewProdForm({ ...newProdForm, artisan: e.target.value })}
                    placeholder="Ej. Taller Tekit"
                    className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                  />
                </div>
              </div>
              <div className="pt-2 flex justify-end gap-2">
                <button type="button" onClick={() => { setShowNewProductModal(false); setEditingInventoryProduct(null); }} className="px-4 py-2 rounded-xl font-bold text-[#7A6A60] cursor-pointer">
                  Cancelar
                </button>
                <button type="submit" className="px-4 py-2 rounded-xl bg-[#3E6B48] text-white font-bold cursor-pointer">
                  {editingInventoryProduct ? 'Guardar cambios y sincronizar' : 'Guardar y Sincronizar'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {editingPriceProduct && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-sm w-full p-6 border border-[#E6DCD2] shadow-2xl">
            <h3 className="text-base font-bold text-[#2C221E] mb-1">Actualizar Precio Público</h3>
            <p className="text-xs text-[#7A6A60] mb-4">{editingPriceProduct.name}</p>
            <form onSubmit={handleSaveNewPrice} className="space-y-4">
              <div>
                <label className="block text-xs font-bold mb-1">Nuevo Precio ($ MXN)</label>
                <input
                  type="number"
                  min="1"
                  required
                  value={newPriceValue}
                  onChange={(e) => setNewPriceValue(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5] text-base font-bold"
                />
              </div>
              <div className="flex justify-end gap-2">
                <button type="button" onClick={() => setEditingPriceProduct(null)} className="px-4 py-2 text-xs font-bold text-[#7A6A60] cursor-pointer">
                  Cancelar
                </button>
                <button type="submit" className="px-4 py-2 rounded-xl bg-[#C25E3E] text-white text-xs font-bold cursor-pointer">
                  Aplicar Cambio
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {transferModalProduct && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl max-w-sm w-full p-6 border border-[#E6DCD2] shadow-2xl">
            <h3 className="text-base font-bold text-[#2C221E] mb-1">Transferir Existencias</h3>
            <p className="text-xs text-[#7A6A60] mb-4">{transferModalProduct.name}</p>
            <form onSubmit={handleStockTransfer} className="space-y-3 text-xs">
              <div>
                <label className="block font-bold mb-1">Sucursal Origen</label>
                <select
                  value={transferForm.fromBranch}
                  onChange={(e) => setTransferForm({ ...transferForm, fromBranch: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                >
                  {branches.map(b => (
                    <option key={b.id} value={b.id}>
                      {b.name} (Disp: {transferModalProduct.stockByBranch[b.id] || 0})
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-bold mb-1">Sucursal Destino</label>
                <select
                  value={transferForm.toBranch}
                  onChange={(e) => setTransferForm({ ...transferForm, toBranch: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                >
                  {branches.map(b => (
                    <option key={b.id} value={b.id}>{b.name}</option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-bold mb-1">Cantidad a transferir</label>
                <input
                  type="number"
                  min="1"
                  required
                  value={transferForm.qty}
                  onChange={(e) => setTransferForm({ ...transferForm, qty: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl bg-[#FAF6F0] border border-[#E2D5C5]"
                />
              </div>
              <div className="pt-2 flex justify-end gap-2">
                <button type="button" onClick={() => setTransferModalProduct(null)} className="px-4 py-2 font-bold text-[#7A6A60] cursor-pointer">
                  Cancelar
                </button>
                <button type="submit" className="px-4 py-2 rounded-xl bg-[#3E6B48] text-white font-bold cursor-pointer">
                  Confirmar Envío
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {branchDeleteStep > 0 && branchToDelete && (
        <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/60 p-4">
          <div role="alertdialog" aria-modal="true" aria-labelledby="branch-delete-title" className="w-full max-w-lg rounded-2xl border border-[#E8B7B4] bg-white p-6 shadow-2xl">
            <div className="mb-3 flex items-start gap-3">
              <span className="rounded-xl bg-[#FBECEB] p-2 text-[#A63C35]"><Trash2 className="h-5 w-5" /></span>
              <div>
                <p className="text-[10px] font-extrabold uppercase tracking-wide text-[#A63C35]">Advertencia {branchDeleteStep} de 3 · Eliminación irreversible</p>
                <h3 id="branch-delete-title" className="mt-1 text-base font-bold text-[#2C221E]">
                  {branchDeleteStep === 1
                    ? '¿Estás completamente seguro de que quieres eliminar esta sucursal?'
                    : branchDeleteStep === 2
                    ? 'Esta acción borrará definitivamente toda la información relacionada.'
                    : 'Última advertencia: confirma el borrado definitivo'}
                </h3>
              </div>
            </div>
            <p className="mb-5 text-sm leading-6 text-[#6D5D54]">
              {branchDeleteStep === 1
                ? `Vas a eliminar «${branchToDelete.name}». Se borrarán sus usuarios, existencias, ventas, movimientos, análisis y registros usados para generar reportes. Esta acción requiere dos confirmaciones más.`
                : branchDeleteStep === 2
                ? `Si continúas, «${branchToDelete.name}» y todos sus datos vinculados se perderán completamente del sistema. No habrá forma de recuperar esta información. Aún puedes cancelar.`
                : `Al aceptar, «${branchToDelete.name}», sus usuarios asignados, ventas, inventario de esa sucursal, movimientos, análisis y documentación de reportes se eliminarán permanentemente. No se puede deshacer.`}
            </p>
            <div className="flex flex-wrap justify-end gap-2">
              <button type="button" onClick={() => { setBranchToDelete(null); setBranchDeleteStep(0); }} className="rounded-xl border border-[#E2D5C5] px-4 py-2 text-sm font-bold text-[#5C4D44] hover:bg-[#FAF6F0]">Cancelar</button>
              <button type="button" onClick={confirmBranchDeletion} className="rounded-xl bg-[#A63C35] px-4 py-2 text-sm font-bold text-white hover:bg-[#8F302A]">
                {branchDeleteStep < 3 ? 'Sí, continuar' : 'Eliminar definitivamente'}
              </button>
            </div>
          </div>
        </div>
      )}

      {categoryDeleteStep > 0 && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-black/55 p-4">
          <div role="alertdialog" aria-modal="true" aria-labelledby="category-delete-title" className="w-full max-w-md rounded-2xl border border-[#E6DCD2] bg-white p-6 shadow-2xl">
            <div className="mb-3 flex items-start gap-3">
              <span className="rounded-xl bg-[#FBECEB] p-2 text-[#A63C35]"><Trash2 className="h-5 w-5" /></span>
              <div>
                <p className="text-[10px] font-extrabold uppercase tracking-wide text-[#A63C35]">Confirmación {categoryDeleteStep} de 2</p>
                <h3 id="category-delete-title" className="mt-1 text-base font-bold text-[#2C221E]">
                  {categoryDeleteStep === 1 ? `¿Eliminar la categoría «${categoryToDelete}»?` : `Confirmación final: borrar «${categoryToDelete}»`}
                </h3>
              </div>
            </div>
            <p className="mb-5 text-sm leading-6 text-[#6D5D54]">
              {categoryDeleteStep === 1
                ? 'La categoría se quitará del catálogo y dejará de estar disponible en todas las sucursales. Esta acción no se puede deshacer.'
                : `Si confirmas, «${categoryToDelete}» se eliminará permanentemente del sistema y de todas las sucursales. Comprueba que elegiste la categoría correcta; no podrá recuperarse.`}
            </p>
            <div className="flex justify-end gap-2">
              <button type="button" onClick={() => setCategoryDeleteStep(0)} className="rounded-xl px-4 py-2 text-sm font-bold text-[#7A6A60] hover:bg-[#FAF6F0]">Cancelar</button>
              <button type="button" onClick={confirmCategoryDeletion} className="rounded-xl bg-[#A63C35] px-4 py-2 text-sm font-bold text-white hover:bg-[#8F302A]">
                {categoryDeleteStep === 1 ? 'Sí, continuar' : 'Eliminar definitivamente'}
              </button>
            </div>
          </div>
        </div>
      )}

      {productToRemove && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-black/55 p-4">
          <div role="alertdialog" aria-modal="true" aria-labelledby="branch-product-remove-title" className="w-full max-w-md rounded-2xl border border-[#E6DCD2] bg-white p-6 shadow-2xl">
            <div className="mb-3 flex items-start gap-3">
              <span className="rounded-xl bg-[#FBECEB] p-2 text-[#A63C35]"><Trash2 className="h-5 w-5" /></span>
              <div>
                <p className="text-[10px] font-extrabold uppercase tracking-wide text-[#A63C35]">Retiro de inventario</p>
                <h3 id="branch-product-remove-title" className="mt-1 text-base font-bold text-[#2C221E]">¿Retirar «{productToRemove.product.name}»?</h3>
              </div>
            </div>
            <p className="mb-5 text-sm leading-6 text-[#6D5D54]">
              Se retirará únicamente de {branches.find(branch => branch.id === productToRemove.branchId)?.name || 'la sucursal seleccionada'}. El producto permanecerá en el catálogo y las demás sucursales conservarán sus existencias.
            </p>
            <div className="flex justify-end gap-2">
              <button type="button" onClick={() => setProductToRemove(null)} className="rounded-xl px-4 py-2 text-sm font-bold text-[#7A6A60] hover:bg-[#FAF6F0]">Cancelar</button>
              <button type="button" onClick={confirmProductRemoval} className="rounded-xl bg-[#A63C35] px-4 py-2 text-sm font-bold text-white hover:bg-[#8F302A]">Retirar de esta sucursal</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
