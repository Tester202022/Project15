import React, { useState, useEffect, useCallback, useRef, useMemo } from 'react';
import { 
  LayoutDashboard, 
  Package, 
  ShoppingCart, 
  DollarSign, 
  AlertTriangle,
  Plus,
  CheckCircle2,
  CheckCircle,
  XCircle,
  Info,
  Clock,
  ChevronRight,
  Menu,
  X,
  FileUp,
  Loader2,
  Search,
  Filter,
  Paperclip,
  AlertCircle,
  Edit,
  ChevronDown,
  FileDown,
  Trash2,
  Minus,
  Users,
  Eye,
  Pencil,
  Printer,
  FileText,
  Camera,
  Check,
  Truck,
  Copy,
  Settings,
  Lock,
  Layers,
  Zap,
  Delete,
  Maximize,
  Minimize,
  ArrowRight,
  CircleDashed,
  Box,
  Activity,
  Bell,
  Tag,
  Wrench,
  ClipboardList,
  ClipboardCheck,
  Receipt,
  PenBox,
  MessageCircle,
  BarChart3,
  Calendar as CalendarIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
// @ts-ignore
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

// Configuração do Worker do PDF.js usando o bundle local do Vite
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

// --- Fullscreen Utility ---
const FullscreenButton = () => {
  const [isFullscreen, setIsFullscreen] = useState(!!document.fullscreenElement);

  useEffect(() => {
    const handleFullscreenChange = () => {
      setIsFullscreen(!!document.fullscreenElement);
    };
    document.addEventListener('fullscreenchange', handleFullscreenChange);
    document.addEventListener('webkitfullscreenchange', handleFullscreenChange);
    document.addEventListener('mozfullscreenchange', handleFullscreenChange);
    document.addEventListener('MSFullscreenChange', handleFullscreenChange);
    return () => {
      document.removeEventListener('fullscreenchange', handleFullscreenChange);
      document.removeEventListener('webkitfullscreenchange', handleFullscreenChange);
      document.removeEventListener('mozfullscreenchange', handleFullscreenChange);
      document.removeEventListener('MSFullscreenChange', handleFullscreenChange);
    };
  }, []);

  const toggleFullscreen = () => {
    try {
      if (!document.fullscreenElement) {
        localStorage.setItem('souplastic_fullscreen_intent', 'true');
        const docElm = document.documentElement as any;
        if (docElm.requestFullscreen) {
          docElm.requestFullscreen();
        } else if (docElm.mozRequestFullScreen) {
          docElm.mozRequestFullScreen();
        } else if (docElm.webkitRequestFullScreen) {
          docElm.webkitRequestFullScreen();
        } else if (docElm.msRequestFullscreen) {
          docElm.msRequestFullscreen();
        }
      } else {
        localStorage.setItem('souplastic_fullscreen_intent', 'false');
        if (document.exitFullscreen) {
          document.exitFullscreen();
        } else if ((document as any).mozCancelFullScreen) {
          (document as any).mozCancelFullScreen();
        } else if ((document as any).webkitExitFullscreen) {
          (document as any).webkitExitFullscreen();
        } else if ((document as any).msExitFullscreen) {
          (document as any).msExitFullscreen();
        }
      }
    } catch (err: any) {
      console.error(`Error with fullscreen: ${err.message}`);
    }
  };

  return (
    <button 
      onClick={(e) => {
        e.stopPropagation();
        toggleFullscreen();
      }}
      className={`p-3 rounded-2xl flex items-center gap-2 transition-all shadow-lg active:scale-95 scroll-mt-20 ${
        isFullscreen 
          ? 'bg-amber-100 text-amber-700 border border-amber-200' 
          : 'bg-slate-100/80 hover:bg-slate-200 text-slate-600 border border-slate-200'
      }`}
      title={isFullscreen ? "Sair Tela Cheia" : "Tela Cheia"}
    >
      {isFullscreen ? (
        <><Minimize size={20} /> <span className="text-[10px] font-black uppercase tracking-widest hidden sm:inline">Sair Fullscreen</span></>
      ) : (
        <><Maximize size={20} /> <span className="text-[10px] font-black uppercase tracking-widest hidden sm:inline">Fullscreen</span></>
      )}
    </button>
  );
};

// --- Notifications System ---
interface CustomToast {
  id: string;
  message: string;
  type: 'success' | 'error' | 'info';
}

const ToastContainer = ({ toasts, onRemove }: { toasts: CustomToast[], onRemove: (id: string) => void }) => {
  return (
    <div className="fixed top-6 right-6 z-[99999] flex flex-col gap-3 pointer-events-none">
      <AnimatePresence>
        {toasts.map((toast) => (
          <motion.div
            key={toast.id}
            initial={{ opacity: 0, x: 20, scale: 0.9 }}
            animate={{ opacity: 1, x: 0, scale: 1 }}
            exit={{ opacity: 0, scale: 0.9, transition: { duration: 0.2 } }}
            className={`
              pointer-events-auto p-4 rounded-2xl shadow-2xl flex items-center gap-4 min-w-[300px] max-w-md border
              ${toast.type === 'success' ? 'bg-emerald-50 border-emerald-100 text-emerald-800' : 
                toast.type === 'error' ? 'bg-red-50 border-red-100 text-red-800' : 
                'bg-blue-50 border-blue-100 text-blue-800'}
            `}
          >
            <div className={`
              w-10 h-10 rounded-xl flex items-center justify-center shrink-0
              ${toast.type === 'success' ? 'bg-emerald-500 text-white' : 
                toast.type === 'error' ? 'bg-red-500 text-white' : 
                'bg-blue-500 text-white'}
            `}>
              {toast.type === 'success' && <CheckCircle size={20} />}
              {toast.type === 'error' && <XCircle size={20} />}
              {toast.type === 'info' && <Info size={20} />}
            </div>
            <div className="flex-1">
              <p className="text-xs font-bold leading-tight">{toast.message}</p>
            </div>
            <button 
              onClick={() => onRemove(toast.id)}
              className="p-1 hover:bg-black/5 rounded-lg transition-colors"
            >
              <X size={16} />
            </button>
          </motion.div>
        ))}
      </AnimatePresence>
    </div>
  );
};

import { auth, db } from './firebase';
import { onAuthStateChanged, signInWithPopup, GoogleAuthProvider, signOut, User } from 'firebase/auth';
import { 
  collection, 
  onSnapshot, 
  doc, 
  addDoc, 
  setDoc, 
  updateDoc, 
  deleteDoc, 
  query, 
  where, 
  orderBy, 
  getDocs,
  getDoc,
  serverTimestamp,
  Transaction,
  runTransaction,
  limit
} from 'firebase/firestore';

// --- Types ---
interface Client {
  id: string;
  name: string;
  fantasyName?: string;
  cnpj: string;
  address: string;
  cep?: string;
  city?: string;
  phone: string;
  email?: string;
}

interface Product {
  id: string; // Código do produto
  name: string;
  type: 'Sacola' | 'Saco' | 'Envelope' | 'Bobina';
  width: number;
  height: number;
  micra: number;
  color: string;
  weightPerThousand: number; // kg/milheiro
  extrusion: string; // Valor da extrusão
  cutting: string;   // Valor do corte
  materialMix: { materialId: string; percentage: number }[];
  materialType: 'HD' | 'BD' | 'PP' | 'BOPP';
  filmType?: 'Tubular' | 'Folha';
  printType?: 'Liso' | 'Impresso';
  printDescription?: string;
}

interface OrderItem {
  productId: string;
  productName: string;
  quantity: number;
  unitPrice: number;
  calculatedWeight: number;
}

interface DeliveryNote {
  id: string;
  orderId: string;
  clientName: string;
  date: string;
  items: {
    productId: string;
    productName: string;
    quantity: number;
    unitPrice: number;
  }[];
  totalValue: number;
}

interface Order {
  id: string;
  clientId: string;
  clientName: string;
  items: OrderItem[];
  totalValue: number;
  totalWeight: number;
  status: 'Pendente' | 'Em Produção' | 'Pronto' | 'Expedição' | 'Entregue';
  date: string;
}

interface StockItem {
  id: string;
  name: string;
  quantity: number;
  minQuantity: number;
  supplier: string;
  category: string;
  unit: string;
}

interface FinanceItem {
  id: string;
  orderNumber?: string;
  invoiceNumber?: string;
  description: string;
  value: number;
  dueDate: string;
  status: 'Pago' | 'Pendente';
  type: 'Receber' | 'Pagar';
  category?: string;
  proofName?: string;
}

interface DashboardData {
  monthlySales: number;
  openOrdersCount: number;
  criticalStockCount: number;
  criticalStock: StockItem[];
  overdueBills: FinanceItem[];
  upcomingEvents: CalendarEvent[];
}

interface ProductionOP {
  id: string;
  orderId: string;
  client: string;
  productId: string;
  productName: string;
  productType: string;
  quantity: number;
  finishedQuantity?: number;
  deliveredQuantity?: number;
  targetWeight: number;
  extrusion?: string;
  cutting?: string;
  materialMix?: { materialId: string; percentage: number }[];
  materialType?: string;
  status: 'Extrusão' | 'Impressão' | 'Corte/Solda' | 'Expedição' | 'Finalizado' | 'Entregue' | string;
  photoUrl?: string;
  history: any[];
  createdAt: string;
  finishedAt?: string;
}

interface QuoteItem {
  description: string;
  model: string;
  width: string | number;
  height: string | number;
  thickness: string | number;
  color: string;
  quantity: number;
  unitPrice: number|string;
  total: number;
  isCustom?: boolean;
}

interface Quote {
  id: string;
  quoteNumber: string;
  clientId: string;
  clientName: string;
  clientCnpj: string;
  date: string;
  time: string;
  items: QuoteItem[];
  totalValue: number;
  deliveryTime: string;
  paymentTerms: string;
  signalAmount: string;
  validity: string;
  introText: string;
  status: 'Pendente' | 'Aprovado' | 'Recusado';
  createdAt: string;
}

interface DailyProduction {
  id: string;
  area: 'EXTRUSÃO' | 'FLEXOGRAFIA' | 'CORTE' | 'EXPEDIÇÃO';
  title: string;
  goalQuantity: number;
  currentQuantity: number;
  status: 'Ativo' | 'Pausado' | 'Finalizado';
  startTime: string;
  endTime?: string;
  estimatedEndTime?: string;
  productionRate: number; // Unidades por segundo
  itemsPerDrop: number; // Quantitativo por toque (queda simples, dupla, etc)
  logs: { timestamp: string; count: number }[];
}

interface CalendarEvent {
  id: string;
  title: string;
  date: string;
  time: string;
  type: 'Compromisso' | 'Lembrete' | 'Tarefa';
  description?: string;
  status: 'Pendente' | 'Concluído';
  remindersSent?: {
    first?: boolean;
    second?: boolean;
    third?: boolean;
  };
  createdAt: string;
}

interface WhatsAppRecipient {
  phone: string;
  apikey: string;
}

interface AppSettings {
  whatsappRecipients?: WhatsAppRecipient[];
}

// --- Components ---

const Dashboard = ({ data, onNavigate }: { data: DashboardData, onNavigate: (tab: any) => void }) => {
  if (!data) return <div className="p-8">Carregando...</div>;

  const todayStr = new Date().toISOString().split('T')[0];
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = tomorrow.toISOString().split('T')[0];

  return (
    <div className="space-y-6">
      <header>
        <h1 className="text-3xl font-bold text-slate-900">Dashboard SouPlastic</h1>
        <p className="text-slate-500">Visão geral da sua fábrica em tempo real.</p>
      </header>

      {/* Alertas do Calendário */}
      {data.upcomingEvents.length > 0 && (
        <div className="space-y-3">
          <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest px-1">Compromissos Urgentes</h3>
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
            {data.upcomingEvents.map(event => {
              const isToday = event.date === todayStr;
              const isTomorrow = event.date === tomorrowStr;
              
              return (
                <motion.div 
                  key={`alert-${event.id}`}
                  initial={{ opacity: 0, x: -20 }}
                  animate={{ opacity: 1, x: 0 }}
                  onClick={() => onNavigate('calendar')}
                  className={`p-4 rounded-2xl border-l-8 shadow-sm cursor-pointer hover:scale-[1.02] transition-all ${
                    isToday 
                      ? 'bg-red-50 border-red-500 text-red-900' 
                      : 'bg-amber-50 border-amber-500 text-amber-900'
                  }`}
                >
                  <div className="flex items-start justify-between">
                    <div>
                      <p className="text-[10px] font-black uppercase tracking-tighter mb-1">
                        <span className="bg-slate-900 text-white px-1.5 py-0.5 rounded mr-1.5">{event.type}</span>
                        {isToday ? 'Hoje' : 'Amanhã'} às {event.time} ({new Date(event.date + 'T12:00:00').toLocaleDateString('pt-BR')})
                      </p>
                      <h4 className="font-bold leading-tight">{event.title}</h4>
                      {event.description && <p className="text-xs opacity-70 mt-1 line-clamp-1">{event.description}</p>}
                    </div>
                    <CalendarIcon size={20} className="opacity-50" />
                  </div>
                </motion.div>
              );
            })}
          </div>
        </div>
      )}

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          onClick={() => onNavigate('orders')}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 cursor-pointer hover:border-blue-200 hover:shadow-md transition-all group"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-blue-50 rounded-lg group-hover:bg-blue-100 transition-colors">
              <Package className="text-blue-600" size={24} />
            </div>
            <span className="text-xs font-semibold text-blue-600 bg-blue-50 px-2 py-1 rounded-full">Ativos</span>
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Pedidos em Aberto</h3>
          <p className="text-2xl font-bold text-slate-900">{data.openOrdersCount} Pedidos</p>
        </motion.div>

        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ delay: 0.1 }}
          onClick={() => onNavigate('stock')}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 cursor-pointer hover:border-orange-200 hover:shadow-md transition-all group"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-orange-50 rounded-lg group-hover:bg-orange-100 transition-colors">
              <AlertTriangle className="text-orange-600" size={24} />
            </div>
            {data.criticalStockCount > 0 && (
              <span className="text-xs font-semibold text-orange-600 bg-orange-50 px-2 py-1 rounded-full">Ação Necessária</span>
            )}
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Estoque Crítico</h3>
          <p className="text-2xl font-bold text-slate-900">{data.criticalStockCount} Materiais</p>
        </motion.div>

        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ delay: 0.2 }}
          onClick={() => onNavigate('finance')}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 cursor-pointer hover:border-red-200 hover:shadow-md transition-all group"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-red-50 rounded-lg group-hover:bg-red-100 transition-colors">
              <Clock className="text-red-600" size={24} />
            </div>
            {data.overdueBills.length > 0 && (
              <span className="text-xs font-semibold text-red-600 bg-red-50 px-2 py-1 rounded-full">Vencidos</span>
            )}
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Contas em Atraso</h3>
          <p className="text-2xl font-bold text-slate-900">{data.overdueBills.length} Boletos</p>
        </motion.div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <h3 className="text-lg font-bold text-slate-900 mb-4">Alertas de Compra Urgente</h3>
          <div className="space-y-4">
            {(data.criticalStock || []).length === 0 ? (
              <p className="text-slate-400 text-sm italic">Nenhum alerta no momento.</p>
            ) : (
              (data.criticalStock || []).map(item => (
                <div key={`crit-${item.id}`} className="flex items-center justify-between p-3 bg-slate-50 rounded-xl">
                  <div>
                    <p className="font-semibold text-slate-800">{item.name}</p>
                    <p className="text-xs text-slate-500">Fornecedor: {item.supplier}</p>
                  </div>
                  <div className="text-right">
                    <p className="text-sm font-bold text-red-600">{item.quantity}kg</p>
                    <p className="text-[10px] uppercase tracking-wider font-bold text-slate-400">Mín: {item.minQuantity}kg</p>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>

        <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <h3 className="text-lg font-bold text-slate-900 mb-4 flex items-center gap-2">
            <AlertCircle className="text-red-600" size={20} /> Cobrança Prioritária (Atrasados)
          </h3>
          <div className="space-y-4">
            {(data.overdueBills || []).length === 0 ? (
              <p className="text-slate-400 text-sm italic">Tudo em dia! Nenhum boleto atrasado.</p>
            ) : (
              (data.overdueBills || []).map(bill => (
                <div key={`bill-${bill.id}`} className="flex items-center justify-between p-3 border-l-4 border-red-600 bg-red-50 rounded-r-xl">
                  <div>
                    <p className="font-semibold text-slate-800">{bill.description}</p>
                    <p className="text-xs text-red-500 font-bold">VENCIDO EM {new Date(bill.dueDate).toLocaleDateString('pt-BR')}</p>
                  </div>
                  <div className="text-right">
                    <p className="font-bold text-red-700">R$ {bill.value.toLocaleString('pt-BR')}</p>
                    <span className="text-[10px] px-1.5 py-0.5 bg-red-600 text-white rounded font-bold uppercase animate-pulse">Atrasado</span>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

// --- Employee Panel ---

const EmployeePanel = ({ 
  onEnterAdmin,
  onSelectStep 
}: { 
  onEnterAdmin: () => void,
  onSelectStep: (step: 'Extrusão' | 'Flexografia' | 'Expedição') => void
}) => {
  return (
    <div className="h-screen w-full bg-slate-50 p-4 md:p-8 flex flex-col items-center justify-center relative overflow-hidden">
      <div className="absolute top-4 right-4 md:top-6 md:right-6">
        <FullscreenButton />
      </div>
      <header className="text-center mb-6 md:mb-10 lg:mb-12">
        <div className="w-12 h-12 md:w-16 lg:w-20 lg:h-20 bg-blue-600 rounded-[20px] md:rounded-[32px] flex items-center justify-center text-white font-black text-2xl md:text-3xl lg:text-4xl mx-auto mb-3 md:mb-4 shadow-xl shadow-blue-100">S</div>
        <h1 className="text-2xl md:text-4xl lg:text-5xl font-black text-slate-900 mb-1 lg:mb-2 tracking-tighter italic">PAINEL OPERACIONAL</h1>
        <p className="text-slate-500 font-bold tracking-[0.2em] border-y border-slate-200 py-1 inline-block uppercase text-[10px] md:text-sm">SouPlastic • Gestão de Fábrica</p>
      </header>

      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3 md:gap-6 w-full max-w-7xl px-4">
        <motion.button 
          onClick={() => onSelectStep('Extrusão')}
          whileTap={{ scale: 0.98 }}
          className="bg-white p-4 md:p-8 lg:p-10 rounded-[24px] md:rounded-[40px] shadow-lg border border-slate-100 group flex flex-col items-center text-center transition-all hover:bg-slate-50"
        >
          <div className="w-12 h-12 md:w-16 lg:w-20 lg:h-20 bg-blue-50 rounded-2xl md:rounded-3xl flex items-center justify-center text-blue-600 mb-2 md:mb-6 group-hover:bg-blue-600 group-hover:text-white transition-all shadow-inner">
            <Zap size={28} md:size={40} className="w-7 h-7 md:w-10 md:h-10" strokeWidth={2.5} />
          </div>
          <span className="text-lg md:text-2xl font-black text-slate-800 tracking-tighter mb-1">EXTRUSÃO</span>
          <span className="text-[8px] md:text-[10px] uppercase font-bold text-slate-400 tracking-widest whitespace-nowrap">Início de Produção</span>
        </motion.button>

        <motion.button 
          onClick={() => onSelectStep('Flexografia')}
          whileTap={{ scale: 0.98 }}
          className="bg-white p-4 md:p-8 lg:p-10 rounded-[24px] md:rounded-[40px] shadow-lg border border-slate-100 group flex flex-col items-center text-center transition-all hover:bg-slate-50"
        >
          <div className="w-12 h-12 md:w-16 lg:w-20 lg:h-20 bg-indigo-50 rounded-2xl md:rounded-3xl flex items-center justify-center text-indigo-600 mb-2 md:mb-6 group-hover:bg-indigo-600 group-hover:text-white transition-all shadow-inner">
            <Layers size={28} md:size={40} className="w-7 h-7 md:w-10 md:h-10" strokeWidth={2.5} />
          </div>
          <span className="text-lg md:text-2xl font-black text-slate-800 tracking-tighter mb-1">FLEXOGRAFIA</span>
          <span className="text-[8px] md:text-[10px] uppercase font-bold text-slate-400 tracking-widest whitespace-nowrap">Impressão Técnica</span>
        </motion.button>

        <motion.button 
          onClick={() => onSelectStep('Expedição')}
          whileTap={{ scale: 0.98 }}
          className="bg-white p-4 md:p-8 lg:p-10 rounded-[24px] md:rounded-[40px] shadow-lg border border-slate-100 group flex flex-col items-center text-center transition-all hover:bg-slate-50 sm:col-span-2 lg:col-span-1"
        >
          <div className="w-12 h-12 md:w-16 lg:w-20 lg:h-20 bg-emerald-50 rounded-2xl md:rounded-3xl flex items-center justify-center text-emerald-600 mb-2 md:mb-6 group-hover:bg-emerald-600 group-hover:text-white transition-all shadow-inner">
            <Truck size={28} md:size={40} className="w-7 h-7 md:w-10 md:h-10" strokeWidth={2.5} />
          </div>
          <span className="text-lg md:text-2xl font-black text-slate-800 tracking-tighter mb-1">EXPEDIÇÃO</span>
          <span className="text-[8px] md:text-[10px] uppercase font-bold text-slate-400 tracking-widest whitespace-nowrap">Corte, Solda & Entrega</span>
        </motion.button>
      </div>

      <motion.button
        onClick={onEnterAdmin}
        whileHover={{ scale: 1.05 }}
        className="mt-8 md:mt-12 flex items-center gap-2 px-6 py-3 bg-slate-900 text-white rounded-2xl font-bold text-sm shadow-xl hover:bg-slate-800 transition-all group"
      >
        <Lock size={18} className="group-hover:rotate-12 transition-transform" />
        Painel Administrativo
      </motion.button>
    </div>
  );
};

const Stock = ({ 
  stock, 
  onAddItem, 
  onUpdateItem, 
  onDeleteItem,
  notify
}: { 
  stock: StockItem[], 
  onAddItem: (data: any) => void,
  onUpdateItem: (id: string, data: any, collection?: string) => void,
  onDeleteItem: (id: string) => void,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [showBulkEntry, setShowBulkEntry] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('Todos');
  const [editingItem, setEditingItem] = useState<StockItem | null>(null);
  const [itemToDeleteStock, setItemToDeleteStock] = useState<StockItem | null>(null);
  const [newItem, setNewItem] = useState({ 
    id: '',
    name: '', 
    quantity: 0, 
    minQuantity: 100, 
    supplier: '',
    category: 'Matéria Prima',
    unit: 'kg'
  });

  const [bulkEntry, setBulkEntry] = useState({
    materialId: '',
    totalQuantity: 0,
    bagWeight: 25,
    supplier: '',
    batchNumber: '',
    type: 'MateriaPrima' as 'MateriaPrima' | 'Bobina',
    width: 0,
    micra: 0,
    color: ''
  });

  const categories = [
    'Matéria Prima', 
    'Pigmento', 
    'Tinta', 
    'Solvente', 
    'Retardador', 
    'Sacolas', 
    'Bobinas', 
    'Saco de Lixo', 
    'Outros'
  ];

  const units = ['kg', 'L', 'un', 'milheiro', 'bobina'];

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddStock(newItem); // Defined below or passed from App
    setShowAdd(false);
    setNewItem({ 
      id: '',
      name: '', 
      quantity: 0, 
      minQuantity: 100, 
      supplier: '',
      category: 'Matéria Prima',
      unit: 'kg'
    });
  };

  const onAddStock = async (itemData: any) => {
    const id = itemData.id || Date.now().toString();
    await setDoc(doc(db, 'stock', id), { ...itemData, id: id });
  };

  const handleBulkEntrySubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const material = stock.find(s => s.id === bulkEntry.materialId);
    if (!material) return;

    await onUpdateItem(bulkEntry.materialId, { quantity: material.quantity + Number(bulkEntry.totalQuantity) });
    
    setShowBulkEntry(false);
    notify("Estoque atualizado com sucesso!", 'success');
  };

  const handleEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingItem) return;
    await onUpdateItem(editingItem.id.toString(), editingItem);
    setEditingItem(null);
  };

  const handleDeleteStock = async () => {
    if (!itemToDeleteStock) return;
    await onDeleteItem(itemToDeleteStock.id.toString());
    setItemToDeleteStock(null);
  };

  const adjustQuantity = async (id: string, amount: number) => {
    const item = stock.find(s => s.id === id);
    if (!item) return;
    const newQty = Math.max(0, item.quantity + amount);
    await onUpdateItem(id, { quantity: newQty });
  };

  const filteredStock = stock.filter(item => {
    const matchesSearch = item.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
                         item.supplier.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesCategory = selectedCategory === 'Todos' || item.category === selectedCategory;
    return matchesSearch && matchesCategory;
  });

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Gestão de Estoque</h2>
          <p className="text-slate-500 text-sm">Controle de insumos, materiais e produtos acabados.</p>
        </div>
        <div className="flex gap-2">
          <button 
            onClick={() => setShowBulkEntry(true)}
            className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-indigo-200"
          >
            <FileUp size={20} /> Entrada por Lote
          </button>
          <button 
            onClick={() => setShowAdd(true)}
            className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-blue-200"
          >
            <Plus size={20} /> Novo Material
          </button>
        </div>
      </div>

      {/* Filtros e Categorias */}
      <div className="grid grid-cols-1 lg:grid-cols-4 gap-6">
        <div className="lg:col-span-1 space-y-4">
          <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
            <h3 className="text-xs font-bold text-slate-400 uppercase mb-4 tracking-wider">Categorias</h3>
            <div className="flex flex-col gap-1">
              <button 
                onClick={() => setSelectedCategory('Todos')}
                className={`text-left px-3 py-2 rounded-lg text-sm font-medium transition-colors ${selectedCategory === 'Todos' ? 'bg-blue-50 text-blue-600' : 'text-slate-600 hover:bg-slate-50'}`}
              >
                Todos os Itens
              </button>
              {categories.map(cat => (
                <button 
                  key={`filter-${cat}`}
                  onClick={() => setSelectedCategory(cat)}
                  className={`text-left px-3 py-2 rounded-lg text-sm font-medium transition-colors ${selectedCategory === cat ? 'bg-blue-50 text-blue-600' : 'text-slate-600 hover:bg-slate-50'}`}
                >
                  {cat}
                </button>
              ))}
            </div>
          </div>

          <div className="bg-blue-600 p-6 rounded-2xl text-white shadow-lg shadow-blue-100">
            <AlertTriangle className="mb-3 opacity-80" size={24} />
            <h4 className="font-bold mb-1">Alerta de Estoque</h4>
            <p className="text-blue-100 text-xs leading-relaxed">
              {stock.filter(i => i.quantity < i.minQuantity).length} itens estão abaixo do nível mínimo de segurança.
            </p>
          </div>
        </div>

        <div className="lg:col-span-3 space-y-4">
          <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm flex gap-4">
            <div className="flex-1 relative">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
              <input 
                type="text"
                placeholder="Pesquisar material ou fornecedor..."
                className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
              />
            </div>
          </div>

          <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-100">
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Material</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Categoria</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Quantidade</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Mínimo</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Status</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Ações</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-50">
                  {filteredStock.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="p-12 text-center text-slate-500">
                        Nenhum item encontrado nesta categoria.
                      </td>
                    </tr>
                  ) : (
                    filteredStock.map(item => (
                      <tr key={item.id} className="hover:bg-slate-50/50 transition-colors">
                        <td className="p-4">
                          <p className="font-bold text-slate-800">{item.name}</p>
                          <p className="text-[10px] text-slate-400 uppercase font-bold">{item.supplier}</p>
                        </td>
                        <td className="p-4">
                          <span className="text-xs font-medium text-slate-500 bg-slate-100 px-2 py-1 rounded-lg">
                            {item.category}
                          </span>
                        </td>
                        <td className="p-4">
                          <div className="flex items-center gap-2">
                            <button 
                              onClick={() => adjustQuantity(item.id, -1)}
                              className="p-1 bg-slate-100 hover:bg-red-100 hover:text-red-600 rounded transition-colors"
                            >
                              <Minus size={12} />
                            </button>
                            <span className="font-mono font-bold text-slate-700 min-w-[40px] text-center">{item.quantity}</span>
                            <button 
                              onClick={() => adjustQuantity(item.id, 1)}
                              className="p-1 bg-slate-100 hover:bg-emerald-100 hover:text-emerald-600 rounded transition-colors"
                            >
                              <Plus size={12} />
                            </button>
                            <span className="text-[10px] text-slate-400 uppercase">{item.unit || 'kg'}</span>
                          </div>
                        </td>
                        <td className="p-4 text-slate-500 font-mono text-sm">{item.minQuantity}</td>
                        <td className="p-4">
                          {item.quantity < item.minQuantity ? (
                            <span className="inline-flex items-center gap-1 text-[10px] font-black text-red-600 bg-red-50 px-2 py-1 rounded uppercase border border-red-100 animate-pulse">
                              <AlertTriangle size={10} /> Reposição
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-[10px] font-black text-emerald-600 bg-emerald-50 px-2 py-1 rounded uppercase border border-emerald-100">
                              <CheckCircle2 size={10} /> Normal
                            </span>
                          )}
                        </td>
                        <td className="p-4">
                          <div className="flex items-center justify-center gap-1">
                            <button 
                              onClick={() => setEditingItem(item)}
                              className="p-1.5 bg-blue-600 text-white rounded hover:opacity-80 transition-all"
                              title="Editar"
                            >
                              <Edit size={14} />
                            </button>
                            <button 
                              onClick={() => setItemToDeleteStock(item)}
                              className="p-1.5 bg-red-600 text-white rounded hover:opacity-80 transition-all"
                              title="Excluir"
                            >
                              <Trash2 size={14} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>

      <AnimatePresence>
        {showBulkEntry && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Entrada por Lote</h3>
                <button onClick={() => setShowBulkEntry(false)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleBulkEntrySubmit} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Tipo de Entrada</label>
                    <div className="flex bg-slate-100 p-1 rounded-xl gap-1">
                      {['MateriaPrima', 'Bobina'].map(t => (
                        <button 
                          key={t}
                          type="button"
                          onClick={() => setBulkEntry({...bulkEntry, type: t as any})}
                          className={`flex-1 py-2 px-1 rounded-lg font-bold text-[10px] transition-all ${bulkEntry.type === t ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:bg-white/50'}`}
                        >
                          {t === 'MateriaPrima' ? 'Matéria Prima' : 'Bobina Semiacabada'}
                        </button>
                      ))}
                    </div>
                  </div>

                  {bulkEntry.type === 'Bobina' && (
                    <div className="md:col-span-2 grid grid-cols-3 gap-2 bg-blue-50/50 p-4 rounded-2xl border border-blue-100/50">
                      <div>
                        <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1">Largura (cm)</label>
                        <input 
                          type="number"
                          className="w-full p-2 bg-white border border-blue-100 rounded-lg text-xs"
                          value={bulkEntry.width}
                          onChange={e => setBulkEntry({...bulkEntry, width: Number(e.target.value)})}
                          placeholder="Ex: 58"
                        />
                      </div>
                      <div>
                        <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1">Espessura (Micra)</label>
                        <input 
                          type="number"
                          className="w-full p-2 bg-white border border-blue-100 rounded-lg text-xs"
                          value={bulkEntry.micra}
                          onChange={e => setBulkEntry({...bulkEntry, micra: Number(e.target.value)})}
                          placeholder="Ex: 18"
                        />
                      </div>
                      <div>
                        <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1">Cor</label>
                        <input 
                          className="w-full p-2 bg-white border border-blue-100 rounded-lg text-xs"
                          value={bulkEntry.color}
                          onChange={e => setBulkEntry({...bulkEntry, color: e.target.value})}
                          placeholder="Ex: Transp"
                        />
                      </div>
                    </div>
                  )}
                  
                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Material</label>
                    <select 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.materialId}
                      onChange={e => setBulkEntry({...bulkEntry, materialId: e.target.value})}
                    >
                      <option value="">Selecione o material...</option>
                      {stock.map(item => (
                        <option key={item.id} value={item.id}>{item.name} ({item.unit})</option>
                      ))}
                    </select>
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Total</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={bulkEntry.totalQuantity}
                      onChange={e => setBulkEntry({...bulkEntry, totalQuantity: Number(e.target.value)})}
                      placeholder="Ex: 1000"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Peso por Saco/Unid</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={bulkEntry.bagWeight}
                      onChange={e => setBulkEntry({...bulkEntry, bagWeight: Number(e.target.value)})}
                      placeholder="Ex: 25"
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.supplier}
                      onChange={e => setBulkEntry({...bulkEntry, supplier: e.target.value})}
                      placeholder="Nome do fornecedor"
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Número do Lote</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.batchNumber}
                      onChange={e => setBulkEntry({...bulkEntry, batchNumber: e.target.value})}
                      placeholder="Ex: LOT-2024-001"
                    />
                  </div>
                </div>

                <div className="bg-blue-50 p-4 rounded-2xl border border-blue-100">
                  <p className="text-sm text-blue-700 font-medium">
                    Serão geradas <span className="font-bold">{bulkEntry.bagWeight > 0 ? Math.floor(bulkEntry.totalQuantity / bulkEntry.bagWeight) : 0}</span> etiquetas individuais.
                  </p>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setShowBulkEntry(false)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-indigo-600 text-white p-4 rounded-2xl font-bold hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-100"
                  >
                    Gerar Etiquetas
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {editingItem && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Editar Material</h3>
                <button onClick={() => setEditingItem(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleEdit} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2 grid grid-cols-1 md:grid-cols-3 gap-4">
                    <div className="md:col-span-1">
                      <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Código / ID</label>
                      <input 
                        className="w-full p-4 bg-slate-100 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono font-bold"
                        value={editingItem.id}
                        disabled
                        placeholder="ID do item"
                      />
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Nome do Material</label>
                      <input 
                        required
                        className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                        value={editingItem.name}
                        onChange={e => setEditingItem({...editingItem, name: e.target.value})}
                      />
                    </div>
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Categoria</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.category}
                      onChange={e => setEditingItem({...editingItem, category: e.target.value})}
                    >
                      {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Unidade</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.unit}
                      onChange={e => setEditingItem({...editingItem, unit: e.target.value})}
                    >
                      {units.map(u => <option key={u} value={u}>{u}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Atual</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={editingItem.quantity}
                      onChange={e => setEditingItem({...editingItem, quantity: Number(e.target.value)})}
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Mínimo de Segurança</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={editingItem.minQuantity}
                      onChange={e => setEditingItem({...editingItem, minQuantity: Number(e.target.value)})}
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.supplier}
                      onChange={e => setEditingItem({...editingItem, supplier: e.target.value})}
                    />
                  </div>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setEditingItem(null)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-blue-600 text-white p-4 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Atualizar Material
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {itemToDeleteStock && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ y: 20, opacity: 0 }}
              animate={{ y: 0, opacity: 1 }}
              exit={{ y: 20, opacity: 0 }}
              transition={{ duration: 0.2, ease: "easeOut" }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-sm shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold text-red-600">Excluir Material</h3>
                <button onClick={() => setItemToDeleteStock(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <div className="space-y-4">
                <p className="text-sm text-slate-600">Tem certeza que deseja excluir <strong>{itemToDeleteStock.name}</strong> do estoque?</p>
                <div className="flex gap-3">
                  <button 
                    key="cancel-del"
                    onClick={() => setItemToDeleteStock(null)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Não
                  </button>
                  <button 
                    key="confirm-del"
                    onClick={handleDeleteStock}
                    className="flex-1 bg-red-600 text-white p-4 rounded-2xl font-bold hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                  >
                    Sim, Excluir
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Novo Material</h3>
                <button onClick={() => setShowAdd(false)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleAdd} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2 grid grid-cols-1 md:grid-cols-3 gap-4">
                    <div className="md:col-span-1">
                      <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider font-black text-blue-600">Código interno</label>
                      <input 
                        required
                        className="w-full p-4 bg-blue-50 border border-blue-100 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono font-bold"
                        value={newItem.id}
                        onChange={e => setNewItem({...newItem, id: e.target.value})}
                        placeholder="Ex: PIG-001"
                      />
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Nome do Material</label>
                      <input 
                        required
                        className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                        value={newItem.name}
                        onChange={e => setNewItem({...newItem, name: e.target.value})}
                        placeholder="Ex: Polietileno Virgem"
                      />
                    </div>
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Categoria</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.category}
                      onChange={e => setNewItem({...newItem, category: e.target.value})}
                    >
                      {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Unidade</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.unit}
                      onChange={e => setNewItem({...newItem, unit: e.target.value})}
                    >
                      {units.map(u => <option key={u} value={u}>{u}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Atual</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={newItem.quantity}
                      onChange={e => setNewItem({...newItem, quantity: Number(e.target.value)})}
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Mínimo de Segurança</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={newItem.minQuantity}
                      onChange={e => setNewItem({...newItem, minQuantity: Number(e.target.value)})}
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Empresa / Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-bold"
                      value={newItem.supplier}
                      onChange={e => setNewItem({...newItem, supplier: e.target.value})}
                      placeholder="Nome da empresa fornecedora"
                    />
                  </div>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setShowAdd(false)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-blue-600 text-white p-4 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Salvar no Estoque
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Clients = ({ clients, onAdd }: { clients: Client[], onAdd: (data: any) => void }) => {
  const [showAdd, setShowAdd] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [newClient, setNewClient] = useState({
    name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: ''
  });

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAdd(newClient);
    setShowAdd(false);
    setNewClient({ name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: '' });
  };

  const filteredClients = clients.filter(c => 
    c.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
    c.cnpj.includes(searchTerm)
  );

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Clientes</h2>
          <p className="text-slate-500 text-sm">Gerenciamento de carteira de clientes da SouPlastic.</p>
        </div>
        <button 
          onClick={() => setShowAdd(true)}
          className="bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-2xl flex items-center gap-2 transition-all shadow-lg shadow-blue-100 font-bold"
        >
          <Plus size={20} /> Novo Cliente
        </button>
      </div>

      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
        <div className="relative">
          <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={20} />
          <input 
            type="text"
            placeholder="Buscar por nome ou CNPJ..."
            className="w-full pl-12 pr-4 py-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
          />
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        {filteredClients.map(client => (
          <motion.div 
            key={`cli-${client.id}`}
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm hover:shadow-md transition-all group"
          >
            <div className="flex items-start justify-between mb-4">
              <div className="w-12 h-12 bg-blue-50 text-blue-600 rounded-2xl flex items-center justify-center font-bold text-xl">
                {client.name.charAt(0)}
              </div>
              <span className="text-[10px] font-black text-slate-300 uppercase tracking-widest">{client.id}</span>
            </div>
            <h4 className="font-bold text-slate-800 text-lg mb-1 group-hover:text-blue-600 transition-colors">{client.name}</h4>
            <p className="text-sm text-slate-400 font-medium mb-4">{client.cnpj}</p>
            
            <div className="space-y-2 pt-4 border-t border-slate-50">
              <div className="flex items-center gap-2 text-sm text-slate-500">
                <div className="w-2 h-2 rounded-full bg-slate-200" />
                <span className="truncate">{client.address}</span>
              </div>
              <div className="flex items-center gap-2 text-sm text-slate-500">
                <div className="w-2 h-2 rounded-full bg-slate-200" />
                <span>{client.phone}</span>
              </div>
            </div>
          </motion.div>
        ))}
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-50" onClick={() => setShowAdd(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-[32px] p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Novo Cliente</h3>
                <button onClick={() => setShowAdd(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleAdd} className="space-y-5">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Razão Social / Nome</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.name}
                      onChange={e => setNewClient({...newClient, name: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Nome Fantasia</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.fantasyName}
                      onChange={e => setNewClient({...newClient, fantasyName: e.target.value})}
                    />
                  </div>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">CNPJ</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.cnpj}
                      onChange={e => setNewClient({...newClient, cnpj: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">E-mail</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.email}
                      onChange={e => setNewClient({...newClient, email: e.target.value})}
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Endereço</label>
                  <input 
                    required
                    className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                    value={newClient.address}
                    onChange={e => setNewClient({...newClient, address: e.target.value})}
                  />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">CEP</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.cep}
                      onChange={e => setNewClient({...newClient, cep: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Cidade/UF</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.city}
                      onChange={e => setNewClient({...newClient, city: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Telefone</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.phone}
                      onChange={e => setNewClient({...newClient, phone: e.target.value})}
                    />
                  </div>
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-5 rounded-2xl font-bold text-lg hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 mt-4">
                  Cadastrar Cliente
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

// --- Bobina Allocation Component ---
const Orders = ({ 
  orders,
  clients,
  products,
  stock,
  production, 
  deliveryNotes,
  onAdvanceOP, 
  onRefreshProduction,
  onCreateOrder,
  onDeleteOrder,
  onDeliverOrder,
  onAddItem,
  viewingOP,
  setViewingOP,
  downloadOPs,
  draftOrder,
  onClearDraft,
  notify
}: { 
  orders: Order[],
  clients: Client[],
  products: Product[],
  stock: StockItem[],
  production: ProductionOP[], 
  deliveryNotes: DeliveryNote[],
  onAdvanceOP: (op: ProductionOP) => void,
  onRefreshProduction: () => void,
  onCreateOrder: (data: any) => void,
  onDeleteOrder: (id: string) => void,
  onDeliverOrder: (id: string) => Promise<any>,
  onAddItem: (collection: string, data: any) => Promise<any>,
  viewingOP: ProductionOP | null,
  setViewingOP: (op: ProductionOP | null) => void,
  downloadOPs: (id: string) => void,
  draftOrder?: any,
  onClearDraft: () => void,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [showAddProduct, setShowAddProduct] = useState(false);
  const [ordersTab, setOrdersTab] = useState<'ativos' | 'historico'>('ativos');
  const [showAddClient, setShowAddClient] = useState(false);
  const [selectedOrder, setSelectedOrder] = useState<Order | null>(null);
  const [clientSearch, setClientSearch] = useState('');
  const [productSearch, setProductSearch] = useState('');
  const [showClientResults, setShowClientResults] = useState(false);
  const [showProductResults, setShowProductResults] = useState(false);
  const [orderToDelete, setOrderToDelete] = useState<string | null>(null);
  const [isParsingPDF, setIsParsingPDF] = useState(false);
  const [editingItemIdx, setEditingItemIdx] = useState<number | null>(null);
  const [tempEditItem, setTempEditItem] = useState<OrderItem | null>(null);
  
  // States para editar item de PEDIDO EXISTENTE
  const [editingOrderDetails, setEditingOrderDetails] = useState<{
    order: Order,
    itemIdx: number,
    item: OrderItem,
    op: ProductionOP
  } | null>(null);

  const [editForm, setEditForm] = useState({
    productId: '',
    productName: '',
    quantity: 0,
    unitPrice: 0,
    calculatedWeight: 0
  });

  const handleSaveExistingOrderItem = async () => {
    if (!editingOrderDetails) return;
    try {
      const { order, itemIdx, op } = editingOrderDetails;
      
      // 1. Atualizar Pedido no Firestore
      const newItems = [...order.items];
      newItems[itemIdx] = {
        ...newItems[itemIdx],
        productId: editForm.productId,
        productName: editForm.productName,
        quantity: Number(editForm.quantity),
        unitPrice: Number(editForm.unitPrice),
        calculatedWeight: Number(editForm.calculatedWeight)
      };
      
      const totalPrice = newItems.reduce((acc, item) => acc + (item.quantity * item.unitPrice), 0);
      const totalWeight = newItems.reduce((acc, item) => acc + (item.calculatedWeight || 0), 0);

      await updateDoc(doc(db, 'orders', order.id), { 
        items: newItems,
        totalValue: totalPrice,
        totalWeight: totalWeight
      });
      
      // 2. Atualizar OP de Produção correspondente
      await updateDoc(doc(db, 'production', op.id), {
        productName: editForm.productName,
        quantity: Number(editForm.quantity),
        targetWeight: Number(editForm.calculatedWeight)
      });
      
      // Logan a ação (usando addDoc diretamente por estarmos no component)
      await addDoc(collection(db, 'system_logs'), {
        action: 'Item de Pedido Editado',
        details: `Item ${editForm.productName} do pedido #${order.id} foi atualizado manualmente via administrativo`,
        category: 'Pedido',
        timestamp: new Date().toISOString(),
        user: auth.currentUser?.email || 'Sistema'
      });
      
      setSelectedOrder(prev => prev ? { 
        ...prev, 
        items: newItems,
        totalValue: totalPrice,
        totalWeight: totalWeight 
      } : null);
      
      setEditingOrderDetails(null);
      notify("Item atualizado com sucesso!", 'success');
    } catch (err: any) {
      notify("Erro ao atualizar item: " + err.message, 'error');
    }
  };

  const pdfInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (draftOrder) {
      setNewOrder({
        clientId: draftOrder.clientId,
        items: draftOrder.items
      });
      setShowAdd(true);
      onClearDraft();
    }
  }, [draftOrder]);

  const handlePDFImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsingPDF(true);
    const reader = new FileReader();
    const prevClientId = newOrder.clientId; // Guardar valor atual antes do async
    reader.onload = async () => {
      try {
        const typedarray = new Uint8Array(reader.result as ArrayBuffer);
        const pdf = await pdfjsLib.getDocument(typedarray).promise;
        let fullText = "";

        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageLines: Record<number, {text: string, x: number}[]> = {};
          
          // Agrupar itens por linha Y com tolerância de 5 pixels para evitar quebras em tabelas
          textContent.items.forEach((item: any) => {
            const y = Math.round(item.transform[5]);
            // Encontrar uma chave Y existente dentro de uma pequena margem
            const existingY = Object.keys(pageLines).map(Number).find(key => Math.abs(key - y) <= 5);
            const targetY = existingY !== undefined ? existingY : y;
            
            if (!pageLines[targetY]) pageLines[targetY] = [];
            pageLines[targetY].push({ text: item.str, x: item.transform[4] });
          });
          
          // Ordenar linhas de cima para baixo
          const sortedY = Object.keys(pageLines).map(Number).sort((a, b) => b - a);
          sortedY.forEach(y => {
            // Ordenar itens da esquerda para a direita (X)
            const lineItems = pageLines[y].sort((a, b) => a.x - b.x);
            fullText += lineItems.map(i => i.text).join(" ") + "\n";
          });
        }

        // --- Parsing Determinístico ---
        
        // 1. Cliente (Razão Social)
        // Mais flexível para pegar qualquer coisa após Razão Social
        const clientMatch = fullText.match(/Razão\s+Social[:\s]+([^\n\r]+)/i);
        const extractedClientName = clientMatch ? clientMatch[1].trim() : "";

        // 2. Itens do Pedido
        const parsedItems: OrderItem[] = [];
        const lines = fullText.split("\n");
        let isHeaderFound = false;

        for (const line of lines) {
          const cleanLine = line.trim();
          if (!cleanLine) continue;

          // Detectar cabeçalho com regex flexível (aceita variações de pontos e espaços)
          if (/NOME\s+QTD\.?\s+VR\.?\s+UNIT\.?/i.test(cleanLine)) {
            isHeaderFound = true;
            continue;
          }

          if (isHeaderFound) {
            // Ignorar linhas totais se existirem
            if (cleanLine.toLowerCase().includes("total")) continue;

            const parts = cleanLine.split(/\s+/);
            if (parts.length >= 3) {
              const priceStr = parts.pop()?.replace('.', '').replace(',', '.') || '0';
              const qtyStr = parts.pop()?.replace('.', '').replace(',', '.') || '0';
              const name = parts.join(" ");

              const unitPrice = parseFloat(priceStr);
              const quantity = parseFloat(qtyStr);

              if (!isNaN(unitPrice) && !isNaN(quantity) && name.length > 3) {
                const foundProduct = products.find(p => p.name.toLowerCase().includes(name.toLowerCase()) || name.toLowerCase().includes(p.name.toLowerCase()));
                
                parsedItems.push({
                  productId: foundProduct?.id || 'manual',
                  productName: foundProduct?.name || name,
                  quantity: quantity,
                  unitPrice: unitPrice,
                  calculatedWeight: foundProduct ? (quantity / 1000) * (foundProduct.weightPerThousand || 0) : 0
                });
              }
            }
          }
        }

        if (parsedItems.length > 0) {
          let clientId = prevClientId;
          let clientSearchVal = clientSearch;

          if (extractedClientName) {
            const foundClient = clients.find(c => 
              c.name.toLowerCase().includes(extractedClientName.toLowerCase()) || 
              extractedClientName.toLowerCase().includes(c.name.toLowerCase())
            );
            if (foundClient) {
              clientId = foundClient.id;
              clientSearchVal = foundClient.name;
            } else {
              notify(`Pedido importado! Atenção: Cliente "${extractedClientName}" não encontrado na sua lista.`, 'error');
            }
          }

          setNewOrder(prev => ({
            ...prev,
            items: [...prev.items, ...parsedItems],
            clientId: clientId || prev.clientId
          }));
          setClientSearch(clientSearchVal);
          setShowAdd(true); // Abre o modal automaticamente ao importar
          notify(`Sucesso! ${parsedItems.length} itens importados do PDF.`, 'success');
        } else {
          notify("Não foi possível identificar itens neste PDF. Verifique se o formato está correto.", 'error');
        }

      } catch (err) {
        console.error("Erro ao ler PDF:", err);
        notify("Erro técnico ao processar o PDF. Certifique-se que o arquivo é válido.", 'error');
      } finally {
        setIsParsingPDF(false);
        if (e.target) e.target.value = '';
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const [newOrder, setNewOrder] = useState<{
    clientId: string;
    items: OrderItem[];
  }>({
    clientId: '',
    items: []
  });

  const [newClient, setNewClient] = useState({
    name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: ''
  });

  const [newItem, setNewItem] = useState<{
    productId: string;
    quantity: number;
    unitPrice: number;
  }>({
    productId: '',
    quantity: 0,
    unitPrice: 0
  });

  const [newProduct, setNewProduct] = useState<Product>({
    id: '', name: '', type: 'Sacola', width: 0, height: 0, micra: 0, color: '', weightPerThousand: 0, extrusion: '', cutting: '', materialMix: [], materialType: 'HD', filmType: 'Tubular', printType: 'Liso', printDescription: ''
  });

  const calculateWeight = (product: Product, quantity: number) => {
    const weight = (quantity / 1000) * (product.weightPerThousand || 0);
    return weight;
  };

  const handleAddItem = () => {
    const product = products.find(p => p.id === newItem.productId);
    if (!product) return;

    const weight = calculateWeight(product, newItem.quantity);
    const item: OrderItem = {
      productId: product.id,
      productName: product.name,
      quantity: newItem.quantity,
      unitPrice: newItem.unitPrice,
      calculatedWeight: typeof weight === 'number' && !isNaN(weight) ? Number(weight.toFixed(2)) : 0
    };

    setNewOrder(prev => ({ ...prev, items: [...prev.items, item] }));
    setNewItem({ productId: '', quantity: 0, unitPrice: 0 });
  };

  const handleAddOrder = async (e: React.FormEvent) => {
    e.preventDefault();
    const client = clients.find(c => c.id === newOrder.clientId);
    if (!client || newOrder.items.length === 0) return;

    await onCreateOrder({
      clientId: client.id,
      clientName: client.name,
      items: newOrder.items
    });
    setShowAdd(false);
    setNewOrder({ clientId: '', items: [] });
  };

  const handleDuplicateOrder = (order: Order) => {
    const client = clients.find(c => c.id === order.clientId);
    setNewOrder({
      clientId: order.clientId,
      items: order.items.map(item => ({
        productId: item.productId,
        productName: item.productName,
        quantity: item.quantity,
        unitPrice: item.unitPrice,
        calculatedWeight: item.calculatedWeight
      }))
    });
    setClientSearch(client?.name || '');
    onClearDraft();
    setSelectedOrder(null);
    setShowAdd(true);
  };

  const handleStartEditItem = (idx: number, item: OrderItem) => {
    setEditingItemIdx(idx);
    setTempEditItem({ ...item });
  };

  const handleSaveEditItem = () => {
    if (editingItemIdx === null || !tempEditItem) return;
    
    const product = products.find(p => p.id === tempEditItem.productId);
    const weight = product ? (tempEditItem.quantity / 1000) * (product.weightPerThousand || 0) : tempEditItem.calculatedWeight;

    const updatedItem = {
      ...tempEditItem,
      calculatedWeight: typeof weight === 'number' && !isNaN(weight) ? Number(weight.toFixed(2)) : tempEditItem.calculatedWeight
    };

    setNewOrder(prev => ({
      ...prev,
      items: prev.items.map((it, i) => i === editingItemIdx ? updatedItem : it)
    }));
    setEditingItemIdx(null);
    setTempEditItem(null);
  };

  const handleDeleteOrder = async (id: string) => {
    await onDeleteOrder(id);
    if (selectedOrder?.id === id) setSelectedOrder(null);
    setOrderToDelete(null);
  };

  const generateDeliveryNotePDF = (order: Order, items: any[], deliveryId?: string) => {
    const doc = new jsPDF();
    const client = clients.find(c => c.id === order.clientId);
    const pageWidth = doc.internal.pageSize.getWidth();
    const margin = 15;

    // --- Header ---
    doc.setFillColor(0, 102, 204); 
    doc.roundedRect(margin, 10, 15, 15, 3, 3, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(12);
    doc.setFont("helvetica", "bold");
    doc.text("S", margin + 7.5, 20, { align: "center" });

    doc.setTextColor(0, 0, 0);
    doc.setFontSize(14);
    doc.text("SOUPLASTIC", margin + 20, 18);
    doc.setFontSize(8);
    doc.setFont("helvetica", "normal");
    doc.text("CNPJ: 21.294.666/0001-70", margin + 20, 23);
    doc.text("RUA AMARO LEITE, 168 - SOCORRO", margin + 20, 27);
    doc.text("São Paulo/SP - CEP: 04763-060", margin + 20, 31);

    doc.setFontSize(9);
    doc.text("(11) 2615-4999", pageWidth - margin, 18, { align: "right" });
    doc.text("souza@souplastic.com.br", pageWidth - margin, 23, { align: "right" });
    doc.setFont("helvetica", "bold");
    doc.text("Vendedor: Veronica Araujo", pageWidth - margin, 28, { align: "right" });

    // --- Order Info Bar ---
    doc.setFillColor(240, 240, 240);
    doc.rect(margin, 38, pageWidth - (margin * 2), 8, 'F');
    doc.setFontSize(10);
    doc.setTextColor(0, 0, 0);
    doc.text(`NOTA DE ENTREGA - PEDIDO Nº ${order.id}`, pageWidth / 2, 43.5, { align: "center" });
    doc.text(new Date().toLocaleDateString('pt-BR'), pageWidth - margin - 2, 43.5, { align: "right" });

    // --- Delivery Date Bar ---
    doc.setFillColor(240, 240, 240);
    doc.rect(margin, 48, pageWidth - (margin * 2), 8, 'F');
    doc.setFont("helvetica", "bold");
    doc.text(`PRAZO DE ENTREGA: ${new Date(order.date).toLocaleDateString('pt-BR')}`, margin + 2, 53.5);

    // --- Dados do Cliente ---
    doc.setFillColor(230, 230, 230);
    doc.rect(margin, 58, pageWidth - (margin * 2), 6, 'F');
    doc.text("DADOS DO CLIENTE", margin + 2, 62.5);

    autoTable(doc, {
      startY: 64,
      margin: { left: margin, right: margin },
      theme: 'grid',
      styles: { fontSize: 8, cellPadding: 2 },
      columnStyles: {
        0: { fontStyle: 'bold', cellWidth: 30 },
        1: { cellWidth: 60 },
        2: { fontStyle: 'bold', cellWidth: 30 },
        3: { cellWidth: 60 },
      },
      body: [
        ["Razão social:", client?.name || "", "Nome fantasia:", client?.fantasyName || client?.name || ""],
        ["CNPJ/CPF:", client?.cnpj || "", "Endereço:", client?.address || ""],
        ["CEP:", client?.cep || "00000-000", "Cidade/UF:", client?.city || "São Paulo/SP"],
        ["Telefone:", client?.phone || "", "E-mail:", client?.email || "contato@cliente.com.br"]
      ]
    });

    const finalY = (doc as any).lastAutoTable.finalY + 5;
    doc.setFillColor(230, 230, 230);
    doc.rect(margin, finalY, pageWidth - (margin * 2), 6, 'F');
    doc.text("PRODUTOS SENDO ENTREGUES", margin + 2, finalY + 4.5);

    const tableData = items.map((item: any) => {
      const unitPrice = item.unitPrice || 0;
      const currentQty = item.currentDeliveryQuantity || item.quantity;
      const subtotal = currentQty * unitPrice;
      return [
        item.productId || "N/A",
        item.productName,
        currentQty.toLocaleString('pt-BR', { minimumFractionDigits: 0 }),
        unitPrice.toLocaleString('pt-BR', { minimumFractionDigits: 2 }),
        subtotal.toLocaleString('pt-BR', { minimumFractionDigits: 2 })
      ];
    });

    autoTable(doc, {
      startY: finalY + 6,
      margin: { left: margin, right: margin },
      head: [['CÓDIGO', 'DESCRIÇÃO', 'QTD', 'P. UNIT', 'TOTAL (R$)']],
      body: tableData,
      theme: 'striped',
      headStyles: { fillColor: [0, 102, 204], textColor: 255 },
      styles: { fontSize: 8 }
    });

    const totalY = (doc as any).lastAutoTable.finalY + 10;
    doc.setFontSize(10);
    doc.setFont("helvetica", "bold");
    const totalValue = items.reduce((acc: number, item: any) => {
      return acc + ((item.currentDeliveryQuantity || item.quantity) * (item.unitPrice || 0));
    }, 0);
    doc.text(`VALOR TOTAL DESTA ENTREGA: R$ ${totalValue.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`, pageWidth - margin, totalY, { align: "right" });

    doc.setFontSize(8);
    doc.setFont("helvetica", "normal");
    doc.text("Declaramos ter recebido os produtos constantes desta nota de entrega.", margin, totalY + 15);
    doc.line(margin, totalY + 30, margin + 80, totalY + 30);
    doc.text("ASSINATURA DO RECEBEDOR", margin + 40, totalY + 34, { align: "center" });

    doc.save(`Entrega_Pedido_${order.id}_${new Date().getTime()}.pdf`);
  };

  const handleDeliver = async (orderId: string) => {
    try {
      const deliveredItems = await onDeliverOrder(orderId.toString());
      notify(`${deliveredItems.length} itens processados para entrega!`, 'success');
      
      const order = orders.find(o => o.id === orderId);
      if (order) {
        generateDeliveryNotePDF(order, deliveredItems);
      }
    } catch (err: any) {
      notify(err.message, 'error');
    }
  };

  const handleAddProduct = async (e: React.FormEvent) => {
    e.preventDefault();
    
    // Validations requested by user
    if (!newProduct.extrusion || newProduct.extrusion.trim() === '') {
      notify("Por favor, informe o valor da Extrusão. Este campo é obrigatório.", 'error');
      return;
    }

    if (!newProduct.cutting || newProduct.cutting.trim() === '') {
      notify("Por favor, informe o Corte (Fundo ou Lateral + Medida). Este campo é obrigatório.", 'error');
      return;
    }

    if (newProduct.printType === 'Impresso' && (!newProduct.printDescription || newProduct.printDescription.trim() === '')) {
      notify("Para produtos impressos, a descrição da impressão é obrigatória.", 'error');
      return;
    }

    await onAddItem('products', { ...newProduct, density: 0.92 });
    setShowAddProduct(false);
    setNewProduct({ id: '', name: '', type: 'Sacola', width: 0, height: 0, micra: 0, color: '', weightPerThousand: 0, extrusion: '', cutting: '', materialMix: [], materialType: 'HD', filmType: 'Tubular', printType: 'Liso', printDescription: '' });
  };

  const handleAddClient = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddItem('clients', newClient);
    setShowAddClient(false);
    setNewClient({ name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: '' });
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Pedidos</h2>
          <p className="text-slate-500 text-sm">Gerencie os pedidos e o catálogo de produtos.</p>
          
          <div className="flex bg-slate-100 p-1 rounded-xl mt-4 w-fit">
            <button 
              onClick={() => setOrdersTab('ativos')}
              className={`px-4 py-1.5 rounded-lg text-xs font-bold transition-all ${ordersTab === 'ativos' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
            >
              Em Processo
            </button>
            <button 
              onClick={() => setOrdersTab('historico')}
              className={`px-4 py-1.5 rounded-lg text-xs font-bold transition-all ${ordersTab === 'historico' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
            >
              Histórico / Entregues
            </button>
          </div>
        </div>
        <div className="flex gap-2 self-start mt-2">
          <button 
            onClick={() => pdfInputRef.current?.click()}
            disabled={isParsingPDF}
            className="bg-amber-100 hover:bg-amber-200 text-amber-700 px-4 py-2 rounded-xl flex items-center gap-2 transition-all font-bold text-sm border border-amber-200 shadow-sm"
          >
            {isParsingPDF ? <Loader2 size={18} className="animate-spin" /> : <FileText size={18} />}
            {isParsingPDF ? 'Lendo...' : 'Importar PDF'}
          </button>
          <input 
            type="file" 
            accept="application/pdf" 
            className="hidden" 
            ref={pdfInputRef} 
            onChange={handlePDFImport} 
          />
          <button onClick={() => setShowAddProduct(true)} className="bg-slate-100 hover:bg-slate-200 text-slate-700 px-4 py-2 rounded-xl flex items-center gap-2 transition-colors font-bold text-sm">
            <Plus size={18} /> Novo Produto
          </button>
          <button onClick={() => setShowAdd(true)} className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors font-bold text-sm shadow-lg shadow-blue-100">
            <Plus size={18} /> Novo Pedido
          </button>
        </div>
      </div>

      <div className="flex flex-col gap-4">
        {(() => {
          const filtered = (orders || []).filter(o => {
            if (ordersTab === 'ativos') return o.status !== 'Entregue';
            return o.status === 'Entregue';
          });
          
          if (filtered.length === 0) {
            return (
              <div className="bg-white p-16 rounded-[32px] border border-dashed border-slate-200 text-center">
                <Box className="mx-auto text-slate-200 mb-4" size={48} />
                <p className="text-slate-400 font-bold uppercase text-[10px] tracking-[0.2em]">Nenhum pedido encontrado</p>
                <p className="text-slate-500 text-sm mt-1">{ordersTab === 'ativos' ? 'Todos os pedidos foram atendidos ou não há pedidos novos.' : 'O histórico aparecerá aqui após as entregas serem realizadas.'}</p>
              </div>
            );
          }
          
          return filtered.map(order => {
            const orderOPs = (production || []).filter(p => String(p.orderId) === String(order.id));
            const totalOrdered = orderOPs.reduce((acc, p) => acc + (p.quantity || 0), 0);
            const totalFinished = orderOPs.reduce((acc, p) => acc + (p.finishedQuantity || 0), 0);
            const percentage = totalOrdered > 0 ? Math.round((totalFinished / totalOrdered) * 100) : 0;
            
            const allReady = (percentage >= 100 && totalOrdered > 0) || (orderOPs.length > 0 && orderOPs.every(p => p.status === 'Finalizado' || p.status === 'Entregue'));
            
            return (
              <motion.div 
                key={order.id} 
                initial={{ opacity: 0, y: 10 }} 
                animate={{ opacity: 1, y: 0 }} 
                className={`p-5 rounded-[24px] shadow-sm border transition-all cursor-pointer group relative flex flex-col md:flex-row md:items-center justify-between gap-6 ${
                  allReady ? 'bg-emerald-50/50 border-emerald-100 shadow-emerald-50' : 'bg-white border-slate-100 hover:shadow-md'
                }`}
                onClick={() => setSelectedOrder(order)}
              >
                {/* Esquerda: Cliente e Info */}
                <div className="flex-1 md:min-w-[200px]">
                  <div className="flex items-center gap-2 mb-1">
                    <span className="text-[10px] font-black text-slate-300 uppercase tracking-widest">#{order.id}</span>
                    <span className={`text-[8px] font-black px-1.5 py-0.5 rounded-md ${
                      allReady ? 'bg-emerald-100 text-emerald-600' : 'bg-blue-50 text-blue-600'
                    }`}>
                      {percentage}% {allReady ? 'PRONTO' : 'CONCLUÍDO'}
                    </span>
                  </div>
                  <h4 className="font-bold text-slate-800 text-lg group-hover:text-blue-600 transition-colors leading-tight">{order.clientName}</h4>
                  <p className="text-xs text-slate-400 font-medium">{new Date(order.date).toLocaleDateString('pt-BR')}</p>
                </div>
                
                {/* Meio: Progress Bar */}
                <div className="flex-1 max-w-md hidden md:block">
                  <div className="flex justify-between items-center mb-1.5">
                    <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Produção</span>
                    <span className="text-[10px] font-bold text-slate-900">{totalFinished} / {totalOrdered}</span>
                  </div>
                  <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
                    <motion.div 
                      initial={{ width: 0 }}
                      animate={{ width: `${percentage}%` }}
                      className={`h-full ${allReady ? 'bg-emerald-500' : 'bg-blue-600'}`}
                    />
                  </div>
                </div>
                
                {/* Direita: Valor e Ações */}
                <div className="flex items-center justify-between md:justify-end gap-8">
                  <div className="text-right">
                    <p className="text-xs font-bold text-slate-400 uppercase tracking-tighter">Valor Total</p>
                    <p className="text-xl font-black text-slate-900 tracking-tighter">R$ {order.totalValue.toLocaleString('pt-BR')}</p>
                  </div>

                  <div className="flex gap-2">
                    <button 
                      onClick={(e) => { e.stopPropagation(); handleDuplicateOrder(order); }}
                      className="p-3 bg-slate-50 text-slate-400 hover:bg-blue-50 hover:text-blue-600 rounded-xl transition-all"
                      title="Duplicar Pedido"
                    >
                      <Copy size={18} />
                    </button>
                    <button 
                      onClick={(e) => { e.stopPropagation(); downloadOPs(order.id); }}
                      className="p-3 bg-slate-50 text-slate-400 hover:bg-blue-50 hover:text-blue-600 rounded-xl transition-all"
                      title="Baixar OPs"
                    >
                      <FileDown size={18} />
                    </button>
                    <button 
                      onClick={(e) => { e.stopPropagation(); setOrderToDelete(order.id); }}
                      className="p-3 bg-slate-50 text-slate-400 hover:bg-red-50 hover:text-red-600 rounded-xl transition-all"
                      title="Excluir Pedido"
                    >
                      <Trash2 size={18} />
                    </button>
                  </div>
                </div>

                {/* Mobile Progress Bar (Visible only on small screens) */}
                <div className="absolute bottom-0 left-0 w-full h-1 md:hidden">
                  <div 
                    className={`h-full ${allReady ? 'bg-emerald-500' : 'bg-blue-600'}`}
                    style={{ width: `${percentage}%` }}
                  />
                </div>
              </motion.div>
            );
          });
        })()}
      </div>

      {/* Modal Detalhes do Pedido */}
      <AnimatePresence>
        {selectedOrder && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-50 overflow-y-auto" onClick={() => setSelectedOrder(null)}>
            <motion.div 
              initial={{ y: 20, opacity: 0 }} 
              animate={{ y: 0, opacity: 1 }} 
              exit={{ y: 20, opacity: 0 }} 
              transition={{ duration: 0.2, ease: "easeOut" }}
              className="bg-white rounded-3xl p-6 md:p-10 w-[95%] max-w-4xl shadow-2xl my-8 relative max-h-[90vh] overflow-y-auto"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-start mb-10">
                <div>
                  <span className="text-xs font-black text-slate-300 uppercase tracking-widest">Detalhes do Pedido #{selectedOrder.id}</span>
                  <h3 className="text-3xl font-black text-slate-800">{selectedOrder.clientName}</h3>
                  <p className="text-slate-400 font-medium">{new Date(selectedOrder.date).toLocaleString('pt-BR')}</p>
                </div>
                <button onClick={() => setSelectedOrder(null)} className="p-3 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={32} className="text-slate-400" />
                </button>
              </div>

              <div className="space-y-6">
                <h5 className="font-bold text-slate-800 uppercase text-xs tracking-widest">Itens e Status de Produção</h5>
                <div className="space-y-3">
                  {(selectedOrder.items || []).map((item, idx) => {
                    const opId = `OP-${selectedOrder.id}-${idx}`;
                    const itemOP = (production || []).find(p => p.id === opId);
                    
                    return (
                      <div key={`order-item-${selectedOrder.id}-${idx}`} className={`p-6 rounded-3xl border flex flex-col md:flex-row md:items-center justify-between gap-4 transition-all ${
                        itemOP?.status === 'Finalizado' || itemOP?.status === 'Entregue'
                          ? 'bg-emerald-50/50 border-emerald-100'
                          : 'bg-slate-50 border-slate-100'
                      }`}>
                        <div className="flex items-center gap-4">
                          <div className="w-12 h-12 bg-white rounded-2xl flex items-center justify-center border border-slate-200 font-black text-slate-300">
                            {idx + 1}
                          </div>
                          <div>
                            <p className="font-bold text-slate-800">{item.productName}</p>
                            <div className="flex items-center gap-2 text-xs font-medium">
                              <span className="text-slate-500">{item.quantity} un pedido</span>
                              {itemOP?.finishedQuantity !== undefined && (
                                <span className="text-blue-600 font-bold">• {itemOP.finishedQuantity} un finalizado</span>
                              )}
                              {itemOP?.deliveredQuantity !== undefined && itemOP.deliveredQuantity > 0 && (
                                <span className="text-emerald-600 font-bold">• {itemOP.deliveredQuantity} un entregue</span>
                              )}
                              <span className="text-slate-400">• {item.calculatedWeight}kg • R$ {item.unitPrice}/un</span>
                            </div>
                            {itemOP?.photoUrl && (
                              <div className="mt-2 flex items-center gap-2">
                                <img 
                                  src={itemOP.photoUrl} 
                                  alt="Foto do item pronto" 
                                  className="w-10 h-10 rounded-lg object-cover border border-slate-200"
                                  referrerPolicy="no-referrer"
                                />
                              </div>
                            )}
                          </div>
                        </div>
                        
                        <div className="flex items-center gap-3">
                          {itemOP?.status !== 'Entregue' && itemOP?.status !== 'Finalizado' ? (
                            <button 
                              onClick={() => {
                                if (itemOP) {
                                  onAdvanceOP(itemOP);
                                } else {
                                  // Criar OP emergencial se não existir
                                  const opId = `OP-${selectedOrder.id}-${idx}`;
                                  const newOP: any = {
                                    id: opId,
                                    orderId: selectedOrder.id,
                                    client: selectedOrder.clientName,
                                    productId: item.productId,
                                    productName: item.productName,
                                    productType: 'Item de Pedido',
                                    quantity: item.quantity,
                                    targetWeight: item.calculatedWeight,
                                    status: 'Corte/Solda', // Status padrão para baixas de venda
                                    createdAt: new Date().toISOString(),
                                    finishedQuantity: 0,
                                    history: [{ step: 'Criação Emergencial', timestamp: new Date().toISOString() }]
                                  };
                                  
                                  setDoc(doc(db, 'production', opId), newOP).then(() => {
                                    onAdvanceOP(newOP);
                                  });
                                }
                              }}
                              className="flex items-center gap-2 px-6 py-3 rounded-2xl text-xs font-black uppercase tracking-widest transition-all shadow-lg hover:scale-105 active:scale-95 bg-blue-600 text-white shadow-blue-200"
                            >
                              <Camera size={18} /> Dar Baixa
                            </button>
                          ) : (itemOP?.status === 'Finalizado' || itemOP?.status === 'Entregue') ? (
                            <div className={`flex items-center gap-2 px-6 py-3 rounded-2xl text-xs font-black uppercase tracking-widest border-2 ${
                              itemOP.status === 'Entregue' ? 'bg-emerald-100 text-emerald-600 border-emerald-200' : 'bg-green-50 text-green-600 border-green-100'
                            }`}>
                              <CheckCircle2 size={18} /> {itemOP.status === 'Entregue' ? 'Entregue' : 'Finalizado'}
                            </div>
                          ) : (
                            <div className="px-6 py-3 bg-slate-200 text-slate-500 rounded-2xl text-xs font-black uppercase">
                              Aguardando
                            </div>
                          )}

                          {itemOP && (
                            <div className="flex gap-2">
                              <button 
                                onClick={() => setViewingOP(itemOP)}
                                className="p-3 bg-white text-slate-400 hover:text-blue-600 rounded-2xl border border-slate-200 transition-all shadow-sm"
                                title="Visualizar OP"
                              >
                                <Eye size={20} />
                              </button>
                              
                              {itemOP.status !== 'Entregue' && (
                                <button 
                                  onClick={() => {
                                    setEditingOrderDetails({ order: selectedOrder, itemIdx: idx, item, op: itemOP });
                                    setEditForm({
                                      productId: item.productId || '',
                                      productName: item.productName,
                                      quantity: item.quantity,
                                      unitPrice: item.unitPrice,
                                      calculatedWeight: item.calculatedWeight
                                    });
                                  }}
                                  className="p-3 bg-white text-slate-400 hover:text-amber-600 rounded-2xl border border-slate-200 transition-all shadow-sm"
                                  title="Editar Item"
                                >
                                  <Pencil size={20} />
                                </button>
                              )}
                            </div>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
                
                {/* Histórico de Entregas */}
                <div className="mt-8 space-y-4">
                  <h5 className="font-bold text-slate-800 uppercase text-xs tracking-widest flex items-center gap-2">
                     <Truck size={16} className="text-emerald-500" /> Histórico de Notas de Entrega
                  </h5>
                  
                  {deliveryNotes.filter(dn => String(dn.orderId) === String(selectedOrder.id)).length > 0 ? (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      {deliveryNotes.filter(dn => String(dn.orderId) === String(selectedOrder.id)).map((dn, dIdx) => (
                        <div key={dn.id} className="p-4 bg-emerald-50 border border-emerald-100 rounded-2xl flex items-center justify-between group hover:border-emerald-300 transition-all">
                          <div>
                            <p className="text-[10px] font-black text-emerald-600 uppercase tracking-tighter">Entrega #{dIdx + 1}</p>
                            <p className="text-sm font-bold text-slate-700">{new Date(dn.date).toLocaleDateString('pt-BR')} às {new Date(dn.date).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}</p>
                            <p className="text-[10px] font-medium text-slate-400">{dn.items.length} itens • R$ {dn.totalValue.toLocaleString('pt-BR')}</p>
                          </div>
                          <button 
                            onClick={() => generateDeliveryNotePDF(selectedOrder, dn.items, dn.id)}
                            className="p-3 bg-white text-emerald-600 rounded-xl shadow-sm border border-emerald-100 hover:bg-emerald-600 hover:text-white transition-all"
                            title="Baixar Nota Novamente"
                          >
                            <FileDown size={20} />
                          </button>
                        </div>
                      ))}
                    </div>
                  ) : selectedOrder.status === 'Entregue' ? (
                    <div className="p-8 bg-slate-50 border border-dashed border-slate-200 rounded-[24px] text-center">
                      <p className="text-slate-500 text-sm mb-4 italic">Não há registros de entregas parciais para este pedido antigo.</p>
                      <button 
                        onClick={() => {
                          const items = selectedOrder.items.map(item => ({
                            productId: item.productId || "N/A",
                            productName: item.productName,
                            quantity: item.quantity,
                            unitPrice: item.unitPrice
                          }));
                          generateDeliveryNotePDF(selectedOrder, items);
                        }}
                        className="inline-flex items-center gap-2 bg-emerald-600 text-white px-6 py-3 rounded-2xl text-sm font-bold hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-100"
                      >
                        <FileDown size={18} /> Gerar Nota de Entrega Completa
                      </button>
                    </div>
                  ) : (
                    <div className="p-6 bg-slate-50 border border-dashed border-slate-200 rounded-[24px] text-center">
                      <p className="text-slate-400 text-xs font-medium italic tracking-wide">As notas aparecerão aqui conforme as entregas forem sendo realizadas.</p>
                    </div>
                  )}
                </div>

                <div className="pt-6 border-t border-slate-100 flex flex-wrap items-center justify-between gap-4">
                  <div className="flex gap-6">
                    <div>
                      <p className="text-[10px] font-black text-slate-400 uppercase">Total</p>
                      <p className="text-xl font-black text-slate-900">R$ {selectedOrder.totalValue.toLocaleString('pt-BR')}</p>
                    </div>
                    <div>
                      <p className="text-[10px] font-black text-slate-400 uppercase">Peso</p>
                      <p className="text-xl font-black text-slate-900">{(selectedOrder.totalWeight || 0).toFixed(2)} kg</p>
                    </div>
                  </div>
                  
                  <div className="flex flex-wrap gap-2">
                    <button 
                      onClick={() => handleDuplicateOrder(selectedOrder)}
                      className="flex items-center gap-2 bg-indigo-50 text-indigo-600 px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-indigo-100 transition-all"
                    >
                      <Plus size={18} /> Duplicar
                    </button>
                    {selectedOrder.status !== 'Entregue' && (
                      <button 
                        onClick={() => handleDeliver(selectedOrder.id)}
                        className="flex items-center gap-2 bg-emerald-600 text-white px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-100"
                      >
                        <Truck size={18} /> Entregar
                      </button>
                    )}
                    <button 
                      onClick={() => downloadOPs(selectedOrder.id)}
                      className="flex items-center gap-2 bg-slate-900 text-white px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-slate-800 transition-all"
                    >
                      <FileDown size={18} /> OPs
                    </button>
                    <button 
                      onClick={() => setOrderToDelete(selectedOrder.id)}
                      className="flex items-center gap-2 bg-red-50 text-red-600 px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-red-100 transition-all"
                    >
                      <Trash2 size={18} /> Excluir
                    </button>
                  </div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Edição de Item de Pedido */}
      <AnimatePresence>
        {editingOrderDetails && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-[10000]">
            <motion.div 
              initial={{ y: 10, opacity: 0 }}
              animate={{ y: 0, opacity: 1 }}
              exit={{ y: 10, opacity: 0 }}
              transition={{ duration: 0.2 }}
              className="bg-white rounded-[40px] p-8 w-full max-w-lg shadow-2xl flex flex-col gap-6 border border-slate-100"
            >
              <div className="flex justify-between items-center">
                <div>
                  <h3 className="text-xl font-black text-slate-800 tracking-tight">Editar Item do Pedido</h3>
                  <p className="text-xs text-slate-500 font-medium italic">Pedido #{editingOrderDetails.order.id}</p>
                </div>
                <button 
                  onClick={() => setEditingOrderDetails(null)}
                  className="p-2 hover:bg-slate-100 rounded-full text-slate-400 transition-colors"
                >
                  <X size={24} />
                </button>
              </div>

              <div className="space-y-4">
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest pl-2">Código (Unid)</label>
                    <input 
                      type="text"
                      value={editForm.productId}
                      onChange={e => setEditForm({ ...editForm, productId: e.target.value })}
                      className="w-full p-4 bg-slate-50 rounded-2xl text-sm font-bold text-slate-700 outline-none focus:ring-2 focus:ring-blue-100 border border-transparent focus:border-blue-200 transition-all"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest pl-2">Nome do Produto</label>
                    <input 
                      type="text"
                      value={editForm.productName}
                      onChange={e => setEditForm({ ...editForm, productName: e.target.value })}
                      className="w-full p-4 bg-slate-50 rounded-2xl text-sm font-bold text-slate-700 outline-none focus:ring-2 focus:ring-blue-100 border border-transparent focus:border-blue-200 transition-all"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest pl-2">Quantidade (un)</label>
                    <input 
                      type="number"
                      value={editForm.quantity}
                      onChange={e => setEditForm({ ...editForm, quantity: Number(e.target.value) })}
                      className="w-full p-4 bg-slate-50 rounded-2xl text-sm font-bold text-slate-700 outline-none focus:ring-2 focus:ring-blue-100 border border-transparent focus:border-blue-200 transition-all"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest pl-2">Preço Unitário (R$)</label>
                    <input 
                      type="number"
                      step="0.01"
                      value={editForm.unitPrice}
                      onChange={e => setEditForm({ ...editForm, unitPrice: Number(e.target.value) })}
                      className="w-full p-4 bg-slate-50 rounded-2xl text-sm font-bold text-slate-700 outline-none focus:ring-2 focus:ring-blue-100 border border-transparent focus:border-blue-200 transition-all"
                    />
                  </div>
                </div>

                <div className="space-y-1">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest pl-2">Peso Calculado (kg)</label>
                  <input 
                    type="number"
                    step="0.01"
                    value={editForm.calculatedWeight}
                    onChange={e => setEditForm({ ...editForm, calculatedWeight: Number(e.target.value) })}
                    className="w-full p-4 bg-slate-50 rounded-2xl text-sm font-bold text-slate-700 outline-none focus:ring-2 focus:ring-blue-100 border border-transparent focus:border-blue-200 transition-all"
                  />
                </div>
              </div>

              <div className="pt-4 flex gap-3">
                <button 
                  onClick={() => setEditingOrderDetails(null)}
                  className="flex-1 p-4 rounded-2xl text-sm font-bold text-slate-500 hover:bg-slate-50 transition-all"
                >
                  Descartar
                </button>
                <button 
                  onClick={handleSaveExistingOrderItem}
                  className="flex-2 p-4 bg-blue-600 text-white rounded-2xl text-sm font-black uppercase tracking-widest shadow-lg shadow-blue-100 hover:bg-blue-700 transition-all"
                >
                  Salvar Alterações
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Pedido */}
      <AnimatePresence>
        {orderToDelete && (
          <div key="order-delete-confirm-overlay" className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-full max-w-sm shadow-2xl"
            >
              <h3 className="text-xl font-bold text-slate-900 mb-2">Confirmar Exclusão</h3>
              <p className="text-sm text-slate-500 mb-6">Tem certeza que deseja excluir o pedido <strong>#{orderToDelete}</strong>? Esta ação não pode ser desfeita.</p>
              
              <div className="grid grid-cols-2 gap-3">
                <button 
                  onClick={() => setOrderToDelete(null)}
                  className="p-4 rounded-2xl font-bold text-slate-400 hover:bg-slate-50 transition-all"
                >
                  Cancelar
                </button>
                <button 
                  onClick={() => handleDeleteOrder(orderToDelete)}
                  className="p-4 rounded-2xl font-bold bg-red-600 text-white hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                >
                  Excluir
                </button>
              </div>
            </motion.div>
          </div>
        )}

        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-50 overflow-y-auto" onClick={() => setShowAdd(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-10 w-[95%] max-w-5xl shadow-2xl my-8 relative max-h-[90vh] overflow-y-auto"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-10">
                <div>
                  <h3 className="text-3xl font-black text-slate-800">Lançar Novo Pedido</h3>
                  <p className="text-slate-400 font-medium">Preencha os dados do cliente e adicione os itens.</p>
                </div>
                <button onClick={() => setShowAdd(false)} className="p-3 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={32} className="text-slate-400" />
                </button>
              </div>
              
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                <div className="lg:col-span-1 space-y-6">
                  <div className="relative">
                    <div className="flex justify-between items-center mb-2">
                      <label className="block text-xs font-bold text-slate-400 uppercase tracking-wider">Cliente</label>
                      <button 
                        onClick={() => setShowAddClient(true)}
                        className="text-[10px] bg-blue-100 text-blue-600 px-2 py-1 rounded-lg font-bold hover:bg-blue-200 transition-all"
                      >
                        + Novo Cliente
                      </button>
                    </div>
                    <div className="relative">
                      <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
                      <input 
                        type="text"
                        placeholder="Pesquisar cliente..."
                        className="w-full pl-11 p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500"
                        value={clientSearch}
                        onChange={e => {
                          setClientSearch(e.target.value);
                          setShowClientResults(true);
                        }}
                        onFocus={() => setShowClientResults(true)}
                      />
                      {showClientResults && clientSearch && (
                        <div className="absolute z-10 w-full mt-2 bg-white border border-slate-200 rounded-2xl shadow-xl max-h-60 overflow-y-auto">
                          {clients.filter(c => c.name.toLowerCase().includes(clientSearch.toLowerCase())).map(c => (
                            <div 
                              key={`res-cli-${c.id}`}
                              className="p-4 hover:bg-blue-50 cursor-pointer border-b border-slate-50 last:border-0"
                              onClick={() => {
                                setNewOrder({...newOrder, clientId: c.id});
                                setClientSearch(c.name);
                                setShowClientResults(false);
                              }}
                            >
                              <p className="font-bold text-slate-800">{c.name}</p>
                              <p className="text-xs text-slate-400">{c.cnpj}</p>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="p-6 bg-blue-50 rounded-3xl border border-blue-100 relative">
                    <div className="flex justify-between items-center mb-4">
                      <h5 className="font-bold text-blue-900">Adicionar Item</h5>
                      <button 
                        onClick={() => setShowAddProduct(true)}
                        className="text-[10px] bg-blue-600 text-white px-2 py-1 rounded-lg font-bold hover:bg-blue-700 transition-all"
                      >
                        + Novo Produto
                      </button>
                    </div>
                    <div className="space-y-4">
                      <div className="relative">
                        <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-blue-400" size={16} />
                        <input 
                          type="text"
                          placeholder="Pesquisar produto..."
                          className="w-full pl-10 p-3 bg-white border border-blue-200 rounded-xl text-sm outline-none focus:ring-2 focus:ring-blue-500"
                          value={productSearch}
                          onChange={e => {
                            setProductSearch(e.target.value);
                            setShowProductResults(true);
                          }}
                          onFocus={() => setShowProductResults(true)}
                        />
                        {showProductResults && productSearch && (
                          <div className="absolute z-10 w-full mt-2 bg-white border border-blue-200 rounded-xl shadow-xl max-h-48 overflow-y-auto">
                            {products.filter(p => p.name.toLowerCase().includes(productSearch.toLowerCase()) || p.id.toLowerCase().includes(productSearch.toLowerCase())).map(p => (
                              <div 
                                key={`res-prd-${p.id}`}
                                className="p-3 hover:bg-blue-50 cursor-pointer border-b border-blue-50 last:border-0"
                                onClick={() => {
                                  setNewItem({...newItem, productId: p.id, unitPrice: 0}); // Preço pode ser carregado se existir no produto
                                  setProductSearch(`${p.id} - ${p.name}`);
                                  setShowProductResults(false);
                                }}
                              >
                                <p className="font-bold text-slate-800 text-sm">{p.id} - {p.name}</p>
                                <p className="text-[10px] text-slate-400">{p.type} | {p.width}x{p.height}x{p.micra}</p>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                      <div className="grid grid-cols-2 gap-3">
                        <div>
                          <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1 ml-1">Qtd</label>
                          <input type="number" placeholder="0" className="w-full p-3 bg-white border border-blue-200 rounded-xl text-sm" value={newItem.quantity || ''} onChange={e => setNewItem({...newItem, quantity: Number(e.target.value)})} />
                        </div>
                        <div>
                          <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1 ml-1">Preço Unit.</label>
                          <input type="number" placeholder="0.00" className="w-full p-3 bg-white border border-blue-200 rounded-xl text-sm" value={newItem.unitPrice || ''} onChange={e => setNewItem({...newItem, unitPrice: Number(e.target.value)})} />
                        </div>
                      </div>
                      <button 
                        onClick={handleAddItem} 
                        disabled={!newItem.productId || !newItem.quantity}
                        className="w-full bg-blue-600 text-white p-3 rounded-xl font-bold text-sm hover:bg-blue-700 transition-all disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        Adicionar ao Carrinho
                      </button>
                    </div>
                  </div>
                </div>

                <div className="lg:col-span-2">
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-2 tracking-wider">Itens do Pedido</label>
                  <div className="bg-slate-50 rounded-3xl p-6 min-h-[300px] border border-slate-100">
                    {newOrder.items.length === 0 ? (
                      <div className="h-full flex flex-col items-center justify-center text-slate-400 space-y-2">
                        <ShoppingCart size={48} strokeWidth={1} />
                        <p className="text-sm italic">Nenhum item adicionado ainda.</p>
                      </div>
                    ) : (
                      <div className="space-y-3">
                        {newOrder.items.map((item, idx) => (
                          <div key={idx} className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100">
                            {editingItemIdx === idx && tempEditItem ? (
                              <div className="space-y-3">
                                <div>
                                  <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Nome do Produto</label>
                                  <input 
                                    type="text" 
                                    className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold text-blue-600"
                                    value={tempEditItem.productName}
                                    onChange={e => setTempEditItem({...tempEditItem, productName: e.target.value})}
                                  />
                                </div>
                                <div className="grid grid-cols-2 gap-3">
                                  <div>
                                    <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Quantidade</label>
                                    <input 
                                      type="number" 
                                      className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm"
                                      value={tempEditItem.quantity}
                                      onChange={e => setTempEditItem({...tempEditItem, quantity: Number(e.target.value)})}
                                    />
                                  </div>
                                  <div>
                                    <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Preço Unitário</label>
                                    <input 
                                      type="number" 
                                      step="0.01"
                                      className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm"
                                      value={tempEditItem.unitPrice}
                                      onChange={e => setTempEditItem({...tempEditItem, unitPrice: Number(e.target.value)})}
                                    />
                                  </div>
                                </div>
                                <div className="flex gap-2 justify-end pt-2">
                                  <button onClick={() => { setEditingItemIdx(null); setTempEditItem(null); }} className="px-3 py-1 text-xs font-bold text-slate-400 hover:bg-slate-50 rounded-lg">Cancelar</button>
                                  <button onClick={handleSaveEditItem} className="px-3 py-1 text-xs font-bold bg-blue-600 text-white rounded-lg hover:bg-blue-700">Salvar Alteração</button>
                                </div>
                              </div>
                            ) : (
                              <div className="flex justify-between items-center">
                                <div>
                                  <p className="font-bold text-slate-800">{item.productName}</p>
                                  <p className="text-xs text-slate-500">{item.quantity} un • {item.calculatedWeight}kg • R$ {item.unitPrice.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}/un</p>
                                </div>
                                <div className="flex gap-1">
                                  <button onClick={() => handleStartEditItem(idx, item)} className="text-blue-400 hover:text-blue-600 p-2" title="Editar item">
                                    <Edit size={18} />
                                  </button>
                                  <button onClick={() => setNewOrder(prev => ({...prev, items: prev.items.filter((_, i) => i !== idx)}))} className="text-red-400 hover:text-red-600 p-2" title="Remover item">
                                    <Trash2 size={18} />
                                  </button>
                                </div>
                              </div>
                            )}
                          </div>
                        ))}
                          <div className="pt-6 border-t border-slate-200 mt-6 flex justify-between items-center">
                            <div>
                              <p className="text-xs font-bold text-slate-400 uppercase">Total Estimado</p>
                              <p className="text-3xl font-black text-slate-900">R$ {newOrder.items.reduce((acc, i) => acc + (i.quantity * i.unitPrice), 0).toLocaleString('pt-BR')}</p>
                            </div>
                            <div className="flex gap-3">
                              <button 
                                onClick={() => setShowAdd(false)}
                                className="px-8 py-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                              >
                                Cancelar
                              </button>
                              <button 
                                onClick={handleAddOrder} 
                                disabled={newOrder.items.length === 0 || !newOrder.clientId}
                                className="bg-green-600 text-white px-8 py-4 rounded-2xl font-bold hover:bg-green-700 transition-all shadow-lg shadow-green-100 disabled:opacity-50"
                              >
                                Fechar Pedido e Gerar OPs
                              </button>
                            </div>
                          </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Cliente */}
      <AnimatePresence>
        {showAddClient && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-[70]" onClick={() => setShowAddClient(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto relative"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Cadastrar Cliente</h3>
                <button onClick={() => setShowAddClient(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} className="text-slate-400" />
                </button>
              </div>
              <form onSubmit={handleAddClient} className="space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <input placeholder="Razão Social / Nome" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.name} onChange={e => setNewClient({...newClient, name: e.target.value})} required />
                  <input placeholder="Nome Fantasia" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.fantasyName} onChange={e => setNewClient({...newClient, fantasyName: e.target.value})} />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <input placeholder="CNPJ" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.cnpj} onChange={e => setNewClient({...newClient, cnpj: e.target.value})} required />
                  <input placeholder="E-mail" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.email} onChange={e => setNewClient({...newClient, email: e.target.value})} />
                </div>
                <input placeholder="Endereço" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.address} onChange={e => setNewClient({...newClient, address: e.target.value})} required />
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <input placeholder="CEP" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.cep} onChange={e => setNewClient({...newClient, cep: e.target.value})} />
                  <input placeholder="Cidade/UF" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.city} onChange={e => setNewClient({...newClient, city: e.target.value})} />
                  <input placeholder="Telefone" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.phone} onChange={e => setNewClient({...newClient, phone: e.target.value})} required />
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-4 rounded-xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 mt-4">
                  Salvar Cliente
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Produto */}
      <AnimatePresence>
        {showAddProduct && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-[60]" onClick={() => setShowAddProduct(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto relative"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Cadastrar Produto</h3>
                <button onClick={() => setShowAddProduct(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} className="text-slate-400" />
                </button>
              </div>
              <form onSubmit={handleAddProduct} className="space-y-4">
                <div className="grid grid-cols-1 gap-4">
                  <input placeholder="Nome do Produto" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.name} onChange={e => setNewProduct({...newProduct, name: e.target.value})} required />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-2">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">Material</p>
                    <div className="flex bg-slate-100 p-1 rounded-xl gap-1">
                      {['HD', 'BD', 'PP', 'BOPP'].map(type => (
                        <button 
                          key={type}
                          type="button"
                          onClick={() => {
                            // Update materialType and also the corresponding fixed material in the mix
                            const oldType = newProduct.materialType || 'HD';
                            const newMix = newProduct.materialMix.map(m => {
                              if (m.materialId === `FIXED_${oldType}`) {
                                return { ...m, materialId: `FIXED_${type}` };
                              }
                              return m;
                            });
                            
                            // If FIXED_oldType wasn't in mix, ensure FIXED_type is added (if others are present)
                            if (!newMix.some(m => m.materialId === `FIXED_${type}`) && newMix.length > 0) {
                              // We don't force it here to avoid total > 100%, but usually base is there
                            }

                            setNewProduct({
                              ...newProduct, 
                              materialType: type,
                              materialMix: newMix
                            });
                          }}
                          className={`flex-1 py-2 px-1 rounded-lg font-bold text-[10px] transition-all ${newProduct.materialType === type ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:bg-white/50'}`}
                        >
                          {type}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
                <div className="grid grid-cols-3 gap-3">
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Larg (cm)</p>
                    <input type="number" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.width || ''} onChange={e => setNewProduct({...newProduct, width: Number(e.target.value)})} />
                  </div>
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Alt (cm)</p>
                    <input type="number" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.height || ''} onChange={e => setNewProduct({...newProduct, height: Number(e.target.value)})} />
                  </div>
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Micra</p>
                    <input type="number" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.micra || ''} onChange={e => setNewProduct({...newProduct, micra: Number(e.target.value)})} />
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Cor</p>
                    <select className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.color} onChange={e => setNewProduct({...newProduct, color: e.target.value})}>
                      <option value="">Selecione</option>
                      <option value="Branco">Branco</option>
                      <option value="Preto">Preto</option>
                      <option value="Tiffany">Tiffany</option>
                      <option value="Rosa BB">Rosa BB</option>
                      <option value="Rosa Escuro">Rosa Escuro</option>
                      <option value="Pink Neon">Pink Neon</option>
                      <option value="Prata">Prata</option>
                      <option value="Vermelho">Vermelho</option>
                      <option value="Amarelo">Amarelo</option>
                      <option value="Lilas">Lilas</option>
                      <option value="Transparente">Transparente</option>
                      <option value="Azul">Azul</option>
                      <option value="Verde">Verde</option>
                      <option value="Laranja">Laranja</option>
                    </select>
                  </div>
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Peso (kg/mil)</p>
                    <input type="number" step="0.001" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.weightPerThousand || ''} onChange={e => setNewProduct({...newProduct, weightPerThousand: Number(e.target.value)})} />
                  </div>
                </div>
                
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Extrusão *</p>
                    <input 
                      placeholder="ex: 40" 
                      required
                      className="w-full p-2.5 bg-white border-2 border-blue-100 rounded-xl focus:border-blue-500 outline-none shadow-sm" 
                      value={newProduct.extrusion} 
                      onChange={e => setNewProduct({...newProduct, extrusion: e.target.value})} 
                    />
                  </div>
                  <div className="space-y-1">
                    <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Corte (Fundo/Lateral + Medida) *</p>
                    <input 
                      placeholder="ex: Fundo 20cm" 
                      required
                      className="w-full p-2.5 bg-white border-2 border-blue-100 rounded-xl focus:border-blue-500 outline-none shadow-sm" 
                      value={newProduct.cutting} 
                      onChange={e => setNewProduct({...newProduct, cutting: e.target.value})} 
                    />
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-2">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">Tipo de Bobina</p>
                    <div className="flex bg-slate-100 p-1 rounded-xl gap-1">
                      {['Tubular', 'Folha'].map(fType => (
                        <button 
                          key={fType}
                          type="button"
                          onClick={() => setNewProduct({...newProduct, filmType: fType as any})}
                          className={`flex-1 py-2 px-1 rounded-lg font-bold text-[10px] transition-all ${newProduct.filmType === fType ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:bg-white/50'}`}
                        >
                          {fType}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="space-y-2">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">Tipo de Produto</p>
                    <select className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl font-bold" value={newProduct.type} onChange={e => setNewProduct({...newProduct, type: e.target.value as any})}>
                      <option>Sacola</option>
                      <option>Saco</option>
                      <option>Envelope</option>
                      <option>Bobina</option>
                    </select>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-2">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">Impressão</p>
                    <div className="flex bg-slate-100 p-1 rounded-xl gap-1">
                      {['Liso', 'Impresso'].map(pType => (
                        <button 
                          key={pType}
                          type="button"
                          onClick={() => setNewProduct({...newProduct, printType: pType as any})}
                          className={`flex-1 py-1.5 px-1 rounded-lg font-bold text-[10px] transition-all ${newProduct.printType === pType ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:bg-white/50'}`}
                        >
                          {pType}
                        </button>
                      ))}
                    </div>
                  </div>
                  {newProduct.printType === 'Impresso' && (
                    <div className="space-y-1">
                      <p className="text-[10px] font-bold text-slate-400 uppercase px-1">O que será impresso? *</p>
                      <input 
                        placeholder="ex: Logo 1 cor" 
                        required
                        className="w-full p-2.5 bg-white border-2 border-blue-100 rounded-xl focus:border-blue-500 outline-none shadow-sm" 
                        value={newProduct.printDescription} 
                        onChange={e => setNewProduct({...newProduct, printDescription: e.target.value})} 
                      />
                    </div>
                  )}
                </div>

                <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200">
                  <p className="text-xs font-black text-slate-400 uppercase mb-4 text-center tracking-widest border-b border-slate-200 pb-2">Mistura Técnica (Total 100%)</p>
                  
                  <div className="space-y-6">
                    {(() => {
                      const baseMaterials = [newProduct.materialType || 'HD', 'LINEAR', '1° LINHA', 'REC'];
                      const activePigments = stock.filter(s => s.category === 'Pigmento' || (s.category === 'Matéria Prima' && !['HD', 'LINEAR', 'REC', 'BD', 'PP', 'BOPP'].some(n => s.name.toUpperCase().includes(n))));
                      
                      const allMaterials = [
                        ...baseMaterials.map(m => ({ id: `FIXED_${m}`, name: m, type: 'base' })),
                        ...activePigments.map(s => ({ id: s.id, name: s.name, type: 'pigment' }))
                      ];

                      const handleSliderChange = (id: string, newVal: number) => {
                        let mix = [...newProduct.materialMix];
                        const existingIdx = mix.findIndex(m => m.materialId === id);
                        const oldValue = existingIdx >= 0 ? mix[existingIdx].percentage : 0;
                        const delta = newVal - oldValue;

                        if (existingIdx >= 0) {
                          mix[existingIdx].percentage = newVal;
                        } else {
                          mix.push({ materialId: id, percentage: newVal });
                        }

                        const others = mix.filter(m => m.materialId !== id && m.percentage > 0);
                        const othersSum = others.reduce((acc, m) => acc + m.percentage, 0);

                        if (delta > 0) {
                          if (othersSum > 0) {
                            others.forEach(m => {
                              const share = m.percentage / othersSum;
                              m.percentage = Math.max(0, m.percentage - (delta * share));
                            });
                          }
                        } else {
                          const remainingToDistribute = Math.abs(delta);
                          if (othersSum > 0) {
                            others.forEach(m => {
                              const share = m.percentage / othersSum;
                              m.percentage += remainingToDistribute * share;
                            });
                          } else {
                            const target = allMaterials.find(m => m.id !== id);
                            if (target) {
                              const tIdx = mix.findIndex(m => m.materialId === target.id);
                              if (tIdx >= 0) mix[tIdx].percentage += remainingToDistribute;
                              else mix.push({ materialId: target.id, percentage: remainingToDistribute });
                            }
                          }
                        }

                        mix = mix.map(m => ({ ...m, percentage: Math.round(m.percentage * 10) / 10 })).filter(m => m.percentage > 0);
                        const finalSum = mix.reduce((acc, m) => acc + m.percentage, 0);
                        if (finalSum !== 100 && mix.length > 0) {
                          const diff = 100 - finalSum;
                          const largest = [...mix].sort((a,b) => b.percentage - a.percentage)[0];
                          largest.percentage = Math.round((largest.percentage + diff) * 10) / 10;
                        }
                        setNewProduct({ ...newProduct, materialMix: mix });
                      };

                      const visibleMaterials = allMaterials.filter(m => m.id.startsWith('FIXED_') || newProduct.materialMix.some(mix => mix.materialId === m.id));
                      const baseList = visibleMaterials.filter(m => m.type === 'base');
                      const pigmentList = visibleMaterials.filter(m => m.type === 'pigment');

                      const renderSlider = (mat: any) => {
                        const val = newProduct.materialMix.find(mix => mix.materialId === mat.id)?.percentage || 0;
                        return (
                          <div key={mat.id} className="space-y-1.5 p-2 bg-white rounded-xl shadow-sm border border-slate-100">
                            <div className="flex justify-between items-center px-1">
                              <div>
                                <span className={`text-[10px] font-black uppercase ${mat.type === 'pigment' ? 'text-indigo-600' : 'text-slate-500'}`}>{mat.name}</span>
                                {mat.type === 'pigment' && <span className="text-[9px] text-slate-400 ml-2">#{mat.id}</span>}
                              </div>
                              <span className="text-xs font-black text-blue-600">{val}%</span>
                            </div>
                            <input 
                              type="range" 
                              min="0" 
                              max="100" 
                              step="0.1"
                              value={val}
                              onChange={e => handleSliderChange(mat.id, Number(e.target.value))}
                              className="w-full h-1.5 bg-slate-100 rounded-lg appearance-none cursor-pointer accent-blue-600"
                            />
                          </div>
                        );
                      };

                      return (
                        <div className="space-y-4">
                          <div className="space-y-2">
                             <p className="text-[10px] font-bold text-slate-400 uppercase px-1">Materiais Base</p>
                             <div className="grid grid-cols-1 gap-2">
                               {baseList.map(renderSlider)}
                             </div>
                          </div>
                          
                          {pigmentList.length > 0 && (
                            <div className="space-y-2">
                              <p className="text-[10px] font-bold text-indigo-400 uppercase px-1">Pigmentos e Aditivos</p>
                              <div className="grid grid-cols-1 gap-2">
                                {pigmentList.map(renderSlider)}
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })()}
                  </div>

                  <div className="pt-3 border-t border-slate-200">
                    <p className="text-[10px] font-bold text-slate-400 uppercase mb-3">Adicionar Pigmentos/Aditivos</p>
                    <div className="flex flex-wrap gap-2">
                       {stock.filter(s => s.category === 'Pigmento' || (s.category === 'Matéria Prima' && !['HD', 'LINEAR', 'REC'].some(n => s.name.toUpperCase().includes(n))))
                        .filter(s => !newProduct.materialMix.some(m => m.materialId === s.id))
                        .map(s => (
                          <button
                            key={s.id}
                            type="button"
                            onClick={() => {
                              const currentSum = newProduct.materialMix.reduce((acc, m) => acc + m.percentage, 0);
                              const newVal = currentSum >= 100 ? 0 : 5; // Start with 5% if space
                              setNewProduct({
                                ...newProduct, 
                                materialMix: [...newProduct.materialMix, { materialId: s.id, percentage: newVal }]
                              });
                            }}
                            className="px-3 py-1.5 bg-white border border-slate-200 rounded-xl text-[10px] font-bold text-slate-600 hover:border-blue-400 hover:text-blue-600 transition-all"
                          >
                            + {s.name}
                          </button>
                        ))
                       }
                    </div>
                  </div>

                  {/* Validação Sum 100% */}
                  {(() => {
                    const total = newProduct.materialMix.reduce((acc, m) => acc + m.percentage, 0);
                    if (total > 0) {
                        return (
                            <div className={`mt-3 p-2 rounded-lg text-center text-[10px] font-black uppercase ${total === 100 ? 'bg-emerald-100 text-emerald-600' : 'bg-red-100 text-red-600'}`}>
                                Total da Mistura: {total}% {total !== 100 && ' (A soma deve ser 100%)'}
                            </div>
                        );
                    }
                    return null;
                  })()}
                </div>

                <button type="submit" className="w-full bg-blue-600 text-white p-4 rounded-xl font-bold">Salvar no Catálogo</button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

    </div>
  );
};

const SystemLogs = () => null;


interface ActiveProductionCardProps {
  entry: DailyProduction;
  onFinish: (id: string) => void | Promise<void>;
  onTap: (entry: DailyProduction) => void | Promise<void>;
  onDelete: (id: string) => void | Promise<void>;
  alarmEnabled: boolean;
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const ActiveProductionCard: React.FC<ActiveProductionCardProps> = ({ entry, onFinish, onTap, onDelete, alarmEnabled, notify }) => {
  const [now, setNow] = useState(Date.now());
  const [isDeleting, setIsDeleting] = useState(false);

  useEffect(() => {
    const timer = setInterval(() => setNow(Date.now()), 200);
    return () => clearInterval(timer);
  }, []);

  const lastLog = entry.logs && entry.logs.length > 0 
    ? entry.logs[entry.logs.length - 1] 
    : { timestamp: entry.startTime, count: entry.currentQuantity || 0 };

  const elapsedSeconds = (now - new Date(lastLog.timestamp).getTime()) / 1000;
  const projectedQuantity = lastLog.count + (elapsedSeconds * (entry.productionRate || 0));
  const displayQuantity = Math.min(entry.goalQuantity, Math.floor(projectedQuantity));
  const remaining = Math.max(0, entry.goalQuantity - displayQuantity);
  
  // Progresso da peça atual (0 a 100%)
  const unitProgress = (projectedQuantity % 1) * 100;
  const ppm = (entry.productionRate || 0) * 60;
  const timePerPieceSeconds = entry.productionRate && entry.productionRate > 0 ? (1 / entry.productionRate) : 0;

  return (
    <motion.div 
      initial={{ opacity: 0, y: 10 }}
      animate={{ opacity: 1, y: 0 }}
      className="bg-white rounded-[40px] border border-slate-100 shadow-xl p-8 relative overflow-hidden group"
    >
      <div className="flex justify-between items-start mb-8 relative z-10">
        <div>
          <span className="text-[10px] font-black text-blue-500 uppercase tracking-widest bg-blue-50 px-2 py-1 rounded-md mb-2 inline-block shadow-sm">ATIVO AGORA</span>
          <h4 className="text-2xl font-black text-slate-900 tracking-tight">{entry.title}</h4>
          <div className="flex items-center gap-2 mt-1">
            <p className="text-slate-400 text-xs font-bold tracking-tight">Iniciado em: {new Date(entry.startTime).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit', second: '2-digit' })}</p>
            {(entry.itemsPerDrop || 1) > 1 && (
              <span className="bg-amber-100 text-amber-700 text-[9px] font-black px-2 py-0.5 rounded-full uppercase tracking-tighter">
                Queda {entry.itemsPerDrop === 2 ? 'Dupla' : entry.itemsPerDrop === 3 ? 'Tripla' : entry.itemsPerDrop === 4 ? 'Quádrupla' : `x${entry.itemsPerDrop}`}
              </span>
            )}
          </div>
        </div>
        <div className="flex items-center gap-2">
          <button 
            type="button"
            disabled={isDeleting}
            onClick={async (e) => {
              e.stopPropagation();
              if (window.confirm("ATENÇÃO: Deseja realmente EXCLUIR esta produção?")) {
                setIsDeleting(true);
                try {
                  await onDelete(entry.id);
                } catch (err) {
                  console.error("Erro ao excluir:", err);
                  notify("Erro ao excluir produção.", 'error');
                  setIsDeleting(false);
                }
              }
            }}
            className={`p-3 rounded-2xl transition-all flex items-center justify-center ${isDeleting ? 'bg-slate-100 text-slate-300 cursor-not-allowed' : 'bg-red-50 text-red-500 hover:bg-red-600 hover:text-white shadow-sm'}`}
            title="Excluir Ordem"
          >
            {isDeleting ? <Loader2 className="animate-spin" size={20} /> : <Trash2 size={20} />}
          </button>
          <button 
            type="button"
            onClick={() => onFinish(entry.id)}
            className="p-3 bg-slate-50 text-slate-400 hover:bg-emerald-50 hover:text-emerald-600 rounded-2xl transition-all shadow-sm flex items-center justify-center"
            title="Finalizar Ordem"
          >
            <CheckCircle2 size={24} />
          </button>
        </div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-5 gap-4 mb-10 relative z-10">
         <div className="bg-slate-50 p-4 rounded-3xl border border-slate-100/50">
           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">PRODUZIDO</p>
           <p className="text-2xl font-black text-slate-900 tabular-nums">{displayQuantity}</p>
         </div>
         <div className="bg-slate-50 p-4 rounded-3xl border border-slate-100/50">
           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">RESTANTE</p>
           <p className="text-2xl font-black text-slate-900 tabular-nums">{remaining}</p>
         </div>
         <div className="bg-slate-50 p-4 rounded-3xl border border-slate-100/50">
           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1 text-center">PPM</p>
           <p className="text-2xl font-black text-blue-600 text-center tabular-nums">{ppm.toFixed(1)}</p>
         </div>
         <div className="bg-slate-50 p-4 rounded-3xl border border-slate-100/50">
           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1 text-center">TEMPO/PEÇA</p>
           <p className="text-sm font-black text-slate-700 text-center tabular-nums mt-1">
             {timePerPieceSeconds >= 60 
               ? `${(timePerPieceSeconds / 60).toFixed(1)} min` 
               : `${timePerPieceSeconds.toFixed(1)} seg`}
           </p>
         </div>
         <div className="bg-slate-900 p-4 rounded-3xl border border-slate-800 shadow-lg col-span-2 md:col-span-1">
           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1 text-center">PREVISÃO TÉRMINO</p>
           <p className="text-xl font-black text-white text-center tabular-nums">
              {entry.estimatedEndTime 
                ? new Date(entry.estimatedEndTime).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })
                : '--:--'}
           </p>
         </div>
      </div>

      <div className="relative pt-2 h-44 mb-8">
        <button 
          onClick={() => onTap(entry)}
          className="w-full h-full bg-slate-50 hover:bg-blue-50 border-2 border-dashed border-slate-200 rounded-[32px] flex flex-col items-center justify-center transition-all group active:scale-[0.98] active:bg-blue-100 ring-offset-4 focus:ring-4 focus:ring-blue-100 outline-none"
        >
          <div className="w-16 h-16 bg-white rounded-full shadow-lg flex items-center justify-center mb-3 group-hover:rotate-12 transition-transform">
             <Zap size={32} className="text-blue-600" />
          </div>
          <span className="text-xs font-black text-slate-400 uppercase tracking-widest">CLIQUE NO RITMO DA MÁQUINA</span>
          
          {/* Barra de progresso da peça atual */}
          <div className="mt-4 w-48 h-2 bg-slate-200 rounded-full overflow-hidden">
             <motion.div 
               animate={{ width: `${unitProgress}%` }}
               transition={{ duration: 0.2, ease: "linear" }}
               className="h-full bg-amber-400"
             />
          </div>
          <span className="text-[9px] font-black text-slate-400 uppercase mt-2">Progresso da peça atual: {Math.floor(unitProgress)}%</span>
        </button>
      </div>

      <div className="w-full h-4 bg-slate-100 rounded-full overflow-hidden shadow-inner">
        <motion.div 
          initial={{ width: 0 }}
          animate={{ width: `${Math.min(100, (displayQuantity / entry.goalQuantity) * 100)}%` }}
          className="h-full bg-blue-600 shadow-[0_0_15px_rgba(37,99,235,0.3)]"
        />
      </div>
      <div className="flex justify-between mt-2 px-1">
         <span className="text-[10px] font-black text-slate-400 tabular-nums">{Math.round((displayQuantity / entry.goalQuantity) * 100)}% GERAL</span>
         <span className="text-[10px] font-black text-slate-400 uppercase tracking-wider">META: {entry.goalQuantity}</span>
      </div>
    </motion.div>
  );
};

const ProductionMonitoring = ({ dailyProduction, onAddProduction, onUpdateProduction, onDeleteProduction, notify }: {
  dailyProduction: DailyProduction[],
  onAddProduction: (data: any) => Promise<any>,
  onUpdateProduction: (id: string, data: any) => Promise<any>,
  onDeleteProduction: (id: string) => Promise<any>,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [activeArea, setActiveArea] = useState<'EXTRUSÃO' | 'FLEXOGRAFIA' | 'CORTE' | 'EXPEDIÇÃO'>('FLEXOGRAFIA');
  const [showAdd, setShowAdd] = useState(false);
  const [newProd, setNewProd] = useState({ title: '', goalQuantity: 0, itemsPerDrop: 1 });
  const [tapHistory, setTapHistory] = useState<number[]>([]);
  const [alarmEnabled, setAlarmEnabled] = useState(false);

  // Resetar calibração ao mudar de área
  useEffect(() => {
    setTapHistory([]);
  }, [activeArea]);

  const activeEntries = dailyProduction.filter(p => p.area === activeArea && p.status !== 'Finalizado');
  const historyEntries = dailyProduction.filter(p => p.area === activeArea && p.status === 'Finalizado');

  const handleTap = async (entry: DailyProduction) => {
    const now = Date.now();
    const newHistory = [now, ...tapHistory].slice(0, 12); // Aumentado para 12 para maior precisão progressiva
    setTapHistory(newHistory);
    
    let calculatedRate = entry.productionRate || 0;
    const multiplier = entry.itemsPerDrop || 1;
    
    // Só começa a calcular o ritmo após o 3º clique (pelo menos 2 intervalos de tempo)
    if (newHistory.length >= 3) {
      const diffs = [];
      for (let i = 0; i < newHistory.length - 1; i++) {
        diffs.push(newHistory[i] - newHistory[i+1]);
      }
      const avgDiff = diffs.reduce((a, b) => a + b, 0) / diffs.length;
      // Ritmo = (Itens por Toque) / (Média de Segundos por Toque)
      calculatedRate = (multiplier * 1000) / avgDiff;
    }

    const currentQuantity = (entry.currentQuantity || 0) + multiplier;
    const remaining = entry.goalQuantity - currentQuantity;
    const secondsLeft = calculatedRate > 0 ? remaining / calculatedRate : 0;
    const estimatedEndTime = calculatedRate > 0 
      ? new Date(Date.now() + secondsLeft * 1000).toISOString() 
      : (entry.estimatedEndTime || null);

    // Verificar alarme
    if (alarmEnabled && currentQuantity >= entry.goalQuantity) {
      if ('Notification' in window && Notification.permission === 'granted') {
          new Notification("Produção Finalizada!", { body: `${entry.title} na área ${entry.area} concluído.` });
      } else {
          notify(`FINALIZADO: ${entry.title} (${entry.area})`, 'success');
      }
    }

    await onUpdateProduction(entry.id, {
      currentQuantity,
      productionRate: calculatedRate,
      estimatedEndTime,
      logs: [...(entry.logs || []).slice(-100), { timestamp: new Date().toISOString(), count: currentQuantity }]
    });
  };

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddProduction({
      area: activeArea,
      title: newProd.title,
      goalQuantity: newProd.goalQuantity,
      itemsPerDrop: newProd.itemsPerDrop,
      currentQuantity: 0,
      status: 'Ativo',
      startTime: new Date().toISOString(),
      productionRate: 0,
      logs: []
    });
    setNewProd({ title: '', goalQuantity: 0, itemsPerDrop: 1 });
    setShowAdd(false);
  };

  const handleFinish = async (id: string) => {
    await onUpdateProduction(id, { 
      status: 'Finalizado',
      endTime: new Date().toISOString()
    });
  };

  const areas = ['EXTRUSÃO', 'FLEXOGRAFIA', 'CORTE', 'EXPEDIÇÃO'];

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-3xl font-black text-slate-900 tracking-tight">Monitoramento de Produção</h2>
          <p className="text-slate-500 font-medium">Controle de ritmo e volume em tempo real.</p>
        </div>
        <button 
          onClick={() => setShowAdd(true)}
          className="bg-blue-600 text-white px-6 py-3 rounded-2xl font-black text-sm flex items-center gap-2 hover:bg-blue-700 transition-all shadow-xl shadow-blue-100"
        >
          <Plus size={20} strokeWidth={3} /> NOVA ORDEM DIÁRIA
        </button>
      </div>

      <div className="flex bg-white p-1 rounded-2xl border border-slate-100 shadow-sm w-fit overflow-x-auto max-w-full">
        {areas.map(area => (
          <button
            key={area}
            onClick={() => setActiveArea(area as any)}
            className={`px-6 py-3 rounded-xl text-xs font-black transition-all whitespace-nowrap ${
              activeArea === area 
                ? 'bg-slate-900 text-white shadow-lg' 
                : 'text-slate-400 hover:text-slate-600 hover:bg-slate-50'
            }`}
          >
            {area}
          </button>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
        <div className="space-y-6">
          <div className="flex items-center justify-between px-2">
             <h3 className="text-xs font-black text-slate-400 uppercase tracking-widest flex items-center gap-2">
               <Zap className="text-amber-500" size={16} /> Produção Ativa
             </h3>
             <button 
              onClick={() => {
                if ('Notification' in window && Notification.permission !== 'granted') {
                  Notification.requestPermission();
                }
                setAlarmEnabled(!alarmEnabled);
              }}
              className={`flex items-center gap-2 text-[10px] font-black uppercase tracking-widest px-3 py-1 rounded-lg transition-all ${alarmEnabled ? 'bg-amber-100 text-amber-600' : 'bg-slate-100 text-slate-400'}`}
             >
               <Bell size={12} /> {alarmEnabled ? 'Alarme Ligado' : 'Ligar Alarme'}
             </button>
          </div>

          {activeEntries.length === 0 ? (
            <div className="bg-white p-12 rounded-[40px] border-2 border-dashed border-slate-100 text-center">
              <Box className="mx-auto text-slate-100 mb-4" size={48} />
              <p className="text-slate-400 font-bold uppercase text-[10px] tracking-widest">Nenhuma produção ativa em {activeArea}</p>
            </div>
          ) : (
            activeEntries.map(entry => (
              <ActiveProductionCard 
                key={entry.id}
                entry={entry}
                onFinish={handleFinish}
                onTap={handleTap}
                onDelete={onDeleteProduction}
                alarmEnabled={alarmEnabled}
              />
            ))
          )}
        </div>

        <div className="space-y-6">
          <h3 className="text-xs font-black text-slate-400 uppercase tracking-widest px-2 flex items-center gap-2">
            <Clock size={16} /> Histórico de Produção
          </h3>

          <div className="bg-white rounded-[40px] border border-slate-100 shadow-sm overflow-hidden min-h-[400px]">
            <div className="divide-y divide-slate-50">
              {historyEntries.length === 0 ? (
                <div className="p-20 text-center text-slate-400">
                  <p className="text-xs font-bold uppercase tracking-widest">Nenhum histórico disponível</p>
                </div>
              ) : (
                historyEntries.sort((a, b) => new Date(b.startTime).getTime() - new Date(a.startTime).getTime()).map(h => (
                  <div key={h.id} className="p-6 hover:bg-slate-50 transition-colors flex items-center justify-between">
                    <div>
                      <h5 className="font-bold text-slate-800">{h.title}</h5>
                      <div className="flex items-center gap-3 mt-1">
                        <span className="text-[10px] font-bold text-slate-400">{new Date(h.startTime).toLocaleDateString('pt-BR')}</span>
                        <span className="text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2 py-0.5 rounded-full">{h.currentQuantity} Itens</span>
                      </div>
                    </div>
                    <div className="flex items-center gap-4">
                      <div className="text-right">
                         <p className="text-[10px] font-black text-slate-300 uppercase tracking-widest">Ritmo Médio</p>
                         <p className="font-black text-slate-600">{(h.productionRate || 0).toFixed(2)}/seg</p>
                      </div>
                      <button 
                        onClick={() => {
                          if (window.confirm("Deseja excluir este registro do histórico?")) {
                            onDeleteProduction(h.id);
                          }
                        }}
                        className="p-2 text-slate-400 hover:text-red-600 hover:bg-red-50 rounded-xl transition-all"
                        title="Excluir Histórico"
                      >
                        <Trash2 size={18} />
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-[100]">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-[40px] p-8 w-full max-w-md shadow-2xl border border-slate-100"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-xl font-black text-slate-900 uppercase">Novo Registro - {activeArea}</h3>
                <button onClick={() => setShowAdd(false)} className="text-slate-400 hover:text-slate-600"><X /></button>
              </div>
              <form onSubmit={handleCreate} className="space-y-6">
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">Título do que está sendo feito</label>
                  <input 
                    required
                    placeholder="Ex: Bobina 40x60 Impressa"
                    className="w-full p-5 bg-slate-50 border border-slate-100 rounded-2xl outline-none focus:ring-4 focus:ring-blue-100 transition-all font-bold"
                    value={newProd.title}
                    onChange={e => setNewProd({...newProd, title: e.target.value})}
                  />
                </div>
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">Quantidade Total (Meta)</label>
                  <input 
                    type="number"
                    required
                    placeholder="Total de itens"
                    className="w-full p-5 bg-slate-50 border border-slate-100 rounded-2xl outline-none focus:ring-4 focus:ring-blue-100 transition-all font-bold"
                    value={newProd.goalQuantity || ''}
                    onChange={e => setNewProd({...newProd, goalQuantity: Number(e.target.value)})}
                  />
                </div>
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2">Itens por Toque (Queda)</label>
                  <div className="grid grid-cols-4 gap-2">
                    {[1, 2, 3, 4, 6, 8, 10, 12].map(num => (
                      <button
                        key={num}
                        type="button"
                        onClick={() => setNewProd({...newProd, itemsPerDrop: num})}
                        className={`p-3 rounded-xl border font-black text-xs transition-all ${
                          newProd.itemsPerDrop === num 
                            ? 'bg-blue-600 text-white border-blue-600 shadow-lg shadow-blue-100' 
                            : 'bg-white text-slate-400 border-slate-100 hover:border-blue-200'
                        }`}
                      >
                        {num === 1 ? 'Simples' : num === 2 ? 'Dupla' : num === 3 ? 'Tripla' : num === 4 ? 'Quádrupla' : `x${num}`}
                      </button>
                    ))}
                  </div>
                </div>
                <button 
                  type="submit" 
                  className="w-full bg-slate-900 text-white p-5 rounded-2xl font-black text-sm hover:bg-slate-800 transition-all shadow-xl shadow-slate-200"
                >
                  INICIAR MONITORAMENTO
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Finance = ({ finance, onAdd, onAddBulk, onUpdate, onDelete, notify }: {
  finance: FinanceItem[],
  onAdd: (data: any) => Promise<any> | void,
  onAddBulk: (data: any[]) => Promise<any> | void,
  onUpdate: (id: string, data: any) => Promise<any> | void,
  onDelete: (id: string) => Promise<any> | void,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [isImporting, setIsImporting] = useState(false);
  const [newItem, setNewItem] = useState({ 
    description: '', 
    value: 0, 
    dueDate: '', 
    status: 'Pendente', 
    type: 'Pagar', 
    category: 'Outros',
    orderNumber: '',
    invoiceNumber: ''
  });
  
  // Filter states
  const [searchTerm, setSearchTerm] = useState('');
  const [filterType, setFilterType] = useState<'Todos' | 'Receber' | 'Pagar'>('Todos');
  const [filterStatus, setFilterStatus] = useState<'Todos' | 'Pago' | 'Pendente' | 'Atrasado'>('Todos');

  // Proof Modal state
  const [selectedItemForProof, setSelectedItemForProof] = useState<FinanceItem | null>(null);
  const [proofFile, setProofFile] = useState<string>('');
  const [viewingProof, setViewingProof] = useState<FinanceItem | null>(null);
  const [itemToDelete, setItemToDelete] = useState<string | null>(null);
  const [deletePassword, setDeletePassword] = useState('');
  const [deleteError, setDeleteError] = useState(false);

  const categories = ['Água', 'Energia', 'Funcionário', 'Matéria Prima', 'Venda', 'Outros'];

  const getStatus = (item: FinanceItem) => {
    if (item.status === 'Pago') return 'Pago';
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const dueDate = new Date(item.dueDate);
    return dueDate < today ? 'Atrasado' : 'Pendente';
  };

  const filteredFinance = finance
    .filter(item => {
      const status = getStatus(item);
      const matchesSearch = item.description.toLowerCase().includes(searchTerm.toLowerCase()) || 
                           (item.category || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
                           (item.invoiceNumber || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
                           (item.orderNumber || '').toLowerCase().includes(searchTerm.toLowerCase());
      const matchesType = filterType === 'Todos' || item.type === filterType;
      const matchesStatus = filterStatus === 'Todos' || status === filterStatus;
      return matchesSearch && matchesType && matchesStatus;
    })
    .sort((a, b) => {
      const statusA = getStatus(a);
      const statusB = getStatus(b);
      if (statusA === 'Atrasado' && statusB !== 'Atrasado') return -1;
      if (statusA !== 'Atrasado' && statusB === 'Atrasado') return 1;
      return new Date(a.dueDate).getTime() - new Date(b.dueDate).getTime();
    });

  const handleExcelImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsImporting(true);
    const reader = new FileReader();
    
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws);

        const mappedData = data.map((row: any) => {
          let dueDate = '';
          if (row['Data']) {
            const parts = String(row['Data']).split('/');
            if (parts.length === 3) {
              dueDate = `${parts[2]}-${parts[1]}-${parts[0]}`;
            }
          }

          let value = 0;
          if (row['Valor']) {
            const valStr = String(row['Valor']).replace(/\./g, '').replace(',', '.');
            value = parseFloat(valStr) || 0;
          }

          return {
            orderNumber: String(row['Cód. Inter'] || row['Nº'] || ''),
            invoiceNumber: String(row['Nº boleto'] || row['NF-e'] || ''),
            description: `${row['Entidade'] || ''} - ${row['Descrição'] || ''}`.trim(),
            value,
            dueDate,
            status: (row['Situação'] === 'Confirmado' || row['Situação'] === 'Concretizada') ? 'Pago' : 'Pendente',
            type: 'Receber',
            category: row['Plano de c'] || 'Venda'
          };
        });

        await onAddBulk(mappedData);
        notify(`${mappedData.length} boletos importados com sucesso!`, 'success');
      } catch (error) {
        console.error('Erro ao importar Excel:', error);
        notify('Erro ao processar o arquivo Excel. Verifique o formato.', 'error');
      } finally {
        setIsImporting(false);
        e.target.value = '';
      }
    };

    reader.readAsBinaryString(file);
  };

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    const id = Date.now().toString();
    await onAdd({ ...newItem, id });
    setShowAdd(false);
    setNewItem({ 
      description: '', value: 0, dueDate: '', status: 'Pendente', type: 'Pagar', category: 'Outros',
      orderNumber: '', invoiceNumber: ''
    });
  };

  const handleMarkAsPaid = async () => {
    if (!selectedItemForProof || !proofFile) return;
    await onUpdate(selectedItemForProof.id.toString(), { 
      status: 'Pago',
      proofName: proofFile
    });
    setSelectedItemForProof(null);
    setProofFile('');
  };

  const confirmDelete = async () => {
    if (deletePassword !== 'SouPlastic@2024') {
      setDeleteError(true);
      return;
    }
    if (itemToDelete) {
      await onDelete(itemToDelete);
      setItemToDelete(null);
      setDeletePassword('');
      setDeleteError(false);
    }
  };

  const quickAdd = (category: string) => {
    setNewItem({
      ...newItem,
      category,
      description: `Conta de ${category} - ${new Date().toLocaleDateString('pt-BR', { month: 'long' })}`,
      type: 'Pagar'
    });
    setShowAdd(true);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Financeiro</h2>
          <p className="text-slate-500 text-sm">Controle de entradas e saídas da SouPlastic.</p>
        </div>
        <div className="flex flex-wrap gap-2">
          <button 
            onClick={() => setShowAdd(true)}
            className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-blue-200"
          >
            <Plus size={20} /> Novo Lançamento
          </button>
          <label className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-emerald-200 cursor-pointer">
            {isImporting ? <Loader2 className="animate-spin" size={20} /> : <FileUp size={20} />}
            {isImporting ? 'Importando...' : 'Importar Excel'}
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleExcelImport} disabled={isImporting} />
          </label>
        </div>
      </div>

      {/* Atalhos de Contas Básicas */}
      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
        <p className="text-xs font-bold text-slate-400 uppercase mb-3 tracking-wider">Lançamentos Rápidos (Contas Básicas)</p>
        <div className="flex flex-wrap gap-2">
          {['Água', 'Energia', 'Funcionário', 'Matéria Prima'].map(cat => (
            <button 
              key={cat}
              onClick={() => quickAdd(cat)}
              className="px-4 py-2 bg-slate-50 hover:bg-blue-50 hover:text-blue-600 border border-slate-200 rounded-xl text-sm font-semibold transition-all flex items-center gap-2"
            >
              <Plus size={14} /> {cat}
            </button>
          ))}
        </div>
      </div>

      {/* Filtros e Pesquisa */}
      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm flex flex-col md:flex-row gap-4">
        <div className="flex-1 relative">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
          <input 
            type="text"
            placeholder="Pesquisar por descrição, categoria, NF-e ou Nº..."
            className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
          />
        </div>
        <div className="flex gap-2">
          <select 
            className="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500 text-sm font-medium"
            value={filterType}
            onChange={e => setFilterType(e.target.value as any)}
          >
            <option value="Todos">Todos Tipos</option>
            <option value="Receber">Receber</option>
            <option value="Pagar">Pagar</option>
          </select>
          <select 
            className="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500 text-sm font-medium"
            value={filterStatus}
            onChange={e => setFilterStatus(e.target.value as any)}
          >
            <option value="Todos">Todos Status</option>
            <option value="Pendente">Pendente</option>
            <option value="Atrasado">Atrasado</option>
            <option value="Pago">Pago</option>
          </select>
        </div>
      </div>

      <div className="bg-white rounded-2xl border border-slate-100 shadow-sm overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-100">
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Nº</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Cliente</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Data</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Situação</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-right">Valor</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Ações</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              {filteredFinance.length === 0 ? (
                <tr>
                  <td colSpan={6} className="p-12 text-center">
                    <div className="bg-slate-50 w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-4">
                      <Search size={32} className="text-slate-300" />
                    </div>
                    <p className="text-slate-500 font-medium">Nenhum boleto encontrado.</p>
                  </td>
                </tr>
              ) : (
                filteredFinance.map(item => {
                  const status = getStatus(item);
                  return (
                    <tr key={item.id} className={`hover:bg-slate-50/50 transition-colors ${status === 'Atrasado' ? 'bg-red-50/20' : ''}`}>
                      <td className="p-4 text-sm text-slate-500 font-mono">{item.orderNumber || '-'}</td>
                      <td className="p-4">
                        <p className="text-sm font-bold text-slate-800">{item.description}</p>
                        <p className="text-[10px] text-slate-400 italic">({item.category || 'Outros'})</p>
                      </td>
                      <td className="p-4 text-sm text-slate-600">{new Date(item.dueDate).toLocaleDateString('pt-BR')}</td>
                      <td className="p-4 text-center">
                        <button 
                          onClick={() => status === 'Pago' ? setViewingProof(item) : setSelectedItemForProof(item)}
                          className="hover:opacity-80 transition-opacity"
                        >
                          {status === 'Pago' ? (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-green-500 text-white text-[10px] font-bold rounded uppercase">Concretizada</span>
                          ) : status === 'Atrasado' ? (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-red-600 text-white text-[10px] font-bold rounded uppercase animate-pulse">Atrasado</span>
                          ) : (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-slate-200 text-slate-600 text-[10px] font-bold rounded uppercase">Pendente</span>
                          )}
                        </button>
                      </td>
                      <td className={`p-4 text-sm font-black text-right ${item.type === 'Receber' ? 'text-green-600' : 'text-red-600'}`}>
                        {item.value.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="p-4">
                        <div className="flex items-center justify-center gap-1">
                          <button 
                            onClick={() => item.status === 'Pago' ? setViewingProof(item) : setSelectedItemForProof(item)}
                            className="p-1.5 bg-[#f39c12] text-white rounded hover:opacity-80 transition-all"
                            title="Ver Detalhes / Comprovante"
                          >
                            <FileDown size={14} />
                          </button>
                          <button 
                            onClick={() => setItemToDelete(item.id)}
                            className="p-1.5 bg-[#dd4b39] text-white rounded hover:opacity-80 transition-all"
                            title="Excluir"
                          >
                            <X size={14} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal de Comprovante */}
      <AnimatePresence>
        {selectedItemForProof && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Anexar Comprovante</h3>
                <button onClick={() => { setSelectedItemForProof(null); setProofFile(''); }} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              
              <div className="bg-slate-50 p-4 rounded-xl mb-6 border border-slate-100">
                <p className="text-xs font-bold text-slate-400 uppercase mb-1">Item</p>
                <p className="font-bold text-slate-800">{selectedItemForProof.description}</p>
                <p className="text-sm font-bold text-blue-600 mt-1">R$ {selectedItemForProof.value.toLocaleString('pt-BR')}</p>
              </div>

              <div className="space-y-4">
                <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-2 mb-4">
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Nº Pedido:</span>
                    <span className="font-bold text-slate-800">{selectedItemForProof.orderNumber || '-'}</span>
                  </div>
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Descrição:</span>
                    <span className="font-bold text-slate-800">{selectedItemForProof.description}</span>
                  </div>
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Valor:</span>
                    <span className="font-bold text-slate-900">R$ {selectedItemForProof.value.toLocaleString('pt-BR')}</span>
                  </div>
                </div>

                <p className="text-sm text-slate-600">Para marcar este boleto como **Pago**, você precisa anexar o comprovante de pagamento.</p>
                
                <label className="block">
                  <div className={`
                    border-2 border-dashed rounded-2xl p-8 text-center transition-all cursor-pointer
                    ${proofFile ? 'border-green-500 bg-green-50' : 'border-slate-200 hover:border-blue-500 hover:bg-blue-50'}
                  `}>
                    {proofFile ? (
                      <div className="flex flex-col items-center gap-2 text-green-600">
                        <CheckCircle2 size={32} />
                        <p className="font-bold text-sm">{proofFile}</p>
                        <button onClick={(e) => { e.preventDefault(); setProofFile(''); }} className="text-xs text-red-500 underline">Remover</button>
                      </div>
                    ) : (
                      <div className="flex flex-col items-center gap-2 text-slate-400">
                        <FileUp size={32} />
                        <p className="font-bold text-sm">Clique para selecionar o arquivo</p>
                        <p className="text-xs">PDF, JPG ou PNG</p>
                      </div>
                    )}
                    <input 
                      type="file" 
                      className="hidden" 
                      onChange={(e) => setProofFile(e.target.files?.[0]?.name || '')} 
                    />
                  </div>
                </label>

                <div className="grid grid-cols-2 gap-3 mt-6">
                  <button 
                    onClick={() => { setSelectedItemForProof(null); setProofFile(''); }}
                    className="w-full p-4 rounded-xl font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 transition-all"
                  >
                    Fechar
                  </button>
                  <button 
                    disabled={!proofFile}
                    onClick={handleMarkAsPaid}
                    className={`
                      w-full p-4 rounded-xl font-bold transition-all flex items-center justify-center gap-2
                      ${proofFile ? 'bg-green-600 text-white hover:bg-green-700' : 'bg-slate-50 text-slate-300 cursor-not-allowed'}
                    `}
                  >
                    <CheckCircle2 size={20} /> Pagar
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Visualização de Comprovante */}
      <AnimatePresence>
        {viewingProof && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Detalhes do Boleto</h3>
                <button onClick={() => setViewingProof(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              
              <div className="bg-green-50 p-6 rounded-2xl border border-green-100 text-center mb-6">
                <div className="w-16 h-16 bg-green-100 text-green-600 rounded-full flex items-center justify-center mx-auto mb-4">
                  <Paperclip size={32} />
                </div>
                <p className="font-bold text-slate-800 mb-1">{viewingProof.proofName}</p>
                <p className="text-xs text-slate-500 italic">Arquivo anexado em: {new Date().toLocaleDateString('pt-BR')}</p>
              </div>

              <div className="space-y-3">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Nº Pedido:</span>
                  <span className="font-bold text-slate-800">{viewingProof.orderNumber || '-'}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Categoria:</span>
                  <span className="font-bold text-slate-800">{viewingProof.category || 'Outros'}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Descrição:</span>
                  <span className="font-bold text-slate-800">{viewingProof.description}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Valor Pago:</span>
                  <span className="font-bold text-green-600">R$ {viewingProof.value.toLocaleString('pt-BR')}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Data Vencimento:</span>
                  <span className="font-bold text-slate-800">{new Date(viewingProof.dueDate).toLocaleDateString('pt-BR')}</span>
                </div>
              </div>

              <button 
                onClick={() => setViewingProof(null)}
                className="w-full mt-8 bg-slate-900 text-white p-4 rounded-xl font-bold hover:bg-slate-800 transition-colors"
              >
                Fechar
              </button>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Confirmação de Exclusão */}
      <AnimatePresence>
        {itemToDelete && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-sm shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold text-red-600">Confirmar Exclusão</h3>
                <button onClick={() => { setItemToDelete(null); setDeletePassword(''); setDeleteError(false); }} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>

              <div className="space-y-4">
                <p className="text-sm text-slate-600">Esta ação é irreversível. Por favor, digite a senha de segurança para continuar.</p>
                
                <div>
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-1">Senha de Segurança</label>
                  <input 
                    type="password"
                    placeholder="Digite a senha..."
                    className={`w-full p-4 bg-slate-50 border rounded-xl outline-none focus:ring-2 transition-all ${deleteError ? 'border-red-500 focus:ring-red-200' : 'border-slate-200 focus:ring-blue-200'}`}
                    value={deletePassword}
                    onChange={(e) => { setDeletePassword(e.target.value); setDeleteError(false); }}
                    onKeyDown={(e) => e.key === 'Enter' && confirmDelete()}
                    autoFocus
                  />
                  {deleteError && <p className="text-xs text-red-500 mt-1 font-bold">Senha incorreta!</p>}
                </div>

                <div className="grid grid-cols-2 gap-3 mt-6">
                  <button 
                    onClick={() => { setItemToDelete(null); setDeletePassword(''); setDeleteError(false); }}
                    className="w-full p-4 rounded-xl font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    onClick={confirmDelete}
                    className="w-full p-4 rounded-xl font-bold bg-red-600 text-white hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                  >
                    Excluir
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Novo Lançamento</h3>
                <button onClick={() => setShowAdd(false)} className="text-slate-400 hover:text-slate-600"><X /></button>
              </div>
              <form onSubmit={handleAdd} className="space-y-4">
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Tipo</label>
                  <div className="grid grid-cols-2 gap-2">
                    <button 
                      type="button"
                      onClick={() => setNewItem({...newItem, type: 'Receber' as any})}
                      className={`p-2 rounded-xl font-bold border ${newItem.type === 'Receber' ? 'bg-green-50 border-green-200 text-green-600' : 'border-slate-200 text-slate-400'}`}
                    >
                      Receber
                    </button>
                    <button 
                      type="button"
                      onClick={() => setNewItem({...newItem, type: 'Pagar' as any})}
                      className={`p-2 rounded-xl font-bold border ${newItem.type === 'Pagar' ? 'bg-red-50 border-red-200 text-red-600' : 'border-slate-200 text-slate-400'}`}
                    >
                      Pagar
                    </button>
                  </div>
                </div>
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Categoria</label>
                  <select 
                    className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                    value={newItem.category}
                    onChange={e => setNewItem({...newItem, category: e.target.value})}
                  >
                    {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Descrição</label>
                  <input 
                    required
                    className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                    value={newItem.description}
                    onChange={e => setNewItem({...newItem, description: e.target.value})}
                  />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Nº Pedido</label>
                    <input 
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.orderNumber}
                      onChange={e => setNewItem({...newItem, orderNumber: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Valor (R$)</label>
                    <input 
                      type="number"
                      step="0.01"
                      required
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.value}
                      onChange={e => setNewItem({...newItem, value: Number(e.target.value)})}
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Vencimento</label>
                    <input 
                      type="date"
                      required
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.dueDate}
                      onChange={e => setNewItem({...newItem, dueDate: e.target.value})}
                    />
                  </div>
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-3 rounded-xl font-bold hover:bg-blue-700 transition-colors">
                  Salvar Lançamento
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Quotes = ({ quotes, clients, onAdd, onDelete, onApprove, notify }: { 
  quotes: Quote[], 
  clients: Client[],
  onAdd: (data: any) => Promise<any>,
  onDelete: (id: string) => Promise<any>,
  onApprove: (quote: Quote) => Promise<void>,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [isApproving, setIsApproving] = useState<string | null>(null);
  const [newQuote, setNewQuote] = useState<Partial<Quote>>({
    clientId: '',
    clientName: '',
    clientCnpj: '',
    items: [],
    deliveryTime: '15/20 dias após aprovação do orçamento e arte.',
    paymentTerms: 'A combinar.',
    signalAmount: '(30%) R$ ******* (PIX CNPJ: 21.294.666/0001-70)',
    validity: '',
    introText: 'Segue orçamento solicitado, SACO em CRISTAL PP, com impressão, quantidade e medidas abaixo:'
  });
  const [newItem, setNewItem] = useState<QuoteItem>({
    description: '',
    model: 'SACO',
    width: '',
    height: '',
    thickness: '',
    color: '',
    quantity: 0,
    unitPrice: 0,
    total: 0
  });

  const addItemToQuote = () => {
    if (!newItem.description.trim()) {
      notify("Por favor, informe a descrição do item.", 'error');
      return;
    }
    const total = Number(newItem.quantity) * Number(newItem.unitPrice || 0);
    setNewQuote(prev => ({
      ...prev,
      items: [...(prev.items || []), { ...newItem, total }]
    }));
    setNewItem({
      description: '',
      model: newItem.model,
      width: '',
      height: '',
      thickness: '',
      color: '',
      quantity: 0,
      unitPrice: 0,
      total: 0
    });
  };

  const removeItemFromQuote = (index: number) => {
    setNewQuote(prev => ({
      ...prev,
      items: (prev.items || []).filter((_, i) => i !== index)
    }));
  };

  const handleCreateQuote = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newQuote.clientId) return notify("Selecione um cliente.", 'error');
    if (!newQuote.items || newQuote.items.length === 0) return notify("Adicione itens.", 'error');

    try {
      const lastNumber = quotes.length > 0 ? Math.max(...quotes.map(q => parseInt(q.quoteNumber) || 0)) : 2025000;
      const quoteNumber = (lastNumber + 1).toString();
      const totalValue = newQuote.items.reduce((acc, item) => acc + item.total, 0);
      const now = new Date();

      await onAdd({
        ...newQuote,
        quoteNumber,
        totalValue,
        date: now.toLocaleDateString('pt-BR'),
        time: now.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }),
        status: 'Pendente',
        createdAt: now.toISOString()
      });
      setShowAdd(false);
      setNewQuote({
        clientId: '',
        clientName: '',
        clientCnpj: '',
        items: [],
        deliveryTime: '15/20 dias após aprovação do orçamento e arte.',
        paymentTerms: 'A combinar.',
        signalAmount: '(30%) R$ ******* (PIX CNPJ: 21.294.666/0001-70)',
        validity: '',
        introText: 'Segue orçamento solicitado, SACO em CRISTAL PP, com impressão, quantidade e medidas abaixo:'
      });
      notify("Orçamento salvo com sucesso!", 'success');
    } catch (err) {
      notify("Erro ao salvar: " + (err as Error).message, 'error');
    }
  };

  const generatePDF = (quote: Quote) => {
    const doc = new jsPDF() as any;
    const margin = 20;
    const pageWidth = doc.internal.pageSize.width;
    const brandBlue: [number, number, number] = [0, 51, 102];
    
    // --- HEADER ---
    doc.setFillColor(brandBlue[0], brandBlue[1], brandBlue[2]);
    doc.rect(0, 0, pageWidth, 18, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(22);
    doc.setFont("helvetica", "bold");
    doc.text("Orçamento", pageWidth / 2, 12, { align: "center" });

    // --- BRANDING ---
    doc.setTextColor(brandBlue[0], brandBlue[1], brandBlue[2]);
    doc.setFontSize(24);
    doc.text("SOUPLASTIC", margin, 32);
    doc.setFontSize(8);
    doc.setTextColor(80);
    doc.setFont("helvetica", "normal");
    doc.text("CNPJ: 21.294.666/0001-70", margin, 37);
    doc.text("Insc. Est.: 145.991.683.116", margin, 41);

    // --- DATE ---
    const months = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
    const d = new Date(quote.createdAt); // Usa a data de criação do orçamento
    const timeStr = d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    doc.setTextColor(0);
    doc.setFontSize(10);
    doc.text(`São Paulo, ${d.getDate()} de ${months[d.getMonth()]} de ${d.getFullYear()} às ${timeStr}.`, pageWidth - margin, 55, { align: "right" });

    // --- CLIENT ---
    doc.setFont("helvetica", "bold");
    doc.setFontSize(12);
    doc.text(quote.clientName.toUpperCase(), margin, 65);

    // --- INTRO ---
    doc.setFont("helvetica", "normal");
    doc.setFontSize(10);
    const intro = quote.introText || `Segue orçamento solicitado, PRODUTO em CRISTAL PP, com impressão, quantidade e medidas abaixo:`;
    const introLines = doc.splitTextToSize(intro, pageWidth - (margin * 2));
    doc.text(introLines, margin, 78);

    // --- TABLE ---
    const tableData = quote.items.map(item => [
      item.quantity.toLocaleString('pt-BR'),
      `${item.model} ${item.description}`,
      `${item.width}x${item.height}x${item.thickness}`,
      item.color,
      item.unitPrice === 'a consultar' ? 'a consultar' : `R$ ${Number(item.unitPrice).toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`,
      `R$ ${item.total.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`
    ]);

    autoTable(doc, {
      startY: 78 + (introLines.length * 5),
      margin: { left: margin, right: margin },
      head: [['Quant.', 'Modelo / Descrição', 'Dimensões', 'Cor', 'Preço Unit.', 'Total']],
      body: tableData,
      theme: 'plain',
      headStyles: { 
        fontStyle: 'bold', 
        textColor: [0, 0, 0], 
        fontSize: 9, 
        cellPadding: { top: 4, bottom: 4, left: 1, right: 1 } 
      },
      styles: { 
        fontSize: 9, 
        cellPadding: { top: 4, bottom: 4, left: 1, right: 1 },
        textColor: [0, 0, 0],
        halign: 'left',
        lineWidth: 0,
        overflow: 'visible'
      },
      columnStyles: {
        0: { cellWidth: 18, halign: 'left' },
        1: { cellWidth: 52, halign: 'left' },
        2: { cellWidth: 38, halign: 'center' },
        3: { cellWidth: 15, halign: 'center' },
        4: { fontStyle: 'bold', cellWidth: 22, halign: 'right' },
        5: { fontStyle: 'bold', halign: 'right', cellWidth: 25 }
      }
    });

    let currentY = (doc as any).lastAutoTable.finalY + 12;

    // --- CONDITIONS ---
    const conditions = [
      { label: "Prazo de entrega:", value: quote.deliveryTime },
      { label: "Pagamento:", value: quote.paymentTerms },
      { label: "Confirmação com sinal:", value: quote.signalAmount },
      { label: "Clichê:", value: "O clichê pertence ao cliente e possui um custo (ao cliente) separado para sua confecção." },
      { label: "Validade da proposta:", value: quote.validity || "7 dias" }
    ];

    conditions.forEach(c => {
      doc.setFont("helvetica", "bold");
      const labelWidth = doc.getTextWidth(c.label) + 4; // Aumentado para 4 para dar um respiro extra
      doc.text(c.label, margin, currentY);
      
      doc.setFont("helvetica", "normal");
      // Garante que o valor não ultrapasse a margem direita quebrando a linha se necessário
      const valueLines = doc.splitTextToSize(c.value, pageWidth - margin - margin - labelWidth);
      doc.text(valueLines, margin + labelWidth, currentY);
      
      // Incrementa o Y baseado na quantidade de linhas ocupadas pelo valor
      currentY += (valueLines.length * 6) + 2;
    });

    // --- RULES/TERMS ---
    currentY += 5;
    doc.setFont("helvetica", "bold");
    doc.text("Termos Gerais:", margin, currentY);
    currentY += 7;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    
    const terms = [
      "1º - A quantidade solicitada poderá sofrer uma variação de até 15% para mais ou para menos.",
      "2º - Dimensão e espessura, a variação será de aproximadamente de 10%.",
      "3º - Reservamo-nos o direito de não aceitar devoluções salvo quando da ocorrência de irregularidades no nosso serviço, o que deve ocorrer em até 24 horas do recebimento.",
      "4º - Reservamo-nos o direito de reajustar os preços deste pedido. O reajuste só pode ocorrer com aprovação do comprador.",
      "5º - O prazo de entrega é contado a partir da aprovação do orçamento e layout.",
      "6º - No caso de ser utilizado transportadora, o valor do frete será por conta do cliente."
    ];

    terms.forEach(term => {
      const lines = doc.splitTextToSize(term, pageWidth - (margin * 2));
      doc.text(lines, margin, currentY);
      currentY += (lines.length * 5) + 2;
    });

    // --- SIGNATURE ---
    const signatureY = 275;
    doc.setDrawColor(180);
    doc.line(margin + 40, signatureY, pageWidth - margin - 40, signatureY);
    doc.setFontSize(10);
    doc.setFont("helvetica", "bold");
    doc.text("ASSINATURA DO CLIENTE", pageWidth / 2, signatureY + 6, { align: "center" });

    doc.save(`Orcamento_${quote.quoteNumber}.pdf`);
  };

  return (
    <div className="space-y-6">
      <header className="flex justify-between items-center">
        <div>
          <h1 className="text-3xl font-bold text-slate-900 tracking-tight">Orçamentos</h1>
          <p className="text-slate-500">Gere e gerencie orçamentos para seus clientes.</p>
        </div>
        <button 
          onClick={() => setShowAdd(true)}
          className="flex items-center gap-2 bg-blue-600 text-white px-6 py-3 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg"
        >
          <Plus size={20} /> Novo Orçamento
        </button>
      </header>

      <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden">
        <table className="w-full text-left">
          <thead className="bg-slate-50 border-b border-slate-100">
            <tr>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase">Nº</th>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase">Cliente</th>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase">Data</th>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase">Total</th>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase">Status</th>
              <th className="px-6 py-4 text-xs font-bold text-slate-400 uppercase text-right">Ações</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-50">
            {quotes.map(quote => (
              <tr key={quote.id} className="hover:bg-slate-50/50 transition-colors">
                <td className="px-6 py-4 font-bold text-slate-900">#{quote.quoteNumber}</td>
                <td className="px-6 py-4 font-bold text-slate-900">{quote.clientName}</td>
                <td className="px-6 py-4 text-sm text-slate-600 font-medium">{quote.date}</td>
                <td className="px-6 py-4 font-black text-blue-600">R$ {quote.totalValue.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}</td>
                <td className="px-6 py-4">
                  <span className={`px-3 py-1 rounded-full text-[10px] font-black uppercase ${
                    quote.status === 'Aprovado' ? 'bg-green-50 text-green-600' : 
                    quote.status === 'Recusado' ? 'bg-red-50 text-red-600' : 'bg-amber-50 text-amber-600'
                  }`}>
                    {quote.status}
                  </span>
                </td>
                <td className="px-6 py-4 text-right">
                  <div className="flex justify-end gap-2">
                    {quote.status === 'Pendente' && (
                       <button 
                        onClick={() => {
                          if (window.confirm("Aprovar orçamento?")) {
                            onApprove(quote);
                          }
                        }}
                        className="p-2 bg-emerald-50 text-emerald-600 hover:bg-emerald-100 rounded-xl transition-all"
                        title="Aprovar"
                      >
                        <Check size={20} />
                      </button>
                    )}
                    <button 
                      onClick={() => generatePDF(quote)}
                      className="p-2 bg-blue-50 text-blue-600 hover:bg-blue-100 rounded-xl transition-all"
                      title="PDF"
                    >
                      <FileDown size={20} />
                    </button>
                    <button 
                      onClick={() => onDelete(quote.id)}
                      className="p-2 bg-red-50 text-red-500 hover:bg-red-100 rounded-xl transition-all"
                      title="Excluir"
                    >
                      <Trash2 size={20} />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.95, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.95, opacity: 0 }}
              className="bg-white rounded-[32px] p-8 w-full max-w-4xl shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-black text-slate-900 tracking-tight">Novo Orçamento</h3>
                <button onClick={() => setShowAdd(false)} className="p-2 bg-slate-50 hover:bg-slate-100 rounded-xl text-slate-400">
                  <X size={24} />
                </button>
              </div>

              <form onSubmit={handleCreateQuote} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  <div>
                    <label className="block text-xs font-black text-slate-400 uppercase tracking-widest mb-2">Cliente</label>
                    <select 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-100 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 font-bold"
                      value={newQuote.clientId}
                      onChange={e => {
                        const client = clients.find(c => c.id === e.target.value);
                        setNewQuote({...newQuote, clientId: client?.id, clientName: client?.name, clientCnpj: client?.cnpj});
                      }}
                    >
                      <option value="">Selecione...</option>
                      {clients.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-black text-slate-400 uppercase tracking-widest mb-2">CNPJ</label>
                    <input disabled className="w-full p-4 bg-slate-100 rounded-2xl font-bold text-slate-500" value={newQuote.clientCnpj} />
                  </div>
                </div>

                <div className="bg-slate-50 p-6 rounded-[24px]">
                  <h4 className="font-bold mb-4">Itens</h4>
                  <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
                    <input 
                      placeholder="Descrição"
                      className="p-3 bg-white border border-slate-200 rounded-xl outline-none"
                      value={newItem.description}
                      onChange={e => setNewItem({...newItem, description: e.target.value})}
                    />
                    <select 
                      className="p-3 bg-white border border-slate-200 rounded-xl outline-none"
                      value={newItem.model}
                      onChange={e => setNewItem({...newItem, model: e.target.value})}
                    >
                      <option value="SACO">SACO</option>
                      <option value="SACOLA">SACOLA</option>
                      <option value="BOBINA">BOBINA</option>
                    </select>
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-2 col-span-2">
                      <div className="relative">
                        <span className="absolute -top-2 left-2 px-1 bg-slate-50 text-[8px] font-bold text-slate-400">LARGURA</span>
                        <input 
                          type="text"
                          placeholder="Largura (ex: 66+4)"
                          className="w-full p-4 bg-white border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all font-bold"
                          value={newItem.width || ''}
                          onChange={e => setNewItem({...newItem, width: e.target.value})}
                        />
                      </div>
                      <div className="relative">
                        <span className="absolute -top-2 left-2 px-1 bg-slate-50 text-[8px] font-bold text-slate-400">ALTURA</span>
                        <input 
                          type="text"
                          placeholder="Altura"
                          className="w-full p-4 bg-white border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all font-bold"
                          value={newItem.height || ''}
                          onChange={e => setNewItem({...newItem, height: e.target.value})}
                        />
                      </div>
                      <div className="relative">
                        <span className="absolute -top-2 left-2 px-1 bg-slate-50 text-[8px] font-bold text-slate-400">ESPESSURA (MICRA)</span>
                        <input 
                          type="text"
                          placeholder="Micra"
                          className="w-full p-4 bg-white border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all font-bold"
                          value={newItem.thickness || ''}
                          onChange={e => setNewItem({...newItem, thickness: e.target.value})}
                        />
                      </div>
                    </div>
                    <input 
                      placeholder="Cor"
                      className="p-3 bg-white border border-slate-200 rounded-xl outline-none"
                      value={newItem.color}
                      onChange={e => setNewItem({...newItem, color: e.target.value})}
                    />
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                     <input 
                      type="number"
                      placeholder="Quantidade"
                      className="p-3 bg-white border border-slate-200 rounded-xl outline-none"
                      value={newItem.quantity || ''}
                      onChange={e => setNewItem({...newItem, quantity: Number(e.target.value)})}
                    />
                    <input 
                      type="number"
                      placeholder="Preço Unit."
                      step="0.001"
                      className="p-3 bg-white border border-slate-200 rounded-xl outline-none"
                      value={newItem.unitPrice || ''}
                      onChange={e => setNewItem({...newItem, unitPrice: e.target.value})}
                    />
                    <button type="button" onClick={addItemToQuote} className="bg-blue-600 text-white rounded-xl font-bold py-2">Add Item</button>
                  </div>

                  <div className="mt-4 space-y-2">
                    {newQuote.items?.map((item, i) => (
                      <div key={i} className="bg-white p-3 rounded-xl border border-slate-200 flex justify-between items-center text-sm">
                        <span>{item.quantity} {item.model} {item.description} ({item.width}x{item.height}x{item.thickness}) - Cor: {item.color || 'N/A'}</span>
                        <div className="flex items-center gap-4">
                          <span className="font-bold">R$ {item.total.toLocaleString('pt-BR')}</span>
                          <button type="button" onClick={() => removeItemFromQuote(i)} className="text-red-500"><Trash2 size={16} /></button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <input placeholder="Prazo entrega" className="p-4 bg-slate-50 rounded-2xl outline-none" value={newQuote.deliveryTime} onChange={e => setNewQuote({...newQuote, deliveryTime: e.target.value})} />
                  <input placeholder="Pagamento" className="p-4 bg-slate-50 rounded-2xl outline-none" value={newQuote.paymentTerms} onChange={e => setNewQuote({...newQuote, paymentTerms: e.target.value})} />
                </div>

                <div>
                  <label className="block text-xs font-black text-slate-400 uppercase tracking-widest mb-2">Texto de Introdução</label>
                  <textarea 
                    placeholder="Texto que aparecerá no início do PDF"
                    className="w-full p-4 bg-slate-50 border border-slate-100 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 font-medium"
                    rows={3}
                    value={newQuote.introText}
                    onChange={e => setNewQuote({...newQuote, introText: e.target.value})}
                  />
                </div>

                <button type="submit" className="w-full bg-slate-900 text-white p-5 rounded-[24px] font-black uppercase tracking-widest shadow-xl">
                  Criar Orçamento
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

// --- Component Helpers ---

const AdminPasswordModal = ({ 
  onClose, 
  error, 
  value, 
  onKeyPress,
  onDelete
}: { 
  onClose: () => void, 
  error: boolean, 
  value: string, 
  onKeyPress: (key: string) => void,
  onDelete: () => void
}) => {
  const keypad = ['1', '2', '3', '4', '5', '6', '7', '8', '9', 'C', '0', 'DEL'];

  return (
    <div className="fixed inset-0 bg-slate-900/80 flex items-center justify-center p-4 z-[100]">
      <motion.div 
        initial={{ y: 20, opacity: 0 }}
        animate={{ y: 0, opacity: 1 }}
        exit={{ y: 20, opacity: 0 }}
        transition={{ duration: 0.2, ease: "easeOut" }}
        className="bg-white rounded-[40px] p-8 w-full max-w-sm shadow-2xl text-center border border-slate-100"
      >
        <div className="w-16 h-16 bg-blue-50 text-blue-600 rounded-2xl flex items-center justify-center mx-auto mb-6 shadow-inner">
          <Lock size={32} />
        </div>
        <h3 className="text-xl font-black text-slate-800 mb-1 tracking-tight">Área Restrita</h3>
        <p className="text-xs text-slate-500 mb-8 font-medium italic">Insira o PIN de acesso</p>
        
        <motion.div 
          animate={error ? { x: [-10, 10, -10, 10, 0] } : {}}
          className="flex justify-center gap-4 mb-10"
        >
          {[1, 2, 3, 4].map((i) => (
            <div 
              key={i} 
              className={`w-4 h-4 rounded-full border-2 transition-all duration-200 ${
                value.length >= i 
                  ? 'bg-blue-600 border-blue-600 scale-125 shadow-lg shadow-blue-200' 
                  : error ? 'border-red-300' : 'border-slate-200'
              }`}
            />
          ))}
        </motion.div>

        {error && (
          <motion.p 
            initial={{ opacity: 0, y: -10 }}
            animate={{ opacity: 1, y: 0 }}
            className="text-red-500 text-[10px] font-black mb-6 uppercase tracking-widest"
          >
             PIN Incorreto
          </motion.p>
        )}

        {/* Numeric Keypad */}
        <div className="grid grid-cols-3 gap-3 mb-8">
          {keypad.map((key) => (
            <motion.button
              key={key}
              whileHover={{ scale: 1.05 }}
              whileTap={{ scale: 0.95 }}
              type="button"
              onClick={() => {
                if (key === 'C') {
                  // Clear everything handled by parent but we can do it here if we want
                  onKeyPress('CLEAR');
                } else if (key === 'DEL') {
                  onDelete();
                } else {
                  onKeyPress(key);
                }
              }}
              className={`
                h-16 rounded-2xl flex items-center justify-center text-xl font-black transition-all shadow-sm
                ${key === 'C' ? 'bg-slate-50 text-slate-400 text-sm' : 
                  key === 'DEL' ? 'bg-slate-50 text-slate-400' : 
                  'bg-white border border-slate-100 text-slate-700 hover:border-blue-200 hover:text-blue-600'}
              `}
            >
              {key === 'DEL' ? <Delete size={20} /> : key}
            </motion.button>
          ))}
        </div>
        
        <button 
          onClick={onClose}
          className="text-xs font-bold text-slate-400 hover:text-slate-600 transition-colors uppercase tracking-widest"
        >
          Cancelar Acesso
        </button>
      </motion.div>
    </div>
  );
};

// --- Main App ---

const Calendar = ({ 
  events, 
  onAdd, 
  onUpdate, 
  onDelete,
  settings,
  onUpdateSettings,
  notify 
}: { 
  events: CalendarEvent[], 
  onAdd: (data: any) => void,
  onUpdate: (id: string, data: any) => void,
  onDelete: (id: string) => void,
  settings: AppSettings,
  onUpdateSettings: (data: AppSettings) => void,
  notify: (msg: string, type?: 'success' | 'error' | 'info') => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [newEvent, setNewEvent] = useState({ 
    title: '', 
    date: '', 
    time: '08:00',
    type: 'Lembrete' as 'Compromisso' | 'Lembrete' | 'Tarefa',
    description: '' 
  });
  const [tempRecipients, setTempRecipients] = useState<WhatsAppRecipient[]>(
    settings.whatsappRecipients || [{ phone: '', apikey: '' }]
  );

  useEffect(() => {
    setTempRecipients(settings.whatsappRecipients || [{ phone: '', apikey: '' }]);
  }, [settings]);

  const handleAddRecipient = () => {
    setTempRecipients([...tempRecipients, { phone: '', apikey: '' }]);
  };

  const handleRemoveRecipient = (index: number) => {
    setTempRecipients(tempRecipients.filter((_, i) => i !== index));
  };

  const handleRecipientChange = (index: number, field: keyof WhatsAppRecipient, value: string) => {
    const newRecipients = [...tempRecipients];
    newRecipients[index][field] = value;
    setTempRecipients(newRecipients);
  };

  const handleTestWhatsApp = async (index: number) => {
    const { phone, apikey } = tempRecipients[index];
    if (!phone || !apikey) {
      notify("Preencha o número e a API Key para testar", 'error');
      return;
    }
    
    notify(`Enviando teste para ${phone}...`, 'info');
    const msg = "✅ *SOUPLASTIC:* Teste de conexão do WhatsApp realizado com sucesso!";
    const url = `https://api.callmebot.com/whatsapp.php?phone=${phone}&text=${encodeURIComponent(msg)}&apikey=${apikey}`;
    
    try {
      await fetch(url, { mode: 'no-cors' });
      notify("Comando de teste enviado! Verifique seu WhatsApp.", 'success');
    } catch (err) {
      notify("Erro ao enviar teste.", 'error');
    }
  };

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAdd({
      ...newEvent,
      status: 'Pendente',
      createdAt: new Date().toISOString(),
      remindersSent: { first: false, second: false, third: false }
    });
    setNewEvent({ title: '', date: '', time: '08:00', type: 'Lembrete', description: '' });
    setShowAdd(false);
    notify("Evento agendado e WhatsApp notificado!", 'success');
  };

  const handleSaveSettings = (e: React.FormEvent) => {
    e.preventDefault();
    onUpdateSettings({ whatsappRecipients: tempRecipients.filter(r => r.phone && r.apikey) });
    setShowSettings(false);
    notify("Configurações de notificação salvas!", 'success');
  };

  const todayStr = new Date().toISOString().split('T')[0];
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = tomorrow.toISOString().split('T')[0];

  const sortedEvents = [...events].sort((a, b) => {
    const dateA = `${a.date}T${a.time}`;
    const dateB = `${b.date}T${b.time}`;
    return dateA.localeCompare(dateB);
  });

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Agenda & Compromissos</h2>
          <p className="text-slate-500 text-sm">Organize suas tarefas e lembretes integrados ao Telegram.</p>
        </div>
        <div className="flex gap-2">
          <button 
            onClick={() => setShowSettings(true)}
            className="bg-slate-100 hover:bg-slate-200 text-slate-600 px-4 py-3 rounded-2xl flex items-center gap-2 transition-all font-bold"
            title="Configurar Notificações"
          >
            <Settings size={20} />
          </button>
          <button 
            onClick={() => setShowAdd(true)}
            className="bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-2xl flex items-center gap-2 transition-all shadow-lg shadow-blue-100 font-bold"
          >
            <Plus size={20} /> Novo Compromisso
          </button>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="space-y-4">
          <h3 className="text-xs font-black text-slate-400 uppercase tracking-widest px-1">Próximos Dias</h3>
          {sortedEvents.length === 0 ? (
            <div className="bg-white p-12 rounded-3xl border border-dashed border-slate-200 text-center text-slate-400">
              <CalendarIcon size={40} className="mx-auto mb-3 opacity-20" />
              <p className="text-sm font-bold">Nenhum compromisso agendado.</p>
            </div>
          ) : (
            sortedEvents.map(event => {
              const isToday = event.date === todayStr;
              const isTomorrow = event.date === tomorrowStr;
              const isPast = event.date < todayStr && event.status === 'Pendente';

              return (
                <motion.div 
                  key={event.id}
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  className={`bg-white p-6 rounded-3xl border shadow-sm flex items-start justify-between gap-4 transition-all ${
                    event.status === 'Concluído' ? 'opacity-50 grayscale' : 
                    isToday ? 'border-red-200 bg-red-50/30' :
                    isTomorrow ? 'border-amber-200 bg-amber-50/30' : 'border-slate-100'
                  }`}
                >
                  <div className="flex-1">
                    <div className="flex items-center gap-2 mb-1">
                      <span className={`text-[10px] font-black px-2 py-0.5 rounded-full uppercase tracking-tighter ${
                        isToday ? 'bg-red-500 text-white animate-pulse' :
                        isTomorrow ? 'bg-amber-500 text-white' :
                        isPast ? 'bg-slate-700 text-white' : 'bg-slate-100 text-slate-500'
                      }`}>
                        {isToday ? 'Hoje' : isTomorrow ? 'Amanhã' : isPast ? 'Em Atraso' : new Date(event.date + 'T12:00:00').toLocaleDateString('pt-BR')} às {event.time}
                      </span>
                      <span className="text-[10px] font-black bg-slate-900 text-white px-2 py-0.5 rounded-full uppercase tracking-tighter">
                        {event.type}
                      </span>
                      {event.status === 'Concluído' && (
                        <span className="text-[10px] font-black bg-emerald-500 text-white px-2 py-0.5 rounded-full uppercase tracking-tighter shadow-sm shadow-emerald-200">
                          Concluído
                        </span>
                      )}
                    </div>
                    <h4 className={`text-lg font-bold text-slate-800 ${event.status === 'Concluído' ? 'line-through' : ''}`}>
                      {event.title}
                    </h4>
                    {event.description && <p className="text-sm text-slate-500 mt-1">{event.description}</p>}
                  </div>
                  <div className="flex items-center gap-1">
                    {event.status === 'Pendente' && (
                      <button 
                        onClick={() => onUpdate(event.id, { status: 'Concluído' })}
                        className="p-3 bg-emerald-50 text-emerald-600 hover:bg-emerald-500 hover:text-white rounded-xl transition-all"
                        title="Concluído"
                      >
                        <Check size={18} />
                      </button>
                    )}
                    <button 
                      onClick={() => onDelete(event.id)}
                      className="p-3 bg-red-50 text-red-600 hover:bg-red-500 hover:text-white rounded-xl transition-all"
                      title="Excluir"
                    >
                      <Trash2 size={18} />
                    </button>
                  </div>
                </motion.div>
              );
            })
          )}
        </div>
        
        <div className="bg-slate-900 rounded-[40px] p-10 text-white relative overflow-hidden hidden lg:block">
           <div className="relative z-10">
              <CalendarIcon size={48} className="mb-6 text-emerald-400" />
              <h3 className="text-3xl font-black tracking-tighter mb-4 italic">SOUPLASTIC<br/>NOTIFIER</h3>
              <p className="text-slate-400 text-sm leading-relaxed mb-8 max-w-xs">Seu assistente virtual enviará lembretes automáticos diretamente para o seu WhatsApp.</p>
              <div className="space-y-4">
                <div className="flex items-start gap-4">
                  <div className="w-10 h-10 rounded-2xl bg-emerald-500 flex items-center justify-center shrink-0 shadow-lg shadow-emerald-500/20">
                    <MessageCircle size={20} />
                  </div>
                  <div>
                    <h5 className="font-bold text-sm">WhatsApp Notifier</h5>
                    <p className="text-xs text-slate-500">Notificações enviadas 24h, 12h e 2h antes de cada compromisso.</p>
                  </div>
                </div>
                <div className="flex items-start gap-4">
                  <div className="w-10 h-10 rounded-2xl bg-blue-500 flex items-center justify-center shrink-0 shadow-lg shadow-blue-500/20">
                    <Bell size={20} />
                  </div>
                  <div>
                    <h5 className="font-bold text-sm">Multi-Alerta</h5>
                    <p className="text-xs text-slate-500">Receba até 3 avisos por evento para manter a produção em dia.</p>
                  </div>
                </div>
              </div>
           </div>
           <div className="absolute top-0 right-0 w-64 h-64 bg-emerald-600/10 rounded-full blur-3xl -mr-32 -mt-32" />
        </div>
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-[40px] p-10 w-[95%] max-w-md shadow-2xl"
            >
              <div className="flex justify-between items-center mb-10">
                <h3 className="text-2xl font-black text-slate-800 tracking-tighter">Novo Evento</h3>
                <button onClick={() => setShowAdd(false)} className="p-3 bg-slate-100 hover:bg-slate-200 rounded-full transition-colors">
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleAdd} className="space-y-5">
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Tipo</label>
                  <div className="grid grid-cols-3 gap-2 bg-slate-100 p-1 rounded-2xl">
                    {['Compromisso', 'Lembrete', 'Tarefa'].map(t => (
                      <button
                        key={t}
                        type="button"
                        onClick={() => setNewEvent({...newEvent, type: t as any})}
                        className={`py-2 rounded-xl text-[10px] font-black uppercase transition-all ${newEvent.type === t ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500'}`}
                      >
                        {t}
                      </button>
                    ))}
                  </div>
                </div>
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Título</label>
                  <input 
                    required
                    className="w-full p-5 bg-slate-50 border border-slate-200 rounded-2xl font-bold focus:ring-4 focus:ring-blue-100 outline-none transition-all"
                    value={newEvent.title}
                    onChange={e => setNewEvent({...newEvent, title: e.target.value})}
                    placeholder="Ex: Reunião com Fornecedor"
                  />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Data</label>
                    <input 
                      required
                      type="date"
                      className="w-full p-5 bg-slate-50 border border-slate-200 rounded-2xl font-bold focus:ring-4 focus:ring-blue-100 outline-none transition-all"
                      value={newEvent.date}
                      onChange={e => setNewEvent({...newEvent, date: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Horário</label>
                    <input 
                      required
                      type="time"
                      className="w-full p-5 bg-slate-50 border border-slate-200 rounded-2xl font-bold focus:ring-4 focus:ring-blue-100 outline-none transition-all"
                      value={newEvent.time}
                      onChange={e => setNewEvent({...newEvent, time: e.target.value})}
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Observações</label>
                  <textarea 
                    className="w-full p-5 bg-slate-50 border border-slate-200 rounded-2xl font-bold focus:ring-4 focus:ring-blue-100 outline-none transition-all h-24"
                    value={newEvent.description}
                    onChange={e => setNewEvent({...newEvent, description: e.target.value})}
                    placeholder="Detalhes adicionais..."
                  />
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-6 rounded-2xl font-black text-lg hover:bg-blue-700 transition-all shadow-xl shadow-blue-100 mt-2">
                  Agendar na SOUPLASTIC
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showSettings && (
          <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-[40px] p-10 w-[95%] max-w-md shadow-2xl"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-black text-slate-800 tracking-tighter">Notificações WhatsApp</h3>
                <button onClick={() => setShowSettings(false)} className="p-3 bg-slate-100 hover:bg-slate-200 rounded-full transition-colors">
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleSaveSettings} className="space-y-6">
                <div className="bg-emerald-50 p-6 rounded-3xl border border-emerald-100 text-xs text-emerald-800 leading-relaxed space-y-2">
                  <p className="font-bold">Como ativar para cada número:</p>
                  <ol className="list-decimal ml-4 space-y-1">
                    <li>Adicione o número do <b>CallMeBot</b> aos contatos.</li>
                    <li>Envie: <b>"I allow callmebot to send me messages"</b>.</li>
                    <li>Pegue as API Keys no site <b>callmebot.com</b>.</li>
                  </ol>
                </div>

                <div className="max-h-[40vh] overflow-y-auto pr-2 space-y-8">
                  {tempRecipients.map((recipient, index) => (
                    <div key={index} className="pt-6 border-t border-slate-100 first:pt-0 first:border-0 relative">
                      <div className="flex justify-between items-center mb-4">
                        <span className="text-[10px] font-black text-blue-600 bg-blue-50 px-2 py-1 rounded-full uppercase">Destinatário #{index + 1}</span>
                        {tempRecipients.length > 1 && (
                          <button 
                            type="button" 
                            onClick={() => handleRemoveRecipient(index)}
                            className="text-red-500 hover:text-red-700 p-1"
                          >
                            <Trash2 size={16} />
                          </button>
                        )}
                      </div>
                      <div className="space-y-4">
                        <div>
                          <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">Número (DDI + DDD + Num)</label>
                          <input 
                            required
                            className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl font-mono text-xs focus:ring-4 focus:ring-emerald-100 outline-none transition-all"
                            value={recipient.phone}
                            onChange={e => handleRecipientChange(index, 'phone', e.target.value)}
                            placeholder="Ex: 5511999999999"
                          />
                        </div>
                        <div>
                          <label className="block text-[10px] font-black text-slate-400 uppercase tracking-widest mb-2 ml-1">API Key</label>
                          <input 
                            required
                            type="password"
                            className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl font-mono text-xs focus:ring-4 focus:ring-emerald-100 outline-none transition-all"
                            value={recipient.apikey}
                            onChange={e => handleRecipientChange(index, 'apikey', e.target.value)}
                            placeholder="Chave CallMeBot"
                          />
                        </div>
                        <button 
                          type="button"
                          onClick={() => handleTestWhatsApp(index)}
                          className="w-full bg-emerald-50 text-emerald-700 p-3 rounded-xl font-bold hover:bg-emerald-100 transition-all text-[10px] flex items-center justify-center gap-2"
                        >
                          <MessageCircle size={14} /> Testar Este Número
                        </button>
                      </div>
                    </div>
                  ))}
                </div>

                <button 
                  type="button"
                  onClick={handleAddRecipient}
                  className="w-full border-2 border-dashed border-slate-200 text-slate-400 p-4 rounded-2xl font-bold hover:border-blue-400 hover:text-blue-500 transition-all flex items-center justify-center gap-2 text-xs"
                >
                  <Plus size={16} /> Adicionar Novo Destinatário
                </button>

                <button type="submit" className="w-full bg-slate-900 text-white p-6 rounded-2xl font-black text-lg hover:bg-slate-800 transition-all shadow-xl shadow-slate-100">
                  Salvar Configurações
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

// --- Main App ---

enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  }
}

function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo: auth.currentUser?.providerData?.map(provider => ({
        providerId: provider.providerId,
        email: provider.email,
      })) || []
    },
    operationType,
    path
  }
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [loading, setLoading] = useState(true);
  // --- Efeito Global de Fullscreen para Tablet ---
  useEffect(() => {
    const triggerFullscreen = () => {
      if (!document.fullscreenElement) {
        const docElm = document.documentElement as any;
        try {
          if (docElm.requestFullscreen) {
            docElm.requestFullscreen().catch(() => {});
          } else if (docElm.webkitRequestFullScreen) {
            docElm.webkitRequestFullScreen();
          } else if (docElm.mozRequestFullScreen) {
            docElm.mozRequestFullScreen();
          } else if (docElm.msRequestFullscreen) {
            docElm.msRequestFullscreen();
          }
        } catch (e) {
          // Silencioso se o usuário bloqueou
        }
      }
    };

    // Adiciona o listener no window para capturar qualquer interação
    window.addEventListener('click', triggerFullscreen);
    window.addEventListener('touchstart', triggerFullscreen);

    return () => {
      window.removeEventListener('click', triggerFullscreen);
      window.removeEventListener('touchstart', triggerFullscreen);
    };
  }, []);

  const [toasts, setToasts] = useState<CustomToast[]>([]);

  const notify = (message: string, type: 'success' | 'error' | 'info' = 'info') => {
    const id = Math.random().toString(36).substr(2, 9);
    const newToast: CustomToast = { id, message, type };
    setToasts(prev => [...prev, newToast]);
    setTimeout(() => {
      removeToast(id);
    }, 5000);
  };

  const removeToast = (id: string) => {
    setToasts(prev => prev.filter(t => t.id !== id));
  };

  // Re-lock fullscreen on next interaction if intent was set but lost
  useEffect(() => {
    const reLockFullscreen = () => {
      if (localStorage.getItem('souplastic_fullscreen_intent') === 'true' && !document.fullscreenElement) {
        const docElm = document.documentElement as any;
        if (docElm.requestFullscreen) {
          docElm.requestFullscreen().catch(() => {});
        } else if (docElm.mozRequestFullScreen) {
          docElm.mozRequestFullScreen().catch(() => {});
        } else if (docElm.webkitRequestFullScreen) {
          docElm.webkitRequestFullScreen().catch(() => {});
        } else if (docElm.msRequestFullscreen) {
          docElm.msRequestFullscreen().catch(() => {});
        }
      }
    };
    window.addEventListener('click', reLockFullscreen);
    return () => window.removeEventListener('click', reLockFullscreen);
  }, []);
  const [viewMode, setViewMode] = useState<'employee' | 'admin'>(() => {
    return (localStorage.getItem('souplastic_view_mode') as 'employee' | 'admin') || 'employee';
  });
  const [calendarEvents, setCalendarEvents] = useState<CalendarEvent[]>([]);
  const [appSettings, setAppSettings] = useState<AppSettings>({});
  const [activeTab, setActiveTab] = useState<'dashboard' | 'stock' | 'orders' | 'finance' | 'clients' | 'products' | 'services' | 'quotes' | 'service_orders' | 'sales' | 'invoices' | 'contracts' | 'support' | 'reports' | 'settings' | 'calendar'>('dashboard');

  const sendWhatsAppMessage = useCallback(async (message: string) => {
    const recipients = appSettings.whatsappRecipients || [];
    if (recipients.length === 0) return;

    try {
      const cleanMsg = message.replace(/<[^>]*>?/gm, ''); // Remove tags HTML
      
      // Envia para todos simultaneamente
      await Promise.all(recipients.map(recipient => {
        if (!recipient.phone || !recipient.apikey) return Promise.resolve();
        const url = `https://api.callmebot.com/whatsapp.php?phone=${recipient.phone}&text=${encodeURIComponent(cleanMsg)}&apikey=${recipient.apikey}`;
        return fetch(url, { mode: 'no-cors' });
      }));
    } catch (err) {
      console.error("Erro ao enviar WhatsApp em massa:", err);
    }
  }, [appSettings]);

  const [activeStep, setActiveStep] = useState<'Extrusão' | 'Flexografia' | 'Expedição' | null>(null);
  const [isCoilWizardOpen, setIsCoilWizardOpen] = useState(false);
  const [coilWizardStep, setCoilWizardStep] = useState<0 | 1 | 2 | 3 | 4>(0); // 0: Cor, 1: Tamanho, 2: Micra, 3: Peso, 4: Sucesso
  const [newCoil, setNewCoil] = useState({
    color: '',
    size: '',
    micra: '',
    weight: ''
  });
  const [generatedCoilId, setGeneratedCoilId] = useState<string | null>(null);
  const [showAdminPasswordModal, setShowAdminPasswordModal] = useState(false);
  const [adminPassword, setAdminPassword] = useState('');
  const [adminPasswordError, setAdminPasswordError] = useState(false);
  const [viewingOP, setViewingOP] = useState<ProductionOP | null>(null);

  const downloadOPs = (orderId: string) => {
    const orderOPs = production.filter(p => String(p.orderId) === String(orderId));
    if (orderOPs.length === 0) return notify('Nenhuma OP encontrada para este pedido.', 'error');

    const doc = new jsPDF() as any;

    orderOPs.forEach((op, index) => {
      if (index > 0) doc.addPage();
      
      const product = products.find(p => p.id === op.productId);
      
      // Page setup
      const pageWidth = doc.internal.pageSize.getWidth();
      const margin = 10;
      const contentWidth = pageWidth - (margin * 2);
      
      // Header Box
      doc.setDrawColor(0);
      doc.setLineWidth(0.5);
      doc.rect(margin, margin, contentWidth, 20);
      doc.setFontSize(8);
      doc.text(`Data/Hora: ${new Date(op.createdAt).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' })}`, margin + contentWidth - 2, margin + 5, { align: "right" });
      
      doc.setFontSize(16);
      doc.setFont("helvetica", "bold");
      doc.text("ORDEM DE PRODUÇÃO (OP)", pageWidth / 2, margin + 8, { align: "center" });
      doc.setFontSize(10);
      doc.text(`OP: ${op.id}`, pageWidth / 2, margin + 13, { align: "center" });
      doc.text(`Pedido: #${op.orderId}`, pageWidth / 2, margin + 17, { align: "center" });
      
      // Logo Placeholder
      doc.setFontSize(14);
      doc.text("SOUPLASTIC", margin + 5, margin + 12);
      
      let y = margin + 20;
      
      // Info Grid 1: Cliente e Pedido
      doc.rect(margin, y, contentWidth, 10);
      doc.setFontSize(10);
      doc.text(`CLIENTE:`, margin + 2, y + 6.5, { fontStyle: 'bold' });
      doc.setFont("helvetica", "normal");
      doc.text(`${op.client}`, margin + 22, y + 6.5);
      
      doc.line(margin + (contentWidth * 0.65), y, margin + (contentWidth * 0.65), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`PEDIDO:`, margin + (contentWidth * 0.65) + 2, y + 6.5);
      doc.setFont("helvetica", "normal");
      doc.text(`#${op.orderId}`, margin + (contentWidth * 0.65) + 18, y + 6.5);
      
      y += 10;
      doc.rect(margin, y, contentWidth, 10);
      doc.setFont("helvetica", "bold");
      doc.text(`SOLICITANTE:`, margin + 2, y + 6.5);
      doc.setFont("helvetica", "normal");
      doc.text(`VERONICA`, margin + 28, y + 6.5);
      
      doc.line(margin + (contentWidth * 0.33), y, margin + (contentWidth * 0.33), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`ASSI:`, margin + (contentWidth * 0.33) + 2, y + 6.5);
      doc.text(`________________`, margin + (contentWidth * 0.33) + 12, y + 6.5);
      
      doc.line(margin + (contentWidth * 0.65), y, margin + (contentWidth * 0.65), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`PREVISÃO:`, margin + (contentWidth * 0.65) + 2, y + 6.5);
      doc.text(`___/___/___`, margin + (contentWidth * 0.65) + 22, y + 6.5);
      
      y += 10;
      // Layout / Impressão / Aprovado
      doc.setFillColor(240, 240, 240);
      doc.rect(margin, y, contentWidth, 8, 'F');
      doc.rect(margin, y, contentWidth, 8);
      doc.setFontSize(9);
      doc.setFont("helvetica", "bold");
      doc.text("LAYOUT", margin + (contentWidth * 0.16), y + 5.5, { align: "center" });
      doc.text("IMPRESSÃO", margin + (contentWidth * 0.5), y + 5.5, { align: "center" });
      doc.text("APROVADO C/ RELEITURA", margin + (contentWidth * 0.83), y + 5.5, { align: "center" });
      doc.line(margin + (contentWidth * 0.33), y, margin + (contentWidth * 0.33), y + 8);
      doc.line(margin + (contentWidth * 0.66), y, margin + (contentWidth * 0.66), y + 8);
      
      y += 8;
      // Excel-like Bobinas Table
      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        head: [['BOBINA', 'KG', 'EXTRUSOR', 'BOBINA', 'KG', 'EXTRUSOR', 'OBSERVAÇÃO']],
        body: [
          ['BOBINA 01', '', '', 'BOBINA 05', '', '', ''],
          ['BOBINA 02', '', '', 'BOBINA 06', '', '', ''],
          ['BOBINA 03', '', '', 'BOBINA 07', '', '', ''],
          ['BOBINA 04', '', '', 'BOBINA 08', '', '', ''],
        ],
        theme: 'grid',
        styles: { fontSize: 7, cellPadding: 1 },
        headStyles: { fillColor: [200, 200, 200], textColor: 0, fontStyle: 'bold' },
        columnStyles: {
          0: { fontStyle: 'bold', cellWidth: 20 },
          1: { cellWidth: 15 },
          2: { cellWidth: 22 },
          3: { fontStyle: 'bold', cellWidth: 20 },
          4: { cellWidth: 15 },
          5: { cellWidth: 22 },
          6: { cellWidth: 'auto' }
        }
      });
      
      y = (doc as any).lastAutoTable.finalY;
      
      // Descrição do Pedido Header
      doc.setFillColor(220, 220, 220);
      doc.rect(margin, y, contentWidth, 8, 'F');
      doc.rect(margin, y, contentWidth, 8);
      doc.setFont("helvetica", "bold");
      doc.text("DESCRIÇÃO DO PEDIDO", pageWidth / 2, y + 6, { align: "center" });
      
      y += 8;
      // Descrição Grid Content
      const startDescY = y;
      
      // Row 1: Quantidade, Material
      doc.setFontSize(9);
      doc.text(`QUANTIDADE:`, margin + 2, y + 6, { fontStyle: 'bold' });
      doc.setFont("helvetica", "normal");
      doc.text(`${op.quantity}`, margin + 28, y + 6);
      
      doc.line(margin + (contentWidth * 0.4), y, margin + (contentWidth * 0.4), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`MATERIAL:`, margin + (contentWidth * 0.4) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      const baseItems = op.materialMix?.filter(m => m.materialId.startsWith('FIXED_')) || [];
      const baseTxt = baseItems.map(m => `${m.materialId.replace('FIXED_', '')} (${m.percentage}%)`).join(', ') || product?.materialType || 'HD';
      doc.text(`${baseTxt}`, margin + (contentWidth * 0.4) + 22, y + 6);
      
      y += 10;
      doc.line(margin, y, margin + contentWidth, y);
      
      // Row 2: Pigmento
      doc.setFont("helvetica", "bold");
      doc.text(`PIGMENTO:`, margin + 2, y + 6);
      doc.setFont("helvetica", "normal");
      const pigItems = op.materialMix?.filter(m => !m.materialId.startsWith('FIXED_')) || [];
      const pigTxt = pigItems.map(m => {
        const s = stock.find(item => item.id === m.materialId);
        return `${s?.name || 'Pigmento'} [${s?.id || ''}] (${m.percentage}%)`;
      }).join(', ') || 'N/A';
      doc.text(`${pigTxt}`, margin + 22, y + 6);
      
      y += 10;
      doc.line(margin, y, margin + contentWidth, y);
      
      // Row 3: Modelo, Espessura, Cor
      doc.setFont("helvetica", "bold");
      doc.text(`MODELO:`, margin + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${op.productType}`, margin + 20, y + 6);
      
      doc.line(margin + (contentWidth * 0.33), y, margin + (contentWidth * 0.33), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`ESPESSURA:`, margin + (contentWidth * 0.33) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${product?.micra || ''}`, margin + (contentWidth * 0.33) + 25, y + 6);
      
      doc.line(margin + (contentWidth * 0.66), y, margin + (contentWidth * 0.66), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`COR SACOLA:`, margin + (contentWidth * 0.66) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${product?.color || ''}`, margin + (contentWidth * 0.66) + 25, y + 6);
      
      y += 10;
      doc.line(margin, y, margin + contentWidth, y);
      
      // Row 4: Extrusão, Corte, Peso, Tipo
      doc.setFont("helvetica", "bold");
      doc.text(`EXTRUSÃO:`, margin + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${op.extrusion || product?.extrusion || '---'}`, margin + 22, y + 6);
      
      doc.line(margin + (contentWidth * 0.35), y, margin + (contentWidth * 0.35), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`CORTE:`, margin + (contentWidth * 0.35) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${op.cutting || product?.cutting || '---'}`, margin + (contentWidth * 0.35) + 16, y + 6);
      
      doc.line(margin + (contentWidth * 0.65), y, margin + (contentWidth * 0.65), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`PESO:`, margin + (contentWidth * 0.65) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${op.targetWeight} KG`, margin + (contentWidth * 0.65) + 14, y + 6);

      doc.line(margin + (contentWidth * 0.82), y, margin + (contentWidth * 0.82), y + 10);
      doc.setFont("helvetica", "bold");
      doc.text(`BOBINA:`, margin + (contentWidth * 0.82) + 2, y + 6);
      doc.setFont("helvetica", "normal");
      doc.text(`${product?.filmType || ''}`, margin + (contentWidth * 0.82) + 16, y + 6);
      
      y += 10;
      doc.rect(margin, startDescY, contentWidth, y - startDescY);
      
      doc.rect(margin, y, contentWidth, 10);
      doc.setFont("helvetica", "bold");
      const printValue = product?.printType === 'Impresso' ? (product?.printDescription || 'IMPRESSO') : 'LISO';
      doc.text(`IMPRESSÃO: ${printValue.toUpperCase()}`, margin + 2, y + 7);
      
      y += 10;

      // Production Sections
      const sections = [
        { title: "Extrusão- Informar a quantidade", fields: ["Data Inicio: / /", "Extrusor :", "Data Fim: / /", "Quantidade:"] },
        { title: "Impressor- Informar a quantidade", fields: ["Data Inicio: / /", "Impressor:", "Data Fim: / /", "Quantidade:"] },
        { title: "Corte e Solda- Informar a quantidade", fields: ["Data Inicio: / /", "Operador :", "Data Fim: / /", "Quantidade:"] },
        { title: "Empacotamento- Informar a quantidade", fields: ["Data Inicio: / /", "Operador :", "Data Fim: / /", "Quantidade:"] }
      ];
      
      sections.forEach(section => {
        y += 10;
        doc.setFillColor(230, 230, 230);
        doc.rect(margin, y, contentWidth, 6, 'F');
        doc.rect(margin, y, contentWidth, 6);
        doc.text(section.title, pageWidth / 2, y + 4.5, { align: "center" });
        
        y += 6;
        doc.rect(margin, y, contentWidth, 15);
        doc.text(section.fields[0], margin + 2, y + 6);
        doc.text(section.fields[1], margin + (contentWidth * 0.3), y + 6);
        doc.text(section.fields[2], margin + 2, y + 12);
        doc.text(section.fields[3], margin + (contentWidth * 0.3), y + 12);
        doc.text("OBS:", margin + (contentWidth * 0.7), y + 9);
        doc.line(margin + (contentWidth * 0.28), y, margin + (contentWidth * 0.28), y + 15);
        doc.line(margin + (contentWidth * 0.68), y, margin + (contentWidth * 0.68), y + 15);
      });
      
      // Footer
      y += 20;
      doc.setFontSize(8);
      doc.text("* Esse documento precisar ser devolvido ao Escritorio com os campos preenchidos conforme solicitado acima.", margin, y);
    });

    doc.save(`Pedido_${orderId}_Todas_OPs.pdf`);
  };

  const handleEnterAdmin = () => {
    setShowAdminPasswordModal(true);
    setAdminPassword('');
    setAdminPasswordError(false);
  };

  const handleAddCoil = async () => {};


  const handleAdminKeyPress = (key: string) => {
    if (key === 'CLEAR') {
      setAdminPassword('');
      setAdminPasswordError(false);
      return;
    }

    const nextPassword = adminPassword + key;
    if (nextPassword.length <= 4) {
      setAdminPassword(nextPassword);
      setAdminPasswordError(false);
      
      if (nextPassword.length === 4) {
        if (nextPassword === "1234") {
          setActiveTab('dashboard'); // Entra direto no dashboard
          setIsSidebarOpen(false); // Fecha a barra lateral
          setViewMode('admin');
          localStorage.setItem('souplastic_view_mode', 'admin');
          setShowAdminPasswordModal(false);
          setAdminPassword('');
        } else {
          setAdminPasswordError(true);
          // Auto clear error after a short delay for better UX
          setTimeout(() => {
            setAdminPassword('');
            setAdminPasswordError(false);
          }, 600);
        }
      }
    }
  };

  const handleAdminDelete = () => {
    setAdminPassword(adminPassword.slice(0, -1));
    setAdminPasswordError(false);
  };

  const handleAdminPasswordSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    // This is now handled by buttons but keeping for completeness
    if (adminPassword === "1234") {
      setActiveTab('dashboard');
      setIsSidebarOpen(false);
      setViewMode('admin');
      localStorage.setItem('souplastic_view_mode', 'admin');
      setShowAdminPasswordModal(false);
    } else {
      setAdminPasswordError(true);
    }
  };

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
      setLoading(false);
    });
    return () => unsubscribe();
  }, []);

  const handleLogin = async () => {
    const provider = new GoogleAuthProvider();
    try {
      await signInWithPopup(auth, provider);
    } catch (error: any) {
      console.error("Login error:", error);
      if (error.code === 'auth/unauthorized-domain') {
        notify(`Domínio não autorizado! Você precisa adicionar este domínio no Firebase Console.\n\nDomínio atual: ${window.location.hostname}\n\nNo Firebase: Authentication > Settings > Authorized Domains`, 'error');
      } else {
        notify("Erro ao fazer login: " + error.message, 'error');
      }
    }
  };

  const handleLogout = async () => {
    try {
      await signOut(auth);
    } catch (error) {
      console.error("Logout error:", error);
    }
  };

  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [production, setProduction] = useState<ProductionOP[]>([]);
  const [stock, setStock] = useState<StockItem[]>([]);
  const [orders, setOrders] = useState<Order[]>([]);
  const [finance, setFinance] = useState<FinanceItem[]>([]);
  const [clients, setClients] = useState<Client[]>([]);
  const [quotes, setQuotes] = useState<Quote[]>([]);
  const [draftOrder, setDraftOrder] = useState<any>(null);
  const [dailyProduction, setDailyProduction] = useState<DailyProduction[]>([]);
  const [products, setProducts] = useState<Product[]>([]);
  const [deliveryNotes, setDeliveryNotes] = useState<DeliveryNote[]>([]);
  
  const [isProcessingPhoto, setIsProcessingPhoto] = useState(false);
  const [showQuantityModal, setShowQuantityModal] = useState<ProductionOP | null>(null);
  const [tempQuantity, setTempQuantity] = useState<string>('');
  const [forceFinish, setForceFinish] = useState(false);

  useEffect(() => {
    if (!user) return;

    // --- MODO ULTRA ECONÔMICO (TEMPO REAL OTIMIZADO) ---
    // Aumentamos os limites para garantir que itens de pedidos recentes sejam vistos.
    
    // Produção: Sincroniza as 1000 mais recentes (aumentado para evitar sumiço de itens em pedidos duplicados)
    const unsubSettings = onSnapshot(doc(db, 'settings', 'global'), (doc) => {
      if (doc.exists()) setAppSettings(doc.data() as AppSettings);
    });

    const unsubProduction = onSnapshot(query(
      collection(db, 'production'), 
      orderBy('createdAt', 'desc'),
      limit(1000)
    ), (snap) => {
      setProduction(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as ProductionOP)));
    }, (error) => handleFirestoreError(error, OperationType.GET, 'production'));

    // Estoque: Sincroniza apenas os 100 mais relevantes
    const unsubStock = onSnapshot(query(collection(db, 'stock'), limit(100)), (snap) => {
      setStock(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as StockItem)));
    }, (error) => handleFirestoreError(error, OperationType.GET, 'stock'));

    // Pedidos: Carrega os mais recentes
    const unsubOrders = onSnapshot(query(
      collection(db, 'orders'), 
      orderBy('date', 'desc'),
      limit(500)
    ), (snap) => {
      setOrders(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as Order)));
    }, (error) => handleFirestoreError(error, OperationType.GET, 'orders'));

    // Produção Diária
    const unsubDailyProd = onSnapshot(query(
      collection(db, 'daily_production'),
      limit(20)
    ), (snap) => {
      setDailyProduction(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as DailyProduction)));
    }, (error) => handleFirestoreError(error, OperationType.GET, 'daily_production'));

    // Outros dados vitais
    const unsubFinance = onSnapshot(query(collection(db, 'finance'), limit(30)), (snap) => {
      setFinance(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any)));
    });

    const unsubClients = onSnapshot(query(collection(db, 'clients'), limit(100)), (snap) => {
      setClients(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any)));
    });

    const unsubProducts = onSnapshot(query(collection(db, 'products'), limit(100)), (snap) => {
      setProducts(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any)));
    });

    const unsubQuotes = onSnapshot(query(collection(db, 'quotes'), limit(20)), (snap) => {
      setQuotes(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any)));
    });

    // Logs Removidos

    const unsubDeliveries = onSnapshot(query(collection(db, 'delivery_notes'), orderBy('date', 'desc'), limit(20)), (snap) => {
      setDeliveryNotes(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any)));
    });

    const unsubCalendar = onSnapshot(query(collection(db, 'calendar_events'), orderBy('date', 'asc'), limit(50)), (snap) => {
      setCalendarEvents(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as CalendarEvent)));
    });

    return () => {
      unsubProduction();
      unsubStock();
      unsubOrders();
      unsubDailyProd();
      unsubFinance();
      unsubClients();
      unsubProducts();
      unsubQuotes();
      unsubDeliveries();
      unsubCalendar();
      unsubSettings();
    };
  }, [user]);

  // Heartbeat para verificar lembretes (a cada 30 segundos)
  useEffect(() => {
    if (!user || calendarEvents.length === 0 || !appSettings.telegramBotToken) return;

    const interval = setInterval(async () => {
      const now = new Date();
      const nowTime = now.getTime();

      for (const event of calendarEvents) {
        if (event.status === 'Concluído') continue;

        const eventDate = new Date(`${event.date}T${event.time}:00`);
        const eventTime = eventDate.getTime();
        const diffMs = eventTime - nowTime;
        const diffHours = diffMs / (1000 * 60 * 60);

        let updateNeeded = false;
        const newReminders = { ...(event.remindersSent || { first: false, second: false, third: false }) };
        let msg = "";

        // 1ª Notificação: 24h antes
        if (diffHours <= 24 && diffHours > 12 && !newReminders.first) {
          newReminders.first = true;
          updateNeeded = true;
          msg = `🔔 <b>AVISO (24h antes):</b>\n\n📌 ${event.type}: <b>${event.title}</b>\n📅 Data: ${new Date(event.date + 'T12:00:00').toLocaleDateString('pt-BR')}\n⏰ Hora: ${event.time}\n\n<i>SouPlastic Notifier</i>`;
        }
        // 2ª Notificação: 12h antes
        else if (diffHours <= 12 && diffHours > 2 && !newReminders.second) {
          newReminders.second = true;
          updateNeeded = true;
          msg = `🔔 <b>AVISO (12h antes):</b>\n\n📌 ${event.type}: <b>${event.title}</b>\n📅 Data: ${new Date(event.date + 'T12:00:00').toLocaleDateString('pt-BR')}\n⏰ Hora: ${event.time}\n\n<i>SouPlastic Notifier</i>`;
        }
        // 3ª Notificação: 2h antes (CRÍTICO)
        else if (diffHours <= 2 && diffHours > 0 && !newReminders.third) {
          newReminders.third = true;
          updateNeeded = true;
          msg = `🚨 <b>ALERTA CRÍTICO (2h antes):</b>\n\n📌 ${event.type}: <b>${event.title}</b>\n📅 Data: Hoje (${new Date(event.date + 'T12:00:00').toLocaleDateString('pt-BR')})\n⏰ Hora: ${event.time}\n\nEstaremos te lembrando novamente no dashboard!`;
        }

        if (updateNeeded) {
          await updateItem('calendar_events', event.id, { remindersSent: newReminders });
          if (msg) {
            await sendWhatsAppMessage(msg);
          }
        }
      }
    }, 30000); // 30 segundos

    return () => clearInterval(interval);
  }, [user, calendarEvents, appSettings, sendWhatsAppMessage]);

  // Temporary function for backward compatibility with components not yet migrated
  const fetchProduction = async () => {}; 

  const logAction = async (action: string, details: string, category: string) => {
    // MODO ULTRA ECONÔMICO: Logs salvos apenas localmente (console) para economizar 1 escrita por ação.
    console.log(`[LOG - ${category}] ${action}: ${details}`);
  };


  const handleAdvanceOP = (op: ProductionOP) => {
    // Sugerir a quantidade restante
    const remaining = op.quantity - (op.finishedQuantity || 0);
    setTempQuantity(remaining > 0 ? remaining.toString() : op.quantity.toString());
    setForceFinish(false);
    setShowQuantityModal(op);
  };

  const handleOpenCoilWizard = () => {};


  const confirmQuantity = async () => {
    if (!showQuantityModal) return;
    const qty = Number(tempQuantity);
    const op = showQuantityModal;
    setShowQuantityModal(null);
    
    setIsProcessingPhoto(true);
    try {
      await handleUpdateOPStep(op.id, 'Finalizar', {
        finishedQuantity: qty,
        forceFinish: forceFinish
      });
      notify('Baixa realizada com sucesso!', 'success');
    } catch (err: any) {
      console.error("Erro ao finalizar OP:", err);
      notify('Erro ao finalizar item: ' + err.message, 'error');
    } finally {
      setIsProcessingPhoto(false);
      setForceFinish(false);
    }
  };

  const dashboardData = useMemo(() => {
    const now = new Date();
    const todayStr = now.toISOString().split('T')[0];
    const tomorrow = new Date();
    tomorrow.setDate(now.getDate() + 1);
    const tomorrowStr = tomorrow.toISOString().split('T')[0];

    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();

    const monthlySales = orders
      .filter((o: any) => {
        const d = new Date(o.date);
        return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
      })
      .reduce((acc: number, o: any) => acc + (o.totalValue || 0), 0);

    const criticalStock = stock.filter((s: any) => s.quantity < (s.minQuantity || 100));

    const overdueBills = finance.filter((f: any) => {
      const dueDate = new Date(f.dueDate);
      return f.status === "Pendente" && dueDate < now;
    });

    const openOrdersCount = orders.filter((o: any) => o.status !== 'Entregue').length;

    const upcomingEvents = calendarEvents.filter(e => 
      e.status === 'Pendente' && (e.date === todayStr || e.date === tomorrowStr)
    );

    return {
      monthlySales,
      openOrdersCount,
      criticalStockCount: criticalStock.length,
      criticalStock,
      overdueBills,
      upcomingEvents
    } as DashboardData;
  }, [orders, stock, finance, production, calendarEvents]);

  // --- DB Helpers ---
  const addItem = async (collectionName: string, data: any) => {
    try {
      const docRef = await addDoc(collection(db, collectionName), data);
      await setDoc(docRef, { ...data, id: docRef.id }, { merge: true });
      await logAction('Novo Registro', `Adicionado item em ${collectionName}`, 
        collectionName === 'stock' ? 'Estoque' : 
        collectionName === 'clients' ? 'Cliente' : 'Produto'
      );
      return { ...data, id: docRef.id };
    } catch (error) {
      console.error(`Error adding to ${collectionName}:`, error);
    }
  };

  const updateItem = async (collectionName: string, id: string, data: any) => {
    try {
      await setDoc(doc(db, collectionName, id), data, { merge: true });
      await logAction('Atualização', `Cadastro de ${collectionName} atualizado (ID: ${id})`, 
        collectionName === 'stock' ? 'Estoque' : collectionName === 'clients' ? 'Cliente' : 'Produto'
      );
    } catch (error) {
      console.error(`Error updating ${collectionName}:`, error);
      throw error;
    }
  };

  const deleteItem = async (collectionName: string, id: string) => {
    console.log(`Iniciando exclusão em ${collectionName} ID ${id}`);
    try {
      const docRef = doc(db, collectionName, id);
      console.log("Referência do documento criada");
      await deleteDoc(docRef);
      console.log("Documento removido do Firestore");
      
      await logAction('Exclusão', `Registro excluído em ${collectionName} (ID: ${id})`, 
        collectionName === 'stock' ? 'Estoque' : 
        collectionName === 'clients' ? 'Cliente' : 
        collectionName === 'daily_production' ? 'Produção' : 'Produto'
      );
      console.log("Log registrado com sucesso");
      notify("Registro excluído com sucesso!", 'success');
    } catch (error: any) {
      console.error(`Error deleting from ${collectionName}:`, error);
      notify("Erro ao excluir: " + (error.message || "Erro desconhecido"), 'error');
    }
  };

  const deleteOrderAndOPs = async (orderId: string) => {
    try {
      // 1. Delete associated OPs first
      const orderOPs = production.filter(p => String(p.orderId) === String(orderId));
      for (const op of orderOPs) {
        await deleteDoc(doc(db, 'production', op.id));
      }
      
      // 2. Delete delivery notes
      const dns = deliveryNotes.filter(dn => String(dn.orderId) === String(orderId));
      for (const dn of dns) {
        await deleteDoc(doc(db, 'delivery_notes', dn.id));
      }

      // 3. Delete the order itself
      await deleteDoc(doc(db, 'orders', orderId));
      
      await logAction('Exclusão', `Pedido #${orderId} e dados associados excluídos`, 'Pedido');
    } catch (error) {
      console.error("Error deleting order and associated data:", error);
    }
  };

  const handleCreateOrder = async (orderData: { clientId: string, clientName: string, items: OrderItem[] }) => {
    // Sequential numeric order ID mechanism with collision protection
    const allNumericIds = orders
      .map(o => parseInt(o.id))
      .filter(id => !isNaN(id));
    
    let lastId = 99;
    if (allNumericIds.length > 0) {
      lastId = Math.max(99, ...allNumericIds);
    }
    
    let orderId = (lastId + 1).toString();
    
    // Safety check: if ID already exists in local state, use timestamp to ensure a fresh ID
    // This happens if the database has more records than the local limit (500)
    if (orders.some(o => o.id === orderId)) {
      orderId = Date.now().toString();
    }

    // Safety: Delete any existing OPs and Delivery Notes for this orderId (prevents duplicates from stale data)
    const existingOPs = production.filter(p => String(p.orderId) === String(orderId));
    for (const oldOP of existingOPs) {
      await deleteDoc(doc(db, 'production', oldOP.id));
    }
    const existingDNs = deliveryNotes.filter(dn => String(dn.orderId) === String(orderId));
    for (const oldDN of existingDNs) {
      await deleteDoc(doc(db, 'delivery_notes', oldDN.id));
    }

    const totalValue = orderData.items.reduce((acc, item) => acc + (item.quantity * item.unitPrice), 0);
    const totalWeight = orderData.items.reduce((acc, item) => acc + item.calculatedWeight, 0);

    const newOrder = {
      id: orderId,
      ...orderData,
      totalValue,
      totalWeight,
      status: "Pendente" as const,
      date: new Date().toISOString()
    };

    await setDoc(doc(db, 'orders', orderId), newOrder);
    await logAction('Entrada de Pedido', `Pedido #${orderId} cadastrado para ${orderData.clientName} (Total: R$ ${totalValue.toLocaleString('pt-BR')})`, 'Pedido');

    if (draftOrder?.quoteId) {
      await updateItem('quotes', draftOrder.quoteId, { status: 'Aprovado' });
    }

    // Generate OPs with a safer, more descriptive ID structure if needed, 
    // but preserving the current pattern while ensuring they are properly awaited
    const opPromises = orderData.items.map(async (item, i) => {
      const product = products.find(p => p.id === item.productId);
      const opId = `OP-${orderId}-${i}`;
      const newOP: ProductionOP = {
        id: opId,
        orderId: orderId,
        client: orderData.clientName,
        productId: item.productId,
        productName: item.productName,
        productType: product?.type || 'Sacola',
        quantity: item.quantity,
        targetWeight: item.calculatedWeight,
        extrusion: product?.extrusion || '',
        cutting: product?.cutting || '',
        materialMix: product?.materialMix || [],
        materialType: product?.materialType || 'HD',
        status: 'Extrusão',
        history: [{ step: 'Criação', data: { timestamp: new Date().toISOString() } }],
        createdAt: new Date().toISOString()
      };
      return setDoc(doc(db, 'production', opId), newOP);
    });

    await Promise.all(opPromises);
  };

  const handleUpdateOPStep = async (opId: string, step: string, data: any) => {
    // Busca os dados da OP diretamente do Firestore para garantir que temos o histórico mais recente
    const opRef = doc(db, 'production', opId);
    const opSnap = await getDoc(opRef);
    if (!opSnap.exists()) {
      throw new Error(`Ordem de Produção ${opId} não encontrada. Por favor, tente novamente.`);
    }
    const op = opSnap.data() as ProductionOP;

    const historyEntry = { step, data, timestamp: new Date().toISOString() };
    const newHistory = [...(op.history || []), historyEntry];

    let nextStatus = op.status;
    let updates = { history: newHistory } as any;

    if (step === 'Extrusão') {
      nextStatus = 'Impressão';
      // Deduct stock
      if (data.mainMaterialId) {
        const { mainMaterialId, pigmentId, totalWeight, pigmentPercent } = data;
        const mainQty = totalWeight * (1 - (pigmentPercent || 0) / 100);
        const pigmentQty = totalWeight * ((pigmentPercent || 0) / 100);
        
        const mainItem = stock.find(s => s.id.toString() === mainMaterialId.toString());
        const pigmentItem = stock.find(s => s.id.toString() === pigmentId.toString());
        
        if (mainItem) await updateDoc(doc(db, 'stock', mainItem.id.toString()), { quantity: mainItem.quantity - mainQty });
        if (pigmentItem) await updateDoc(doc(db, 'stock', pigmentItem.id.toString()), { quantity: pigmentItem.quantity - pigmentQty });
      }
    } else if (step === 'Impressão') {
      nextStatus = 'Corte/Solda';
      if (data.inkId) {
        const { inkId, solventId, inkQty, solventQty } = data;
        const inkItem = stock.find(s => s.id.toString() === inkId.toString());
        const solventItem = stock.find(s => s.id.toString() === solventId.toString());
        
        if (inkItem) await updateDoc(doc(db, 'stock', inkItem.id.toString()), { quantity: inkItem.quantity - inkQty });
        if (solventItem) await updateDoc(doc(db, 'stock', solventItem.id.toString()), { quantity: solventItem.quantity - solventQty });
      }
    } else if (step === 'Corte/Solda') {
      nextStatus = 'Expedição';
    } else if (step === 'Expedição' || step === 'Finalizar') {
      const currentFinished = op.finishedQuantity || 0;
      const incrementalFinished = data.finishedQuantity !== undefined ? data.finishedQuantity : (op.quantity - currentFinished);
      const totalFinished = currentFinished + incrementalFinished;
      
      updates.finishedQuantity = totalFinished;
      
      await logAction('Baixa em Item', `Concluído mais ${incrementalFinished} un de ${op.productName} para ${op.client}`, 'Produção');

      if (totalFinished >= op.quantity || data.forceFinish) {
        nextStatus = 'Finalizado';
        updates.finishedAt = new Date().toISOString();
      } else {
        nextStatus = 'Expedição';
      }

      // Baixa automática do estoque baseada no materialMix se houver (apenas a parte incremental)
      if (op.materialMix && op.materialMix.length > 0) {
        try {
          const unitWeight = (op.targetWeight || 0) / (op.quantity || 1);
          const incrementalWeightUsed = unitWeight * incrementalFinished;

          for (const mix of op.materialMix) {
            const qtyToDeduct = incrementalWeightUsed * ((mix.percentage || 0) / 100);
            const stockItem = stock.find(s => s.id.toString() === mix.materialId.toString());
            
            if (stockItem) {
              const newQty = (stockItem.quantity || 0) - qtyToDeduct;
              await updateDoc(doc(db, 'stock', stockItem.id.toString()), { 
                quantity: newQty 
              });
            }
          }
        } catch (stockErr) {
          console.error("Erro ao dar baixa no estoque:", stockErr);
          // Não bloqueia a finalização da OP se o estoque falhar, mas loga o erro
        }
      }
    }

    if (data.photo) updates.photoUrl = data.photo;
    updates.status = nextStatus;

    await updateDoc(opRef, updates);
  };

  const handleDeliverOrder = async (orderId: string) => {
    // Agora inclui OPs que estão em 'Expedição' mas têm quantidade finalizada pendente de entrega
    const readyOPs = production.filter(p => 
      String(p.orderId) === String(orderId) && 
      (p.status === 'Finalizado' || (p.status === 'Expedição' && (p.finishedQuantity || 0) > (p.deliveredQuantity || 0)))
    );

    if (readyOPs.length === 0) throw new Error("Nenhum item pronto para entrega.");

    const order = (orders || []).find(o => String(o.id) === String(orderId));
    if (!order) throw new Error("Pedido não encontrado.");

    const itemsToReturn = [];
    const deliveryNoteItems = [];
    let deliveryTotalValue = 0;

    for (const op of readyOPs) {
      const currentFinished = op.finishedQuantity || 0;
      const alreadyDelivered = op.deliveredQuantity || 0;
      const toDeliver = currentFinished - alreadyDelivered;
      
      if (toDeliver <= 0) continue;

      const newDeliveredTotal = alreadyDelivered + toDeliver;
      const isCompletelyDelivered = newDeliveredTotal >= op.quantity || op.status === 'Finalizado';
      
      await updateDoc(doc(db, 'production', op.id), { 
        deliveredQuantity: newDeliveredTotal,
        status: isCompletelyDelivered ? 'Entregue' : 'Expedição'
      });
      
      // Encontrar preço unitário do item no pedido original
      const opIdParts = op.id.split('-');
      const itemIdx = parseInt(opIdParts[opIdParts.length - 1]);
      const orderItem = order?.items[itemIdx];
      const unitPrice = orderItem?.unitPrice || 0;

      itemsToReturn.push({
        ...op,
        currentDeliveryQuantity: toDeliver
      });

      deliveryNoteItems.push({
        productId: op.productId || "N/A",
        productName: op.productName,
        quantity: toDeliver,
        unitPrice: unitPrice
      });

      deliveryTotalValue += (toDeliver * unitPrice);
    }

    if (itemsToReturn.length === 0) throw new Error("Quantidades já entregues.");

    // Salvar registro da nota de entrega no histórico
    const deliveryNoteData = {
      orderId: orderId,
      clientName: order.clientName,
      date: new Date().toISOString(),
      items: deliveryNoteItems,
      totalValue: deliveryTotalValue
    };
    await addDoc(collection(db, 'delivery_notes'), deliveryNoteData);

    const orderOPs = production.filter(p => String(p.orderId) === String(orderId));
    // Verifica se TODAS as OPs deste pedido foram totalmente entregues
    const allDelivered = orderOPs.every(p => {
      if (p.status === 'Entregue') return true;
      // Se esta OP está sendo entregue agora, verifica se completou
      const rop = itemsToReturn.find(r => r.id === p.id);
      if (rop) {
        return (p.deliveredQuantity || 0) + (rop.currentDeliveryQuantity || 0) >= p.quantity;
      }
      return false;
    });
    
    if (allDelivered) {
      await updateDoc(doc(db, 'orders', orderId), { status: 'Entregue' });
    }

    await logAction('Pedido Entregue', `Pedido #${orderId} entregue para o cliente`, 'Pedido');

    return itemsToReturn;
  };

  const handleApproveQuote = async (quote: Quote) => {
    try {
      const orderDate = new Date().toISOString().split('T')[0];
      const items: OrderItem[] = quote.items.map(item => ({
        productId: 'CUSTOM',
        productName: `${item.model} ${item.description}`,
        quantity: Number(item.quantity),
        unitPrice: Number(item.unitPrice),
        calculatedWeight: 0
      }));

      const newOrderData = {
        quoteId: quote.id,
        clientId: quote.clientId,
        clientName: quote.clientName,
        items,
        totalValue: quote.totalValue,
        totalWeight: 0,
        status: 'Pendente',
        date: orderDate
      };

      setDraftOrder(newOrderData);
      setActiveTab('orders');
      
      // Update quote status to approved - optional if user wants to wait for final order save
      // but usually approving from quote means the intent is clear.
      // Keeping it as pending until saved as order might be better, 
      // but user said "gerando um novo pedido, em cima desse orçamento"
      // Let's just switch and pre-fill for now.
    } catch (err) {
      notify("Erro ao processar orçamento.", 'error');
    }
  };

  const navItems = [
    { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
    { id: 'calendar', label: 'Calendário', icon: CalendarIcon },
    { id: 'clients', label: 'Cadastros', icon: Users },
    { id: 'quotes', label: 'Orçamentos', icon: FileText },
    { id: 'products', label: 'Produtos', icon: Tag },
    { id: 'orders', label: 'Vendas', icon: ShoppingCart },
    { id: 'stock', label: 'Estoque', icon: Box },
    { id: 'finance', label: 'Financeiro', icon: DollarSign },
    { id: 'invoices', label: 'Notas fiscais', icon: Receipt },
    { id: 'settings', label: 'Configurações', icon: Settings },
  ];

  if (loading) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center">
        <Loader2 className="animate-spin text-blue-600" size={48} />
      </div>
    );
  }

  if (!user) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="bg-white p-10 rounded-[40px] shadow-2xl max-w-md w-full text-center border border-slate-100"
        >
          <div className="w-24 h-24 bg-blue-600 rounded-[32px] flex items-center justify-center text-white font-black text-5xl mx-auto mb-8 shadow-2xl shadow-blue-200 rotate-3 hover:rotate-0 transition-transform cursor-default">S</div>
          <h1 className="text-4xl font-black text-slate-900 mb-3 tracking-tight">SouPlastic</h1>
          <p className="text-slate-500 font-medium mb-10">Gestão Industrial & Logística</p>
          
          <button 
            onClick={handleLogin}
            className="w-full bg-white border-2 border-slate-100 text-slate-700 p-5 rounded-[24px] font-bold flex items-center justify-center gap-4 hover:bg-slate-50 hover:border-slate-200 transition-all shadow-sm active:scale-[0.98]"
          >
            <img src="https://www.gstatic.com/firebasejs/ui/2.0.0/images/auth/google.svg" alt="Google" className="w-6 h-6" referrerPolicy="no-referrer" />
            Entrar com Google
          </button>
          
          <div className="mt-10 p-4 bg-slate-50 rounded-2xl border border-slate-100">
            <p className="text-[11px] text-slate-400 uppercase tracking-widest font-bold mb-2">Nota de Acesso</p>
            <p className="text-xs text-slate-500 leading-relaxed">
              Se o login não aparecer ou fechar sozinho, certifique-se de que o navegador não está bloqueando janelas pop-up. Se estiver usando Railway, verifique se o domínio está autorizado no Firebase Console.
            </p>
          </div>
        </motion.div>
      </div>
    );
  }

  if (viewMode === 'employee') {
    return (
      <main className="h-screen w-full relative bg-slate-50 flex flex-col overflow-hidden">
        {activeStep ? (
          <div className="flex-1 flex flex-col overflow-hidden">
            <header className="bg-white border-b border-slate-200 p-3 md:p-4 flex items-center justify-between sticky top-0 z-10 w-full flex-shrink-0">
              <div className="flex items-center gap-3">
                <button 
                  onClick={() => {
                    if (isCoilWizardOpen) {
                      setIsCoilWizardOpen(false);
                    } else {
                      setActiveStep(null);
                    }
                  }}
                  className="p-2 hover:bg-slate-100 rounded-xl text-slate-400 transition-all active:scale-95"
                >
                  {isCoilWizardOpen ? <ChevronRight className="rotate-180" size={20} /> : <X size={20} />}
                </button>
                <div>
                  <h1 className="text-lg font-black text-slate-900 leading-tight">SISTEMA DE PRODUÇÃO</h1>
                  <p className="text-[9px] font-bold text-blue-600 uppercase tracking-widest leading-none">{isCoilWizardOpen ? 'Cadastro de Bobina' : activeStep}</p>
                </div>
              </div>
              <div className="flex items-center gap-3">
                <FullscreenButton />
                <div className="w-8 h-8 bg-blue-600 rounded-lg flex items-center justify-center text-white font-black text-sm">S</div>
              </div>
            </header>

            <div className="flex-1 p-4 md:p-6 overflow-y-auto bg-slate-50 scrollbar-hide">
              <div className="max-w-6xl mx-auto space-y-6 md:space-y-8 pb-10">
                
                {activeStep === 'Extrusão' ? (
                  <div className="space-y-10">
                    <div className="space-y-12">
                      {/* Funcionalidade de Bobinas Removida */}
                    </div>
                  </div>
                ) : (
                  <>
                    <div className="flex items-center justify-between">
                      <h2 className="text-sm font-bold text-slate-400 uppercase tracking-widest">Ordens em Aberto ({
                        production.filter(p => {
                          if (activeStep === 'Extrusão') return p.status === 'Extrusão';
                          if (activeStep === 'Flexografia') return p.status === 'Impressão';
                          if (activeStep === 'Expedição') return p.status === 'Expedição' || p.status === 'Corte/Solda';
                          return false;
                        }).length
                      })</h2>
                      <div className="flex gap-2">
                        <span className="flex items-center gap-1 text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2 py-1 rounded-lg">
                          <Check size={10} /> Online
                        </span>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 gap-4">
                      {production
                        .filter(p => {
                          if (activeStep === 'Extrusão') return p.status === 'Extrusão';
                          if (activeStep === 'Flexografia') return p.status === 'Impressão';
                          if (activeStep === 'Expedição') return p.status === 'Expedição' || p.status === 'Corte/Solda';
                          return false;
                        })
                        .map(op => (
                          <motion.div 
                            key={op.id}
                            initial={{ opacity: 0 }}
                            animate={{ opacity: 1 }}
                            className="bg-white p-6 rounded-[32px] border border-slate-100 shadow-sm flex flex-col lg:flex-row lg:items-center justify-between gap-6"
                          >
                            <div className="flex items-center gap-5">
                              <div className={`w-14 h-14 rounded-2xl flex items-center justify-center font-black text-lg ${
                                activeStep === 'Extrusão' ? 'bg-blue-50 text-blue-600' :
                                activeStep === 'Flexografia' ? 'bg-indigo-50 text-indigo-600' :
                                'bg-emerald-50 text-emerald-600'
                              }`}>
                                {op.id.split('-').pop()}
                              </div>
                              <div>
                                <div className="flex items-center gap-2 mb-1">
                                  <span className="text-[10px] font-black text-slate-300 uppercase tracking-widest">#{op.orderId}</span>
                                  <span className="w-1 h-1 bg-slate-200 rounded-full"></span>
                                  <span className="text-[10px] font-black text-blue-400 uppercase tracking-widest">{op.productType}</span>
                                </div>
                                <h3 className="font-bold text-slate-800 text-lg">{op.productName}</h3>
                                <p className="text-xs text-slate-500 font-medium">Cliente: {op.client}</p>
                              </div>
                            </div>

                            <div className="flex flex-wrap items-center gap-4 lg:gap-8">
                              <div className="text-left lg:text-right">
                                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1">Meta / Restante</p>
                                <p className="text-xl font-black text-slate-900">{op.quantity} <span className="text-xs text-slate-400 font-bold">un</span></p>
                              </div>
                              <button 
                                onClick={() => handleAdvanceOP(op)}
                                className={`flex items-center gap-2 px-8 py-4 rounded-2xl text-xs font-black uppercase tracking-widest transition-all shadow-lg hover:scale-105 active:scale-95 ${
                                  activeStep === 'Extrusão' ? 'bg-blue-600 text-white shadow-blue-100' :
                                  activeStep === 'Flexografia' ? 'bg-indigo-600 text-white shadow-indigo-100' :
                                  'bg-emerald-600 text-white shadow-emerald-100'
                                }`}
                              >
                                <Camera size={20} /> Dar Baixa
                              </button>
                            </div>
                          </motion.div>
                        ))
                      }
                      
                      {production.filter(p => {
                        if (activeStep === 'Extrusão') return p.status === 'Extrusão';
                        if (activeStep === 'Flexografia') return p.status === 'Impressão';
                        if (activeStep === 'Expedição') return p.status === 'Expedição' || p.status === 'Corte/Solda';
                        return false;
                      }).length === 0 && (
                        <div className="py-20 text-center text-slate-400">
                          <div className="w-20 h-20 bg-slate-100 rounded-full flex items-center justify-center mx-auto mb-6">
                            <CheckCircle2 size={40} className="text-slate-300" />
                          </div>
                          <p className="font-bold text-lg text-slate-500">Tudo em dia!</p>
                          <p className="text-sm">Não há ordens pendentes para este setor no momento.</p>
                          <button 
                            onClick={() => setActiveStep(null)}
                            className="mt-8 px-6 py-3 bg-slate-200 text-slate-600 rounded-xl text-xs font-bold hover:bg-slate-300 transition-colors"
                          >
                            Voltar ao Início
                          </button>
                        </div>
                      )}
                    </div>
                  </>
                )}
              </div>
            </div>
          </div>
        ) : (
          <EmployeePanel 
            onEnterAdmin={handleEnterAdmin} 
            onSelectStep={(step) => setActiveStep(step)}
          />
        )}
        
        <AnimatePresence>
          {showAdminPasswordModal && (
            <AdminPasswordModal 
              value={adminPassword}
              onKeyPress={handleAdminKeyPress}
              onDelete={handleAdminDelete}
              onClose={() => setShowAdminPasswordModal(false)}
              error={adminPasswordError}
            />
          )}
        </AnimatePresence>
      </main>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 flex font-sans text-slate-900">
      {/* Sidebar Mobile Overlay */}
      <AnimatePresence>
        {isSidebarOpen && (
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={() => setIsSidebarOpen(false)}
            className="fixed inset-0 bg-slate-900/40 z-40 lg:hidden"
          />
        )}
      </AnimatePresence>

      {/* Sidebar */}
      <aside className={`
        fixed inset-y-0 left-0 w-72 bg-[#f8f9fa] border-r border-slate-200 z-50 transition-transform duration-300 overflow-y-auto
        ${isSidebarOpen ? 'translate-x-0' : '-translate-x-full'}
      `}>
        <div className="flex flex-col h-full">
          {/* Sidebar Header Match */}
          <div className="px-4 py-6">
            <div className="bg-[#111c26] p-4 rounded-xl flex items-center justify-between text-white shadow-xl">
              <div className="flex items-center gap-3">
                <div className="w-12 h-12 bg-white rounded-full flex items-center justify-center overflow-hidden p-1 border-2 border-slate-700">
                  <div className="w-full h-full bg-blue-600 rounded-full flex items-center justify-center text-white font-black text-xl shadow-inner">S</div>
                </div>
                <div>
                  <h3 className="font-extrabold text-sm uppercase tracking-wider">MATRIZ</h3>
                  <p className="text-[9px] text-slate-400 font-bold">21.294.666/0001-70</p>
                </div>
              </div>
              <ChevronDown size={18} className="text-slate-400" />
            </div>
          </div>

          <nav className="flex-1 overflow-y-auto">
            {navItems.map((item, index) => (
              <button
                key={item.id}
                type="button"
                onClick={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setActiveTab(item.id as any);
                  setIsSidebarOpen(false);
                }}
                className={`
                  w-full flex items-center gap-4 px-6 py-4 border-b border-slate-100 transition-all cursor-pointer group relative
                  ${activeTab === item.id 
                    ? 'bg-white text-blue-600 border-l-4 border-l-blue-600' 
                    : 'text-slate-500 hover:bg-slate-50 hover:text-slate-800'}
                `}
              >
                <item.icon 
                  size={22} 
                  className={`transition-colors ${activeTab === item.id ? 'text-blue-600' : 'text-slate-400 group-hover:text-slate-600'}`} 
                />
                <span className={`text-[15px] font-medium ${activeTab === item.id ? 'font-bold' : ''}`}>
                  {item.label}
                </span>
                
                <div className="ml-auto flex items-center gap-2">
                  <ChevronRight 
                    size={14} 
                    className={`transition-transform ${activeTab === item.id ? 'text-blue-600' : 'text-slate-300 group-hover:translate-x-1'}`} 
                  />
                </div>
              </button>
            ))}
          </nav>

          {/* Sair do Administrativo fixed at bottom or just after nav */}
          <div className="p-4 border-t border-slate-200">
            <button 
              type="button"
              onClick={() => {
                setViewMode('employee');
                localStorage.setItem('souplastic_view_mode', 'employee');
                setActiveStep(null);
              }}
              className="flex items-center justify-center gap-2 w-full px-4 py-3 bg-slate-900 text-white rounded-xl text-xs font-black uppercase tracking-widest hover:bg-slate-800 transition-all shadow-md active:scale-95"
            >
               <ChevronRight size={18} className="rotate-180" /> 
               <span>Sair Administrativo</span>
            </button>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className={`flex-1 flex flex-col min-w-0 transition-all duration-300 ${isSidebarOpen ? 'opacity-60 lg:ml-64' : ''}`}>
        <header className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-6">
          <div className="flex items-center gap-3">
            <button onClick={() => setIsSidebarOpen(!isSidebarOpen)} className="p-2 -ml-2 text-slate-600 hover:bg-slate-50 rounded-lg transition-colors">
              <Menu size={24} />
            </button>
            <div className="flex items-center gap-2 lg:hidden">
              <div className="w-8 h-8 bg-blue-600 rounded-lg flex items-center justify-center text-white font-black">S</div>
              <span className="font-black tracking-tight">SouPlastic</span>
            </div>
          </div>
          
          <div className="hidden lg:flex items-center gap-3">
            <FullscreenButton />
            <span className="text-xs font-bold text-slate-400 uppercase tracking-widest px-2 border-l border-slate-200 ml-2">Admin</span>
            <div className="w-8 h-8 bg-slate-900 rounded-lg flex items-center justify-center text-white">
              <Users size={16} />
            </div>
          </div>
        </header>

        <div className="p-6 lg:p-10 max-w-7xl mx-auto w-full">
          <AnimatePresence mode="wait">
            <motion.div
              key={activeTab}
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              transition={{ duration: 0.15 }}
            >
              {activeTab === 'dashboard' && <Dashboard data={dashboardData} onNavigate={(tab) => setActiveTab(tab)} />}
              {activeTab === 'calendar' && (
                <Calendar 
                  events={calendarEvents} 
                  onAdd={async (data) => {
                    const docRec = await addItem('calendar_events', data);
                    // Notificação imediata ao criar
                    const msg = `🆕 *NOVO AGENDAMENTO:*\n\n📌 ${data.type}: *${data.title}*\n📅 Data: ${new Date(data.date + 'T12:00:00').toLocaleDateString('pt-BR')}\n⏰ Hora: ${data.time}\n\nAgendado por: ${auth.currentUser?.email}`;
                    await sendWhatsAppMessage(msg);
                    return docRec;
                  }} 
                  onUpdate={(id, data) => updateItem('calendar_events', id, data)}
                  onDelete={(id) => deleteItem('calendar_events', id)}
                  settings={appSettings}
                  onUpdateSettings={(data) => setDoc(doc(db, 'settings', 'global'), data)}
                  notify={notify}
                />
              )}
              {activeTab === 'clients' && (
                <Clients 
                  clients={clients} 
                  onAdd={(data) => addItem('clients', data)} 
                />
              )}
              {activeTab === 'quotes' && (
                <Quotes 
                  quotes={quotes}
                  clients={clients}
                  onAdd={(data) => addItem('quotes', data)}
                  onDelete={(id) => deleteItem('quotes', id)}
                  onApprove={handleApproveQuote}
                  notify={notify}
                />
              )}
              {activeTab === 'stock' && (
                <Stock 
                  stock={stock} 
                  onAddItem={(data) => addItem('stock', data)}
                  onUpdateItem={(id, data, coll) => updateItem(coll || 'stock', id, data)}
                  onDeleteItem={(id) => deleteItem('stock', id)}
                  notify={notify}
                />
              )}
              {activeTab === 'orders' && (
                <Orders 
                  orders={orders}
                  clients={clients}
                  products={products}
                  stock={stock}
                  production={production}
                  deliveryNotes={deliveryNotes}
                  onAdvanceOP={handleAdvanceOP} 
                  onRefreshProduction={() => {}} // No-op, handled by onSnapshot
                  onCreateOrder={handleCreateOrder}
                  onDeleteOrder={deleteOrderAndOPs}
                  onDeliverOrder={handleDeliverOrder}
                  onAddItem={addItem}
                  viewingOP={viewingOP}
                  setViewingOP={setViewingOP}
                  downloadOPs={downloadOPs}
                  draftOrder={draftOrder}
                  onClearDraft={() => setDraftOrder(null)}
                  notify={notify}
                />
              )}

              {activeTab === 'finance' && (
                <Finance 
                  finance={finance}
                  onAdd={(data) => addItem('finance', data)}
                  onAddBulk={async (items) => {
                    for (const item of items) {
                      await addItem('finance', item);
                    }
                  }}
                  onUpdate={(id, data) => updateItem('finance', id, data)}
                  onDelete={(id) => deleteItem('finance', id)}
                  notify={notify}
                />
              )}
              {/* Placeholders for new tabs */}
              {['products', 'invoices', 'settings'].includes(activeTab) && (
                <div className="bg-white p-12 rounded-[40px] border-2 border-dashed border-slate-100 text-center flex flex-col items-center justify-center min-h-[400px]">
                  <div className="w-20 h-20 bg-slate-50 rounded-3xl flex items-center justify-center text-slate-300 mb-6">
                    {activeTab === 'products' && <Tag size={40} />}
                    {activeTab === 'invoices' && <Receipt size={40} />}
                    {activeTab === 'settings' && <Settings size={40} />}
                  </div>
                  <h3 className="text-xl font-black text-slate-900 uppercase tracking-tighter mb-2">Módulo {navItems.find(i => i.id === activeTab)?.label}</h3>
                  <p className="text-slate-400 font-medium max-w-sm">Esta funcionalidade está sendo preparada para o próximo lançamento da plataforma.</p>
                </div>
              )}
            </motion.div>
          </AnimatePresence>
        </div>

        {/* Modals e Overlays */}
        <AnimatePresence>
          {viewingOP && (
            <div className="fixed inset-0 bg-slate-900/90 flex flex-col items-center justify-end sm:justify-center p-0 sm:p-4 z-[9999]" onClick={() => setViewingOP(null)}>
              <motion.div 
                initial={{ y: "100%", opacity: 0 }} 
                animate={{ y: 0, opacity: 1 }} 
                exit={{ y: "100%", opacity: 0 }} 
                transition={{ type: "spring", damping: 25, stiffness: 200 }}
                className="bg-white rounded-t-3xl sm:rounded-3xl w-full max-w-5xl shadow-2xl relative overflow-hidden flex flex-col max-h-[95vh] sm:max-h-[90vh]"
                onClick={e => e.stopPropagation()}
              >
                {/* Handle visual para mobile */}
                <div className="sm:hidden w-full flex justify-center pt-3 pb-1 bg-slate-100">
                  <div className="w-12 h-1.5 bg-slate-300 rounded-full"></div>
                </div>

                <div className="p-4 bg-slate-100 border-b border-slate-200 flex flex-wrap gap-3 justify-between items-center sticky top-0 z-10">
                  <div className="flex items-center gap-3">
                    <div className="bg-blue-600 p-2 rounded-lg text-white">
                      <FileText size={20} />
                    </div>
                    <div>
                      <h3 className="font-black text-slate-800 uppercase tracking-tighter text-sm sm:text-base">Ordem de Produção</h3>
                      <p className="text-[10px] text-slate-500 font-bold uppercase">{viewingOP.id} • {viewingOP.client}</p>
                    </div>
                  </div>
                  
                  <div className="flex items-center gap-2 ml-auto">
                    <button 
                      onClick={() => {
                        // Tentar imprimir a área específica ou baixar o PDF
                        downloadOPs(viewingOP.orderId);
                      }}
                      className="flex items-center gap-2 bg-blue-600 text-white px-3 sm:px-5 py-2 sm:py-2.5 rounded-xl font-bold text-xs sm:text-sm hover:bg-blue-700 transition-all shadow-lg shadow-blue-200"
                    >
                      <Printer size={18} /> <span className="hidden xs:inline">Imprimir / Baixar</span>
                    </button>
                    <button 
                      onClick={() => setViewingOP(null)} 
                      className="flex items-center gap-2 bg-white border-2 border-slate-200 text-slate-600 px-3 sm:px-5 py-2 sm:py-2.5 rounded-xl font-bold text-xs sm:text-sm hover:bg-slate-50 transition-all"
                    >
                      <X size={20} /> <span className="hidden xs:inline">Fechar</span>
                    </button>
                  </div>
                </div>

                <div className="flex-1 overflow-y-auto p-4 sm:p-10 bg-slate-50/50">
                  {/* Alerta de Bobinas no Estoque removido para economia de dados */}

                  <div className="bg-white shadow-xl border border-slate-200 mx-auto max-w-[800px] p-4 sm:p-8 font-mono text-[9px] sm:text-[10px] text-slate-900 leading-tight print:shadow-none print:border-none">
                    {/* Header Style Excel */}
                    <div className="border-2 border-slate-900">
                      <div className="flex border-b-2 border-slate-900 h-16">
                        <div className="w-1/4 border-r-2 border-slate-900 flex items-center justify-center font-black text-lg">SOUPLASTIC</div>
                        <div className="w-1/2 border-r-2 border-slate-900 flex items-center justify-center font-black text-base sm:text-xl text-center">ORDEM DE PRODUÇÃO (OP)</div>
                        <div className="w-1/4 flex flex-col">
                          <div className="h-1/2 border-b-2 border-slate-900 flex items-center px-2 font-bold">
                            Data/Hora: {new Date(viewingOP.createdAt).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' })}
                          </div>
                          <div className="h-1/2 flex items-center px-2 font-bold bg-slate-100 text-blue-600">OP: {viewingOP.id}</div>
                        </div>
                      </div>

                      <div className="flex border-b-2 border-slate-900 h-10">
                        <div className="w-2/3 border-r-2 border-slate-900 flex items-center px-2 overflow-hidden whitespace-nowrap text-ellipsis">
                          <span className="font-bold mr-2">CLIENTE:</span> {viewingOP.client}
                        </div>
                        <div className="w-1/3 flex items-center px-2">
                          <span className="font-bold mr-2">PEDIDO:</span> #{viewingOP.orderId}
                        </div>
                      </div>

                      <div className="flex border-b-2 border-slate-900 h-10">
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center px-2">
                          <span className="font-bold mr-2">SOLICITANTE:</span> VERONICA
                        </div>
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center px-2">
                          <span className="font-bold mr-2">ASSI:</span> ________________
                        </div>
                        <div className="w-1/3 flex items-center px-2">
                          <span className="font-bold mr-2">PREVISÃO:</span> ___/___/___
                        </div>
                      </div>

                      {/* Layout / Impressão Section */}
                      <div className="flex border-b-2 border-slate-900 h-8 bg-slate-100 font-bold">
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">LAYOUT</div>
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">IMPRESSÃO</div>
                        <div className="w-1/3 flex items-center justify-center">APROVADO C/ RELEITURA</div>
                      </div>
                      <div className="flex border-b-2 border-slate-900 h-12">
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">
                          <div className="flex gap-4">
                            <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> OK</div>
                            <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> NÃO</div>
                          </div>
                        </div>
                        <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">
                          <div className="flex gap-4">
                            <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> OK</div>
                            <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> NÃO</div>
                          </div>
                        </div>
                        <div className="w-1/3 flex items-center justify-center">
                          <div className="flex gap-4">
                            <div className="flex items-center gap-1"><span className="font-bold">APROVADO</span> <div className="w-4 h-4 border border-slate-900"></div></div>
                            <div className="flex items-center gap-1"><span className="font-bold">NEGADO</span> <div className="w-4 h-4 border border-slate-900"></div></div>
                          </div>
                        </div>
                      </div>

                      {/* Bobinas Table */}
                      <div className="bg-slate-200 text-center font-bold py-1 border-b-2 border-slate-900 uppercase tracking-widest">Observações do Pedido</div>
                      <div className="grid grid-cols-7 border-b-2 border-slate-900 font-bold bg-slate-50">
                        <div className="border-r border-slate-900 px-1 py-1">BOBINA</div>
                        <div className="border-r border-slate-900 px-1 py-1">KG</div>
                        <div className="border-r border-slate-900 px-1 py-1">EXTRUSOR</div>
                        <div className="border-r border-slate-900 px-1 py-1">BOBINA</div>
                        <div className="border-r border-slate-900 px-1 py-1">KG</div>
                        <div className="border-r border-slate-900 px-1 py-1">EXTRUSOR</div>
                        <div className="px-1 py-1">OBSERVAÇÃO</div>
                      </div>
                      {[1, 2, 3, 4].map(i => (
                        <div key={i} className="grid grid-cols-7 border-b border-slate-400 h-6">
                          <div className="border-r border-slate-900 px-1 flex items-center font-bold">BOBINA 0{i}:</div>
                          <div className="border-r border-slate-900"></div>
                          <div className="border-r border-slate-900"></div>
                          <div className="border-r border-slate-900 px-1 flex items-center font-bold">BOBINA 0{i+4}:</div>
                          <div className="border-r border-slate-900"></div>
                          <div className="border-r border-slate-900"></div>
                          <div></div>
                        </div>
                      ))}

                      {/* Descrição do Pedido */}
                      <div className="bg-slate-200 text-center font-bold py-1 border-y-2 border-slate-900 uppercase tracking-widest">Descrição do Pedido</div>
                      <div className="border-b-2 border-slate-900 grid grid-cols-2 h-10 divide-x-2 divide-slate-900">
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">QUANTIDADE:</span> {viewingOP.quantity}
                        </div>
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">MATERIAL:</span> {viewingOP.materialMix?.filter(m => m.materialId.startsWith('FIXED_')).map(m => `${m.materialId.replace('FIXED_', '')} (${m.percentage}%)`).join(', ') || products.find(p => p.id === viewingOP.productId)?.materialType || 'HD'}
                        </div>
                      </div>
                      <div className="border-b-2 border-slate-900 flex items-center px-2 h-10">
                        <span className="font-bold mr-2">PIGMENTO:</span> {(() => {
                          const pigments = viewingOP.materialMix?.filter(m => !m.materialId.startsWith('FIXED_')) || [];
                          return pigments.map(m => {
                            const s = stock.find(item => item.id === m.materialId);
                            return `${s?.name || 'Pigmento'} [${s?.id || ''}] (${m.percentage}%)`;
                          }).join(', ') || 'N/A';
                        })()}
                      </div>
                      <div className="border-b-2 border-slate-900 grid grid-cols-3 h-10 divide-x-2 divide-slate-900">
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">MODELO:</span> {viewingOP.productType}
                        </div>
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">ESPESSURA:</span> {products.find(p => p.id === viewingOP.productId)?.micra}
                        </div>
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">COR SACOLA:</span> {products.find(p => p.id === viewingOP.productId)?.color}
                        </div>
                      </div>
                      <div className="border-b-2 border-slate-900 grid grid-cols-4 h-10 divide-x-2 divide-slate-900">
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">EXTRUSÃO:</span> {viewingOP.extrusion || '---'}
                        </div>
                        <div className="flex items-center px-2 text-[8px] sm:text-[10px]">
                          <span className="font-bold mr-2">CORTE:</span> {viewingOP.cutting || '---'}
                        </div>
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">PESO:</span> {viewingOP.targetWeight} KG
                        </div>
                        <div className="flex items-center px-2">
                          <span className="font-bold mr-2">BOBINA:</span> {products.find(p => p.id === viewingOP.productId)?.filmType}
                        </div>
                      </div>
                      <div className="border-b-2 border-slate-900 flex items-center px-2 h-10">
                        <span className="font-bold mr-2">IMPRESSÃO:</span> {(() => {
                          const product = products.find(p => p.id === viewingOP.productId);
                          return product?.printType === 'Impresso' ? (product?.printDescription || 'IMPRESSO') : 'LISO';
                        })().toUpperCase()}
                      </div>

                      {/* Production Steps */}
                      {['Extrusão', 'Impressão', 'Corte e Solda', 'Empacotamento'].map(step => (
                        <div key={step} className="border-t-2 border-slate-900">
                          <div className="bg-slate-100 font-bold px-2 py-1 border-b border-slate-900 text-center uppercase">{step} - INFORMAR QUANTIDADE</div>
                          <div className="grid grid-cols-3 h-16">
                            <div className="border-r border-slate-900 p-1 flex flex-col justify-between">
                              <div>DATA INÍCIO: ___/___/___</div>
                              <div>DATA FIM: ___/___/___</div>
                            </div>
                            <div className="border-r border-slate-900 p-1 flex flex-col justify-between">
                              <div>OPERADOR: ________________</div>
                              <div>QUANTIDADE: _______________</div>
                            </div>
                            <div className="p-1">OBS:</div>
                          </div>
                        </div>
                      ))}
                    </div>
                    <div className="mt-4 text-[8px] italic">* Este documento deve ser devolvido ao escritório com todos os campos preenchidos.</div>
                  </div>
                </div>
              </motion.div>
            </div>
          )}
          {/* Global Processing Loader */}
          {isProcessingPhoto && (
            <motion.div 
              key="loader-overlay"
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[100] flex flex-col items-center justify-center text-white p-6 text-center"
            >
              <div className="w-24 h-24 bg-blue-600 rounded-full flex items-center justify-center mb-6 shadow-2xl shadow-blue-500/50">
                <Loader2 className="animate-spin" size={48} />
              </div>
              <h2 className="text-3xl font-black mb-2">Processando Baixa</h2>
              <p className="text-blue-100 max-w-xs leading-relaxed font-medium">
                Estamos salvando as informações no sistema. Por favor, não feche esta janela.
              </p>
            </motion.div>
          )}

          {showQuantityModal && (
            <div key="quantity-modal" className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
              <motion.div 
                initial={{ scale: 0.9, opacity: 0 }}
                animate={{ scale: 1, opacity: 1 }}
                exit={{ scale: 0.9, opacity: 0 }}
                className="bg-white rounded-3xl p-8 w-full max-w-sm shadow-2xl"
              >
                <h3 className="text-xl font-bold text-slate-900 mb-2">Quantidade Produzida</h3>
                <div className="text-sm text-slate-500 mb-6 flex flex-col gap-1">
                  <span className="flex justify-between">
                    <span>Pedido:</span>
                    <span className="font-bold">{showQuantityModal.quantity} un</span>
                  </span>
                  {showQuantityModal.finishedQuantity! > 0 && (
                    <span className="flex justify-between text-blue-600">
                      <span>Já produzido:</span>
                      <span className="font-bold">{showQuantityModal.finishedQuantity} un</span>
                    </span>
                  )}
                  <span className="flex justify-between text-slate-400">
                    <span>Restante:</span>
                    <span className="font-bold">{(showQuantityModal.quantity - (showQuantityModal.finishedQuantity || 0))} un</span>
                  </span>
                </div>
                
                <input 
                  type="number"
                  className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl text-2xl font-black text-center outline-none focus:ring-2 focus:ring-blue-500 mb-4"
                  value={tempQuantity}
                  onChange={e => setTempQuantity(e.target.value)}
                  autoFocus
                />

                <label className="flex items-center gap-3 p-4 bg-amber-50 rounded-2xl border border-amber-100 mb-6 cursor-pointer select-none">
                  <input 
                    type="checkbox" 
                    className="w-5 h-5 rounded border-amber-300 text-amber-600 focus:ring-amber-500" 
                    checked={forceFinish}
                    onChange={e => setForceFinish(e.target.checked)}
                  />
                  <div className="flex flex-col">
                    <span className="text-xs font-black text-amber-700 uppercase">Encerrar este item</span>
                    <span className="text-[10px] text-amber-600 font-medium">Marcar como finalizado mesmo se a quantidade for menor</span>
                  </div>
                </label>
                
                <div className="grid grid-cols-2 gap-3">
                  <button 
                    onClick={() => setShowQuantityModal(null)}
                    className="p-4 rounded-2xl font-bold text-slate-400 hover:bg-slate-50 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    onClick={confirmQuantity}
                    className="p-4 rounded-2xl font-bold bg-blue-600 text-white hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Confirmar
                  </button>
                </div>
              </motion.div>
            </div>
          )}
        </AnimatePresence>


        {/* Modal de Senha Admin */}
        <AnimatePresence>
          {showAdminPasswordModal && (
            <AdminPasswordModal 
              value={adminPassword}
              onKeyPress={handleAdminKeyPress}
              onDelete={handleAdminDelete}
              onClose={() => setShowAdminPasswordModal(false)}
              error={adminPasswordError}
            />
          )}
        </AnimatePresence>
      </main>
      <ToastContainer toasts={toasts} onRemove={removeToast} />
    </div>
  );
}
