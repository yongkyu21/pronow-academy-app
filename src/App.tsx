import React, { useState, useEffect, useMemo, useRef } from 'react';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts';
import './index.css';
import * as XLSX from 'xlsx';
import {
  Plus, Trash2, Save, Download, Users, DollarSign, BarChart3, X, Calculator,
  Settings, ArrowLeft, Pencil, RefreshCw, AlertCircle, CalendarDays, Search,
  FileText, Wallet, CheckCircle, Edit3, User, RotateCcw, AlertTriangle, Phone,
  CreditCard, GraduationCap, Clock, Calendar, Percent, ArrowUpDown, ListFilter,
  Database, Camera, StickyNote, ShieldAlert, Lock, LogOut, KeyRound, Check,
  ChevronLeft, ChevronRight, ChevronDown, ArrowRight, Activity, Upload,
  CheckSquare, Square, CloudRain, UserMinus, Repeat, CheckCircle2, TrendingUp,
  Shield, History, Layers, AlertOctagon, MoreHorizontal, MousePointerClick,
  PieChart, TrendingDown, LayoutDashboard, LineChart, ChevronUp, CalendarX,
  CalendarOff, CheckCircle2 as CheckDone, LayoutGrid, List as ListIcon, Filter,
  Briefcase,
} from 'lucide-react';

// ----------------------------------------------------------------------
// 브랜드 컬러 및 상수
// ----------------------------------------------------------------------
const THEME = {
  navy: '#122B46',
  cream: '#F5F4F0',
  navyLight: 'rgba(18, 43, 70, 0.08)',
  navyHover: '#0a1a2b',
  accent: '#E2FF3D',
};

const STATUS_CONFIG = {
  수강예정: { color: 'bg-gray-100 text-gray-500', icon: <Clock size={14} /> },
  완료: { color: 'bg-green-50 text-green-700', icon: <CheckCircle2 size={14} /> },
  우천취소: { color: 'bg-blue-50 text-blue-700', icon: <CloudRain size={14} /> },
  개인결석: { color: 'bg-orange-50 text-orange-700', icon: <UserMinus size={14} /> },
  보강완료: { color: 'bg-purple-50 text-purple-700', icon: <Repeat size={14} /> },
  '휴강(보강필요)': { color: 'bg-red-50 text-red-600', icon: <CalendarX size={14} /> },
};

const DAYS_OF_WEEK = ['월', '화', '수', '목', '금', '토', '일'];
const TIME_SLOTS = [];

for (let i = 6; i < 23; i++) {
  TIME_SLOTS.push(`${i.toString().padStart(2, '0')}:00`);
  TIME_SLOTS.push(`${i.toString().padStart(2, '0')}:30`);
}

const COACH_PALETTE = [
  { bg: 'bg-[#F0F4F8]', border: 'border-[#D9E2EC]', text: 'text-[#102A43]', badge: 'bg-[#BCCCDC] text-[#102A43]' },
  { bg: 'bg-[#F0F5F1]', border: 'border-[#CDE2D6]', text: 'text-[#184E33]', badge: 'bg-[#A3D1B6] text-[#184E33]' },
  { bg: 'bg-[#FFF3EC]', border: 'border-[#FADCC7]', text: 'text-[#8A3A05]', badge: 'bg-[#F5B487] text-[#8A3A05]' },
  { bg: 'bg-[#F6F4F9]', border: 'border-[#E3D9ED]', text: 'text-[#41276B]', badge: 'bg-[#C6B0DD] text-[#41276B]' },
  { bg: 'bg-[#FFF3F5]', border: 'border-[#FCD3DB]', text: 'text-[#941A31]', badge: 'bg-[#FAA4B7] text-[#941A31]' },
  { bg: 'bg-[#E6FFFA]', border: 'border-[#B2F5EA]', text: 'text-[#234E52]', badge: 'bg-[#81E6D9] text-[#234E52]' },
  { bg: 'bg-[#FFFFF0]', border: 'border-[#FEFCBF]', text: 'text-[#744210]', badge: 'bg-[#FAF089] text-[#744210]' },
  { bg: 'bg-[#EBF8FF]', border: 'border-[#BEE3F8]', text: 'text-[#2A4365]', badge: 'bg-[#90CDF4] text-[#2A4365]' },
];

// ----------------------------------------------------------------------
// UI Components
// ----------------------------------------------------------------------
const Card = React.forwardRef(({ children, className = '' }, ref) => (
  <div ref={ref} className={`bg-white rounded-3xl shadow-[0_8px_30px_rgb(0,0,0,0.04)] overflow-hidden ${className}`}>
    {children}
  </div>
));

Card.displayName = 'Card';

const CardHeader = ({ children, className = '' }) => <div className={`p-6 md:p-8 pb-4 ${className}`}>{children}</div>;

const CardTitle = ({ children, className = '' }) => (
  <h3 className={`text-xl font-black tracking-tight flex items-center gap-2 ${className}`} style={{ color: THEME.navy }}>{children}</h3>
);

const CardContent = ({ children, className = '' }) => <div className={`p-6 md:p-8 pt-0 ${className}`}>{children}</div>;

const InputGroup = ({ label, error, children, className = '' }) => (
  <div className={`bg-gray-50/50 p-2 rounded-2xl border transition-all duration-200 ${error ? 'border-red-200 bg-red-50/30' : 'border-gray-100 focus-within:bg-white focus-within:border-[#122B46] focus-within:shadow-sm'} ${className}`}>
    <label className={`block text-[10px] font-black px-2 pt-1 uppercase tracking-wider ${error ? 'text-red-500' : 'text-gray-400'}`}>{label}</label>
    {children}
  </div>
);

const BaseInput = React.forwardRef(({ className = '', ...props }, ref) => (
  <input ref={ref} className={`w-full bg-transparent p-2 text-sm font-bold outline-none ${className || 'text-gray-800'}`} {...props} />
));

BaseInput.displayName = 'BaseInput';

const BaseSelect = React.forwardRef(({ className = '', children, ...props }, ref) => (
  <select ref={ref} className={`w-full bg-transparent p-2 text-sm font-bold outline-none cursor-pointer ${className || 'text-gray-800'}`} {...props}>
    {children}
  </select>
));

BaseSelect.displayName = 'BaseSelect';

function NavBtn({ label, icon, tab, active, setTab }) {
  const isActive = active === tab;
  return (
    <button onClick={() => setTab(tab)} className={`flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold transition-all whitespace-nowrap ${isActive ? 'shadow-sm text-[#122B46]' : 'text-gray-400 hover:bg-gray-50 hover:text-gray-900'}`} style={isActive ? { backgroundColor: THEME.accent } : {}}>
      {icon} <span className="hidden sm:inline tracking-tight">{label}</span>
    </button>
  );
}

// ----------------------------------------------------------------------
// Helper Functions & Hooks
// ----------------------------------------------------------------------
const getCoachStyle = (coachName, coachesList) => {
  if (!coachName) return { bg: 'bg-gray-50', border: 'border-gray-200', text: 'text-gray-800', badge: 'bg-gray-200 text-gray-700' };
  const coach = coachesList.find((c) => c.name === coachName);
  if (!coach) return { bg: 'bg-gray-50', border: 'border-gray-200', text: 'text-gray-800', badge: 'bg-gray-200 text-gray-700' };
  const paletteIndex = coach.colorId !== undefined ? coach.colorId : coachesList.indexOf(coach);
  return COACH_PALETTE[paletteIndex % COACH_PALETTE.length];
};

const getMonday = (d) => {
  const date = new Date(d);
  const day = date.getDay();
  const diff = date.getDate() - day + (day === 0 ? -6 : 1);
  return new Date(date.setDate(diff));
};

const addDays = (date, days) => {
  const result = new Date(date);
  result.setDate(result.getDate() + days);
  return result;
};

const formatDateString = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;

const formatDisplayDate = (date) => `${date.getMonth() + 1}/${date.getDate()}(${DAYS_OF_WEEK[date.getDay() === 0 ? 6 : date.getDay() - 1]})`;

const formatPhoneNumber = (value) => {
  if (!value) return '';
  const clean = value.replace(/[^\d]/g, '');
  if (clean.length === 0) return '';
  if (clean.startsWith('02') && clean.length > 2) {
    if (clean.length <= 5) return `${clean.slice(0, 2)}-${clean.slice(2)}`;
    if (clean.length <= 9) return `${clean.slice(0, 2)}-${clean.slice(2, 5)}-${clean.slice(5)}`;
    return `${clean.slice(0, 2)}-${clean.slice(2, 6)}-${clean.slice(6)}`;
  }
  if (clean.length <= 3) return clean;
  if (clean.length <= 7) return `${clean.slice(0, 3)}-${clean.slice(3)}`;
  if (clean.length <= 10) return `${clean.slice(0, 3)}-${clean.slice(3, 6)}-${clean.slice(6)}`;
  return `${clean.slice(0, 3)}-${clean.slice(3, 7)}-${clean.slice(7, 11)}`;
};

const getProjectedEndDate = (startDateStr, lessonDays, totalSessions) => {
  if (!startDateStr || !lessonDays || lessonDays.length === 0 || !totalSessions) return '9999-12-31';
  let count = 0;
  let currentDate = new Date(startDateStr);
  let lastValidDate = new Date(startDateStr);
  let safety = 0;
  while (count < totalSessions && safety < 365) {
    const dayIndex = currentDate.getDay();
    const dayName = DAYS_OF_WEEK[dayIndex === 0 ? 6 : dayIndex - 1];
    if (lessonDays.includes(dayName)) {
      count++;
      lastValidDate = new Date(currentDate);
    }
    currentDate.setDate(currentDate.getDate() + 1);
    safety++;
  }
  return formatDateString(lastValidDate);
};

function useLocalStorage(key, initialValue) {
  const [storedValue, setStoredValue] = useState(() => {
    if (typeof window === 'undefined') return initialValue;
    try {
      const item = window.localStorage.getItem(key);
      return item ? JSON.parse(item) : initialValue;
    } catch (error) { return initialValue; }
  });
  const setValue = (value) => {
    try {
      setStoredValue((prev) => {
        const valueToStore = value instanceof Function ? value(prev) : value;
        if (typeof window !== 'undefined') {
          window.localStorage.setItem(key, JSON.stringify(valueToStore));
        }
        return valueToStore;
      });
    } catch (error) { 
      console.error(error); 
      // ✨ [수정] 용량 초과 시 명시적인 경고 알림 추가
      window.alert('🚨 데이터 저장 공간이 부족합니다! (브라우저 용량 초과)\n\n방금 입력한 내용이 저장되지 않았을 수 있습니다. [환경 설정]에서 즉시 시스템 백업을 받은 후 오래된 데이터를 정리해 주세요.');
    }
  };
  return [storedValue, setValue];
}

// ----------------------------------------------------------------------
// Initial Data
// ----------------------------------------------------------------------
const INITIAL_COACHES = [
  { id: 1, name: '박현옥', contact: '010-1234-5678', account: '농협 123-4567-8901-11', dailyPayRate: 40, colorId: 0 },
];

const INITIAL_LESSON_CONFIG = [
  { id: '1', name: '평일 1:1 개인 (4회)', price: 200000, sessions: 4 },
  { id: '2', name: '평일 1:1 개인 (8회)', price: 360000, sessions: 8 },
  { id: '3', name: '평일 2:1 듀오 (4회)', price: 300000, sessions: 4 },
  { id: '4', name: '주말 1:1 개인 (4회)', price: 220000, sessions: 4 },
  { id: '5', name: '주말 2:1 듀오 (4회)', price: 320000, sessions: 4 },
  { id: '6', name: '쿠폰(Flex) 5회권', price: 300000, sessions: 5 },
  { id: '7', name: '원포인트 1회 집중', price: 70000, sessions: 1 },
  { id: '8', name: '풀코트 대관+레슨(1H)', price: 120000, sessions: 1 },
  { id: '9', name: '그룹 스타터 클래스 (4회)', price: 150000, sessions: 4 },
  { id: '10', name: '그룹 레벨업 클래스 (4회)', price: 150000, sessions: 4 },
];

const INITIAL_PAYMENT_CONFIG = [
  { id: 1, name: '카드 결제' }, { id: 2, name: '계좌 이체' },
  { id: 3, name: '현금 영수증' }, { id: 4, name: '지역 화폐' }, { id: 5, name: '환불 (현금/계좌)' }
];

const INITIAL_COURTS = ['A코트', 'B코트', 'C코트'];

const INITIAL_STUDENTS = [];
const INITIAL_RECORDS = [];

const LoginScreen = ({ onLogin, coaches }) => {
  const [loginMode, setLoginMode] = useState('admin');
  const [inputPw, setInputPw] = useState('');
  const [selectedCoach, setSelectedCoach] = useState('');
  const [error, setError] = useState('');

  const handleSubmit = (e) => {
    e.preventDefault();
    if (loginMode === 'coach' && !selectedCoach) {
      setError('접속할 코치를 선택해주세요.');
      return;
    }
    if (onLogin(loginMode, inputPw, selectedCoach)) {
      setError('');
    } else {
      setError('비밀번호가 올바르지 않습니다.');
    }
  };

  return (
    <div className="min-h-screen flex items-center justify-center p-4" style={{ backgroundColor: THEME.cream }}>
      <div className="w-full max-w-md bg-white rounded-3xl shadow-xl p-8 md:p-10 animate-in fade-in zoom-in duration-500">
        <div className="text-center pb-8 pt-2">
          <div className="mx-auto mb-5 w-20 h-20 flex items-center justify-center rounded-3xl shadow-sm" style={{ backgroundColor: THEME.navy }}>
            <span className="text-4xl font-black text-white">P</span>
          </div>
          
          <h2 className="text-3xl font-black tracking-tighter mb-1" style={{ color: THEME.navy }}>
            TENNIS
          </h2>
          <p className="text-xs text-gray-400 font-bold uppercase tracking-widest mt-2">Management System</p>
        </div>
        <div className="flex bg-gray-50/80 p-1.5 rounded-2xl mb-8">
          <button onClick={() => { setLoginMode('admin'); setError(''); }} className={`flex-1 py-2.5 text-sm font-bold rounded-xl transition-all ${loginMode === 'admin' ? 'bg-white shadow-sm text-[#122B46]' : 'text-gray-400 hover:text-gray-600'}`}>관리자 접속</button>
          <button onClick={() => { setLoginMode('coach'); setError(''); }} className={`flex-1 py-2.5 text-sm font-bold rounded-xl transition-all ${loginMode === 'coach' ? 'bg-white shadow-sm text-[#122B46]' : 'text-gray-400 hover:text-gray-600'}`}>코치진 접속</button>
        </div>
        <form onSubmit={handleSubmit} className="space-y-4">
          {loginMode === 'coach' && (
            <div className="relative group">
              <User className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400 z-10" size={20} />
              <BaseSelect value={selectedCoach} onChange={(e) => setSelectedCoach(e.target.value)} className="pl-12 bg-gray-50/50 border border-gray-100 rounded-2xl focus:ring-2 focus:bg-white text-gray-800 transition-all py-4">
                <option value="">본인 프로필 선택</option>
                {coaches.map((c) => <option key={c.id} value={c.name}>{c.name} 코치</option>)}
              </BaseSelect>
              <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 text-gray-300 pointer-events-none" size={20} />
            </div>
          )}
          <div className="relative group">
            <input type="password" value={inputPw} onChange={(e) => setInputPw(e.target.value)} placeholder={loginMode === 'admin' ? '관리자 마스터 비밀번호' : '공용 접속 비밀번호'} className="w-full p-4 pl-12 bg-gray-50/50 border border-gray-100 rounded-2xl focus:outline-none focus:ring-2 focus:bg-white transition-all text-gray-800 placeholder-gray-400 font-medium" />
            <Lock className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400 transition-colors group-focus-within:text-[#122B46]" size={20} />
          </div>
          {error && <p className="text-red-500 text-sm text-center font-bold animate-pulse">{error}</p>}
          <button type="submit" className="w-full py-4 text-[#122B46] rounded-2xl font-black text-lg transition-all shadow-sm hover:shadow flex items-center justify-center gap-2 transform active:scale-[0.98] mt-2" style={{ backgroundColor: THEME.accent }}>시작하기 <ArrowRight size={20} /></button>
        </form>
        <div className="mt-8 pt-6 border-t border-gray-100 text-center">
          <p className="text-[10px] font-bold text-gray-300">Created by @pronow2025</p>
        </div>
      </div>
    </div>
  );
};

// ----------------------------------------------------------------------
// Main Application
// ----------------------------------------------------------------------
export default function App() {
  const [activeTab, setActiveTab] = useState('dashboard');
  const [appPassword, setAppPassword] = useLocalStorage('tb_app_password_v3', '1234');
  const [sharedPassword, setSharedPassword] = useLocalStorage('tb_shared_password_v3', '5678');
  const [isLoggedIn, setIsLoggedIn] = useState(false);
  const [userRole, setUserRole] = useState('admin');
  const [loggedCoach, setLoggedCoach] = useState(null);
  
  const [systemName, setSystemName] = useLocalStorage('tb_system_name_v3', 'PRONOW 테니스 관리');
  const [records, setRecords] = useLocalStorage('tb_records_v3', INITIAL_RECORDS);
  const [coaches, setCoaches] = useLocalStorage('tb_coaches_v3', INITIAL_COACHES);
  const [students, setStudents] = useLocalStorage('tb_students_v3', INITIAL_STUDENTS);
  const [lessonConfig, setLessonConfig] = useLocalStorage('tb_lesson_config_v3', INITIAL_LESSON_CONFIG);
  const [paymentConfig, setPaymentConfig] = useLocalStorage('tb_payment_config_v3', INITIAL_PAYMENT_CONFIG);
  const [courtsConfig, setCourtsConfig] = useLocalStorage('tb_courts_config_v3', INITIAL_COURTS);

  const [statsMode, setStatsMode] = useState('monthly');
  const [dashboardSearch, setDashboardSearch] = useState('');
  const [dashboardSort, setDashboardSort] = useState('latest');
  const [dashboardCoachFilter, setDashboardCoachFilter] = useState('');
  const [studentSearch, setStudentSearch] = useState('');
  const [studentSort, setStudentSort] = useState('name');
  const [studentFilterStatus, setStudentFilterStatus] = useState('all');
  const [coachListSearch, setCoachListSearch] = useState('');

  const [newDate, setNewDate] = useState(formatDateString(new Date()));
  const [dashboardDate, setDashboardDate] = useState(formatDateString(new Date()));
  const [selectedCoach, setSelectedCoach] = useState('');
  const [selectedStudent, setSelectedStudent] = useState('');
  const [selectedType, setSelectedType] = useState('');
  const [selectedPayment, setSelectedPayment] = useState('');
  const [inputTime, setInputTime] = useState('');
  const [inputFee, setInputFee] = useState(0);
  const [inputDailyPay, setInputDailyPay] = useState(0);
  const [selectedCourt, setSelectedCourt] = useState(courtsConfig[0] || '');
  const [selectedStatus, setSelectedStatus] = useState('');
  const [formErrors, setFormErrors] = useState({});
  const [isRecurring, setIsRecurring] = useState(false);
  const [viewMonth, setViewMonth] = useState(formatDateString(new Date()).slice(0, 7));
  const [viewWeek, setViewWeek] = useState('all');
  const [scheduleSelectedCoach, setScheduleSelectedCoach] = useState('');
  const [currentScheduleDate, setCurrentScheduleDate] = useState(formatDateString(new Date()));

  const scheduleRef = useRef(null);
  const todayScheduleRef = useRef(null);
  const printTodayRef = useRef(null);
  const printWeekFullRef = useRef(null);
  const printMemberListRef = useRef(null);
  const fileInputRef = useRef(null);

  const [isModalOpen, setIsModalOpen] = useState(false);
  const [modalType, setModalType] = useState(null);
  const [studentModalTab, setStudentModalTab] = useState('info');
  const [editingEntityId, setEditingEntityId] = useState(null);
  const [deleteTargetId, setDeleteTargetId] = useState(null);
  const [historyTarget, setHistoryTarget] = useState(null);
  const [selectedRecordIds, setSelectedRecordIds] = useState([]);
  const [batchCandidates, setBatchCandidates] = useState([]);
  const [selectedBatchIds, setSelectedBatchIds] = useState([]);

  const [recordForm, setRecordForm] = useState({ date: '', time: '', coach: '', student: '', type: '', payment: '', court: '', status: '', fee: 0, dailyPay: 0 });
  const [newCoachForm, setNewCoachForm] = useState({ name: '', contact: '', account: '', dailyPayRate: 40, colorId: 0 });
  const [newStudentForm, setNewStudentForm] = useState({
    names: [''], contact: '', gender: '', age: '', residence: '', lessonType: '', paymentType: '', fee: '',
    paymentDate: formatDateString(new Date()), 
    startDate: formatDateString(new Date()),
    lessonDays: [], lessonTimes: {}, lessonTime: '',
    assignedCoach: '', memo: '', paymentHistory: [], standbyTicket: null, unpaidBalance: 0, isActive: true
  });
  const [addPaymentForm, setAddPaymentForm] = useState({ date: formatDateString(new Date()), amount: '', type: '', method: '' });
  const [passwordForm, setPasswordForm] = useState({ current: '', new: '', confirm: '' });
  const [passwordError, setPasswordError] = useState('');
  const [tempSharedPw, setTempSharedPw] = useState('');
  const [lessonForm, setLessonForm] = useState({ name: '', price: '', sessions: '' });
  const [editingLessonId, setEditingLessonId] = useState(null);
  const [paymentForm, setPaymentForm] = useState({ name: '', discountRate: '' });
  const [editingPaymentId, setEditingPaymentId] = useState(null);

  useEffect(() => { if (activeTab === 'dashboard') { setCurrentScheduleDate(dashboardDate); } }, [dashboardDate, activeTab]);

  // ✨ [추가] 브라우저 창 닫기/새로고침 방지 (안전장치)
  useEffect(() => {
    const handleBeforeUnload = (e) => {
      e.preventDefault();
      e.returnValue = ''; // 크롬 등 최신 브라우저에서 경고창을 띄우기 위한 필수 설정
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, []);

  // ✨ [추가] 브라우저 창 닫기/새로고침 방지 (안전장치)
  useEffect(() => {
    const handleBeforeUnload = (e) => {
      e.preventDefault();
      e.returnValue = ''; // 크롬 등 최신 브라우저에서 경고창을 띄우기 위한 필수 설정
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, []);

  // ✨ [추가] 브라우저 창 닫기/새로고침 방지 (안전장치)
  useEffect(() => {
    const handleBeforeUnload = (e) => {
      e.preventDefault();
      e.returnValue = ''; // 크롬 등 최신 브라우저에서 경고창을 띄우기 위한 필수 설정
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, []);

  // ✨ [추가] 브라우저 창 닫기/새로고침 방지 (안전장치)
  useEffect(() => {
    const handleBeforeUnload = (e) => {
      e.preventDefault();
      e.returnValue = ''; // 크롬 등 최신 브라우저에서 경고창을 띄우기 위한 필수 설정
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, []);

  const handleFullSystemBackup = () => {
    const data = { records, coaches, students, lessonConfig, paymentConfig, courtsConfig, systemName, exportDate: new Date().toISOString() };
    const jsonString = JSON.stringify(data, null, 2);
    const blob = new Blob([jsonString], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `PRONOW_BACKUP_${formatDateString(new Date())}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleLogin = (mode, inputPw, coachName) => {
    const targetPw = mode === 'admin' ? appPassword : sharedPassword;
    if (inputPw === targetPw) {
      setIsLoggedIn(true);
      setUserRole(mode);
      if (mode === 'coach') {
        setLoggedCoach(coachName);
        setSelectedCoach(coachName);
        setScheduleSelectedCoach(coachName);
      }
      return true;
    }
    return false;
  };

  const handleConfirmLogout = () => {
    if (userRole === 'admin') handleFullSystemBackup();
    setIsLoggedIn(false);
    setUserRole('admin');
    setLoggedCoach(null);
    setActiveTab('dashboard');
    setIsModalOpen(false);
  };

  const handleChangePassword = () => {
    setPasswordError('');
    if (passwordForm.current !== appPassword) { setPasswordError('현재 비밀번호 불일치'); return; }
    if (passwordForm.new.length < 4) { setPasswordError('새 비밀번호는 4자리 이상'); return; }
    if (passwordForm.new !== passwordForm.confirm) { setPasswordError('비밀번호 확인 불일치'); return; }
    setAppPassword(passwordForm.new);
    setPasswordForm({ current: '', new: '', confirm: '' });
    setModalType('saveSuccess');
    setIsModalOpen(true);
  };

  useEffect(() => {
    const lesson = lessonConfig.find((c) => c.name === selectedType);
    if (!lesson) return;
    const currentStudent = students.find((s) => s.name === selectedStudent);
    let feeBase = lesson.price;
    if (currentStudent && currentStudent.lessonType === selectedType && currentStudent.fee) {
      feeBase = Number(currentStudent.fee);
    } 
    const currentCoach = coaches.find((c) => c.name === selectedCoach);
    const rate = currentCoach ? currentCoach.dailyPayRate || 40 : 0;
    const sessions = lesson.sessions || 1;
    const sessionPrice = feeBase / sessions;
    const calculatedDailyPay = sessionPrice * (rate / 100);

    if (selectedStatus === '우천취소' || selectedStatus === '휴강(보강필요)') {
      setInputFee(0); setInputDailyPay(0);
    } else {
      setInputFee(Math.round(sessionPrice)); setInputDailyPay(Math.round(calculatedDailyPay));
    }
  }, [selectedType, selectedCoach, selectedStatus, lessonConfig, coaches, selectedStudent, students]);

  const getWeekNumber = (dateStr) => {
    if (!dateStr) return 0;
    const date = new Date(dateStr);
    const firstDay = new Date(date.getFullYear(), date.getMonth(), 1);
    return Math.ceil((date.getDate() + firstDay.getDay()) / 7);
  };

  const processedDashboardRecords = useMemo(() => {
    let data = records.filter((r) => {
      const isMonthMatch = r.date.startsWith(viewMonth);
      const isWeekMatch = viewWeek === 'all' || getWeekNumber(r.date) === Number(viewWeek);
      const isCoachMatch = userRole === 'admin' ? (dashboardCoachFilter ? r.coach === dashboardCoachFilter : true) : r.coach === loggedCoach;
      return isMonthMatch && isWeekMatch && isCoachMatch;
    });

    if (viewMonth) {
      const [year, month] = viewMonth.split('-').map(Number);
      const daysInMonth = new Date(year, month, 0).getDate();
      for (let d = 1; d <= daysInMonth; d++) {
        const dateObj = new Date(year, month - 1, d);
        const dateStr = formatDateString(dateObj);
        if (viewWeek !== 'all' && getWeekNumber(dateStr) !== Number(viewWeek)) continue;
        const dayIndex = dateObj.getDay();
        const dayLabel = DAYS_OF_WEEK[dayIndex === 0 ? 6 : dayIndex - 1];
        
        const activeStudents = students.filter((s) => {
          if (s.isActive === false) return false;
          if (userRole === 'coach' && s.assignedCoach !== loggedCoach) return false;
          if (userRole === 'admin' && dashboardCoachFilter && s.assignedCoach !== dashboardCoachFilter) return false;
          if (!s.lessonDays?.includes(dayLabel)) return false;
          const startDate = s.startDate || s.paymentDate;
          if (dateStr < startDate) return false;

          const lesson = lessonConfig.find((l) => l.name === s.lessonType);
          const totalSessions = lesson ? lesson.sessions : 0;
          const endDate = getProjectedEndDate(startDate, s.lessonDays, totalSessions);
          if (dateStr > endDate) return false;
          const isDone = records.some((r) => r.date === dateStr && r.student === s.name);
          if (isDone) return false;
          return true;
        });
        activeStudents.forEach((s) => {
          const time = s.lessonTimes?.[dayLabel] || s.lessonTime;
          data.push({ id: `plan-${s.id}-${dateStr}`, date: dateStr, time: time, coach: s.assignedCoach, student: s.name, type: s.lessonType, payment: s.paymentType, court: '미정', status: '수강예정', fee: 0, dailyPay: 0, isPlan: true, originStudent: s });
        });
      }
    }
    if (dashboardSearch) {
      const lower = dashboardSearch.toLowerCase();
      data = data.filter((r) => 
        r.student?.toLowerCase()?.includes(lower) || 
        r.coach?.toLowerCase()?.includes(lower) || 
        r.type?.toLowerCase()?.includes(lower)
      );
    }

    data.sort((a, b) => {
      if (dashboardSort === 'student') {
        const nameDiff = (a.student || '').localeCompare(b.student || '');
        if (nameDiff !== 0) return nameDiff;
        return new Date(b.date) - new Date(a.date);
      }
      if (dashboardSort === 'oldest') {
        const dateDiff = new Date(a.date) - new Date(b.date);
        if (dateDiff !== 0) return dateDiff;
        return (a.time || '').localeCompare(b.time || '');
      }
      const dateDiff = new Date(b.date) - new Date(a.date);
      if (dateDiff !== 0) return dateDiff;
      return (b.time || '').localeCompare(a.time || ''); 
    });
    return data;
  }, [records, viewMonth, viewWeek, dashboardSearch, dashboardSort, userRole, loggedCoach, students, lessonConfig, dashboardCoachFilter]);

  const todaySchedule = useMemo(() => {
    const currentDashboardDateObj = new Date(dashboardDate);
    const dayIndex = currentDashboardDateObj.getDay();
    const todayLabel = DAYS_OF_WEEK[dayIndex === 0 ? 6 : dayIndex - 1];
    const todayRecords = records.filter((r) => {
      const isDateMatch = r.date === dashboardDate;
      const isCoachMatch = userRole === 'admin' ? (dashboardCoachFilter ? r.coach === dashboardCoachFilter : true) : r.coach === loggedCoach;
      return isDateMatch && isCoachMatch;
    });

    const todayPlans = students.filter((s) => {
        if (s.isActive === false) return false;
        if (userRole === 'admin') { if (dashboardCoachFilter && s.assignedCoach !== dashboardCoachFilter) return false; } 
        else { if (s.assignedCoach !== loggedCoach) return false; }
        if (!s.lessonDays?.includes(todayLabel)) return false;
        
        const startDate = s.startDate || s.paymentDate;
        if (dashboardDate < startDate) return false;
        // ✨ [수정] 이름뿐만 아니라 '해당 시간'의 기록인지 확인하여 투타임 스케줄 증발 방지
        const targetTime = s.lessonTimes?.[todayLabel] || s.lessonTime;
        const isDone = todayRecords.some((r) => r.student === s.name && r.time === targetTime);
        return !isDone;
    }).map((s) => ({ id: `plan-${s.id}`, time: s.lessonTimes?.[todayLabel] || s.lessonTime, student: s.name, coach: s.assignedCoach, court: '미정', type: s.lessonType, status: '예정', isPlan: true, originStudent: s }));

    return [...todayRecords, ...todayPlans].filter((item) => {
        if (!item.isPlan) return true;
        const studentObj = students.find((s) => s.name === item.student);
        if (!studentObj) return true;
        const startDate = studentObj.startDate || studentObj.paymentDate;
        const lesson = lessonConfig.find((l) => l.name === studentObj.lessonType);
        const totalSessions = lesson ? lesson.sessions : 0;
        const endDate = getProjectedEndDate(startDate, studentObj.lessonDays, totalSessions);
        return dashboardDate <= endDate;
      }).sort((a, b) => a.time.localeCompare(b.time));
  }, [records, students, userRole, loggedCoach, dashboardCoachFilter, lessonConfig, dashboardDate]);

  const dashboardStats = useMemo(() => {
    const total = todaySchedule.length;
    const completed = todaySchedule.filter((i) => i.status === '완료').length;
    const canceled = todaySchedule.filter((i) => ['우천취소', '개인결석', '휴강(보강필요)'].includes(i.status)).length;
    const pending = total - completed - canceled;
    return { total, completed, canceled, pending };
  }, [todaySchedule]);

  const getStudentSessionInfo = (student) => {
    const allowed = student.totalSessions || (lessonConfig.find((l) => l.name === student.lessonType)?.sessions || 0);
    const used = records.filter((r) => r.student === student.name && (r.status === '완료' || r.status === '개인결석' || r.status === '노쇼')).length;
    const remaining = allowed - used;
    const isExpiring = allowed > 0 && remaining <= 2;
    return { allowed, used, remaining, isExpiring };
  };

  const processedStudents = useMemo(() => {
    let data = [...students];
    
    if (studentFilterStatus === 'inactive') {
      data = data.filter((s) => s.isActive === false);
    } else {
      data = data.filter((s) => s.isActive !== false);
      if (studentFilterStatus !== 'all') {
        data = data.filter((s) => {
          const sessionInfo = getStudentSessionInfo(s);
          const isUnpaid = s.paymentType === '미납' || (s.paymentHistory && s.paymentHistory[0]?.method === '미납');
          if (studentFilterStatus === 'expiring') return sessionInfo.isExpiring;
          if (studentFilterStatus === 'unpaid') return isUnpaid;
          return true;
        });
      }
    }

    if (studentSearch) {
      const lower = studentSearch.toLowerCase();
      data = data.filter((s) => 
        s.name?.toLowerCase()?.includes(lower) || 
        s.residence?.toLowerCase()?.includes(lower) || 
        s.contact?.includes(lower) || 
        s.assignedCoach?.toLowerCase()?.includes(lower)
      );
    }
    
    data.sort((a, b) => {
      if (studentSort === 'name') return (a.name || '').localeCompare(b.name || '');
      if (studentSort === 'latest') return b.id - a.id;
      return 0;
    });
    return data;
  }, [students, studentSearch, studentSort, studentFilterStatus, records, lessonConfig]);

  const processedPayrollStats = useMemo(() => {
    const currentRecords = records.filter((r) => {
      const isMonthMatch = r.date.startsWith(viewMonth);
      const isWeekMatch = viewWeek === 'all' || getWeekNumber(r.date) === Number(viewWeek);
      return (isMonthMatch && isWeekMatch && (r.status === '완료' || !r.status || r.status === '보강완료'));
    });
    const statsObj = {};
    coaches.forEach((c) => (statsObj[c.name] = 0));
    currentRecords.forEach((r) => { if (statsObj[r.coach] !== undefined) statsObj[r.coach] += Number(r.dailyPay || 0); });
    return Object.entries(statsObj).map(([name, total]) => ({ name, total }));
  }, [records, viewMonth, viewWeek, coaches]);

  const processedCoachList = useMemo(() => {
    let data = [...coaches];
    if (coachListSearch) {
      const lower = coachListSearch.toLowerCase();
      data = data.filter((c) => c.name.toLowerCase().includes(lower) || (c.contact && c.contact.includes(lower)));
    }
    return data;
  }, [coaches, coachListSearch]);

  const historyData = useMemo(() => {
    if (!historyTarget) return [];
    return records.filter((r) => {
        const isMonthMatch = r.date.startsWith(viewMonth);
        const isTargetMatch = historyTarget.type === 'coach' ? r.coach === historyTarget.name : r.student === historyTarget.name;
        const isWeekMatch = viewWeek === 'all' || getWeekNumber(r.date) === Number(viewWeek);
        return isMonthMatch && isTargetMatch && isWeekMatch;
      }).sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [records, historyTarget, viewMonth, viewWeek]);

  const handleStudentSelect = (e) => {
    const sName = e.target.value;
    setSelectedStudent(sName);
    setFormErrors((prev) => ({ ...prev, student: false }));
    const student = students.find((s) => s.name === sName);
    if (student) {
      if (student.assignedCoach && userRole === 'admin') setSelectedCoach(student.assignedCoach);
      if (student.lessonType) setSelectedType(student.lessonType);
      if (student.paymentType) setSelectedPayment(student.paymentType);
      if (!inputTime) {
        const dayOfWeekIndex = new Date(newDate).getDay();
        const dayOfWeekStr = DAYS_OF_WEEK[dayOfWeekIndex === 0 ? 6 : dayOfWeekIndex - 1];
        const timeForDay = student.lessonTimes?.[dayOfWeekStr] || student.lessonTime;
        if (timeForDay) setInputTime(timeForDay);
      }
    }
  };

  const handleDayToggle = (day) => {
    setNewStudentForm((prev) => {
      const currentDays = prev.lessonDays || [];
      const isSelected = currentDays.includes(day);
      const newDays = isSelected ? currentDays.filter((d) => d !== day) : [...currentDays, day];
      const sortedDays = newDays.sort((a, b) => DAYS_OF_WEEK.indexOf(a) - DAYS_OF_WEEK.indexOf(b));
      const newLessonTimes = { ...(prev.lessonTimes || {}) };
      if (isSelected) delete newLessonTimes[day];
      else newLessonTimes[day] = prev.lessonTime || '';
      return { ...prev, lessonDays: sortedDays, lessonTimes: newLessonTimes };
    });
  };

  const handleStudentFormLessonChange = (e) => {
    const type = e.target.value;
    const lesson = lessonConfig.find((l) => l.name === type);
    setNewStudentForm({ ...newStudentForm, lessonType: type, fee: lesson ? lesson.price : 0, totalSessions: lesson ? lesson.sessions : 0 });
  };
  const handleStudentFormPaymentChange = (e) => setNewStudentForm((prev) => ({ ...prev, paymentType: e.target.value }));

  const handleOpenBatchHolidayModal = (e) => {
    if (e) { e.preventDefault(); e.stopPropagation(); }
    if (userRole !== 'admin') return window.alert('관리자만 사용할 수 있습니다.');
    const [year, month, day] = dashboardDate.split('-').map(Number);
    const targetDateObj = new Date(year, month - 1, day);
    const dayIndex = targetDateObj.getDay();
    const dayLabel = DAYS_OF_WEEK[dayIndex === 0 ? 6 : dayIndex - 1];
    const candidates = [];
    students.forEach((s) => {
      if (s.isActive === false) return;
      if (!s.lessonDays?.includes(dayLabel)) return;
      
      const startDate = s.startDate || s.paymentDate;
      if (dashboardDate < startDate) return;

      const lesson = lessonConfig.find((l) => l.name === s.lessonType);
      const totalSessions = lesson ? lesson.sessions : 0;
      const endDate = getProjectedEndDate(startDate, s.lessonDays, totalSessions);
      if (dashboardDate > endDate) return;
      const existingRecord = records.find((r) => r.date === dashboardDate && r.student === s.name);
      candidates.push({ student: s, time: s.lessonTimes?.[dayLabel] || s.lessonTime, status: existingRecord ? existingRecord.status : '수업 예정', isRecorded: !!existingRecord, recordId: existingRecord?.id });
    });
    setBatchCandidates(candidates);
    setSelectedBatchIds(candidates.map((c) => c.student.id));
    setModalType('batchHoliday');
    setIsModalOpen(true);
  };

  const handleExecuteBatchHoliday = () => {
    let newRecords = [...records];
    let processedCount = 0;
    batchCandidates.forEach((c) => {
      if (!selectedBatchIds.includes(c.student.id)) return;
      if (c.isRecorded) {
        // ✨ [수정] 이미 레슨이 '완료'된 기록은 휴강으로 덮어쓰지 않음 (강사료 보존)
        if (c.status === '완료') return; 
      
        newRecords = newRecords.map((r) => r.id === c.recordId ? { ...r, status: '휴강(보강필요)', fee: 0, dailyPay: 0 } : r);
      } else {
        newRecords.push({ id: Date.now() + Math.floor(Math.random() * 100000) + processedCount, date: dashboardDate, time: c.time, coach: c.student.assignedCoach, student: c.student.name, type: c.student.lessonType, payment: c.student.paymentType, court: courtsConfig[0] || '미정', status: '휴강(보강필요)', fee: 0, dailyPay: 0 });
      }
      processedCount++;
    });
    setRecords(newRecords);
    setIsModalOpen(false);
    window.alert(`${processedCount}건이 휴강 처리되었습니다.`);
  };

  const handleAddPaymentToStudent = () => {
    if (!addPaymentForm.amount) return;
    
    // ✨ [수정] 환불 수단일 경우, 관리자가 양수로 적었어도 자동으로 마이너스(-) 처리
    let finalAmount = Number(addPaymentForm.amount);
    if (addPaymentForm.method?.includes('환불') && finalAmount > 0) {
      finalAmount = -finalAmount;
    }
    
    const newPayment = { id: Date.now().toString(), date: addPaymentForm.date, amount: finalAmount, type: newStudentForm.lessonType || '수강/환불', method: addPaymentForm.method || '수동 입력' };
    setNewStudentForm((prev) => ({ ...prev, paymentHistory: [newPayment, ...(prev.paymentHistory || [])] }));
    setAddPaymentForm({ date: formatDateString(new Date()), amount: '', type: '', method: '' });
  };

  const handleDeletePaymentFromStudent = (paymentId) => setNewStudentForm((prev) => ({ ...prev, paymentHistory: (prev.paymentHistory || []).filter((p) => p.id !== paymentId) }));

  const handleAddRecord = (isContinue = false) => {
    const errors = {};
    if (!newDate) errors.date = true;
    if (!selectedCoach) errors.coach = true;
    if (!selectedStudent) errors.student = true;
    if (!inputTime) errors.time = true;
    if (!selectedType) errors.type = true;
    if (!selectedCourt) errors.court = true;
    if (Object.keys(errors).length > 0) {
      setFormErrors(errors);
      window.alert('필수 입력 항목(날짜, 시간, 코트, 코치, 회원, 수강권)을 모두 선택해주세요.');
      return;
    }
    const recordsToAdd = [];
    const loopCount = isRecurring ? 4 : 1;
    for (let i = 0; i < loopCount; i++) {
      const targetDate = formatDateString(addDays(new Date(newDate), i * 7));
      
      // ✨ [수정] 현재 선택된 회원의 고유 ID 찾기 추가
      const targetStudentObj = students.find((s) => s.name === selectedStudent);
      
      // ✨ [수정] push 안의 객체에 studentId 속성 추가
      recordsToAdd.push({ 
        id: Date.now() + i, 
        date: targetDate, 
        time: inputTime, 
        coach: selectedCoach, 
        student: selectedStudent, 
        studentId: targetStudentObj ? targetStudentObj.id : null, 
        type: selectedType, 
        payment: selectedPayment, 
        court: selectedCourt, 
        status: selectedStatus || '수강예정', 
        fee: Number(inputFee), 
        dailyPay: Number(inputDailyPay) 
      });
    }
    if (recordsToAdd.length === 0) return;
    setRecords([...recordsToAdd, ...records]);
    const inputMonth = recordsToAdd[0].date.slice(0, 7);
    if (inputMonth !== viewMonth) setViewMonth(inputMonth);
    if (!isContinue) {
      if (userRole === 'admin') setSelectedCoach('');
      setSelectedStudent(''); setSelectedType('');
      setSelectedPayment(''); setSelectedCourt(''); setSelectedStatus(''); setIsRecurring(false); setInputFee(0); setInputDailyPay(0);
      setModalType('saveSuccess'); setIsModalOpen(true);
    } else {
      setSelectedStudent(''); setSelectedType('');
      window.alert(`${recordsToAdd.length}건이 저장되었습니다. 다음 회원을 입력하세요.`);
    }
    setFormErrors({});
  };

  const handleUpdateRecord = () => {
    if (!recordForm.date || !recordForm.time || !recordForm.coach || !recordForm.student || !recordForm.court) { window.alert('필수 정보를 모두 입력해주세요.'); return; }

    if (editingEntityId) {
      setRecords(records.map((r) => r.id === editingEntityId ? { ...r, ...recordForm, fee: Number(recordForm.fee), dailyPay: Number(recordForm.dailyPay) } : r));
    } else {
      // ✨ [수정] 등록 버튼 더블클릭 및 네트워크 지연으로 인한 완전 동일한 중복 데이터 생성 차단
      const isDuplicate = records.some(r => r.date === recordForm.date && r.time === recordForm.time && r.student === recordForm.student);
      if (isDuplicate) {
        window.alert('⚠️ 이미 동일한 날짜/시간에 해당 회원의 레슨 기록이 존재합니다. 중복 클릭이 방지되었습니다.');
        setIsModalOpen(false);
        return;
      }

      const newRecord = { id: Date.now(), ...recordForm, fee: Number(recordForm.fee), dailyPay: Number(recordForm.dailyPay) };
      setRecords([...records, newRecord]);
      const inputMonth = newRecord.date.slice(0, 7);
      if (inputMonth !== viewMonth) setViewMonth(inputMonth);
    }
    setModalType('saveSuccess');
    setIsModalOpen(true);
  };

  const handleDeleteSingleRecord = () => {
    if (editingEntityId && window.confirm('정말 이 레슨 기록을 삭제하시겠습니까?')) setRecords(records.filter((r) => r.id !== editingEntityId));
    setIsModalOpen(false);
  };
  const handleToggleSelectRecord = (id) => setSelectedRecordIds((prev) => prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]);
// ✨ [수정] isPlan(예정 데이터)은 제외하고 실제 등록된 기록(레슨)의 ID만 전체 선택하도록 필터링
const handleToggleSelectAll = (e) => setSelectedRecordIds(e.target.checked ? processedDashboardRecords.filter(r => !r.isPlan).map((r) => r.id) : []);
  const handleDeleteSelected = () => { if (selectedRecordIds.length === 0) return; setModalType('deleteMultiple'); setIsModalOpen(true); };
  const confirmDeleteMultiple = () => { setRecords(records.filter((r) => !selectedRecordIds.includes(r.id))); setSelectedRecordIds([]); setIsModalOpen(false); };
  
  const handleAddCourt = () => { const courtName = window.prompt('추가할 코트 이름을 입력하세요 (예: 3번 코트)');
  if (courtName && !courtsConfig.includes(courtName)) setCourtsConfig([...courtsConfig, courtName]); };
  const handleDeleteCourt = (court) => { if (window.confirm(`${court}를 삭제하시겠습니까?`)) setCourtsConfig(courtsConfig.filter((c) => c !== court)); };

  const openAddModal = (type) => {
    setModalType(type);
    setEditingEntityId(null);
    if (type === 'coach') setNewCoachForm({ name: '', contact: '', account: '', dailyPayRate: 40, colorId: 0 });
    else if (type === 'student') {
      setNewStudentForm({ names: [''], contact: '', gender: '', age: '', residence: '', lessonType: '', paymentType: '', fee: '', paymentDate: formatDateString(new Date()), startDate: formatDateString(new Date()), lessonDays: [], lessonTimes: {}, lessonTime: '', assignedCoach: '', memo: '', paymentHistory: [], isActive: true });
      setStudentModalTab('info');
      setAddPaymentForm({ date: formatDateString(new Date()), amount: '', type: '', method: '' });
    } else if (type === 'addRecord') {
      if (userRole === 'admin') setSelectedCoach('');
      setSelectedStudent(''); setSelectedType(''); setSelectedPayment('');
      setSelectedCourt(''); setSelectedStatus(''); setIsRecurring(false); setInputFee(0); setInputDailyPay(0);
    }
    setIsModalOpen(true);
  };

  const handleAddFromSchedule = (date, time) => { setNewDate(date); setInputTime(time); openAddModal('addRecord'); };
  const handleRequestEditRecord = (record) => { setEditingEntityId(record.id); setRecordForm({ ...record }); setModalType('editRecord'); setIsModalOpen(true); };
  
  const handleAddFromPlan = (student, date, time) => {
    const lesson = lessonConfig.find((l) => l.name === student.lessonType);
    const coach = coaches.find((c) => c.name === (student.assignedCoach || ''));
    let calculatedFee = 0; let calculatedDailyPay = 0;
    if (lesson) {
      const feeBase = Number(student.fee) || lesson.price;
      const sessions = lesson.sessions || 1;
      const sessionPrice = feeBase / sessions;
      calculatedFee = Math.round(sessionPrice);
      if (coach) { const rate = coach.dailyPayRate || 40;
      calculatedDailyPay = Math.round(sessionPrice * (rate / 100)); }
    }
    setRecordForm({ date: date, time: time, coach: student.assignedCoach || '', student: student.name, type: student.lessonType || '', payment: student.paymentType || '', court: courtsConfig[0] || '', status: '수강예정', fee: calculatedFee, dailyPay: calculatedDailyPay });
    setEditingEntityId(null); setModalType('editRecord'); setIsModalOpen(true);
  };

  const handleDeactivateStudent = () => {
    if(window.confirm('🚫 이 회원의 남은 일정을 모두 삭제하고 [비활성(종료)] 상태로 변경하시겠습니까?\n\n(환불액은 결제이력에 마이너스로 따로 입력하셔야 하며, 과거의 매출 및 정산 기록은 안전하게 보존됩니다.)')) {
      // ✨ [수정] 모달에서 입력 중이던 데이터(newStudentForm)를 병합하여 저장
      const joinedName = (newStudentForm.names || []).filter(n => n.trim() !== '').join(', ');
      const currentFormData = { ...newStudentForm, name: joinedName };

      setStudents(prev => prev.map(s => s.id === editingEntityId ? { ...s, ...currentFormData, isActive: false, lessonDays: [], lessonTimes: {}, lessonTime: '' } : s));
      setIsModalOpen(false);
    }
  };

  const handleReactivateStudent = () => {
    if(window.confirm('✅ 이 회원을 다시 활성화하시겠습니까?\n\n(수강 요일과 시간은 다시 배정해주셔야 합니다.)')) {
      setStudents(prev => prev.map(s => s.id === editingEntityId ? { ...s, isActive: true } : s));
      setIsModalOpen(false);
    }
  };

  const handleSaveNewEntity = () => {
    if (modalType === 'coach' || modalType === 'editCoach') {
      if (!newCoachForm.name.trim()) { window.alert('코치 이름을 입력해주세요.'); return; }
      if (modalType === 'coach') setCoaches([...coaches, { id: Date.now(), ...newCoachForm, dailyPayRate: Number(newCoachForm.dailyPayRate) }]);
      else setCoaches(coaches.map((c) => c.id === editingEntityId ? { ...c, ...newCoachForm, dailyPayRate: Number(newCoachForm.dailyPayRate) } : c));
    } else if (modalType === 'student' || modalType === 'editStudent') {
      
      const joinedName = (newStudentForm.names || []).filter(n => n.trim() !== '').join(', ');
      if (!joinedName) { window.alert('회원 이름을 입력해주세요.'); return; }

      if (modalType === 'student') {
        const studentToSave = { ...newStudentForm, name: joinedName };
        if (studentToSave.fee && Number(studentToSave.fee) > 0) {
          studentToSave.paymentHistory = [{ id: Date.now().toString(), date: studentToSave.paymentDate || formatDateString(new Date()), amount: Number(studentToSave.fee), type: studentToSave.lessonType || '신규 수강', method: studentToSave.paymentType || '미지정' }];
        }
        setStudents((prev) => [...prev, { id: Date.now(), ...studentToSave }]);
      } else {
        const studentToSave = { ...newStudentForm, name: joinedName };

        // ✨ [수정] 이름이 변경되었다면, 기존 레슨 기록(records)의 이름도 일괄 동기화
        const oldStudent = students.find(s => s.id === editingEntityId);
        if (oldStudent && oldStudent.name !== joinedName) {
          setRecords(prevRecords => prevRecords.map(r => 
            r.student === oldStudent.name ? { ...r, student: joinedName } : r
          ));
        }

        setStudents((prev) => prev.map((s) => s.id === editingEntityId ? { ...s, ...studentToSave } : s));
      }
    } else if (modalType === 'renewStudent') {
      const studentToSave = { ...newStudentForm };
      const renewedLesson = lessonConfig.find((l) => l.name === studentToSave.lessonType);
      const addedSessions = renewedLesson ? renewedLesson.sessions : 0;
      const baseFee = renewedLesson ? renewedLesson.price : 0;
      const paidAmount = Number(studentToSave.fee) || 0;
      const unpaid = (baseFee - paidAmount > 0) ? (baseFee - paidAmount) : 0;
      const newPayment = { id: Date.now().toString(), date: studentToSave.paymentDate || formatDateString(new Date()), amount: paidAmount, type: studentToSave.paymentMode === 'standby' ? '예약금 선결제' : (studentToSave.lessonType || '재수강'), method: studentToSave.paymentType || '미지정' };
      setStudents(students.map((s) => {
        if (s.id === editingEntityId) {
          const currentTotal = s.totalSessions || (lessonConfig.find(l => l.name === s.lessonType)?.sessions || 0);
          if (studentToSave.paymentMode === 'standby') {
            return { ...s, paymentHistory: [newPayment, ...(s.paymentHistory || [])], standbyTicket: { lessonType: studentToSave.lessonType, sessions: addedSessions, paymentDate: studentToSave.paymentDate, startDate: studentToSave.startDate, targetFee: baseFee }, unpaidBalance: unpaid, memo: studentToSave.memo };
          }
// ✨ [수정] startDate는 최초 시작일을 유지해야 미래 캘린더 일정이 꼬이지 않음 (s.startDate 로 변경)
return { ...s, lessonType: studentToSave.lessonType, paymentType: studentToSave.paymentType, fee: studentToSave.fee, paymentDate: studentToSave.paymentDate, startDate: s.startDate, totalSessions: currentTotal + addedSessions, paymentHistory: [newPayment, ...(s.paymentHistory || [])], standbyTicket: null, unpaidBalance: 0, memo: studentToSave.memo };
        }
        return s;
      }));
    } else if (modalType === 'addRecord') return handleAddRecord(false);
    else if (modalType === 'editRecord') return handleUpdateRecord();
    setIsModalOpen(false); setEditingEntityId(null);
  };

  const handleActivateStandbyTicket = (student) => {
    if (!student.standbyTicket) return;
    const sessionInfo = typeof getStudentSessionInfo === 'function' ? getStudentSessionInfo(student) : { remaining: 0 };
    let msg = sessionInfo.remaining > 0 ? `🚨 [경고] 아직 기존 수업이 ${sessionInfo.remaining}회 남아있습니다!\n\n지금 당장 개시하면 남은 수업의 강사료가 새 수강권 단가로 정산되어버립니다.\n\n정말 지금 강제로 개시하시겠습니까?` : `대기 중인 수강권을 개시하시겠습니까?`;
    if (student.unpaidBalance > 0) msg += `\n\n💰 (확인 시, 남은 잔금 ${student.unpaidBalance.toLocaleString()}원이 오늘 자 매출(결제 내역)에 자동 추가됩니다.)`;
    if (window.confirm(msg)) {
      const newPayment = student.unpaidBalance > 0 ? { id: Date.now().toString(), date: new Date().toISOString().split('T')[0], amount: student.unpaidBalance, type: '잔금 결제 (수강권 개시)', method: '미지정' } : null;
      setStudents(prevStudents => prevStudents.map(s => {
        if (s.id === student.id) {
          const defaultSessions = lessonConfig?.find(l => l.name === s.lessonType)?.sessions || 0;
          const currentTotal = s.totalSessions || defaultSessions;
          return { ...s, lessonType: s.standbyTicket.lessonType, fee: s.standbyTicket.targetFee, totalSessions: currentTotal + s.standbyTicket.sessions, paymentDate: s.standbyTicket.paymentDate, startDate: s.standbyTicket.startDate || s.standbyTicket.paymentDate, paymentHistory: newPayment ? [newPayment, ...(s.paymentHistory || [])] : (s.paymentHistory || []), standbyTicket: null, unpaidBalance: 0 };
        }
        return s;
      }));
      setTimeout(() => { window.alert('새로운 수강권이 성공적으로 개시되었습니다! 🎉'); }, 100);
    }
  };

  const handleRequestRenewStudent = (student) => { 
    setEditingEntityId(student.id);

    // ✨ [수정] 기존 결제 금액(fee)을 그대로 가져오거나, 없으면 수강권 기본 단가를 세팅
    const defaultFee = student.fee || (lessonConfig.find(l => l.name === student.lessonType)?.price || '');

    setNewStudentForm({ 
      ...student, 
      paymentDate: formatDateString(new Date()), 
      startDate: formatDateString(new Date()), 
      fee: defaultFee, // 👈 자동 입력 마법!
      paymentMode: 'full', // 기본값을 '즉시 갱신'으로 
      unpaidBalance: 0 
    }); 
    setModalType('renewStudent'); 
    setIsModalOpen(true); 
  }; 
  const handleRequestEditStudent = (student) => {
    const namesArray = student.name ? student.name.split(',').map(n => n.trim()) : [''];
    setNewStudentForm({ ...student, names: namesArray, startDate: student.startDate || student.paymentDate, isActive: student.isActive !== false });
    setEditingEntityId(student.id);
    setStudentModalTab('menu'); // ✨ [수정] 퀵-액션 메뉴가 가장 먼저 뜨도록 변경
    setModalType('editStudent');
    setIsModalOpen(true);
  };
  const handleRequestEditCoach = (coach) => { setEditingEntityId(coach.id); setNewCoachForm({ ...coach, colorId: coach.colorId !== undefined ? coach.colorId : 0 }); setModalType('editCoach'); setIsModalOpen(true); };
// ✨ [수정] 코치의 레슨 기록 유무를 검증하여 정산 장부 파손 방지
const handleRequestDeleteCoach = (id) => { 
  const coachToDelete = coaches.find(c => c.id === id);
  if (coachToDelete) {
    const hasRecords = records.some(r => r.coach === coachToDelete.name);
    if (hasRecords) {
      window.alert("🚨 [삭제 불가] 해당 코치의 과거 레슨 및 정산 기록이 장부에 존재합니다.\n\n재무/회계 데이터 보존을 위해 영구 삭제할 수 없으며, 필요시 코치 이름 뒤에 '(퇴사)' 등을 덧붙여 관리해 주세요.");
      return;
    }
  }
  setDeleteTargetId(id); 
  setModalType('deleteCoach'); 
  setIsModalOpen(true); 
};
  const handleConfirmDeleteCoach = () => { setCoaches(coaches.filter((c) => c.id !== deleteTargetId)); setIsModalOpen(false); setDeleteTargetId(null); };
  
  // ✨ 영구 삭제 방어 로직 적용
  const handleRequestDeleteStudent = (id) => { 
    const studentToDelete = students.find(s => s.id === id);
    if (!studentToDelete) return;

    const hasRecords = records.some(r => r.student === studentToDelete.name);
    const hasPayments = (studentToDelete.paymentHistory && studentToDelete.paymentHistory.length > 0) || (studentToDelete.fee && Number(studentToDelete.fee) > 0);

    if (hasRecords || hasPayments) {
      window.alert("🚨 [삭제 불가] 결제 내역이나 수업 기록이 존재하는 회원은 재무/회계 장부 보존을 위해 영구 삭제할 수 없습니다.\n\n안전하게 '회원 수정(✏️)' 창 내부의 [수강 강제 종료] 버튼을 이용해 비활성화 처리해 주세요.");
      return;
    }

    if (window.confirm("이 회원은 결제 및 수업 내역이 없습니다.\n\n정말 [영구 삭제]하시겠습니까?")) { 
      setStudents(prev => prev.filter((s) => s.id !== id));
      setIsModalOpen(false); 
    } 
  };
  
  const handleRequestDeleteLesson = (id) => { setDeleteTargetId(id); setModalType('deleteLesson'); setIsModalOpen(true); };
  const handleConfirmDeleteLesson = () => { setLessonConfig(lessonConfig.filter((item) => item.id !== deleteTargetId)); setIsModalOpen(false); };
  const handleRequestDeletePayment = (id) => { setDeleteTargetId(id); setModalType('deletePayment'); setIsModalOpen(true); };
  const handleConfirmDeletePayment = () => { setPaymentConfig(paymentConfig.filter((item) => item.id !== deleteTargetId)); setIsModalOpen(false); };
  const handleSaveLesson = () => {
    if (!lessonForm.name) return;
    if (editingLessonId) setLessonConfig(lessonConfig.map((item) => item.id === editingLessonId ? { ...item, name: lessonForm.name, price: Number(lessonForm.price), sessions: Number(lessonForm.sessions) } : item));
    else setLessonConfig([...lessonConfig, { id: Date.now().toString(), name: lessonForm.name, price: Number(lessonForm.price), sessions: Number(lessonForm.sessions) }]);
    setLessonForm({ name: '', price: '', sessions: '' });
  };
  const handleSavePayment = () => {
    if (!paymentForm.name) return;
    if (editingPaymentId) setPaymentConfig(paymentConfig.map((item) => item.id === editingPaymentId ? { ...item, name: paymentForm.name, discountRate: Number(paymentForm.discountRate) } : item));
    else setPaymentConfig([...paymentConfig, { id: Date.now().toString(), name: paymentForm.name, discountRate: Number(paymentForm.discountRate) }]);
    setPaymentForm({ name: '', discountRate: '' });
  };
  const handlePrevWeek = () => setCurrentScheduleDate((prev) => formatDateString(addDays(new Date(prev), -7)));
  const handleNextWeek = () => setCurrentScheduleDate((prev) => formatDateString(addDays(new Date(prev), 7)));
  const handleTodayWeek = () => setCurrentScheduleDate(formatDateString(new Date()));
  const handleDashboardPrevDay = () => setDashboardDate((prev) => formatDateString(addDays(new Date(prev), -1)));
  const handleDashboardNextDay = () => setDashboardDate((prev) => formatDateString(addDays(new Date(prev), 1)));
  const handleDashboardToday = () => setDashboardDate(formatDateString(new Date()));
  const loadHtml2Canvas = () => {
    return new Promise((resolve, reject) => {
      if (window.html2canvas) return resolve(window.html2canvas);
      const script = document.createElement('script');
      script.src = 'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js';
      script.onload = () => resolve(window.html2canvas);
      script.onerror = reject; document.head.appendChild(script);
    });
  };
  
  const exportAsImage = async (targetRef, fileNamePrefix, suffix = '') => {
    if (!targetRef.current) return;
    try {
      const html2canvas = await loadHtml2Canvas();
      const canvas = await html2canvas(targetRef.current, { scale: 2, backgroundColor: '#ffffff', useCORS: true });
      const image = canvas.toDataURL('image/png');
      const link = document.createElement('a'); link.href = image;
      link.download = `${fileNamePrefix}_${formatDateString(new Date())}${suffix}.png`;
      link.click();
    } catch (error) { window.alert('이미지 저장 중 오류가 발생했습니다.'); }
  };

  const downloadScheduleImage = () => exportAsImage(printWeekFullRef, '주간스케줄_통합');
  const downloadTodayScheduleImage = () => exportAsImage(printTodayRef, '오늘의일정', '_A4');
  const downloadMemberListImage = () => exportAsImage(printMemberListRef, '회원현황');
  const downloadExcel = () => {
    const today = formatDateString(new Date());

    const allPayments = [];
    students.forEach(s => {
      if (s.paymentHistory && s.paymentHistory.length > 0) {
        s.paymentHistory.forEach(p => allPayments.push({ ...p, studentName: s.name, contact: s.contact, memo: s.memo || '' }));
      } else if (s.paymentDate && s.fee) {
        allPayments.push({ date: s.paymentDate, studentName: s.name, contact: s.contact, type: s.lessonType, method: s.paymentType, amount: s.fee, memo: s.memo || '' });
      }
    });
    const paymentRows = allPayments.map(p => {
      if (!p.date) return null;
      const [year, month] = p.date.split('-');
      const quarter = `${Math.ceil(Number(month) / 3)}분기`;
      return {
        '결제연도': `${year}년`,
        '결제분기': quarter,
        '결제월': `${month}월`,
        '실제결제일자': p.date,
        '회원명': p.studentName || '',
        '연락처': p.contact || '',
        '수강권명': p.type || '',
        '결제수단': p.method || '',
        '결제금액(매출)': Number(p.amount) || 0,
        '특이사항(메모)': p.memo || ''
      };
    }).filter(Boolean);
    
    const lessonRows = records.map(r => {
      if (!r.date) return null;
      const [year, month] = r.date.split('-');
      const quarter = `${Math.ceil(Number(month) / 3)}분기`;
      
      // ✨ 엑셀 다운로드 연락처 에러 방어망 추가
      const studentObj = students.find(s => s.name === r.student);
      const contact = studentObj ? studentObj.contact : '(삭제된 회원)';

      return {
        '수업연도': `${year}년`,
        '수업분기': quarter,
        '수업월': `${month}월`,
        '실제수업일자': r.date,
        '시간': r.time,
        '상태': r.status || '완료',
        '회원명': r.student || '',
        '연락처': contact,
        '담당코치': r.coach || '',
        '수강권명': r.type || '',
        '정산액(강사료)': Number(r.dailyPay) || 0
      };
    }).filter(Boolean);

    const wb = XLSX.utils.book_new();
    const wsPayment = XLSX.utils.json_to_sheet(paymentRows);
    const wsLesson = XLSX.utils.json_to_sheet(lessonRows);

    wsPayment['!cols'] = [{ wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 30 }, { wch: 15 }, { wch: 15 }, { wch: 40 }];
    wsLesson['!cols'] = [{ wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 15 }, { wch: 10 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 30 }, { wch: 15 }];

    XLSX.utils.book_append_sheet(wb, wsPayment, "결제회계_마스터");
    XLSX.utils.book_append_sheet(wb, wsLesson, "수업정산_마스터");

    XLSX.writeFile(wb, `PRONOW_통합정산데이터_${today}.xlsx`);
  };

  const handleFullSystemRestore = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = JSON.parse(event.target.result);
        if (data.records && data.coaches && data.students) {
          setRecords(data.records); setCoaches(data.coaches); setStudents(data.students);
          if (data.lessonConfig) setLessonConfig(data.lessonConfig);
          if (data.paymentConfig) setPaymentConfig(data.paymentConfig);
          if (data.courtsConfig) setCourtsConfig(data.courtsConfig);
          if (data.systemName) setSystemName(data.systemName);
          setModalType('restoreSuccess'); setIsModalOpen(true);
        } else { window.alert('올바른 백업 파일 포맷이 아닙니다.'); }
      } catch (err) { window.alert('파일을 읽는 중 오류가 발생했습니다.'); }
      if (fileInputRef.current) fileInputRef.current.value = '';
    };
    reader.readAsText(file);
  };

  const handleResetSystem = () => {
    if (window.confirm('⚠️ 경고: 모든 데이터가 초기 상태로 되돌아갑니다.\n이 작업은 복구할 수 없습니다.\n\n정말 초기화하시겠습니까?')) {
      setRecords(INITIAL_RECORDS);
      setCoaches(INITIAL_COACHES); setStudents(INITIAL_STUDENTS);
      setLessonConfig(INITIAL_LESSON_CONFIG); setPaymentConfig(INITIAL_PAYMENT_CONFIG); setCourtsConfig(INITIAL_COURTS);
      window.alert('시스템이 초기화되었습니다.');
    }
  };

  const handleModalConfirm = () => {
    switch (modalType) {
      case 'batchHoliday': return handleExecuteBatchHoliday();
      case 'logout': return handleConfirmLogout();
      case 'deleteMultiple': return confirmDeleteMultiple();
      case 'deleteStudent': return handleRequestDeleteStudent(deleteTargetId);
      case 'deleteCoach': return handleConfirmDeleteCoach();
      case 'deleteLesson': return handleConfirmDeleteLesson();
      case 'deletePayment': return handleConfirmDeletePayment();
      case 'coach':
      case 'student':
      case 'renewStudent':
      case 'addRecord':
      case 'editRecord':
        return handleSaveNewEntity();
      default:
        if (modalType?.startsWith('edit')) return handleSaveNewEntity();
        return setIsModalOpen(false);
    }
  };

  const MonthNavigator = ({ viewMonthValue, setViewMonthFn }) => {
    const changeMonth = (offset) => {
      const current = viewMonthValue || new Date().toISOString().slice(0, 7);
      const [year, month] = current.split('-').map(Number);
      const newDate = new Date(year, month - 1 + offset, 1);
      setViewMonthFn(`${newDate.getFullYear()}-${String(newDate.getMonth() + 1).padStart(2, '0')}`);
    };
    return (
      <div className="flex items-center bg-white rounded-2xl shadow-[0_2px_10px_rgba(0,0,0,0.03)] border border-gray-100 p-1">
        <button onClick={() => changeMonth(-1)} className="p-2 text-gray-400 hover:text-[#122B46] hover:bg-gray-50 rounded-xl transition-all" title="이전 달"><ChevronLeft size={18} /></button>
        <div className="relative flex items-center justify-center px-2 min-w-[125px] group cursor-pointer">
          <CalendarDays size={16} className="text-gray-400 mr-2 absolute left-1" />
          <span className="text-sm font-black text-gray-800 tracking-tight pl-5 group-hover:text-[#122B46] transition-colors">{viewMonthValue ? `${viewMonthValue.split('-')[0]}년 ${viewMonthValue.split('-')[1]}월` : ''}</span>
          <input type="month" value={viewMonthValue || ''} onChange={(e) => setViewMonthFn(e.target.value)} className="absolute inset-0 w-full h-full opacity-0 cursor-pointer" />
        </div>
        <button onClick={() => changeMonth(1)} className="p-2 text-gray-400 hover:text-[#122B46] hover:bg-gray-50 rounded-xl transition-all" title="다음 달"><ChevronRight size={18} /></button>
        <div className="w-px h-5 bg-gray-200 mx-1"></div>
        <button onClick={() => setViewMonthFn(`${new Date().getFullYear()}-${String(new Date().getMonth() + 1).padStart(2, '0')}`)} className="px-3 py-1.5 text-xs font-black text-gray-400 hover:text-[#122B46] hover:bg-gray-50 rounded-xl transition-all whitespace-nowrap">이번 달</button>
      </div>
    );
  };

  const renderStatistics = () => {
    let viewMonthSafe = new Date().toISOString().slice(0, 7);
    if (typeof viewMonth !== 'undefined' && viewMonth && typeof viewMonth === 'string') viewMonthSafe = viewMonth;
    const [yearStr, monthStr] = viewMonthSafe.split('-');
    const targetYear = yearStr; const targetMonthNum = Number(monthStr) || 1; const targetQuarter = Math.ceil(targetMonthNum / 3);
    
    let filteredRecords = [];
    let filteredPayments = [];
    let chartData = []; let chartTitle = '';
    try {
      const allPayments = [];
      students.forEach(s => {
        if (s.paymentHistory && s.paymentHistory.length > 0) {
          s.paymentHistory.forEach(p => {
            if (p.date) allPayments.push({ ...p, amount: Number(p.amount) || 0 });
          });
        } else if (s.paymentDate && s.fee) {
          allPayments.push({ date: s.paymentDate, amount: Number(s.fee) || 0 });
        }
      });

      if (statsMode === 'yearly') {
        filteredRecords = records.filter((r) => r && r.date && r.date.startsWith(targetYear) && r.status !== '우천취소');
        filteredPayments = allPayments.filter((p) => p.date && p.date.startsWith(targetYear));
        chartTitle = `${targetYear}년 연간 매출 추이`;
        chartData = Array.from({ length: 12 }, (_, i) => { 
          const mStr = String(i + 1).padStart(2, '0'); 
          return { label: `${i + 1}월`, revenue: filteredPayments.filter(p => p.date.startsWith(`${targetYear}-${mStr}`)).reduce((sum, p) => sum + p.amount, 0) }; 
        });
      } else if (statsMode === 'quarterly') {
        const startMonth = (targetQuarter - 1) * 3 + 1;
        const qMonths = [startMonth, startMonth + 1, startMonth + 2].map(m => String(m).padStart(2, '0'));
        filteredRecords = records.filter((r) => { if (!r || !r.date || r.status === '우천취소') return false; const [ry, rm] = r.date.split('-'); return ry === targetYear && qMonths.includes(rm); });
        filteredPayments = allPayments.filter((p) => { if (!p || !p.date) return false; const [py, pm] = p.date.split('-'); return py === targetYear && qMonths.includes(pm); });
        chartTitle = `${targetYear}년 ${targetQuarter}분기 매출 추이`;
        chartData = qMonths.map(mStr => ({ label: `${Number(mStr)}월`, revenue: filteredPayments.filter(p => p.date.startsWith(`${targetYear}-${mStr}`)).reduce((sum, p) => sum + p.amount, 0) }));
      } else {
        filteredRecords = records.filter((r) => r && r.date && String(r.date).startsWith(viewMonthSafe) && r.status !== '우천취소');
        filteredPayments = allPayments.filter((p) => p.date && p.date.startsWith(viewMonthSafe));
        chartTitle = `${viewMonthSafe} 월별 매출 추이`;
        const daysInMonth = new Date(Number(yearStr) || 2026, Number(monthStr) || 3, 0).getDate() || 31;
        chartData = Array.from({ length: daysInMonth }, (_, i) => ({ label: `${i + 1}일`, revenue: filteredPayments.filter((p) => p.date === `${viewMonthSafe}-${String(i + 1).padStart(2, '0')}`).reduce((sum, p) => sum + p.amount, 0) }));
      }
    } catch (e) { console.error("데이터 필터링 에러:", e); }

    const totalRevenue = filteredPayments.reduce((sum, p) => sum + p.amount, 0);
    const totalPayroll = filteredRecords.reduce((sum, r) => sum + (Number(r.dailyPay) || 0), 0);
    const totalClasses = filteredRecords.filter((r) => r.status === '완료').length;
    const activeMembers = new Set(filteredRecords.map((r) => r.student || '알수없음')).size;
    const lessonCounts = {};
    filteredRecords.forEach((r) => { lessonCounts[r.type || r.lessonType || '기타'] = (lessonCounts[r.type || r.lessonType || '기타'] || 0) + 1; });
    const lessonShare = Object.entries(lessonCounts).map(([name, count]) => ({ name, count, percent: ((count / (filteredRecords.length || 1)) * 100).toFixed(1) })).sort((a, b) => b.count - a.count);
    const coachStatsMap = {}; 
    coaches.forEach((c) => { if (c && c.name) coachStatsMap[c.name] = { name: c.name, count: 0, revenue: 0, payroll: 0 }; });
    filteredRecords.forEach((r) => { if (r.coach && coachStatsMap[r.coach]) { if (r.status === '완료') coachStatsMap[r.coach].count += 1; coachStatsMap[r.coach].revenue += Number(r.fee) || 0; coachStatsMap[r.coach].payroll += Number(r.dailyPay) || 0; } });

    return (
      <div className="space-y-6 animate-in fade-in duration-500">
     <div className="flex justify-end w-full mb-2">
          <div className="flex flex-wrap items-center gap-2">
            <button onClick={downloadExcel} className="flex items-center gap-1.5 px-5 py-2.5 bg-[#122B46] text-[#E2FF3D] text-sm font-black rounded-xl shadow-sm hover:scale-105 active:scale-95 transition-all"><Download size={16} /> <span className="hidden sm:inline">정산 데이터 다운로드</span></button>
            <div className="flex bg-white rounded-xl p-1.5 border border-gray-100 shadow-[0_2px_10px_rgba(0,0,0,0.03)] hidden sm:flex">
              {['yearly', 'quarterly', 'monthly'].map(m => (
                <button key={m} onClick={() => setStatsMode(m)} className={`px-3 py-1.5 text-xs font-bold rounded-xl transition-all ${statsMode === m ? 'text-[#122B46] bg-gray-50 shadow-sm' : 'text-gray-400 hover:bg-gray-50/50'}`}>{m === 'yearly' ? '연간' : m === 'quarterly' ? '분기' : '월별'}</button>
              ))}
            </div>
            <MonthNavigator viewMonthValue={viewMonthSafe} setViewMonthFn={setViewMonth} />
          </div>      
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50 relative overflow-hidden"><div className="absolute top-6 right-6 p-2 bg-blue-50 text-blue-500 rounded-full"><DollarSign size={16} /></div><span className="text-xs font-bold text-gray-400 mb-2 block uppercase tracking-wider">총 결제액 (매출)</span><span className="text-2xl font-black text-gray-900">{totalRevenue.toLocaleString()}원</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50 relative overflow-hidden"><div className="absolute top-6 right-6 p-2 bg-green-50 text-green-500 rounded-full"><TrendingUp size={16} /></div><span className="text-xs font-bold text-gray-400 mb-1 block uppercase tracking-wider">순수익 (Net Income)</span><span className="text-2xl font-black text-gray-900 block">{(totalRevenue - totalPayroll).toLocaleString()}원</span><span className="text-[10px] text-gray-400 font-medium">강사료 차감 후 수익</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50 relative overflow-hidden"><div className="absolute top-6 right-6 p-2 bg-purple-50 text-purple-500 rounded-full"><Layers size={16} /></div><span className="text-xs font-bold text-gray-400 mb-2 block">총 수업 횟수</span><span className="text-2xl font-black text-gray-900">{totalClasses}회</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50 relative overflow-hidden"><div className="absolute top-6 right-6 p-2 bg-orange-50 text-orange-500 rounded-full"><Users size={16} /></div><span className="text-xs font-bold text-gray-400 mb-2 block">활동 회원수</span><span className="text-2xl font-black text-gray-900">{activeMembers}명</span></div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="lg:col-span-2 bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50">
            <div className="flex items-center gap-2.5 mb-6"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><BarChart3 size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">{chartTitle}</h3></div>
            <div className="h-64 w-full">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={chartData} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                  <XAxis dataKey="label" tick={{ fontSize: 10, fill: '#94a3b8' }} axisLine={false} tickLine={false} interval={0} tickFormatter={(val) => statsMode === 'monthly' ? String(val).replace('일', '') : val} />
                  <YAxis tick={{ fontSize: 10, fill: '#94a3b8' }} axisLine={false} tickLine={false} tickFormatter={(v) => v === 0 ? '' : `${v/10000}만`} />
                  <Tooltip cursor={{ fill: '#f8fafc' }} contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 4px 20px rgba(0,0,0,0.08)', fontSize: '12px', fontWeight: 'bold' }} formatter={(value) => [`${Number(value).toLocaleString()}원`, '매출']} labelFormatter={(label) => statsMode === 'monthly' ? `${viewMonthSafe}-${String(label).replace('일', '').padStart(2, '0')}일` : label} />
                  <Bar dataKey="revenue" fill="#122B46" radius={[4, 4, 0, 0]} maxBarSize={40} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
          <div className="bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50">
            <div className="flex items-center gap-2.5 mb-6"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><PieChart size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">수강권 점유율</h3></div>
            <div className="space-y-5 mt-4">
              {lessonShare.length > 0 ? lessonShare.map((item, idx) => (
                <div key={item.name}><div className="flex justify-between text-xs font-bold text-gray-800 mb-1.5"><span>{item.name}</span><span>{item.percent}%</span></div><div className="w-full bg-gray-100 rounded-full h-2 overflow-hidden"><div className="h-2 rounded-full" style={{ width: `${item.percent}%`, backgroundColor: idx === 0 ? '#122B46' : idx === 1 ? '#475569' : '#94a3b8' }}></div></div></div>
              )) : <div className="text-center text-gray-400 text-sm font-bold py-10">데이터가 없습니다.</div>}
            </div>
          </div>
        </div>
        <div className="bg-white rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.02)] border border-gray-50 overflow-hidden">
          <div className="p-6 border-b border-gray-50 flex justify-between items-center">
            <div className="flex items-center gap-2.5">
              <div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><Users size={18} strokeWidth={2.5}/></div>
              <h3 className="text-lg font-black text-[#122B46] tracking-tight">코치별 상세 성과</h3>
            </div>
            <span className="text-[11px] font-bold text-gray-400 bg-gray-50 px-3 py-1.5 rounded-lg hidden sm:inline-block">리스트를 클릭하면 정산 상세 내역을 볼 수 있습니다.</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-sm text-left"><thead className="bg-gray-50/50 text-gray-400 font-bold text-[11px] tracking-wider"><tr><th className="p-5 font-bold">코치명</th><th className="p-5 font-bold text-center">진행 수업</th><th className="p-5 font-bold text-right">총 수업 기여</th><th className="p-5 font-bold text-right">지급 강사료</th><th className="p-5 font-bold text-right">회사 수익</th></tr></thead>
            <tbody className="divide-y divide-gray-50">
                {Object.values(coachStatsMap).map((c) => (
                  <tr 
                    key={c.name} 
                    onClick={() => setHistoryTarget({ type: 'coach', name: c.name })}
                    className="hover:bg-blue-50/40 cursor-pointer transition-colors group"
                    title={`${c.name} 코치의 상세 내역 보기`}
                  >
                    <td className="p-5 font-black text-gray-800 group-hover:text-[#122B46]">{c.name}</td>
                    <td className="p-5 text-center font-bold text-gray-600">{c.count}회</td>
                    <td className="p-5 text-right font-black text-[#122B46]">{c.revenue.toLocaleString()}원</td>
                    <td className="p-5 text-right font-medium text-gray-400 group-hover:text-blue-600 transition-colors">{c.payroll.toLocaleString()}원</td>
                    <td className="p-5 text-right font-black text-green-500">{(c.revenue - c.payroll).toLocaleString()}원</td>
                  </tr>
                ))}
              </tbody> 
            </table>
          </div>
        </div>
      </div>
    );
  };

  const renderDashboard = () => {
    const finalTodayList = todaySchedule;
    const summaryStats = { total: finalTodayList.length, pending: finalTodayList.filter((i) => i.status === '예정' || i.status === '수강예정').length, completed: finalTodayList.filter((i) => i.status === '완료').length, canceled: finalTodayList.filter((i) => ['우천취소', '개인결석', '휴강(보강필요)'].includes(i.status)).length };

    return (
      <div className="space-y-6 animate-in fade-in duration-500">
        
       {/* 🌟 1. 대시보드 컨트롤 영역 (제목 제거) */}
       <div className="flex justify-end mb-2">
          <div className="flex flex-wrap items-center gap-2">
            <MonthNavigator viewMonthValue={viewMonth} setViewMonthFn={setViewMonth} />
            <div className="bg-white px-2 py-1.5 rounded-2xl shadow-sm border border-gray-100 flex items-center">
              <BaseSelect value={viewWeek} onChange={(e) => setViewWeek(e.target.value)} className="px-2 border-none font-bold text-gray-600">
                <option value="all">전체 주</option>{[1, 2, 3, 4, 5, 6].map((w) => (<option key={w} value={w}>{w}주차</option>))}
              </BaseSelect>
            </div>
          </div>
        </div>

        {/* 🌟 2. 상단 4단 요약 카드 (이 라인과 하단 패널의 선이 완벽히 일치하게 됩니다) */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-6">
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-gray-50 flex flex-col items-center justify-center transition-all hover:shadow-md"><span className="text-[11px] font-bold text-gray-400 uppercase tracking-wider mb-2">총 일정</span><span className="text-3xl font-black text-[#122B46]">{summaryStats.total}</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-gray-50 flex flex-col items-center justify-center transition-all hover:shadow-md"><span className="text-[11px] font-bold text-gray-400 uppercase tracking-wider mb-2">진행 대기</span><span className="text-3xl font-black text-blue-500">{summaryStats.pending}</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-gray-50 flex flex-col items-center justify-center transition-all hover:shadow-md"><span className="text-[11px] font-bold text-gray-400 uppercase tracking-wider mb-2">완료됨</span><span className="text-3xl font-black text-green-500">{summaryStats.completed}</span></div>
          <div className="bg-white p-6 rounded-3xl shadow-sm border border-gray-50 flex flex-col items-center justify-center transition-all hover:shadow-md"><span className="text-[11px] font-bold text-gray-400 uppercase tracking-wider mb-2">취소/휴강</span><span className="text-3xl font-black text-red-500">{summaryStats.canceled}</span></div>
        </div>

        {/* 🌟 3. 좌우 분할 패널 (lg:grid-cols-4를 적용하여 1:3의 완벽한 오와열 정렬 달성) */}
        <div className="grid grid-cols-1 lg:grid-cols-4 gap-6 items-start">
          
          {/* [좌측 25%]: 오늘의 일정 (컴팩트하고 세련된 UI로 압축) */}
          <div className="lg:col-span-1 flex flex-col h-full">
            <Card ref={todayScheduleRef} className="flex-1 flex flex-col h-full shadow-sm border border-gray-100 overflow-hidden">
              <CardHeader className="pb-4 border-b border-gray-50 flex flex-col gap-3 px-5 pt-5 bg-white">
                <div className="flex justify-between items-center w-full">
                <div className="flex items-center gap-2.5">
  <div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><CalendarDays size={18} strokeWidth={2.5}/></div>
  <h3 className="text-lg font-black text-[#122B46] tracking-tight">오늘의 일정</h3>
</div>
                  <div className="flex items-center gap-1.5">
                    {userRole === 'admin' && <button type="button" onClick={handleOpenBatchHolidayModal} className="p-2 bg-red-50 text-red-500 hover:bg-red-100 rounded-lg transition-colors" title="일괄 휴강 처리"><CalendarOff size={14} /></button>}
                    <button onClick={downloadTodayScheduleImage} className="p-2 bg-gray-50 text-gray-500 hover:bg-[#122B46] hover:text-[#E2FF3D] rounded-lg transition-colors" title="일정 캡처"><Camera size={14} /></button>
                  </div>
                </div>
                <div className="flex items-center justify-between bg-gray-50/80 rounded-xl p-1 border border-gray-100 w-full shadow-inner">
                  <button onClick={handleDashboardPrevDay} className="p-1.5 text-gray-400 hover:text-gray-800 hover:bg-white rounded-lg transition"><ChevronLeft size={14} strokeWidth={3} /></button>
                  <span className="text-[11px] font-black text-[#122B46] tracking-tight">{dashboardDate.slice(5).replace('-', '.')} ({DAYS_OF_WEEK[new Date(dashboardDate).getDay() === 0 ? 6 : new Date(dashboardDate).getDay() - 1]})</span>
                  <button onClick={handleDashboardNextDay} className="p-1.5 text-gray-400 hover:text-gray-800 hover:bg-white rounded-lg transition"><ChevronRight size={14} strokeWidth={3} /></button>
                  <button onClick={handleDashboardToday} className="text-[9px] font-black px-2 py-1 bg-white border border-gray-200 text-gray-600 rounded-md shadow-sm ml-1 hover:text-[#122B46]">오늘</button>
                </div>
                {userRole === 'admin' && (
                  <div className="relative w-full">
                    <BaseSelect value={dashboardCoachFilter} onChange={(e) => setDashboardCoachFilter(e.target.value)} className="appearance-none bg-white border border-gray-200 text-gray-700 text-xs font-bold py-2.5 pl-3 pr-8 rounded-xl w-full shadow-sm">
                      <option value="">전체 코치 보기</option>
                      {coaches.map((c) => (<option key={c.id} value={c.name}>{c.name} 코치</option>))}
                    </BaseSelect>
                    <ChevronDown size={14} className="absolute right-3 top-1/2 -translate-y-1/2 text-gray-400 pointer-events-none" />
                  </div>
                )}
              </CardHeader>
              
              <CardContent className="pt-0 px-0 flex-1 overflow-y-auto custom-scrollbar h-[550px] bg-white">
                {finalTodayList.length > 0 ? (
                  <div className="divide-y divide-gray-50">
                    {finalTodayList.map((item) => {
                      const isPlan = item.isPlan; const statusCfg = STATUS_CONFIG[item.status] || { color: 'bg-gray-100 text-gray-500', icon: <Clock size={12} /> };
                      return (
                        <div key={item.id} onClick={() => isPlan ? handleAddFromPlan(item.originStudent, dashboardDate, item.time) : handleRequestEditRecord(item)} className={`flex items-center gap-3 px-4 py-3.5 transition-all cursor-pointer group ${isPlan ? 'bg-gray-50/30 hover:bg-gray-50 border-b border-gray-100/50 border-dashed' : 'hover:bg-blue-50/40'}`}>
                          <div className={`font-black text-xs w-11 text-center bg-gray-50/80 py-2 rounded-lg border border-gray-100 ${isPlan ? 'text-gray-400' : 'text-[#122B46] shadow-sm'}`}>{item.time}</div>
                          <div className="flex-1 min-w-0">
                            <div className="flex items-center gap-1 mb-0.5"><span className={`font-black text-sm truncate ${isPlan ? 'text-gray-500' : 'text-gray-900'}`}>{item.student}</span>{isPlan && <span className="text-[8px] font-black bg-gray-200 text-gray-500 px-1 py-0.5 rounded">예정</span>}</div>
                            <div className="text-[10px] font-bold text-gray-400 flex items-center gap-1 truncate"><span className={`${isPlan ? 'opacity-60' : 'text-gray-500'}`}>{item.coach}</span><span className="w-0.5 h-0.5 rounded-full bg-gray-300"></span><span className={`${!item.court || item.court === '미정' ? 'text-orange-400' : ''} truncate`}>{item.court || '미정'}</span></div>
                          </div>
                          <div className="shrink-0 flex items-center">
                            {!isPlan && <span className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[9px] font-black shadow-sm border border-white ${statusCfg.color}`}>{statusCfg.icon}</span>}
                            {isPlan && <button className="px-2.5 py-1.5 bg-[#122B46] text-[#E2FF3D] text-[9px] font-black rounded-lg shadow-sm opacity-0 group-hover:opacity-100 transition-all border border-[#0a1a2b]">등록</button>}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                ) : <div className="text-center py-16 text-gray-400 font-bold bg-gray-50/30 h-full flex flex-col items-center justify-center gap-2"><CalendarX size={24} className="text-gray-300" /> <span className="text-xs">예정된 레슨이 없습니다.</span></div>}
                
                <div className="p-3 mx-4 my-4 bg-gray-50/80 rounded-xl border border-dashed border-gray-300 flex justify-center hover:bg-[#122B46] hover:border-[#122B46] group transition-all cursor-pointer" onClick={() => { setNewDate(dashboardDate); setInputTime(''); openAddModal('addRecord'); }}>
                  <button className="text-[11px] font-black text-gray-500 group-hover:text-[#E2FF3D] flex items-center gap-1.5 transition-colors"><Plus size={14} /> 추가 일정 등록</button>
                </div>
              </CardContent>
            </Card>
          </div>

{/* [우측 75%]: 주간 시간표 (노트북 화면 최적화 및 가로스크롤 방지) */}
<div className="lg:col-span-3 flex flex-col h-full">
            <Card ref={scheduleRef} className="flex-1 shadow-sm border border-gray-100 overflow-hidden flex flex-col h-full lg:mt-0 mt-4">
              <CardHeader className="pb-4 border-b border-gray-50 flex flex-col gap-4 px-5 pt-5 bg-white z-10">
                <div className="flex justify-between items-center w-full">
                  <div className="flex items-center gap-2.5">
                    <div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><LayoutGrid size={18} strokeWidth={2.5}/></div>
                    <h3 className="text-lg font-black text-[#122B46] tracking-tight">주간 시간표</h3>
                  </div>
                  <div className="flex items-center gap-2 w-auto">
                    {userRole === 'admin' ? (
                      <BaseSelect value={scheduleSelectedCoach} onChange={(e) => setScheduleSelectedCoach(e.target.value)} className="px-3 py-2 bg-white border border-gray-200 rounded-xl shadow-sm text-xs font-bold text-gray-700">
                        <option value="">전체 코치 보기</option>{coaches.map((c) => (<option key={c.id} value={c.name}>{c.name}</option>))}
                      </BaseSelect>
                    ) : <span className="px-4 py-2 bg-white border border-gray-200 rounded-xl text-xs font-black text-[#122B46] shadow-sm text-center">{loggedCoach} 코치</span>}
                    <button onClick={downloadScheduleImage} className="p-2.5 text-gray-400 hover:text-[#122B46] hover:bg-gray-50 rounded-xl transition-all border border-gray-200 shadow-sm shrink-0" title="주간 시간표 캡처">
                      <Camera size={16} />
                    </button>
                  </div>
                </div>
                
                <div className="flex justify-center items-center">
                  <div className="flex items-center gap-1.5 bg-gray-50/80 rounded-xl p-1.5 shadow-sm border border-gray-100/50">
                    <button onClick={handlePrevWeek} className="p-1.5 text-gray-400 hover:text-gray-800 hover:bg-white rounded-lg transition shadow-sm border border-transparent hover:border-gray-200"><ChevronLeft size={16} strokeWidth={3} /></button>
                    <div className="relative px-4 text-sm font-black text-[#122B46] tracking-tight text-center min-w-[140px]">
                      {formatDisplayDate(getMonday(currentScheduleDate))} - {formatDisplayDate(addDays(getMonday(currentScheduleDate), 6))}
                      <input type="date" value={currentScheduleDate} onChange={(e) => setCurrentScheduleDate(e.target.value)} className="absolute inset-0 w-full h-full opacity-0 cursor-pointer" />
                    </div>
                    <button onClick={handleNextWeek} className="p-1.5 text-gray-400 hover:text-gray-800 hover:bg-white rounded-lg transition shadow-sm border border-transparent hover:border-gray-200"><ChevronRight size={16} strokeWidth={3} /></button>
                    <div className="w-px h-4 bg-gray-200 mx-1"></div>
                    <button onClick={handleTodayWeek} className="px-2.5 py-1 text-[10px] font-black text-gray-500 bg-white border border-gray-200 rounded-lg hover:bg-gray-50 hover:text-[#122B46] transition shadow-sm">이번주</button>
                  </div>
                </div>
              </CardHeader>
              
              {/* ✨ 킬러 수정: overflow-x-auto를 추가하여 페이지 전체에 가로스크롤이 생기는 노트북 이슈 완벽 해결 */}
              <CardContent className="p-0 overflow-hidden flex-1 relative bg-gray-50/30">
                <div className="h-[550px] overflow-y-auto overflow-x-auto relative custom-scrollbar">
                  {/* ✨ min-w-[800px] 제거 후 화면 유연성에 맡김 */}
                  <div className="min-w-[600px] w-full">
                    <div className="flex bg-white text-gray-500 font-black uppercase text-[10px] tracking-widest border-b-2 border-gray-100 sticky top-0 z-10 shadow-sm">
                      <div className="w-14 p-2 text-center bg-gray-100/50 flex items-center justify-center border-r border-gray-100">시간</div>
                      {DAYS_OF_WEEK.map((day, index) => {
                        const date = addDays(getMonday(currentScheduleDate), index);
                        const dateStr = formatDateString(date); const isSelected = dashboardDate === dateStr;
                        return (
                          <div key={day} onClick={() => setDashboardDate(dateStr)} className={`flex-1 p-2 text-center flex flex-col items-center justify-center border-r border-gray-100/80 cursor-pointer hover:bg-blue-50/50 transition-colors ${isSelected ? 'bg-[#122B46] text-[#E2FF3D] hover:bg-[#0a1a2b]' : 'bg-white'}`} title="해당 날짜 보기">
                            <span className={`text-[12px] ${isSelected ? 'font-black' : 'font-bold'}`}>{day}</span>
                            <span className={`text-[9px] mt-0.5 ${isSelected ? 'opacity-100 font-bold text-white' : 'font-medium opacity-60'}`}>{date.getMonth() + 1}.{date.getDate()}</span>
                          </div>
                        );
                      })}
                    </div>
                    {TIME_SLOTS.map((time) => (
                      <div key={time} className="flex border-b border-gray-100/80 group hover:bg-white transition-colors bg-gray-50/20">
                        <div className="w-14 p-2 text-[9px] font-black text-center text-gray-400 flex items-center justify-center bg-gray-50/80 border-r border-gray-100/80">{time}</div>
                        {DAYS_OF_WEEK.map((day, dayIndex) => {
                          const targetDate = addDays(getMonday(currentScheduleDate), dayIndex); const dateStr = formatDateString(targetDate);
                          const dayRecords = records.filter((r) => r.date === dateStr);
                          const planStudents = students.filter((s) => { if (s.isActive === false) return false; if (scheduleSelectedCoach && s.assignedCoach !== scheduleSelectedCoach) return false; if (!s.lessonDays?.includes(day)) return false; return (s.lessonTimes?.[day] || s.lessonTime) === time; });
                          const activePlanStudents = planStudents.filter((s) => { 
                            const startDate = s.startDate || s.paymentDate;
                            if (dateStr < startDate) return false;
                            const lesson = lessonConfig.find((l) => l.name === s.lessonType);
                            return dateStr <= getProjectedEndDate(startDate, s.lessonDays, lesson ? lesson.sessions : 0); 
                          });
                          const recordStudents = dayRecords.filter((r) => r.time === time && (!scheduleSelectedCoach || r.coach === scheduleSelectedCoach));
                          return (
                            <div key={`${day}-${time}`} onClick={() => handleAddFromSchedule(dateStr, time)} className="flex-1 p-1 border-r border-gray-100/80 min-h-[50px] relative group/cell cursor-pointer hover:bg-blue-50/40 transition-all">
                              <div className="absolute inset-0 flex items-center justify-center opacity-0 group-hover/cell:opacity-100 pointer-events-none"><Plus size={14} className="text-[#122B46]/30" /></div>
                              {recordStudents.map((r) => {
                                const statusCfg = STATUS_CONFIG[r.status || '완료'];
                                return (
                                  <div key={`rec-${r.id}`} onClick={(e) => { e.stopPropagation(); handleRequestEditRecord(r); }} className={`text-[9px] sm:text-[10px] p-1.5 rounded-lg mb-1 border shadow-sm cursor-pointer hover:scale-[1.03] hover:shadow-md transition-transform ${statusCfg?.color}`}>
                                    <div className="flex justify-between items-center mb-0.5"><span className="font-black truncate max-w-[75%] text-gray-800">{r.student}</span>{statusCfg?.icon}</div>
                                    <div className="text-[8px] font-bold opacity-80 truncate">{!scheduleSelectedCoach ? r.coach : r.court}</div>
                                  </div>
                                );
                              })}
                              {activePlanStudents.map((s) => {
                                if (dayRecords.some((r) => r.student === s.name)) return null;
                                const coachName = s.assignedCoach || s.coach; const style = getCoachStyle(coachName, coaches);
                                return (
                                  <div key={`plan-${s.id}`} onClick={(e) => { e.stopPropagation(); handleAddFromPlan(s, dateStr, time); }} className={`text-[9px] sm:text-[10px] p-1.5 rounded-lg mb-1 border shadow-sm cursor-pointer hover:scale-[1.03] hover:shadow-md transition-transform ${style.bg} ${style.border}`}>
                                    <div className={`font-black truncate ${style.text}`}>{s.name}</div>
                                    <div className="text-[8px] text-gray-500 mt-0.5 font-bold opacity-80 truncate">{!scheduleSelectedCoach ? coachName : '예정'}</div>
                                  </div>
                                );
                              })}
                            </div>
                          );
                        })}
                      </div>
                    ))}
                  </div>
                </div>
              </CardContent>
            </Card>
          </div>
        </div>

        {/* 🌟 4. 하단 월간 내역 (가로 100% 꽉 차게 배치) */}
        <Card className="shadow-sm border border-gray-100">
          <CardHeader className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-4 pb-4 border-b border-gray-50">
            <div className="flex items-center gap-3">
            <div className="flex items-center gap-2.5">
  <div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><ListIcon size={18} strokeWidth={2.5}/></div>
  <h3 className="text-lg font-black text-[#122B46] tracking-tight">{viewMonth}월 전체 내역</h3>
</div>
              {selectedRecordIds.length > 0 ? (
                <button onClick={handleDeleteSelected} className="px-3 py-1.5 bg-red-50 text-red-600 rounded-lg text-[11px] font-bold hover:bg-red-100 transition-all flex items-center gap-1"><Trash2 size={12} /> {selectedRecordIds.length}개 삭제</button>
              ) : <span className="text-[10px] font-bold text-gray-400 bg-gray-50 px-2 py-1 rounded-md">총 {processedDashboardRecords.length}건 (예정 포함)</span>}
            </div>
            <div className="flex gap-2 w-full sm:w-auto">
              <div className="relative flex-1 min-w-[140px] group">
                <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-gray-400 pointer-events-none group-focus-within:text-[#122B46]" />
                <input type="text" placeholder="검색..." value={dashboardSearch} onChange={(e) => setDashboardSearch(e.target.value)} className="w-full pl-9 pr-3 py-2 bg-gray-50 border border-gray-200 rounded-xl focus:outline-none focus:ring-1 focus:ring-[#122B46] focus:bg-white transition-all text-xs font-bold text-gray-800 shadow-inner" />
              </div>
              <BaseSelect className="px-3 py-2 bg-gray-50 border-gray-200 rounded-xl focus:bg-white text-xs w-28" value={dashboardSort} onChange={(e) => setDashboardSort(e.target.value)}>
                <option value="latest">최신순</option><option value="oldest">과거순</option><option value="student">회원명순</option>
              </BaseSelect>
            </div>
          </CardHeader>
          <CardContent className="overflow-x-auto p-0">
            {processedDashboardRecords.length > 0 ? (
              <table className="w-full text-sm text-left">
                <thead className="bg-gray-50/80 text-gray-500 font-black uppercase text-[10px] tracking-wider border-b border-gray-100">
                  <tr><th className="p-3 w-10 text-center"><input type="checkbox" checked={selectedRecordIds.length === processedDashboardRecords.length} onChange={handleToggleSelectAll} className="w-3.5 h-3.5 rounded text-[#122B46] border-gray-300" /></th><th className="p-3">날짜/시간</th><th className="p-3">상태</th><th className="p-3">코트</th><th className="p-3">회원명/코치</th><th className="p-3">수강권</th>{userRole === 'admin' && <th className="p-3 text-right">수업료</th>}</tr>
                </thead>
                <tbody className="divide-y divide-gray-50">
                  {processedDashboardRecords.map((record) => {
                    const isChecked = selectedRecordIds.includes(record.id); const statusCfg = STATUS_CONFIG[record.status || '완료']; const isPlan = record.isPlan;
                    return (
                      <tr key={record.id} onClick={() => isPlan ? handleAddFromPlan(record.originStudent, record.date, record.time) : handleRequestEditRecord(record)} className={`transition-colors cursor-pointer text-xs ${isPlan ? 'bg-gray-50/30 hover:bg-gray-50' : isChecked ? 'bg-blue-50/30' : 'hover:bg-blue-50/20'}`}>
                        <td className="p-3 text-center" onClick={(e) => e.stopPropagation()}>{!isPlan && <input type="checkbox" checked={isChecked} onChange={() => handleToggleSelectRecord(record.id)} className="w-3.5 h-3.5 rounded text-[#122B46] border-gray-300" />}</td>
                        <td className="p-3"><div className={`font-black ${isPlan ? 'text-gray-400' : 'text-gray-800'}`}>{record.date.slice(5)}</div><div className={`text-[10px] font-bold ${isPlan ? 'text-gray-300' : 'text-gray-400'}`}>{record.time}</div></td>
                        <td className="p-3"><span className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10px] font-black ${statusCfg?.color}`}>{statusCfg?.icon} {record.status || '완료'}</span></td>
                        <td className="p-3 font-bold text-gray-500">{record.court || '-'}</td>
                        <td className="p-3"><div className={`font-black text-sm ${isPlan ? 'text-gray-500' : 'text-gray-900'}`}>{record.student}</div><div className="text-[10px] font-bold text-gray-400">{record.coach} 코치</div></td>
                        <td className="p-3 text-gray-500 font-bold">{record.type}</td>
                        {userRole === 'admin' && <td className="p-3 text-right font-black text-[#122B46]">{isPlan || record.status === '우천취소' ? '-' : `${Math.round(Number(record.fee || 0)).toLocaleString()}원`}</td>}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            ) : <div className="text-center py-12 text-gray-400 font-bold bg-gray-50/30">해당 기간의 레슨 기록이 없습니다.</div>}
          </CardContent>
        </Card>
      </div>
    );
  };

  const renderStudents = () => {
    let displayStudents = [...processedStudents];
    if (userRole === 'coach') displayStudents = displayStudents.filter((s) => s.assignedCoach === loggedCoach);
    return (
      <div className="space-y-6 animate-in fade-in duration-500">
        
{/* 🌟 1. 상단 액션 버튼 영역 (제목 제거) */}
<div className="flex justify-end w-full mb-2">
          <button onClick={() => { setNewStudentForm({ names: [''], contact: '', gender: '', age: '', residence: '', lessonType: '', paymentType: '', fee: '', paymentDate: new Date().toISOString().split('T')[0], startDate: new Date().toISOString().split('T')[0], lessonDays: [], lessonTimes: {}, lessonTime: '', assignedCoach: '', memo: '', paymentHistory: [], standbyTicket: null, unpaidBalance: 0, isActive: true }); setEditingEntityId(null); setStudentModalTab('info'); setModalType('student'); setIsModalOpen(true); }} className="flex items-center justify-center gap-2 bg-[#122B46] text-[#E2FF3D] px-5 py-2.5 rounded-xl text-sm font-black shadow-lg hover:bg-[#1a3a5f] transition-all transform hover:scale-105 active:scale-95 w-full sm:w-auto">
  <Plus size={18} strokeWidth={3} /> 신규 회원 등록
          </button>
        </div>

        <Card>
          <CardHeader>
            {/* 🌟 2. 필터 버튼과 검색창만 남은 하얀 박스 헤더 */}
            <div className="flex flex-col lg:flex-row justify-between gap-4 border-b border-gray-50 pb-6">
              <div className="flex flex-wrap gap-2">
                {['all', 'expiring', 'unpaid', 'inactive'].map((status) => (
                  <button key={status} onClick={() => setStudentFilterStatus(status)} className={`px-5 py-2.5 rounded-xl text-sm font-bold transition-all duration-300 shadow-sm ${studentFilterStatus === status ? 'bg-[#122B46] text-[#E2FF3D] border-transparent transform scale-105' : 'bg-white text-gray-500 border border-gray-200 hover:bg-gray-50 hover:text-gray-800'}`}>
                    {status === 'all' && '진행중 회원'}{status === 'expiring' && '⚠️ 재결제 임박'}{status === 'unpaid' && '🚨 미납 회원'}{status === 'inactive' && '🔒 종료/환불'}
                  </button>
                ))}
              </div>
               <div className="flex flex-col sm:flex-row gap-3 w-full lg:w-auto">
                <div className="relative flex-1 sm:min-w-[250px] group">
                  <Search size={16} className="absolute left-4 top-1/2 -translate-y-1/2 text-gray-400 pointer-events-none transition-colors group-focus-within:text-[#122B46]" />
                  <input type="text" placeholder="이름, 연락처, 코치 검색" value={studentSearch} onChange={(e) => setStudentSearch(e.target.value)} className="w-full pl-11 pr-4 py-2.5 bg-white border border-gray-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#122B46]/20 focus:border-[#122B46] transition-all text-sm font-bold text-gray-800 shadow-sm" />
                </div>
                <div className="w-full sm:w-36 shrink-0">
                  <BaseSelect value={studentSort} onChange={(e) => setStudentSort(e.target.value)} className="px-4 py-2.5 border border-gray-200 rounded-xl h-full">
                    <option value="name">이름순</option><option value="latest">최신등록순</option>
                  </BaseSelect>
                </div>
              </div>
            </div>
          </CardHeader>
          <CardContent className="pt-6 md:pt-8 bg-gray-50/30">
            <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-6 mb-8">
              {displayStudents.map((student) => {
                const sessionInfo = getStudentSessionInfo(student);
                const lastPayment = student.paymentHistory && student.paymentHistory.length > 0 ? student.paymentHistory[0].date : student.paymentDate;
                const isUnpaid = student.paymentType === '미납' || (student.paymentHistory && student.paymentHistory[0]?.method === '미납');
                const progressPercent = sessionInfo.allowed > 0 ? (sessionInfo.used / sessionInfo.allowed) * 100 : 0;
                return (
                  <div key={student.id} className={`bg-white p-6 rounded-3xl shadow-[0_2px_15px_rgba(0,0,0,0.03)] border transition-all group relative ${isUnpaid ? 'border-red-200 shadow-red-50' : 'border-gray-100/50 hover:shadow-[0_8px_30px_rgba(0,0,0,0.06)]'}`}>
                    {student.isActive === false && <div className="absolute top-0 right-0 bg-gray-500 text-white text-[10px] font-black px-4 py-2 rounded-bl-2xl rounded-tr-2xl shadow-sm flex items-center gap-1"><Lock size={12} /> 수강 종료</div>}
                    {student.isActive !== false && sessionInfo.isExpiring && <div className="absolute top-0 right-0 bg-red-500 text-white text-[10px] font-black px-4 py-2 rounded-bl-2xl rounded-tr-2xl shadow-sm flex items-center gap-1"><AlertTriangle size={12} /> 재결제 임박</div>}
                    {student.isActive !== false && isUnpaid && <div className="absolute bottom-4 right-4 bg-red-100 text-red-600 text-[10px] font-black px-3 py-1 rounded-full shadow-sm flex items-center gap-1"><AlertOctagon size={12} /> 미납</div>}
                    
                    <div className="flex justify-between items-start mb-4">
                      <div className="cursor-pointer group/title" onClick={() => setHistoryTarget({ type: 'student', name: student.name })}>
                        <h4 className={`font-black text-xl transition-colors ${student.isActive === false ? 'text-gray-400' : 'text-gray-900 group-hover/title:text-[#122B46]'}`}>{student.name} 회원</h4>
                        <a href={`tel:${student.contact}`} onClick={(e) => e.stopPropagation()} className="text-xs font-bold text-gray-400 mt-1 hover:text-blue-500 flex items-center gap-1 transition-colors"><Phone size={10} /> {student.contact}</a>
                      </div>
                      {userRole === 'admin' && (
                        <div className="flex gap-1.5 opacity-0 group-hover:opacity-100 transition-opacity">
                          {student.isActive !== false && <button onClick={() => handleRequestRenewStudent(student)} className="text-gray-400 hover:text-green-500 p-2 rounded-xl hover:bg-green-50 transition-colors" title="재수강 갱신"><RefreshCw size={14} /></button>}
                          <button onClick={() => handleRequestEditStudent(student)} className="text-gray-400 hover:text-[#122B46] p-2 rounded-xl hover:bg-gray-50 transition-colors" title="정보 수정"><Pencil size={14} /></button>
                          <button onClick={(e) => { e.stopPropagation(); handleRequestDeleteStudent(student.id); }} className="text-gray-400 hover:text-red-500 p-2 rounded-xl hover:bg-red-50 transition-colors" title="삭제"><Trash2 size={14} /></button>                          
                        </div>
                      )}
                    </div>
                    <div className="space-y-3 mt-4">
                      <div className={`flex items-center gap-2.5 text-sm font-medium p-2.5 rounded-xl ${student.isActive === false ? 'bg-gray-100/50 text-gray-400' : 'bg-gray-50/80 text-gray-500'}`}>
                        <Calendar size={16} className={student.isActive === false ? 'text-gray-300' : 'text-gray-400'} />
                        {student.lessonDays?.length > 0 ? student.lessonDays.map((d) => `${d}(${student.lessonTimes?.[d] || student.lessonTime || '시간미정'})`).join(', ') : '요일/시간 미정'}
                      </div>
                      {student.isActive !== false && sessionInfo.allowed > 0 && (
                        <div className="py-1">
                          <div className="flex justify-between text-[10px] font-bold text-gray-500 mb-1"><span>수강 진행률</span><span className={sessionInfo.isExpiring ? 'text-red-500' : 'text-[#122B46]'}>{Math.round(progressPercent)}% ({sessionInfo.used}/{sessionInfo.allowed})</span></div>
                          <div className="w-full bg-gray-100 rounded-full h-1.5 overflow-hidden"><div className={`h-1.5 rounded-full transition-all duration-500 ${sessionInfo.isExpiring ? 'bg-red-400' : 'bg-[#122B46]'}`} style={{ width: `${Math.min(progressPercent, 100)}%` }}></div></div>
                        </div>
                      )}
                      {student.isActive !== false && student.standbyTicket && (
                        <div className="mt-2 bg-[#E2FF3D]/20 border border-[#E2FF3D]/50 rounded-xl p-3 flex justify-between items-center shadow-sm">
                          <div><p className="text-[11px] font-black text-[#122B46]">🎟️ 대기 수강권 있음</p><p className="text-[10px] font-bold text-gray-500 mt-0.5">받을 잔금: {student.unpaidBalance > 0 ? <span className="text-red-500 font-black">{student.unpaidBalance.toLocaleString()}원</span> : '없음'}</p></div>
                          <button onClick={(e) => { e.stopPropagation(); handleActivateStandbyTicket(student); }} className="px-3 py-2 bg-[#122B46] text-[#E2FF3D] text-[10px] font-black rounded-lg shadow-md hover:scale-105 active:scale-95 transition-all">개시하기</button>
                        </div>
                      )}
                      {student.memo && (
                        <div className={`mt-2 mb-3 p-3 border rounded-xl shadow-sm ${student.isActive === false ? 'bg-gray-50 border-gray-200' : 'bg-yellow-50/80 border-yellow-200'}`}><p className={`text-[10px] font-black mb-1 ${student.isActive === false ? 'text-gray-500' : 'text-yellow-600'}`}>📝 참고 메모</p><p className={`text-xs font-bold whitespace-pre-wrap leading-relaxed ${student.isActive === false ? 'text-gray-400' : 'text-gray-700'}`}>{student.memo}</p></div>
                      )}
                      <div className="flex justify-between items-center text-sm font-bold pt-2 border-t border-gray-50">
                        <span className={`flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs ${student.isActive === false ? 'bg-gray-100 text-gray-400' : 'bg-blue-50/50 text-[#122B46]'}`}><User size={12} /> {student.assignedCoach || '미배정'}</span>
                        <div className="flex flex-col items-end gap-1">{lastPayment && <span className="text-[10px] text-gray-400 mt-0.5"><CreditCard size={10} className="inline mr-1 mb-0.5" /> {lastPayment}</span>}</div>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </CardContent>
        </Card>
      </div>
    );
  };
  

  const renderSettings = () => (
    <div className="space-y-6 animate-in fade-in duration-500">

      {/* ==========================================
          🌟 상단: 아카데미 운영 마스터 설정 (자주 쓰는 기능)
      ========================================== */}
      <div className="pt-2">
      <div className="flex items-center gap-3 mb-6">
          <div className="w-1.5 h-4 bg-[#122B46] rounded-full opacity-80"></div>
          <h3 className="text-sm font-black text-[#122B46] tracking-wider">운영 마스터 설정</h3>
          <div className="flex-1 h-px bg-gray-200"></div>
        </div>
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-8 mb-8">
          {/* 1. 코치진 정보 관리 */}
          <Card className="lg:col-span-2 flex flex-col h-full border border-gray-100 shadow-sm">
            <CardHeader className="pb-4 border-b border-gray-50/50 flex justify-between items-center"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><Users size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">코치진 정보 관리</h3></div></CardHeader>
            <CardContent className="pt-6 flex-1 flex flex-col">
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-5 mb-6">
                {processedCoachList.map((coach) => (
                  <div key={coach.id} className="p-6 bg-white border border-gray-100/80 rounded-3xl shadow-sm hover:shadow-md transition-all group flex flex-col justify-between">
                    <div>
                      <div className="flex justify-between items-start mb-4">
                        <h4 className="font-black text-lg text-gray-900">{coach.name} 코치</h4>
                        <div className="flex gap-1.5 opacity-0 group-hover:opacity-100 transition-opacity">
                          <button onClick={() => handleRequestEditCoach(coach)} className="text-gray-400 hover:text-[#122B46] p-2 rounded-xl hover:bg-gray-50"><Pencil size={14} /></button>
                          <button onClick={() => handleRequestDeleteCoach(coach.id)} className="text-gray-400 hover:text-red-500 p-2 rounded-xl hover:bg-red-50"><Trash2 size={14} /></button>
                        </div>
                      </div>
                      <div className="space-y-2 mt-2">
                        <div className="flex items-center gap-3 text-xs text-gray-600 font-medium"><Phone size={14} className="text-gray-300" /> {formatPhoneNumber(coach.contact) || '연락처 없음'}</div>
                        <div className="flex items-center gap-3 text-xs text-gray-600 font-medium"><CreditCard size={14} className="text-gray-300" /> {coach.account || '계좌 정보 없음'}</div>
                      </div>
                    </div>
                    <div className="flex items-center gap-2 text-xs font-black mt-5 pt-4 border-t border-gray-50" style={{ color: THEME.navy }}><Activity size={14} className="text-gray-300" /> 정산 비율: {coach.dailyPayRate || 40}%</div>
                  </div>
                ))}
              </div>
              <button onClick={() => openAddModal('coach')} className="w-full py-4 text-[#122B46] rounded-xl text-sm font-black transition-all shadow-sm hover:shadow-md flex justify-center items-center gap-2 mt-auto" style={{ backgroundColor: THEME.accent }}><Plus size={18} /> 신규 코치 등록</button>
            </CardContent>
          </Card>

          {/* 2. 코트 설정 */}
          <Card className="lg:col-span-2">
            <CardHeader className="border-b border-gray-50/50 pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><CheckSquare size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">코트 (Court) 설정</h3></div></CardHeader>
            <CardContent className="pt-6">
              <div className="flex flex-wrap gap-3 mb-6">
                {courtsConfig.map((c) => (<span key={c} className="bg-gray-50 text-[#122B46] px-4 py-2 rounded-xl text-sm font-black flex items-center gap-2 border shadow-sm">{c} <button onClick={() => handleDeleteCourt(c)} className="text-gray-300 hover:text-red-500"><X size={16} /></button></span>))}
              </div>
              <button onClick={handleAddCourt} className="w-full py-4 border-2 border-dashed border-gray-200 text-gray-400 rounded-xl text-sm font-bold hover:bg-gray-50 hover:text-[#122B46]">+ 코트 추가</button>
            </CardContent>
          </Card>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
          {/* 3. 수강권 관리 (명칭 변경됨) */}
          <Card className={editingLessonId ? 'ring-2' : ''} style={{ '--tw-ring-color': THEME.navy }}>
            <CardHeader className="border-b border-gray-50/50 flex justify-between items-center pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><Briefcase size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">수강권 관리</h3></div>{editingLessonId && <span className="text-[10px] text-white px-3 py-1 rounded-full bg-[#122B46] animate-pulse">수정 중</span>}</CardHeader>
            <CardContent className="pt-6">
              <div className="overflow-x-auto mb-8 border border-gray-100 rounded-2xl h-56 custom-scrollbar">
                <table className="w-full text-sm text-left"><thead className="bg-gray-50 text-gray-500 text-[10px] font-bold uppercase sticky top-0 border-b border-gray-100"><tr><th className="p-4">수강권 분류</th><th className="p-4">수강료</th><th className="p-4">횟수</th><th className="p-4 text-center">관리</th></tr></thead>
                  <tbody className="divide-y divide-gray-50">
                    {lessonConfig.map((item) => (
                      <tr key={item.id} className={editingLessonId === item.id ? 'bg-blue-50/30' : 'hover:bg-gray-50/50'}>
                        <td className="p-4 font-black">{item.name}</td><td className="p-4 font-bold text-[#122B46]">{item.price.toLocaleString()}원</td><td className="p-4 text-gray-500">{item.sessions}회</td>
                        <td className="p-4 text-center"><button onClick={() => { setLessonForm({ name: item.name, price: item.price, sessions: item.sessions }); setEditingLessonId(item.id); }} className="p-2 text-gray-400 hover:text-[#122B46]"><Pencil size={14} /></button><button onClick={() => handleRequestDeleteLesson(item.id)} className="p-2 text-gray-400 hover:text-red-500"><Trash2 size={14} /></button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div className={`p-5 rounded-2xl space-y-4 ${editingLessonId ? 'bg-blue-50/30 border-blue-100' : 'bg-gray-50/50 border-gray-100/50'} border`}>
                <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-wider">{editingLessonId ? '수강권 수정' : '신규 수강권 추가'}</h4>
                <InputGroup label="수강권명"><BaseInput value={lessonForm.name} onChange={(e) => setLessonForm({ ...lessonForm, name: e.target.value })} /></InputGroup>
                <div className="flex gap-4"><InputGroup label="금액" className="w-1/2"><BaseInput type="number" value={lessonForm.price} onChange={(e) => setLessonForm({ ...lessonForm, price: e.target.value })} /></InputGroup><InputGroup label="횟수" className="w-1/2"><BaseInput type="number" value={lessonForm.sessions} onChange={(e) => setLessonForm({ ...lessonForm, sessions: e.target.value })} /></InputGroup></div>
                <div className="flex gap-3 pt-2">
                  <button onClick={() => { setEditingLessonId(null); setLessonForm({ name: '', price: '', sessions: '' }); }} className="w-1/3 py-3 bg-white border border-gray-200 text-gray-600 rounded-xl text-sm font-bold">취소</button>
                  <button onClick={handleSaveLesson} className={`flex-1 py-3 text-white rounded-xl text-sm font-black flex justify-center gap-2 ${editingLessonId ? 'bg-[#122B46]' : 'bg-gray-800'}`}>{editingLessonId ? <><RefreshCw size={16} /> 수정 완료</> : <><Plus size={16} /> 추가하기</>}</button>
                </div>
              </div>
            </CardContent>
          </Card>

          {/* 4. 결제 수단 관리 */}
          <Card className={editingPaymentId ? 'ring-2' : ''} style={{ '--tw-ring-color': THEME.navy }}>
            <CardHeader className="border-b border-gray-50/50 flex justify-between items-center pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><CreditCard size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">결제 수단 관리</h3></div>{editingPaymentId && <span className="text-[10px] text-white px-3 py-1 rounded-full bg-[#122B46] animate-pulse">수정 중</span>}</CardHeader>
            <CardContent className="pt-6">
              <div className="overflow-x-auto mb-8 border border-gray-100 rounded-2xl h-56 custom-scrollbar">
                <table className="w-full text-sm text-left"><thead className="bg-gray-50 text-gray-500 text-[10px] font-bold uppercase sticky top-0 border-b border-gray-100"><tr><th className="p-4">결제수단 명칭</th><th className="p-4 text-center">관리</th></tr></thead>
                  <tbody className="divide-y divide-gray-50">
                    {paymentConfig.map((item) => (
                      <tr key={item.id} className={editingPaymentId === item.id ? 'bg-blue-50/30' : 'hover:bg-gray-50/50'}><td className="p-4 font-black text-[#122B46]">{item.name}</td><td className="p-4 text-center"><button onClick={() => { setPaymentForm({ name: item.name, discountRate: 0 }); setEditingPaymentId(item.id); }} className="p-2 text-gray-400 hover:text-[#122B46]"><Pencil size={14} /></button><button onClick={() => handleRequestDeletePayment(item.id)} className="p-2 text-gray-400 hover:text-red-500"><Trash2 size={14} /></button></td></tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div className={`p-5 rounded-2xl space-y-4 ${editingPaymentId ? 'bg-blue-50/30 border-blue-100' : 'bg-gray-50/50 border-gray-100/50'} border`}>
                <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-wider">{editingPaymentId ? '수단 수정' : '신규 수단 추가'}</h4>
                <InputGroup label="수단명"><BaseInput value={paymentForm.name} onChange={(e) => setPaymentForm({ ...paymentForm, name: e.target.value, discountRate: 0 })} /></InputGroup>
                <div className="flex gap-3 pt-2">
                  <button onClick={() => { setEditingPaymentId(null); setPaymentForm({ name: '', discountRate: 0 }); }} className="w-1/3 py-3 bg-white border border-gray-200 text-gray-600 rounded-xl text-sm font-bold">취소</button>
                  <button onClick={handleSavePayment} className={`flex-1 py-3 text-white rounded-xl text-sm font-black flex justify-center gap-2 ${editingPaymentId ? 'bg-[#122B46]' : 'bg-gray-800'}`}>{editingPaymentId ? <><RefreshCw size={16} /> 수정 완료</> : <><Plus size={16} /> 추가하기</>}</button>
                </div>
              </div>
            </CardContent>
          </Card>
        </div>
      </div>

      {/* ==========================================
          🌟 하단: 시스템 및 보안 관리 (드물게 쓰는 기능)
      ========================================== */}
      <div className="pt-10 mt-8 border-t border-gray-100">
      <div className="flex items-center gap-3 mb-6">
          <div className="w-1.5 h-4 bg-[#122B46] rounded-full opacity-80"></div>
          <h3 className="text-sm font-black text-[#122B46] tracking-wider">시스템 및 보안 설정</h3>
          <div className="flex-1 h-px bg-gray-200"></div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 items-stretch">
          <Card className="flex flex-col h-full border border-gray-100 shadow-sm">
            <CardHeader className="border-b border-gray-50/50 pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><KeyRound size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">마스터 비밀번호 변경</h3></div></CardHeader>
            <CardContent className="pt-6 space-y-4 flex-1 flex flex-col justify-between">
              <div className="space-y-4">
                <InputGroup label="현재 비밀번호"><BaseInput type="password" value={passwordForm.current} onChange={(e) => setPasswordForm({ ...passwordForm, current: e.target.value })} /></InputGroup>
                <InputGroup label="새 비밀번호"><BaseInput type="password" value={passwordForm.new} onChange={(e) => setPasswordForm({ ...passwordForm, new: e.target.value })} /></InputGroup>
                <InputGroup label="비밀번호 확인"><BaseInput type="password" value={passwordForm.confirm} onChange={(e) => setPasswordForm({ ...passwordForm, confirm: e.target.value })} /></InputGroup>
                {passwordError && <p className="text-red-500 text-xs font-bold px-2">{passwordError}</p>}
              </div>
              <button onClick={handleChangePassword} className="w-full py-3.5 text-white rounded-2xl text-sm font-black shadow-md mt-6 hover:-translate-y-0.5 transition-transform" style={{ backgroundColor: THEME.navy }}>변경 내용 저장</button>
            </CardContent>
          </Card>

          <Card className="flex flex-col h-full border border-gray-100 shadow-sm">
            <CardHeader className="border-b border-gray-50/50 pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><Users size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">코치 공용 비밀번호 설정</h3></div></CardHeader>
            <CardContent className="pt-6 space-y-4 flex-1 flex flex-col justify-between">
              <div>
                <p className="text-xs text-gray-500 mb-4 font-medium leading-relaxed">코치진이 로그인할 때 사용할 공통 비밀번호입니다.<br/>쉽게 기억할 수 있는 번호로 설정해 주세요.</p>
                <InputGroup label="새 공용 비밀번호"><BaseInput type="text" value={tempSharedPw} onChange={(e) => setTempSharedPw(e.target.value)} placeholder="변경할 비밀번호 입력" /></InputGroup>
              </div>
              <div className="flex justify-between items-center mt-6 pt-4 border-t border-gray-50">
                <span className="text-xs font-black text-[#122B46] bg-blue-50/80 px-4 py-2 rounded-xl">현재: {sharedPassword}</span>
                <button onClick={() => { if (tempSharedPw) { setSharedPassword(tempSharedPw); setTempSharedPw(''); window.alert('변경 완료'); } }} className="px-5 py-2.5 bg-[#122B46] hover:bg-[#0a1a2b] text-white rounded-xl text-xs font-bold shadow-sm transition-colors">변경하기</button>
              </div>
            </CardContent>
          </Card>
    
          <Card className="md:col-span-2">
            <CardHeader className="border-b border-gray-50/50 pb-4"><div className="flex items-center gap-2.5"><div className="p-2 bg-[#122B46] text-[#E2FF3D] rounded-xl shadow-sm"><Database size={18} strokeWidth={2.5}/></div><h3 className="text-lg font-black text-[#122B46] tracking-tight">데이터 백업 및 관리</h3></div></CardHeader>
            <CardContent className="pt-8">
              <div className="bg-blue-50/30 p-6 md:p-8 rounded-3xl border border-blue-50 max-w-2xl mx-auto">
                <h4 className="font-black text-[#122B46] mb-2 text-center md:text-left">시스템 전체 백업 / 복원</h4>
                <div className="flex flex-col sm:flex-row gap-3 mt-6 mb-4">
                  <button onClick={handleFullSystemBackup} className="flex-1 py-3.5 text-white rounded-xl font-black flex justify-center gap-2" style={{ backgroundColor: THEME.navy }}><Download size={16} /> 백업 받기</button>
                  <button onClick={() => fileInputRef.current?.click()} className="flex-1 py-3.5 bg-white border border-[#122B46]/20 text-[#122B46] rounded-xl font-black flex justify-center gap-2"><Upload size={16} /> 복원 하기</button>
                  <input type="file" accept=".json" className="hidden" ref={fileInputRef} onChange={handleFullSystemRestore} />
                </div>
                <button onClick={handleResetSystem} className="w-full py-3 bg-red-100/50 text-red-600 border border-red-200/50 rounded-xl text-xs font-black flex justify-center gap-2"><AlertTriangle size={14} /> 데이터 전체 초기화</button>
              </div>
            </CardContent>
          </Card>
        </div>
      </div>
    </div>
  );

  const printStyles = {
    title: { fontSize: '16px', fontWeight: 'bold', color: '#334155', marginBottom: '8px', paddingLeft: '8px' },
    grid: { display: 'grid', gridTemplateColumns: '80px repeat(7, 1fr)', border: '2px solid #cbd5e1' },
    header: { backgroundColor: '#f1f5f9', padding: '8px', borderBottom: '2px solid #cbd5e1', textAlign: 'center', fontWeight: '900', color: '#1e293b', fontSize: '13px' },
    timeCell: { padding: '6px', borderRight: '1px solid #cbd5e1', borderBottom: '1px solid #e2e8f0', textAlign: 'center', fontWeight: 'bold', fontSize: '12px', color: '#64748b', backgroundColor: '#f8fafc', display: 'flex', alignItems: 'center', justifyContent: 'center' },
    dataCell: { padding: '2px', borderBottom: '1px solid #e2e8f0', minHeight: '40px', backgroundColor: 'white' }
  };

  const renderPrintScheduleTable = (title, timeSlots, titleColor) => (
    <div style={{ marginBottom: '10px' }}>
      <h3 style={{ ...printStyles.title, borderLeft: `4px solid ${titleColor}` }}>{title}</h3>
      <div style={printStyles.grid}>
        <div style={{ ...printStyles.header, fontSize: '12px', borderRight: '1px solid #cbd5e1' }}>Time</div>
        {DAYS_OF_WEEK.map((d, i) => (
          <div key={`head-${d}`} style={{ ...printStyles.header, borderRight: i === 6 ? 'none' : '1px solid #cbd5e1' }}>{d} <span style={{ fontSize: '10px', fontWeight: 'normal', display: 'block' }}>{addDays(getMonday(currentScheduleDate), i).getDate()}일</span></div>
        ))}
        {timeSlots.map((time) => (
          <React.Fragment key={`time-${time}`}>
            <div style={printStyles.timeCell}>{time}</div>
            {DAYS_OF_WEEK.map((day, cIdx) => {
              const targetDate = formatDateString(addDays(getMonday(currentScheduleDate), cIdx));
              const cellRecords = records.filter((r) => r.date === targetDate && r.time === time && (!scheduleSelectedCoach || r.coach === scheduleSelectedCoach));
              const activeCellPlans = students.filter((s) => s.isActive !== false && (!scheduleSelectedCoach || s.assignedCoach === scheduleSelectedCoach) && s.lessonDays?.includes(day) && (s.lessonTimes?.[day] || s.lessonTime) === time && !cellRecords.some((r) => r.student === s.name)).filter((s) => {
                const startDate = s.startDate || s.paymentDate;
                if (targetDate < startDate) return false;
                return targetDate <= getProjectedEndDate(startDate, s.lessonDays, s.totalSessions || (lessonConfig.find((l) => l.name === s.lessonType)?.sessions || 0));
              });
              return (
                <div key={`cell-${day}-${time}`} style={{ ...printStyles.dataCell, borderRight: cIdx === 6 ? 'none' : '1px solid #cbd5e1' }}>
                  {[...cellRecords, ...activeCellPlans].map((item, idx) => {
                    const coachName = item.coach || item.assignedCoach; const styleObj = getCoachStyle(coachName, coaches);
                    return (
                      <div key={idx} style={{ backgroundColor: styleObj.bg.match(/\[(.*?)\]/)?.[1] || '#f8fafc', padding: '2px 4px', borderRadius: '4px', marginBottom: '2px', fontSize: '10px', border: `1px solid ${styleObj.border.match(/\[(.*?)\]/)?.[1] || '#e2e8f0'}`, opacity: item.isPlan ? 0.7 : 1 }}>
                        <div style={{ fontWeight: '900', color: styleObj.text.match(/\[(.*?)\]/)?.[1] || '#334155' }}>{item.student || item.name}</div>
                        <div style={{ fontSize: '9px', opacity: 0.8, color: styleObj.text.match(/\[(.*?)\]/)?.[1] || '#334155' }}>{coachName}</div>
                      </div>
                    );
                  })}
                </div>
              );
            })}
          </React.Fragment>
        ))}
      </div>
    </div>
  );

  if (!isLoggedIn) return <LoginScreen onLogin={handleLogin} coaches={coaches} />;

  return (
    <div className="min-h-screen font-sans text-gray-900" style={{ backgroundColor: THEME.cream }}>
      <div className="max-w-7xl mx-auto space-y-8 p-4 md:p-6 lg:p-8 pt-6">
        <header className="bg-white p-4 pr-6 rounded-3xl shadow-[0_4px_20px_rgba(0,0,0,0.03)] border border-gray-50/50">
          <div className="flex flex-col xl:flex-row items-center gap-6">
            <div className="flex items-center gap-4 w-full xl:w-auto px-2">
              <div className="w-12 h-12 rounded-2xl flex items-center justify-center text-[#122B46] font-black text-2xl shadow-sm border border-[#122B46]/10" style={{ backgroundColor: THEME.accent }}>P</div>
              <div>
                <h1 className="text-2xl font-black tracking-tighter" style={{ color: THEME.navy, fontFamily: 'Arial Black, Impact, sans-serif' }}>TENNIS</h1>
                <p className="text-[10px] text-gray-400 font-black uppercase tracking-widest flex items-center gap-1.5 mt-0.5">{userRole === 'admin' ? <><Shield size={12} className="text-blue-500" /> 관리자 모드</> : <><User size={12} /> {loggedCoach} 코치 접속중</>}</p>
              </div>
            </div>
            <div className="flex-1 w-full overflow-x-auto hide-scrollbar">
              <div className="flex items-center gap-2">
                <NavBtn label="일정 관리" icon={<LayoutDashboard size={16} />} tab="dashboard" active={activeTab} setTab={setActiveTab} />
                <NavBtn label="회원 관리" icon={<Users size={16} />} tab="students" active={activeTab} setTab={setActiveTab} />
                {userRole === 'admin' && <NavBtn label="성과 분석" icon={<LineChart size={16} />} tab="statistics" active={activeTab} setTab={setActiveTab} />}
                <div className="w-px h-6 bg-gray-200 mx-2"></div>
                {userRole === 'admin' && <NavBtn label="환경 설정" icon={<Settings size={16} />} tab="settings" active={activeTab} setTab={setActiveTab} />}
                <button onClick={() => { setModalType('logout'); setIsModalOpen(true); }} className="flex items-center gap-2 px-4 py-2.5 rounded-2xl text-sm font-bold text-gray-400 hover:bg-red-50 hover:text-red-600 transition-all whitespace-nowrap"><LogOut size={16} /> <span className="hidden sm:inline">로그아웃</span></button>
              </div>
            </div>
          </div>
        </header>

        <main>
          {activeTab === 'dashboard' && renderDashboard()}
          {activeTab === 'students' && renderStudents()}
          {userRole === 'admin' && activeTab === 'statistics' && renderStatistics()}
          {userRole === 'admin' && activeTab === 'settings' && renderSettings()}
        </main>

        <footer className="py-8 mt-4 border-t border-gray-100 text-center">
          <p className="text-xs font-bold text-[#122B46] mb-1">Created by @pronow2025</p>
          <p className="text-[10px] text-gray-400 font-medium">Copyright © {new Date().getFullYear()} PRONOW TENNIS. All rights reserved.<br />본 프로그램의 무단 전재 및 재배포를 금지합니다.</p>
        </footer>
      </div>

      {isModalOpen && (
        <div className="fixed inset-0 bg-[#122B46]/60 backdrop-blur-sm flex items-center justify-center z-50 p-4 animate-in fade-in duration-200">
          <div className="bg-white p-8 md:p-10 rounded-[2rem] shadow-2xl w-full max-w-md max-h-[90vh] overflow-y-auto custom-scrollbar relative">
       
{/* ✨ [수정] 신규 디자인이 적용된 모달에서는 구형 중앙 정렬 헤더를 숨김 처리 */}
{!(modalType === 'student' || modalType === 'editStudent' || modalType === 'renewStudent') && (
              <div className="text-center pb-6">
                {modalType === 'saveSuccess' && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-green-50 text-green-500 mb-4"><CheckCircle size={32} /></div>}
                {modalType === 'restoreSuccess' && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-blue-50 text-blue-500 mb-4"><Database size={32} /></div>}
                {modalType && modalType.startsWith('delete') && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-red-50 text-red-500 mb-4"><AlertTriangle size={32} /></div>}
                {modalType === 'addRecord' && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-[#122B46] text-[#E2FF3D] mb-4"><Plus size={32} /></div>}
                {modalType === 'editRecord' && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-orange-50 text-orange-500 mb-4"><Pencil size={32} /></div>}
                {modalType === 'batchHoliday' && <div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-red-50 text-red-500 mb-4"><CalendarOff size={32} /></div>}
                <h3 className="text-xl font-black text-gray-900 tracking-tight mt-2">{modalType === 'batchHoliday' ? '오늘의 휴강 대상 관리' : modalType === 'logout' ? '로그아웃 하시겠습니까?' : modalType === 'saveSuccess' ? '저장/변경 완료' : modalType === 'restoreSuccess' ? '데이터 복원 완료' : modalType === 'deleteMultiple' ? `${selectedRecordIds.length}개 항목 삭제할까요?` : modalType === 'coach' ? '신규 코치 등록' : modalType === 'addRecord' ? '빠른 레슨 등록' : modalType === 'editRecord' ? '레슨 정보 수정' : modalType === 'editCoach' ? '코치 정보 수정' : modalType && modalType.startsWith('delete') ? '정말 삭제하시겠습니까?' : '알림'}</h3>
              </div>
            )}

            {modalType === 'addRecord' && (
              <div className="space-y-4 mb-4">
                <div className="grid grid-cols-2 gap-3">
                  <InputGroup label="날짜 *" error={formErrors.date}><BaseInput type="date" value={newDate} onChange={(e) => setNewDate(e.target.value)} /></InputGroup>
                  <InputGroup label="시간 *" error={formErrors.time}><BaseSelect value={inputTime} onChange={(e) => setInputTime(e.target.value)}>{TIME_SLOTS.map((t) => (<option key={t} value={t}>{t}</option>))}</BaseSelect></InputGroup>
                </div>
                <InputGroup label="배정 코트 *" error={formErrors.court}><BaseSelect value={selectedCourt} onChange={(e) => { setSelectedCourt(e.target.value); setFormErrors((p) => ({ ...p, court: false })); }}><option value="">선택</option>{courtsConfig.map((c) => (<option key={c} value={c}>{c}</option>))}</BaseSelect></InputGroup>
                <InputGroup label="담당 코치 *" error={formErrors.coach}><BaseSelect value={selectedCoach} onChange={(e) => { setSelectedCoach(e.target.value); setFormErrors((p) => ({ ...p, coach: false })); }} disabled={userRole === 'coach'}><option value="">선택</option>{coaches.map((c) => (<option key={c.id} value={c.name}>{c.name}</option>))}</BaseSelect></InputGroup>
                <InputGroup label="회원명 *" error={formErrors.student}><BaseSelect className="text-[#122B46]" value={selectedStudent} onChange={handleStudentSelect}><option value="">회원 선택</option>{students.map((s) => (<option key={s.id} value={s.name}>{s.name} ({s.lessonDays?.join(',') || '미정'})</option>))}</BaseSelect></InputGroup>
                <div className="grid grid-cols-2 gap-3">
                  <InputGroup label="수강권 분류 *" error={formErrors.type}><BaseSelect value={selectedType} onChange={(e) => { setSelectedType(e.target.value); setFormErrors((p) => ({ ...p, type: false })); }}><option value="">선택</option>{lessonConfig.map((t) => (<option key={t.id} value={t.name}>{t.name}</option>))}</BaseSelect></InputGroup>
                  <InputGroup label="출결 상태"><BaseSelect value={selectedStatus} onChange={(e) => setSelectedStatus(e.target.value)} style={{ color: selectedStatus === '우천취소' ? '#ef4444' : THEME.navy }}><option value="">선택</option>{Object.keys(STATUS_CONFIG).map((k) => (<option key={k} value={k}>{k}</option>))}</BaseSelect></InputGroup>
                </div>
                {Object.keys(formErrors).length > 0 && <p className="text-xs text-red-500 font-bold flex items-center gap-1.5"><AlertCircle size={14} /> 필수 항목을 확인해주세요.</p>}
              </div>
            )}

            {modalType === 'editRecord' && (
              <div className="space-y-4 mb-4">
                <InputGroup label="날짜"><BaseInput type="date" value={recordForm.date} onChange={(e) => setRecordForm({ ...recordForm, date: e.target.value })} /></InputGroup>
                <div className="grid grid-cols-2 gap-3">
                  <InputGroup label="시간"><BaseSelect value={recordForm.time} onChange={(e) => setRecordForm({ ...recordForm, time: e.target.value })}>{TIME_SLOTS.map((t) => (<option key={t} value={t}>{t}</option>))}</BaseSelect></InputGroup>
                  <InputGroup label="배정 코트"><BaseSelect value={recordForm.court} onChange={(e) => setRecordForm({ ...recordForm, court: e.target.value })}>{courtsConfig.map((c) => (<option key={c} value={c}>{c}</option>))}</BaseSelect></InputGroup>
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <InputGroup label="담당 코치"><BaseSelect value={recordForm.coach} onChange={(e) => setRecordForm({ ...recordForm, coach: e.target.value })}>{coaches.map((c) => (<option key={c.id} value={c.name}>{c.name}</option>))}</BaseSelect></InputGroup>
                  <InputGroup label="출결 상태"><BaseSelect value={recordForm.status} onChange={(e) => setRecordForm({ ...recordForm, status: e.target.value })} style={{ color: recordForm.status === '우천취소' ? '#ef4444' : THEME.navy }}><option value="">선택</option>{Object.keys(STATUS_CONFIG).map((k) => (<option key={k} value={k}>{k}</option>))}</BaseSelect></InputGroup>
                </div>
                <InputGroup label="회원명 (수정 불가)"><BaseInput type="text" value={recordForm.student} disabled className="text-gray-500" /></InputGroup>
                <div className="grid grid-cols-2 gap-3">
                  <InputGroup label="수강료"><BaseInput type="number" value={recordForm.fee} onChange={(e) => setRecordForm({ ...recordForm, fee: e.target.value })} /></InputGroup>
                  <InputGroup label="정산액"><BaseInput type="number" value={recordForm.dailyPay} onChange={(e) => setRecordForm({ ...recordForm, dailyPay: e.target.value })} /></InputGroup>
                </div>
                <div className="flex justify-end pt-2"><button onClick={handleDeleteSingleRecord} className="px-4 py-2 bg-red-50 text-red-500 rounded-xl text-xs font-bold flex items-center gap-1"><Trash2 size={14} /> 삭제하기</button></div>
              </div>
            )}

            {(modalType === 'coach' || modalType === 'editCoach') && (
              <div className="space-y-3 mb-8">
                <InputGroup label="이름"><BaseInput type="text" value={newCoachForm.name} onChange={(e) => setNewCoachForm({ ...newCoachForm, name: e.target.value })} /></InputGroup>
                <InputGroup label="연락처"><BaseInput type="text" value={newCoachForm.contact} onChange={(e) => setNewCoachForm({ ...newCoachForm, contact: formatPhoneNumber(e.target.value) })} /></InputGroup>
                <InputGroup label="계좌번호"><BaseInput type="text" value={newCoachForm.account} onChange={(e) => setNewCoachForm({ ...newCoachForm, account: e.target.value })} /></InputGroup>
                <InputGroup label="정산 비율 (%)"><BaseInput type="number" value={newCoachForm.dailyPayRate} onChange={(e) => setNewCoachForm({ ...newCoachForm, dailyPayRate: e.target.value })} /></InputGroup>
                <div className="space-y-2"><label className="text-[10px] font-black text-gray-400 uppercase tracking-wider block px-2">대표 색상 선택</label><div className="flex flex-wrap gap-2">{COACH_PALETTE.map((p, idx) => (<button key={idx} type="button" onClick={() => setNewCoachForm({ ...newCoachForm, colorId: idx })} className={`w-8 h-8 rounded-full border-2 transition-all ${p.bg} ${newCoachForm.colorId === idx ? 'border-[#122B46] scale-110 shadow-md' : 'border-transparent opacity-70 hover:opacity-100'}`}>{newCoachForm.colorId === idx && (<Check size={14} className={`mx-auto ${p.text}`} />)}</button>))}</div></div>
              </div>
            )}

{/* ==========================================
                ✨ 1. 재수강 모달 (Renew)
            ========================================== */}
{/* ==========================================
                ✨ 1. 재수강 모달 (Renew)
            ========================================== */}
            {modalType === 'renewStudent' && (
              <div className="space-y-6 animate-in fade-in duration-300 mb-6">
                {/* 🌟 통합 헤더 (Unified Header) - 중앙 정렬 */}
                <div className="flex flex-col items-center justify-center text-center border-b border-gray-100 pb-6 mb-6">
                  <div className="w-16 h-16 bg-[#122B46] text-[#E2FF3D] rounded-2xl flex items-center justify-center shadow-sm mb-4">
                    <RefreshCw size={28} />
                  </div>
                  <h3 className="text-2xl font-black text-[#122B46] tracking-tight">{newStudentForm.name} 회원 재등록</h3>
                  <p className="text-xs font-bold text-gray-400 mt-1.5">기존 수강 정보를 바탕으로 결제를 갱신합니다.</p>
                </div>

                {/* 결제 방식 스위치 */}
                <div className="flex bg-gray-100/80 p-1.5 rounded-xl shadow-inner">
                  <button onClick={() => setNewStudentForm({ ...newStudentForm, paymentMode: 'full', unpaidBalance: 0 })} className={`flex-1 py-3 text-sm font-black rounded-lg transition-all ${newStudentForm.paymentMode !== 'standby' ? 'bg-white shadow-sm text-[#122B46]' : 'text-gray-400 hover:text-gray-600'}`}>⚡ 전액 결제 (즉시 갱신)</button>
                  <button onClick={() => setNewStudentForm({ ...newStudentForm, paymentMode: 'standby' })} className={`flex-1 py-3 text-sm font-black rounded-lg transition-all ${newStudentForm.paymentMode === 'standby' ? 'bg-[#122B46] shadow-sm text-[#E2FF3D]' : 'text-gray-400 hover:text-gray-600'}`}>🎟️ 예약금 선결제 (대기)</button>
                </div>

                {/* 입력 카드 구역 */}
                <div className="bg-gray-50/50 border border-gray-100 p-5 rounded-3xl space-y-4">
                  <div className="grid grid-cols-2 gap-4">
                    <InputGroup label="수강권 연장"><BaseSelect value={newStudentForm.lessonType} onChange={handleStudentFormLessonChange}><option value="">선택</option>{lessonConfig.map((t) => (<option key={t.id} value={t.name}>{t.name}</option>))}</BaseSelect></InputGroup>
                    <InputGroup label="결제수단"><BaseSelect value={newStudentForm.paymentType} onChange={handleStudentFormPaymentChange}><option value="">선택</option>{paymentConfig.map((t) => (<option key={t.id} value={t.name}>{t.name}</option>))}</BaseSelect></InputGroup>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <InputGroup label="결제일"><BaseInput type="date" value={newStudentForm.paymentDate} onChange={(e) => setNewStudentForm({ ...newStudentForm, paymentDate: e.target.value })} /></InputGroup>
                    <InputGroup label="새 스케줄 시작일"><BaseInput type="date" className="text-blue-600" value={newStudentForm.startDate} onChange={(e) => setNewStudentForm({ ...newStudentForm, startDate: e.target.value })} disabled={newStudentForm.paymentMode === 'standby'} /></InputGroup>
                  </div>
                  <InputGroup label="결제 사유 / 메모장"><BaseInput type="text" value={newStudentForm.memo} onChange={(e) => setNewStudentForm({ ...newStudentForm, memo: e.target.value })} placeholder="예: 재수강 할인 적용" /></InputGroup>
                </div>

                {/* 하이엔드 결제 금액창 */}
                <div className="p-6 rounded-3xl bg-white border border-gray-100 shadow-[0_2px_15px_rgba(0,0,0,0.03)]">
                  <div className="flex justify-between items-center mb-5 pb-5 border-b border-gray-100">
                     <span className="text-sm font-bold text-gray-500">수강권 정가</span>
                     <span className="text-sm font-black text-gray-800">{(() => { const lesson = lessonConfig?.find(l => l.name === newStudentForm.lessonType); return (lesson ? lesson.price : 0).toLocaleString(); })()}원</span>
                  </div>
                  <div className="flex justify-between items-end relative">
                    <span className="text-sm font-black text-[#122B46] mb-2">{newStudentForm.paymentMode === 'standby' ? '선결제(예약금) 입력' : '최종 실결제 금액'}</span>
                    <div className="w-48 relative">
                      <input type="number" className="w-full text-right text-3xl font-black text-[#122B46] bg-transparent border-b-2 border-[#122B46] focus:border-[#E2FF3D] outline-none pb-1 pr-6 transition-colors" value={newStudentForm.fee} onChange={(e) => setNewStudentForm({ ...newStudentForm, fee: e.target.value })} placeholder="0" />
                      <span className="absolute right-0 bottom-2 text-sm font-bold text-gray-400">원</span>
                    </div>
                  </div>
                  {newStudentForm.paymentMode === 'standby' && (
                    <div className="flex justify-between items-center mt-6 pt-5 border-t border-gray-100 animate-in fade-in">
                      <span className="text-xs font-black text-red-500">나중에 받을 잔금</span>
                      <span className="text-xl font-black text-red-500">{(() => { const lesson = lessonConfig?.find(l => l.name === newStudentForm.lessonType); const baseFee = lesson ? lesson.price : 0; const paid = Number(newStudentForm.fee) || 0; return (baseFee - paid > 0 ? baseFee - paid : 0).toLocaleString(); })()}원</span>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* ==========================================
                ✨ 2. 신규 등록 & 기존 회원 관리 모달 공통 (Student & Edit)
            ========================================== */}
            {(modalType === 'student' || modalType === 'editStudent') && (
              <div className="space-y-6 mb-6">
                
                {/* 🌟 통합 헤더 (Unified Header) - 중앙 정렬 */}
                <div className="flex flex-col items-center justify-center text-center border-b border-gray-100 pb-6 relative">
                  {/* 기존 회원일 때 홈으로 돌아가는 미니 버튼 - 좌측 상단 절대배치 */}
                  {modalType === 'editStudent' && studentModalTab !== 'menu' && (
                    <button onClick={() => setStudentModalTab('menu')} className="absolute left-0 top-0 p-3 bg-gray-50 text-gray-600 hover:bg-[#122B46] hover:text-[#E2FF3D] rounded-xl transition-colors shadow-sm"><ArrowLeft size={18} strokeWidth={3} /></button>
                  )}
                  
                  <div className="w-16 h-16 bg-[#122B46] text-[#E2FF3D] rounded-2xl flex items-center justify-center shadow-sm mb-4">
                    {modalType === 'student' ? <Plus size={28} strokeWidth={3} /> : <User size={28} />}
                  </div>
                  <h3 className="text-2xl font-black text-[#122B46] tracking-tight">{modalType === 'student' ? '신규 회원 등록' : `${newStudentForm.name} 회원 관리`}</h3>
                  <p className="text-xs font-bold text-gray-400 mt-1.5">{modalType === 'student' ? '새로운 회원의 프로필과 수강권을 설정합니다.' : '원하시는 관리 메뉴를 선택해주세요.'}</p>
                </div>

                {/* ✨ [기존 회원] 퀵 액션 메뉴 */}
                {modalType === 'editStudent' && studentModalTab === 'menu' && (
                  <div className="grid grid-cols-2 gap-4 animate-in fade-in zoom-in duration-300">
                     <button onClick={() => setStudentModalTab('finance')} className="p-6 bg-white border border-gray-100 rounded-3xl shadow-sm hover:shadow-md hover:border-[#122B46] transition-all flex flex-col items-center gap-3 group">
                       <div className="p-4 bg-green-50 text-green-600 rounded-2xl group-hover:bg-green-100 group-hover:scale-110 transition-transform"><CreditCard size={28} /></div>
                       <span className="text-sm font-black text-gray-800">결제 및 환불 관리</span>
                     </button>
                     <button onClick={() => setStudentModalTab('schedule')} className="p-6 bg-white border border-gray-100 rounded-3xl shadow-sm hover:shadow-md hover:border-[#122B46] transition-all flex flex-col items-center gap-3 group">
                       <div className="p-4 bg-blue-50 text-blue-600 rounded-2xl group-hover:bg-blue-100 group-hover:scale-110 transition-transform"><Calendar size={28} /></div>
                       <span className="text-sm font-black text-gray-800">스케줄 및 수강권</span>
                     </button>
                     <button onClick={() => setStudentModalTab('info')} className="p-6 bg-white border border-gray-100 rounded-3xl shadow-sm hover:shadow-md hover:border-[#122B46] transition-all flex flex-col items-center gap-3 group">
                       <div className="p-4 bg-orange-50 text-orange-600 rounded-2xl group-hover:bg-orange-100 group-hover:scale-110 transition-transform"><User size={28} /></div>
                       <span className="text-sm font-black text-gray-800">기본 프로필 수정</span>
                     </button>
                     <button onClick={() => setStudentModalTab('history')} className="p-6 bg-white border border-gray-100 rounded-3xl shadow-sm hover:shadow-md hover:border-[#122B46] transition-all flex flex-col items-center gap-3 group">
                       <div className="p-4 bg-purple-50 text-purple-600 rounded-2xl group-hover:bg-purple-100 group-hover:scale-110 transition-transform"><History size={28} /></div>
                       <span className="text-sm font-black text-gray-800">과거 수강 기록 조회</span>
                     </button>
                  </div>
                )}

                {/* 신규 등록이거나, 기존 회원에서 메뉴를 선택했을 때 보여지는 입력 폼들 */}
                {studentModalTab !== 'menu' && (
                  <div className="space-y-6 animate-in fade-in">
                    
                    {/* [1] 기본 프로필 구역 */}
                    {(modalType === 'student' || studentModalTab === 'info') && (
                      <div className="bg-gray-50/50 border border-gray-100 p-5 rounded-3xl space-y-4">
                        {modalType === 'student' && <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-wider">Step 1. 인적사항 등록</h4>}
                        <div className="space-y-3 mb-2 border-b border-gray-100 pb-5">
                          {(newStudentForm.names || ['']).map((name, idx) => (
                            <div key={idx} className="flex gap-2">
                              <InputGroup label={idx === 0 ? "대표 회원명 *" : `동반 수강생 ${idx}`} className="flex-1 bg-white">
                                <BaseInput type="text" value={name} onChange={(e) => { const newNames = [...(newStudentForm.names || [''])]; newNames[idx] = e.target.value; setNewStudentForm({ ...newStudentForm, names: newNames }); }} placeholder="이름 입력" className={idx > 0 ? "text-blue-600" : ""} />
                              </InputGroup>
                              {idx > 0 && <button type="button" onClick={() => { const newNames = newStudentForm.names.filter((_, i) => i !== idx); setNewStudentForm({ ...newStudentForm, names: newNames }); }} className="p-3 text-red-400 hover:bg-red-50 rounded-2xl transition-colors self-end mb-0.5"><Trash2 size={16} /></button>}
                            </div>
                          ))}
                          <button type="button" onClick={() => setNewStudentForm({ ...newStudentForm, names: [...(newStudentForm.names || ['']), ''] })} className="w-full py-3 border-2 border-dashed border-gray-200 text-gray-400 rounded-2xl text-[11px] font-black uppercase hover:bg-white hover:border-[#122B46] hover:text-[#122B46] flex justify-center items-center gap-1 transition-all"><Plus size={14} /> 동반 인원 추가</button>
                        </div>
                        <InputGroup label="연락처" className="bg-white"><BaseInput type="text" value={newStudentForm.contact} onChange={(e) => setNewStudentForm({ ...newStudentForm, contact: formatPhoneNumber(e.target.value) })} /></InputGroup>
                        <InputGroup label="특이사항 / 메모" className="bg-white"><BaseInput type="text" value={newStudentForm.memo} onChange={(e) => setNewStudentForm({ ...newStudentForm, memo: e.target.value })} placeholder="예: 무릎 안 좋음 등" /></InputGroup>
                      </div>
                    )}

                    {/* [2] 스케줄 및 수강권 구역 */}
                    {(modalType === 'student' || studentModalTab === 'schedule') && (
                      <div className="bg-gray-50/50 border border-gray-100 p-5 rounded-3xl space-y-4">
                        {modalType === 'student' && <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-wider">Step 2. 수강권 배정</h4>}
                        <div className="grid grid-cols-2 gap-3">
                          <InputGroup label="수강권 선택" className="bg-white"><BaseSelect value={newStudentForm.lessonType} onChange={handleStudentFormLessonChange}><option value="">선택</option>{lessonConfig.map((t) => (<option key={t.id} value={t.name}>{t.name}</option>))}</BaseSelect></InputGroup>
                          <InputGroup label="담당 코치" className="bg-white"><BaseSelect value={newStudentForm.assignedCoach} onChange={(e) => setNewStudentForm({ ...newStudentForm, assignedCoach: e.target.value })}><option value="">선택</option>{coaches.map((c) => (<option key={c.id} value={c.name}>{c.name}</option>))}</BaseSelect></InputGroup>
                        </div>
                        <InputGroup label="수업 시작일" className="bg-white"><BaseInput type="date" className="text-blue-600" value={newStudentForm.startDate} onChange={(e) => setNewStudentForm({ ...newStudentForm, startDate: e.target.value })} /></InputGroup>

                        <div className="pt-2">
                          <label className="text-[10px] font-black text-gray-400 uppercase mb-2 block px-2">수강 요일 지정</label>
                          <div className="flex gap-2 flex-wrap">
                            {DAYS_OF_WEEK.map((day) => {
                              const isSelected = newStudentForm.lessonDays?.includes(day);
                              return (
                                <label key={day} className={`flex items-center justify-center w-11 h-11 rounded-2xl font-black cursor-pointer text-sm shadow-sm transition-transform ${isSelected ? 'text-white scale-110' : 'bg-white text-gray-400 hover:bg-gray-100'}`} style={isSelected ? { backgroundColor: THEME.navy } : {}}><input type="checkbox" className="hidden" checked={isSelected} onChange={() => handleDayToggle(day)} />{day}</label>
                              );
                            })}
                          </div>
                        </div>
                        
                        {newStudentForm.lessonDays?.length > 0 && (
                          <div className="mt-4 p-4 bg-white border border-gray-100 rounded-2xl space-y-3 shadow-sm">
                            <label className="text-[10px] font-black text-[#122B46] uppercase tracking-wider block">선택한 요일의 수업 시간</label>
                            {newStudentForm.lessonDays.map((day) => (
                              <div key={`time-${day}`} className="flex items-center gap-3"><span className="w-10 text-center font-black text-gray-600 bg-gray-50 py-2 rounded-xl text-sm border border-gray-100">{day}</span><select value={newStudentForm.lessonTimes?.[day] || ''} onChange={(e) => setNewStudentForm((prev) => ({ ...prev, lessonTimes: { ...(prev.lessonTimes || {}), [day]: e.target.value } }))} className="flex-1 bg-white p-2 text-sm font-bold text-gray-800 rounded-xl border outline-none focus:border-[#122B46]"><option value="">시간 선택</option>{TIME_SLOTS.map((t) => (<option key={t} value={t}>{t}</option>))}</select></div>
                            ))}
                          </div>
                        )}
                      </div>
                    )}

                    {/* [3] 결제 및 재무 구역 */}
                    {(modalType === 'student' || studentModalTab === 'finance') && (
                      <div className="bg-gray-50/50 border border-gray-100 p-5 rounded-3xl space-y-4">
                        {modalType === 'student' && <h4 className="text-[11px] font-black text-gray-400 uppercase tracking-wider">Step 3. 결제 정보</h4>}
                        
                        {/* 신규 등록 전용 초기 결제 폼 */}
                        {modalType === 'student' && (
                          <>
                            <div className="grid grid-cols-2 gap-3 mb-2">
                              <InputGroup label="결제수단" className="bg-white"><BaseSelect value={newStudentForm.paymentType} onChange={handleStudentFormPaymentChange}><option value="">선택</option>{paymentConfig.map((t) => (<option key={t.id} value={t.name}>{t.name}</option>))}</BaseSelect></InputGroup>
                              <InputGroup label="결제일" className="bg-white"><BaseInput type="date" value={newStudentForm.paymentDate} onChange={(e) => setNewStudentForm({ ...newStudentForm, paymentDate: e.target.value })} /></InputGroup>
                            </div>
                            <div className="flex justify-between items-end relative p-4 bg-white border border-gray-100 rounded-2xl shadow-sm">
                              <span className="text-sm font-black text-[#122B46] mb-1">실결제 금액</span>
                              <div className="w-40 relative">
                                <input type="number" className="w-full text-right text-2xl font-black text-[#122B46] bg-transparent border-b-2 border-[#122B46] focus:border-[#E2FF3D] outline-none pb-1 pr-5 transition-colors" value={newStudentForm.fee} onChange={(e) => setNewStudentForm({ ...newStudentForm, fee: e.target.value })} placeholder="0" />
                                <span className="absolute right-0 bottom-1.5 text-xs font-bold text-gray-400">원</span>
                              </div>
                            </div>
                          </>
                        )}

                        {/* 기존 회원 전용 환불/추가결제 내역 관리 폼 */}
                        {modalType === 'editStudent' && (
                          <div className="pt-2">
                            <div className="flex flex-wrap gap-2 mb-4 bg-white p-3 rounded-2xl border border-gray-100 shadow-sm">
                              <input type="date" value={addPaymentForm.date} onChange={(e) => setAddPaymentForm({ ...addPaymentForm, date: e.target.value })} className="bg-gray-50 p-2.5 rounded-xl text-xs font-bold text-gray-700 flex-1" />
                              <input type="number" placeholder="결제금액" value={addPaymentForm.amount} onChange={(e) => setAddPaymentForm({ ...addPaymentForm, amount: e.target.value })} className="bg-gray-50 p-2.5 rounded-xl text-xs font-bold text-gray-700 flex-1 min-w-[110px]" />
                              <select value={addPaymentForm.method} onChange={(e) => setAddPaymentForm({ ...addPaymentForm, method: e.target.value })} className="bg-gray-50 p-2.5 rounded-xl text-xs font-bold text-gray-700 flex-1">
                                <option value="">수단 선택</option>
                                {paymentConfig.map(p => <option key={p.id} value={p.name}>{p.name}</option>)}
                              </select>
                              <button onClick={handleAddPaymentToStudent} className="bg-[#122B46] text-[#E2FF3D] px-5 py-2.5 rounded-xl text-xs font-black w-full sm:w-auto hover:shadow-md transition-all">등록</button>
                            </div>

                            <div className="max-h-48 overflow-y-auto custom-scrollbar space-y-2 pr-2">
                              {(newStudentForm.paymentHistory || []).length > 0 ? (newStudentForm.paymentHistory.map((payment) => (
                                <div key={payment.id} className="flex justify-between items-center p-4 bg-white border border-gray-100 rounded-2xl shadow-sm">
                                  <div><div className="text-[11px] font-black text-gray-400 mb-0.5">{payment.date} | {payment.type} ({payment.method})</div><div className={`text-sm font-black ${Number(payment.amount) < 0 ? 'text-red-500' : 'text-[#122B46]'}`}>{Number(payment.amount).toLocaleString()}원</div></div>
                                  <button onClick={() => handleDeletePaymentFromStudent(payment.id)} className="p-2 text-gray-300 hover:bg-red-50 hover:text-red-500 rounded-xl transition-colors"><Trash2 size={16} /></button>
                                </div>
                              ))) : <div className="text-center py-8 text-xs font-bold text-gray-400 bg-white rounded-2xl border border-dashed border-gray-200">결제 이력이 없습니다.</div>}
                            </div>
                            
                            <div className="mt-8 pt-6 border-t border-gray-100">
                              {newStudentForm.isActive !== false ? (
                                <button type="button" onClick={handleDeactivateStudent} className="w-full py-4 bg-white border-2 border-red-100 text-red-500 hover:bg-red-50 rounded-2xl text-sm font-black flex items-center justify-center gap-2 transition-colors"><Lock size={16} strokeWidth={3} /> 수강 강제 종료 및 비활성화</button>
                              ) : (
                                <button type="button" onClick={handleReactivateStudent} className="w-full py-4 bg-blue-50 text-[#122B46] hover:bg-blue-100 rounded-2xl text-sm font-black flex items-center justify-center gap-2 transition-colors"><RotateCcw size={16} strokeWidth={3} /> 회원 상태 복구하기</button>
                              )}
                            </div>
                          </div>
                        )}
                      </div>
                    )}

                    {/* [4] 수강 이력 구역 (기존 회원 전용) */}
                    {studentModalTab === 'history' && (
                      <div className="bg-gray-50/50 border border-gray-100 p-2 rounded-3xl space-y-2 max-h-[400px] overflow-y-auto custom-scrollbar">
                        {records.filter((r) => r.student === newStudentForm.name).length > 0 ? (records.filter((r) => r.student === newStudentForm.name).sort((a, b) => new Date(b.date) - new Date(a.date)).map((r) => {
                          const statusCfg = STATUS_CONFIG[r.status || '완료'];
                          return (
                            <div key={r.id} className="flex justify-between items-center p-4 bg-white border border-gray-100 rounded-2xl shadow-sm">
                              <div className="flex items-center gap-4"><div className={`p-3 rounded-2xl ${statusCfg?.color || 'bg-gray-100'}`}>{statusCfg?.icon || <Check size={18} />}</div><div><div className="text-sm font-black text-gray-800">{r.date} {r.time}</div><div className="text-[11px] font-bold text-gray-400 mt-1">{r.type} | {r.coach} 코치</div></div></div>
                              {userRole === 'admin' && <div className="text-right"><div className="text-xs font-black text-[#122B46] bg-gray-50 px-2.5 py-1.5 rounded-lg border border-gray-100">{Number(r.fee).toLocaleString()}원</div></div>}
                            </div>
                          );
                        })) : <div className="text-center py-12 text-gray-400 font-bold">수강 이력이 존재하지 않습니다.</div>}
                      </div>
                    )}
                  </div>
                )}
              </div>
            )}

            <div className="flex gap-3 mt-4">
              {modalType !== 'saveSuccess' && modalType !== 'restoreSuccess' && (
                <button onClick={() => setIsModalOpen(false)} className="flex-1 py-4 bg-gray-50 text-gray-500 hover:bg-gray-100 rounded-xl font-black">취소</button>
              )}
              <button onClick={handleModalConfirm} className="flex-1 py-4 text-[#122B46] font-black rounded-xl shadow-sm hover:shadow-md transition-all active:scale-[0.98]" style={{ backgroundColor: THEME.accent }}>확인</button>
            </div>
          </div>
        </div>
      )}

      {isModalOpen && modalType === 'batchHoliday' && (
        <div className="fixed inset-0 bg-[#122B46]/60 backdrop-blur-sm flex items-center justify-center z-50 p-4">
          <div className="bg-white p-8 md:p-10 rounded-[2rem] shadow-2xl w-full max-w-md">
            
            <div className="text-center pb-6"><div className="mx-auto flex items-center justify-center h-16 w-16 rounded-full bg-red-50 text-red-500 mb-4"><CalendarOff size={32} /></div><h3 className="text-xl font-black">오늘의 휴강 대상 관리</h3></div>
            <div className="space-y-4 mb-4">
              <p className="text-sm text-gray-500 text-center mb-4">선택한 회원의 수업 상태를 <b>'휴강'</b>으로 변경합니다.</p>
              <div className="bg-gray-50 rounded-2xl border max-h-60 overflow-y-auto p-2">
                {batchCandidates.length > 0 ? (batchCandidates.map((c) => (
                  <label key={c.student.id} className="flex justify-between p-3 bg-white rounded-xl mb-2 shadow-sm cursor-pointer hover:bg-red-50">
                    <div className="flex items-center gap-3"><input type="checkbox" checked={selectedBatchIds.includes(c.student.id)} onChange={(e) => { e.target.checked ? setSelectedBatchIds([...selectedBatchIds, c.student.id]) : setSelectedBatchIds(selectedBatchIds.filter((id) => id !== c.student.id)); }} className="w-4 h-4 text-red-500" />
                      <div><div className="text-sm font-black text-gray-800">{c.student.name} <span className="text-gray-400">({c.time})</span></div><div className="text-xs text-gray-400">{c.student.assignedCoach} | {c.status}</div></div>
                    </div>
                    {c.isRecorded ? <span className="text-[10px] bg-gray-100 text-gray-500 px-2 py-1 rounded">기존</span> : <span className="text-[10px] bg-blue-50 text-blue-500 px-2 py-1 rounded">예정</span>}
                  </label>
                ))) : <div className="text-center py-8 text-gray-400 font-bold text-xs">대상자가 없습니다.</div>}
              </div>
            </div>
            <div className="flex gap-3 mt-4"><button onClick={() => setIsModalOpen(false)} className="flex-1 py-4 bg-gray-50 rounded-2xl font-black text-gray-500">취소</button><button onClick={handleExecuteBatchHoliday} className="flex-1 py-4 rounded-2xl font-black text-[#122B46]" style={{ backgroundColor: THEME.accent }}>확인</button></div>
          </div>
        </div>
      )}

      {historyTarget && (
        <div className="fixed inset-0 bg-[#122B46]/60 backdrop-blur-sm flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-[2rem] shadow-2xl w-full max-w-2xl flex flex-col max-h-[80vh]">
            {/* ✨ 상단 X 버튼 삭제 및 제목 중앙 정렬 */}
            <div className="p-8 border-b border-gray-50 flex justify-center items-center">
              <h3 className="text-2xl font-black text-gray-900">{historyTarget.name} 이력</h3>
            </div>
            <div className="overflow-y-auto flex-1 p-0">
              {historyData.length > 0 ? (
                <table className="w-full text-sm text-left"><thead className="bg-white text-gray-400 text-[10px] sticky top-0 shadow-sm"><tr><th className="p-5">날짜</th><th className="p-5">{historyTarget.type === 'coach' ? '회원' : '담당 코치'}</th><th className="p-5">수강권</th><th className="p-5 text-right">{historyTarget.type === 'coach' ? '정산액' : '수강료'}</th></tr></thead>
                  <tbody className="divide-y divide-gray-50">{historyData.map((record) => (<tr key={record.id} className="hover:bg-gray-50/50"><td className="p-5 font-bold text-gray-600">{record.date.slice(5)} {record.time}</td><td className="p-5 font-black">{historyTarget.type === 'coach' ? record.student : record.coach}</td><td className="p-5 text-gray-500">{record.type}</td><td className="p-5 text-right font-black" style={{ color: THEME.navy }}>{historyTarget.type === 'coach' ? `+${record.dailyPay.toLocaleString()}원` : `${record.fee.toLocaleString()}원`}</td></tr>))}</tbody>
                </table>
) : <div className="text-center py-20 text-gray-300 font-bold"><p>기록이 없습니다.</p></div>}
</div>

{/* ✨ 하단 통합 닫기 버튼 추가 */}
<div className="p-6 border-t border-gray-50 flex gap-3">
  <button onClick={() => setHistoryTarget(null)} className="flex-1 py-4 bg-gray-50 text-gray-500 hover:bg-gray-100 rounded-2xl font-black transition-colors">닫기</button>
</div>
</div>
</div>
)}

      {/* 인쇄용 영역 모음 */}
      <div style={{ position: 'absolute', left: '-10000px', top: 0 }}>
        <div ref={printTodayRef} style={{ width: '800px', backgroundColor: 'white', padding: '40px', fontFamily: 'sans-serif' }}>
          <div style={{ borderBottom: '3px solid #122B46', paddingBottom: '10px', marginBottom: '20px', display: 'flex', justifyContent: 'space-between', alignItems: 'end' }}>
            <div><h1 style={{ fontSize: '32px', fontWeight: '900', color: '#122B46', margin: 0 }}>오늘의 레슨 일정</h1><p style={{ fontSize: '16px', fontWeight: 'bold', color: '#64748b' }}>{formatDateString(new Date())} ({DAYS_OF_WEEK[new Date().getDay() === 0 ? 6 : new Date().getDay() - 1]})</p></div>
            <div style={{ fontSize: '12px', fontWeight: 'bold', color: '#94a3b8' }}>PRONOW TENNIS SYSTEM</div>
          </div>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '14px' }}>
            <thead><tr style={{ backgroundColor: '#f1f5f9', borderTop: '2px solid #334155', borderBottom: '2px solid #334155' }}><th style={{ padding: '12px' }}>시간</th><th style={{ padding: '12px' }}>회원명</th><th style={{ padding: '12px' }}>코치</th><th style={{ padding: '12px' }}>코트</th><th style={{ padding: '12px' }}>수강권</th><th style={{ padding: '12px' }}>상태</th></tr></thead>
            <tbody>
              {todaySchedule.length > 0 ? (todaySchedule.map((item, idx) => (<tr key={idx} style={{ borderBottom: '1px solid #e2e8f0', backgroundColor: idx % 2 === 0 ? 'white' : '#f8fafc' }}><td style={{ padding: '16px', textAlign: 'center', fontWeight: '900', fontSize: '18px', color: '#122B46' }}>{item.time}</td><td style={{ padding: '16px', fontWeight: 'bold' }}>{item.student}</td><td style={{ padding: '16px', color: '#475569' }}>{item.coach}</td><td style={{ padding: '16px', textAlign: 'center', fontWeight: 'bold' }}>{item.court || '-'}</td><td style={{ padding: '16px', textAlign: 'center', fontSize: '12px', color: '#64748b' }}>{item.type}</td><td style={{ padding: '16px', textAlign: 'center' }}><span style={{ padding: '4px 12px', borderRadius: '999px', fontSize: '12px', fontWeight: 'bold', backgroundColor: item.status === '완료' ? '#dcfce7' : item.status === '예정' || item.status === '수강예정' ? '#f1f5f9' : '#fee2e2', color: item.status === '완료' ? '#15803d' : item.status === '예정' || item.status === '수강예정' ? '#64748b' : '#b91c1c' }}>{item.status}</span></td></tr>))) : (<tr><td colSpan="6" style={{ padding: '40px', textAlign: 'center', color: '#94a3b8' }}>일정이 없습니다.</td></tr>)}
            </tbody>
          </table>
        </div>

        <div ref={printWeekFullRef} style={{ width: '1122px', backgroundColor: 'white', padding: '40px', fontFamily: 'sans-serif' }}>
          <div style={{ borderBottom: '3px solid #122B46', paddingBottom: '10px', marginBottom: '20px', display: 'flex', justifyContent: 'space-between', alignItems: 'end' }}>
            <div><h1 style={{ fontSize: '28px', fontWeight: '900', color: '#122B46', margin: 0 }}>주간 스케줄 (Weekly Schedule)</h1><span style={{ fontSize: '14px', fontWeight: 'bold', color: '#64748b' }}>{formatDisplayDate(getMonday(currentScheduleDate))} - {formatDisplayDate(addDays(getMonday(currentScheduleDate), 6))}</span></div>
            <div style={{ textAlign: 'right' }}><div style={{ fontSize: '20px', fontWeight: '900', color: '#122B46' }}>프로나우 (PRONOW)</div><div style={{ fontSize: '12px', color: '#94a3b8' }}>TENNIS ACADEMY</div></div>
          </div>
          {renderPrintScheduleTable('오전 (AM 06:00 ~ 14:00)', TIME_SLOTS.slice(0, 17), '#E2FF3D')}
          <div style={{ height: '30px' }}></div>
          {renderPrintScheduleTable('오후 (PM 14:30 ~ 22:30)', TIME_SLOTS.slice(17), '#122B46')}
        </div>

        <div ref={printMemberListRef} style={{ width: '800px', backgroundColor: 'white', padding: '40px', fontFamily: 'sans-serif' }}>
          <div style={{ borderBottom: '3px solid #122B46', paddingBottom: '10px', marginBottom: '20px', display: 'flex', justifyContent: 'space-between', alignItems: 'end' }}>
            <div><h1 style={{ fontSize: '32px', fontWeight: '900', color: '#122B46', margin: 0 }}>회원 명단 및 수강 현황</h1><p style={{ fontSize: '16px', fontWeight: 'bold', color: '#64748b', marginTop: '5px' }}>기준일: {formatDateString(new Date())}</p></div>
            <div style={{ fontSize: '12px', fontWeight: 'bold', color: '#94a3b8' }}>PRONOW TENNIS SYSTEM</div>
          </div>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
            <thead><tr style={{ backgroundColor: '#f1f5f9', borderTop: '2px solid #334155', borderBottom: '2px solid #334155' }}><th style={{ padding: '10px', textAlign: 'left', color: '#334155' }}>회원명</th><th style={{ padding: '10px', textAlign: 'left', color: '#334155' }}>수강 정보</th><th style={{ padding: '10px', textAlign: 'left', color: '#334155' }}>배정 요일/시간</th><th style={{ padding: '10px', textAlign: 'center', color: '#334155' }}>진행률</th><th style={{ padding: '10px', textAlign: 'center', color: '#334155' }}>상태</th></tr></thead>
            <tbody>
              {processedStudents.map((student, idx) => {
                const sessionInfo = getStudentSessionInfo(student);
                const isUnpaid = student.paymentType === '미납' || (student.paymentHistory && student.paymentHistory[0]?.method === '미납');
                return (
                  <tr key={idx} style={{ borderBottom: '1px solid #e2e8f0', backgroundColor: idx % 2 === 0 ? 'white' : '#f8fafc' }}>
                    <td style={{ padding: '10px' }}><div style={{ fontWeight: 'bold', fontSize: '14px', color: '#1e293b' }}>{student.name}</div><div style={{ color: '#94a3b8', marginTop: '2px' }}>{student.contact}</div></td>
                    <td style={{ padding: '10px' }}><div style={{ fontWeight: 'bold', color: '#475569' }}>{student.lessonType}</div><div style={{ color: '#64748b' }}>{student.assignedCoach} 코치</div></td>
                    <td style={{ padding: '10px', color: '#334155' }}>{student.lessonDays?.map((d) => `${d}(${student.lessonTimes?.[d] || student.lessonTime || '-'})`).join(', ') || '-'}</td>
                    <td style={{ padding: '10px', textAlign: 'center' }}>{student.isActive !== false && sessionInfo.allowed > 0 ? <span style={{ fontWeight: 'bold', color: '#122B46' }}>{sessionInfo.used} / {sessionInfo.allowed}회</span> : '-'}</td>
                    <td style={{ padding: '10px', textAlign: 'center' }}>{student.isActive === false ? <span style={{ display: 'inline-block', padding: '2px 6px', borderRadius: '4px', backgroundColor: '#f1f5f9', color: '#64748b', fontSize: '10px', fontWeight: 'bold' }}>종료</span> : isUnpaid ? <span style={{ display: 'inline-block', padding: '2px 6px', borderRadius: '4px', backgroundColor: '#fee2e2', color: '#b91c1c', fontSize: '10px', fontWeight: 'bold', marginRight: '4px' }}>미납</span> : sessionInfo.isExpiring ? <span style={{ display: 'inline-block', padding: '2px 6px', borderRadius: '4px', backgroundColor: '#ffedd5', color: '#c2410c', fontSize: '10px', fontWeight: 'bold' }}>만료임박</span> : <span style={{ display: 'inline-block', padding: '2px 6px', borderRadius: '4px', backgroundColor: '#dcfce7', color: '#15803d', fontSize: '10px', fontWeight: 'bold' }}>정상</span>}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
      <style dangerouslySetInnerHTML={{ __html: `
        @import url("https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.css");
        body, .font-sans { font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, system-ui, Roboto, 'Helvetica Neue', 'Segoe UI', 'Apple SD Gothic Neo', 'Noto Sans KR', 'Malgun Gothic', sans-serif !important; }
        .custom-scrollbar::-webkit-scrollbar { width: 6px; height: 6px; } 
        .custom-scrollbar::-webkit-scrollbar-track { background: transparent; } 
        .custom-scrollbar::-webkit-scrollbar-thumb { background-color: #cbd5e1; border-radius: 20px; } 
        .hide-scrollbar::-webkit-scrollbar { display: none; } 
        .hide-scrollbar { -ms-overflow-style: none; scrollbar-width: none; }
      ` }} />
    </div>
  );
}