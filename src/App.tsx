import React, { useState, useEffect } from 'react';
import { 
  Plus, 
  History, 
  BarChart3, 
  Trash2, 
  Edit2, 
  ChevronLeft, 
  ChevronRight,
  Calendar as CalendarIcon,
  MapPin,
  FileText,
  Save,
  X,
  Upload,
  Download,
  Info
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { 
  format, 
  startOfWeek, 
  endOfWeek, 
  startOfMonth, 
  endOfMonth, 
  startOfYear, 
  endOfYear,
  eachDayOfInterval,
  eachMonthOfInterval,
  isSameDay,
  isSameMonth,
  parseISO,
  subWeeks,
  subMonths,
  subYears,
  addWeeks,
  addMonths,
  addYears
} from 'date-fns';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Legend,
  LineChart,
  Line
} from 'recharts';
import { motion, AnimatePresence } from 'motion/react';
import { ClimbingSession, BOULDERING_GRADES, LEAD_GRADES } from './types';
import { cn } from './lib/utils';

export default function App() {
  const [view, setView] = useState<'form' | 'list' | 'stats'>('form');
  const [sessions, setSessions] = useState<ClimbingSession[]>([]);
  const [gyms, setGyms] = useState<string[]>([]);
  const [editingSession, setEditingSession] = useState<ClimbingSession | null>(null);
  const [loading, setLoading] = useState(true);

  // Stats state
  const [statsRange, setStatsRange] = useState<'week' | 'month' | 'year'>('month');
  const [statsDate, setStatsDate] = useState(new Date());

  useEffect(() => {
    fetchSessions();
    fetchGyms();
  }, []);

  const fetchSessions = async () => {
    try {
      const res = await fetch('/api/sessions');
      const data = await res.json();
      setSessions(data);
    } catch (err) {
      console.error('Failed to fetch sessions', err);
    } finally {
      setLoading(false);
    }
  };

  const fetchGyms = async () => {
    try {
      const res = await fetch('/api/gyms');
      const data = await res.json();
      setGyms(data);
    } catch (err) {
      console.error('Failed to fetch gyms', err);
    }
  };

  const handleSubmit = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const data: any = Object.fromEntries(formData.entries());
    
    // Convert numeric fields
    [...BOULDERING_GRADES, ...LEAD_GRADES].forEach(grade => {
      data[grade.key] = parseFloat(data[grade.key] || '0');
    });

    try {
      const url = editingSession ? `/api/sessions/${editingSession.id}` : '/api/sessions';
      const method = editingSession ? 'PUT' : 'POST';
      
      const res = await fetch(url, {
        method,
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(data),
      });

      if (res.ok) {
        fetchSessions();
        fetchGyms();
        setEditingSession(null);
        setView('list');
      }
    } catch (err) {
      console.error('Failed to save session', err);
    }
  };

  const handleDelete = async (id: number) => {
    try {
      const res = await fetch(`/api/sessions/${id}`, { method: 'DELETE' });
      if (res.ok) {
        fetchSessions();
      } else {
        alert('删除失败');
      }
    } catch (err) {
      console.error('Failed to delete session', err);
      alert('网络错误，删除失败');
    }
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const rawData = XLSX.utils.sheet_to_json(ws);

        if (rawData.length === 0) {
          alert('Excel文件为空');
          return;
        }

        const formatDateForDB = (val: any) => {
          if (!val) return format(new Date(), 'yyyy-MM-dd');
          if (val instanceof Date) return format(val, 'yyyy-MM-dd');
          if (typeof val === 'number') {
            const date = XLSX.SSF.parse_date_code(val);
            return `${date.y}-${String(date.m).padStart(2, '0')}-${String(date.d).padStart(2, '0')}`;
          }
          // Try to clean up string dates like "2026-1-2" -> "2026-01-02"
          const s = String(val).trim();
          if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(s)) {
            const parts = s.split('-');
            return `${parts[0]}-${parts[1].padStart(2, '0')}-${parts[2].padStart(2, '0')}`;
          }
          return s;
        };

        // Map Chinese/Label column names to database keys
        const mappedData = rawData.map((row: any) => {
          const mapped: any = {
            date: formatDateForDB(row['日期'] || row['date']),
            gym: String(row['岩馆'] || row['gym'] || '未知岩馆'),
            notes: String(row['备注'] || row['notes'] || ''),
            bouldering_v0_v1: parseFloat(row['V0-V1'] || row['bouldering_v0_v1'] || 0),
            bouldering_v2: parseFloat(row['V2'] || row['bouldering_v2'] || 0),
            bouldering_v3: parseFloat(row['V3'] || row['bouldering_v3'] || 0),
            bouldering_v4: parseFloat(row['V4'] || row['bouldering_v4'] || 0),
            lead_5_9: parseFloat(row['5.9'] || row['lead_5_9'] || 0),
            lead_5_10a: parseFloat(row['5.10a'] || row['lead_5_10a'] || 0),
            lead_5_10b: parseFloat(row['5.10b'] || row['lead_5_10b'] || 0),
            lead_5_10c: parseFloat(row['5.10c'] || row['lead_5_10c'] || 0),
            lead_5_10d: parseFloat(row['5.10d'] || row['lead_5_10d'] || 0),
            lead_5_11a: parseFloat(row['5.11a'] || row['lead_5_11a'] || 0),
            lead_5_11b: parseFloat(row['5.11b'] || row['lead_5_11b'] || 0),
            lead_5_11c: parseFloat(row['5.11c'] || row['lead_5_11c'] || 0),
            lead_5_11d: parseFloat(row['5.11d'] || row['lead_5_11d'] || 0),
          };
          return mapped;
        });

        const res = await fetch('/api/sessions/bulk', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(mappedData),
        });

        if (res.ok) {
          const result = await res.json();
          alert(`成功导入 ${result.count} 条记录`);
          fetchSessions();
          fetchGyms();
        } else {
          alert('导入失败，请检查文件格式');
        }
      } catch (err) {
        console.error('Import error:', err);
        alert('解析Excel文件失败');
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = '';
  };

  const downloadTemplate = () => {
    const template = [
      {
        '日期': format(new Date(), 'yyyy-MM-dd'),
        '岩馆': '示例岩馆',
        '备注': '备注信息',
        'V0-V1': 0,
        'V2': 0,
        'V3': 0,
        'V4': 0,
        '5.9': 0,
        '5.10a': 0,
        '5.10b': 0,
        '5.10c': 0,
        '5.10d': 0,
        '5.11a': 0,
        '5.11b': 0,
        '5.11c': 0,
        '5.11d': 0
      }
    ];
    const ws = XLSX.utils.json_to_sheet(template);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "ClimbingData");
    XLSX.writeFile(wb, "攀爬导入模板.xlsx");
  };

  const exportData = () => {
    if (sessions.length === 0) {
      alert('没有可导出的数据');
      return;
    }

    const dataToExport = sessions.map(s => ({
      '日期': s.date,
      '岩馆': s.gym,
      '备注': s.notes,
      'V0-V1': s.bouldering_v0_v1,
      'V2': s.bouldering_v2,
      'V3': s.bouldering_v3,
      'V4': s.bouldering_v4,
      '5.9': s.lead_5_9,
      '5.10a': s.lead_5_10a,
      '5.10b': s.lead_5_10b,
      '5.10c': s.lead_5_10c,
      '5.10d': s.lead_5_10d,
      '5.11a': s.lead_5_11a,
      '5.11b': s.lead_5_11b,
      '5.11c': s.lead_5_11c,
      '5.11d': s.lead_5_11d
    }));

    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "ClimbingSessions");
    XLSX.writeFile(wb, `攀爬训练记录_${format(new Date(), 'yyyy-MM-dd')}.xlsx`);
  };

  const safeParseISO = (dateStr: string) => {
    if (!dateStr) return new Date(0);
    try {
      const d = parseISO(dateStr);
      return isNaN(d.getTime()) ? new Date(0) : d;
    } catch {
      return new Date(0);
    }
  };

  const getStatsData = () => {
    let start, end;
    if (statsRange === 'week') {
      start = startOfWeek(statsDate, { weekStartsOn: 1 });
      end = endOfWeek(statsDate, { weekStartsOn: 1 });
      
      const days = eachDayOfInterval({ start, end });
      return days.map(day => {
        const daySessions = sessions.filter(s => isSameDay(safeParseISO(s.date), day));
        const bouldering = daySessions.reduce((acc, s) => acc + s.bouldering_v0_v1 + s.bouldering_v2 + s.bouldering_v3 + s.bouldering_v4, 0);
        const lead = daySessions.reduce((acc, s) => acc + s.lead_5_9 + s.lead_5_10a + s.lead_5_10b + s.lead_5_10c + s.lead_5_10d + s.lead_5_11a + s.lead_5_11b + s.lead_5_11c + s.lead_5_11d, 0);
        return {
          name: format(day, 'EEE'),
          date: format(day, 'yyyy-MM-dd'),
          bouldering,
          lead,
          total: bouldering + lead
        };
      });
    } else if (statsRange === 'month') {
      start = startOfMonth(statsDate);
      end = endOfMonth(statsDate);
      
      const days = eachDayOfInterval({ start, end });
      return days.map(day => {
        const daySessions = sessions.filter(s => isSameDay(safeParseISO(s.date), day));
        const bouldering = daySessions.reduce((acc, s) => acc + s.bouldering_v0_v1 + s.bouldering_v2 + s.bouldering_v3 + s.bouldering_v4, 0);
        const lead = daySessions.reduce((acc, s) => acc + s.lead_5_9 + s.lead_5_10a + s.lead_5_10b + s.lead_5_10c + s.lead_5_10d + s.lead_5_11a + s.lead_5_11b + s.lead_5_11c + s.lead_5_11d, 0);
        return {
          name: format(day, 'dd'),
          date: format(day, 'yyyy-MM-dd'),
          bouldering,
          lead,
          total: bouldering + lead
        };
      });
    } else {
      start = startOfYear(statsDate);
      end = endOfYear(statsDate);
      
      const months = eachMonthOfInterval({ start, end });
      return months.map(month => {
        const monthSessions = sessions.filter(s => isSameMonth(safeParseISO(s.date), month));
        const bouldering = monthSessions.reduce((acc, s) => acc + s.bouldering_v0_v1 + s.bouldering_v2 + s.bouldering_v3 + s.bouldering_v4, 0);
        const lead = monthSessions.reduce((acc, s) => acc + s.lead_5_9 + s.lead_5_10a + s.lead_5_10b + s.lead_5_10c + s.lead_5_10d + s.lead_5_11a + s.lead_5_11b + s.lead_5_11c + s.lead_5_11d, 0);
        return {
          name: format(month, 'MMM'),
          date: format(month, 'yyyy-MM'),
          bouldering,
          lead,
          total: bouldering + lead
        };
      });
    }
  };

  const getGradeDistribution = () => {
    let start, end;
    if (statsRange === 'week') {
      start = startOfWeek(statsDate, { weekStartsOn: 1 });
      end = endOfWeek(statsDate, { weekStartsOn: 1 });
    } else if (statsRange === 'month') {
      start = startOfMonth(statsDate);
      end = endOfMonth(statsDate);
    } else {
      start = startOfYear(statsDate);
      end = endOfYear(statsDate);
    }

    const filteredSessions = sessions.filter(s => {
      const d = safeParseISO(s.date);
      return d >= start && d <= end;
    });

    const boulderingDist = BOULDERING_GRADES.map(g => ({
      name: g.label,
      count: filteredSessions.reduce((acc, s) => acc + (s as any)[g.key], 0)
    })).filter(d => d.count > 0);

    const leadDist = LEAD_GRADES.map(g => ({
      name: g.label,
      count: filteredSessions.reduce((acc, s) => acc + (s as any)[g.key], 0)
    })).filter(d => d.count > 0);

    return { boulderingDist, leadDist };
  };

  const statsData = getStatsData();
  const { boulderingDist, leadDist } = getGradeDistribution();

  return (
    <div className="min-h-screen bg-zinc-50 pb-20 md:pb-0">
      {/* Header */}
      <header className="sticky top-0 z-30 glass px-4 py-4 flex items-center justify-between">
        <h1 className="text-xl font-bold tracking-tight flex items-center gap-2">
          <div className="w-8 h-8 bg-zinc-900 rounded-lg flex items-center justify-center text-white">
            <BarChart3 size={18} />
          </div>
          ClimbLog
        </h1>
        <div className="flex gap-2">
          <button 
            onClick={() => { setEditingSession(null); setView('form'); }}
            className={cn(
              "p-2 rounded-full transition-colors",
              view === 'form' ? "bg-zinc-900 text-white" : "hover:bg-zinc-200 text-zinc-600"
            )}
          >
            <Plus size={20} />
          </button>
          <button 
            onClick={() => setView('list')}
            className={cn(
              "p-2 rounded-full transition-colors",
              view === 'list' ? "bg-zinc-900 text-white" : "hover:bg-zinc-200 text-zinc-600"
            )}
          >
            <History size={20} />
          </button>
          <button 
            onClick={() => setView('stats')}
            className={cn(
              "p-2 rounded-full transition-colors",
              view === 'stats' ? "bg-zinc-900 text-white" : "hover:bg-zinc-200 text-zinc-600"
            )}
          >
            <BarChart3 size={20} />
          </button>
        </div>
      </header>

      <main className="max-w-3xl mx-auto p-4 md:p-8">
        <AnimatePresence mode="wait">
          {view === 'form' && (
            <motion.div
              key="form"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <h2 className="text-2xl font-bold">{editingSession ? '编辑训练记录' : '记录新训练'}</h2>
                {editingSession && (
                  <button onClick={() => { setEditingSession(null); setView('list'); }} className="text-zinc-500 hover:text-zinc-900">
                    <X size={20} />
                  </button>
                )}
              </div>

              <form onSubmit={handleSubmit} className="space-y-8">
                {/* Basic Info */}
                <section className="bg-white p-6 rounded-2xl shadow-sm border border-zinc-200 space-y-4">
                  <h3 className="text-sm font-semibold uppercase tracking-wider text-zinc-400 flex items-center gap-2">
                    <CalendarIcon size={14} /> 基础信息
                  </h3>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="text-sm font-medium">训练日期</label>
                      <input 
                        type="date" 
                        name="date" 
                        required 
                        defaultValue={editingSession?.date || format(new Date(), 'yyyy-MM-dd')}
                        className="w-full p-2.5 bg-zinc-50 border border-zinc-200 rounded-xl focus:ring-2 focus:ring-zinc-900 outline-none transition-all"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-sm font-medium">训练岩馆</label>
                      <div className="relative">
                        <input 
                          list="gym-list"
                          name="gym" 
                          required 
                          defaultValue={editingSession?.gym || ''}
                          placeholder="选择或输入岩馆"
                          className="w-full p-2.5 bg-zinc-50 border border-zinc-200 rounded-xl focus:ring-2 focus:ring-zinc-900 outline-none transition-all"
                        />
                        <datalist id="gym-list">
                          {gyms.map(g => <option key={g} value={g} />)}
                        </datalist>
                      </div>
                    </div>
                  </div>
                  <div className="space-y-1">
                    <label className="text-sm font-medium">备注 (可选)</label>
                    <textarea 
                      name="notes" 
                      defaultValue={editingSession?.notes || ''}
                      rows={2}
                      className="w-full p-2.5 bg-zinc-50 border border-zinc-200 rounded-xl focus:ring-2 focus:ring-zinc-900 outline-none transition-all resize-none"
                    />
                  </div>
                </section>

                {/* Bouldering */}
                <section className="bg-white p-6 rounded-2xl shadow-sm border border-zinc-200 space-y-4">
                  <h3 className="text-sm font-semibold uppercase tracking-wider text-zinc-400 flex items-center gap-2">
                    抱石数量 (按级别)
                  </h3>
                  <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
                    {BOULDERING_GRADES.map(grade => (
                      <div key={grade.key} className="space-y-1">
                        <label className="text-xs font-medium text-zinc-500">{grade.label}</label>
                        <input 
                          type="number" 
                          name={grade.key} 
                          step="0.5"
                          min="0"
                          defaultValue={editingSession ? (editingSession as any)[grade.key] : 0}
                          className="w-full p-2.5 bg-zinc-50 border border-zinc-200 rounded-xl focus:ring-2 focus:ring-zinc-900 outline-none transition-all"
                        />
                      </div>
                    ))}
                  </div>
                </section>

                {/* Lead/Difficulty */}
                <section className="bg-white p-6 rounded-2xl shadow-sm border border-zinc-200 space-y-4">
                  <h3 className="text-sm font-semibold uppercase tracking-wider text-zinc-400 flex items-center gap-2">
                    难度数量 (按级别)
                  </h3>
                  <div className="grid grid-cols-3 md:grid-cols-5 gap-4">
                    {LEAD_GRADES.map(grade => (
                      <div key={grade.key} className="space-y-1">
                        <label className="text-xs font-medium text-zinc-500">{grade.label}</label>
                        <input 
                          type="number" 
                          name={grade.key} 
                          step="0.5"
                          min="0"
                          defaultValue={editingSession ? (editingSession as any)[grade.key] : 0}
                          className="w-full p-2.5 bg-zinc-50 border border-zinc-200 rounded-xl focus:ring-2 focus:ring-zinc-900 outline-none transition-all"
                        />
                      </div>
                    ))}
                  </div>
                </section>

                <button 
                  type="submit"
                  className="w-full py-4 bg-zinc-900 text-white rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-zinc-800 transition-all active:scale-[0.98]"
                >
                  <Save size={20} />
                  {editingSession ? '更新记录' : '保存训练记录'}
                </button>
              </form>
            </motion.div>
          )}

          {view === 'list' && (
            <motion.div
              key="list"
              initial={{ opacity: 0, x: 10 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -10 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <h2 className="text-2xl font-bold">历史记录</h2>
                <div className="flex gap-2">
                  <button 
                    onClick={exportData}
                    className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-zinc-600 hover:text-zinc-900 bg-white border border-zinc-200 rounded-xl shadow-sm transition-all"
                    title="导出所有数据到Excel"
                  >
                    <Download size={16} />
                    导出数据
                  </button>
                  <button 
                    onClick={downloadTemplate}
                    className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-zinc-600 hover:text-zinc-900 bg-white border border-zinc-200 rounded-xl shadow-sm transition-all"
                    title="下载Excel模板"
                  >
                    模板
                  </button>
                  <label className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-white bg-zinc-900 hover:bg-zinc-800 rounded-xl shadow-sm cursor-pointer transition-all">
                    <Upload size={16} />
                    导入Excel
                    <input 
                      type="file" 
                      accept=".xlsx, .xls" 
                      className="hidden" 
                      onChange={handleImport}
                    />
                  </label>
                </div>
              </div>

              <div className="bg-blue-50 border border-blue-100 p-4 rounded-2xl flex items-start gap-3">
                <Info size={18} className="text-blue-500 mt-0.5 shrink-0" />
                <div className="text-sm text-blue-700">
                  <p className="font-bold mb-1">导入提示：</p>
                  <p>请确保Excel表格的列名与模板一致。日期格式建议为 YYYY-MM-DD。</p>
                </div>
              </div>

              {loading ? (
                <div className="flex justify-center py-20">
                  <div className="w-8 h-8 border-4 border-zinc-200 border-t-zinc-900 rounded-full animate-spin" />
                </div>
              ) : sessions.length === 0 ? (
                <div className="text-center py-20 bg-white rounded-3xl border border-dashed border-zinc-300">
                  <p className="text-zinc-400">还没有任何记录，开始你的第一次训练吧！</p>
                </div>
              ) : (
                <div className="space-y-4">
                  {sessions.map(session => (
                    <div key={session.id} className="bg-white p-5 rounded-2xl shadow-sm border border-zinc-200 group">
                      <div className="flex justify-between items-start mb-3">
                        <div>
                          <p className="text-sm font-bold text-zinc-400">{format(safeParseISO(session.date), 'yyyy年MM月dd日')}</p>
                          <h3 className="text-lg font-bold flex items-center gap-1.5">
                            <MapPin size={16} className="text-zinc-400" />
                            {session.gym}
                          </h3>
                        </div>
                        <div className="flex gap-1 md:opacity-0 md:group-hover:opacity-100 transition-opacity">
                          <button 
                            onClick={() => { setEditingSession(session); setView('form'); }}
                            className="p-2 hover:bg-zinc-100 rounded-lg text-zinc-500"
                          >
                            <Edit2 size={16} />
                          </button>
                          <button 
                            onClick={() => handleDelete(session.id!)}
                            className="p-2 hover:bg-red-50 rounded-lg text-red-500"
                          >
                            <Trash2 size={16} />
                          </button>
                        </div>
                      </div>
                      
                      <div className="flex flex-wrap gap-4 mb-3">
                        <div className="px-3 py-1.5 bg-blue-50 text-blue-700 rounded-lg text-sm font-medium">
                          抱石: {session.bouldering_v0_v1 + session.bouldering_v2 + session.bouldering_v3 + session.bouldering_v4} 条
                        </div>
                        <div className="px-3 py-1.5 bg-emerald-50 text-emerald-700 rounded-lg text-sm font-medium">
                          难度: {session.lead_5_9 + session.lead_5_10a + session.lead_5_10b + session.lead_5_10c + session.lead_5_10d + session.lead_5_11a + session.lead_5_11b + session.lead_5_11c + session.lead_5_11d} 条
                        </div>
                      </div>

                      {session.notes && (
                        <div className="flex items-start gap-2 text-sm text-zinc-500 bg-zinc-50 p-3 rounded-xl">
                          <FileText size={14} className="mt-0.5 shrink-0" />
                          <p className="italic">{session.notes}</p>
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              )}
            </motion.div>
          )}

          {view === 'stats' && (
            <motion.div
              key="stats"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.98 }}
              className="space-y-6"
            >
              <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                <h2 className="text-2xl font-bold">训练统计</h2>
                <div className="flex bg-zinc-200 p-1 rounded-xl">
                  {(['week', 'month', 'year'] as const).map(range => (
                    <button
                      key={range}
                      onClick={() => setStatsRange(range)}
                      className={cn(
                        "px-4 py-1.5 rounded-lg text-sm font-medium transition-all",
                        statsRange === range ? "bg-white shadow-sm text-zinc-900" : "text-zinc-500 hover:text-zinc-700"
                      )}
                    >
                      {range === 'week' ? '周' : range === 'month' ? '月' : '年'}
                    </button>
                  ))}
                </div>
              </div>

              <div className="flex items-center justify-between bg-white p-4 rounded-2xl border border-zinc-200 shadow-sm">
                <button 
                  onClick={() => {
                    if (statsRange === 'week') setStatsDate(subWeeks(statsDate, 1));
                    else if (statsRange === 'month') setStatsDate(subMonths(statsDate, 1));
                    else setStatsDate(subYears(statsDate, 1));
                  }}
                  className="p-2 hover:bg-zinc-100 rounded-full"
                >
                  <ChevronLeft size={20} />
                </button>
                <span className="font-bold text-lg">
                  {statsRange === 'week' && `${format(startOfWeek(statsDate, { weekStartsOn: 1 }), 'MM/dd')} - ${format(endOfWeek(statsDate, { weekStartsOn: 1 }), 'MM/dd')}`}
                  {statsRange === 'month' && format(statsDate, 'yyyy年MM月')}
                  {statsRange === 'year' && format(statsDate, 'yyyy年')}
                </span>
                <button 
                  onClick={() => {
                    if (statsRange === 'week') setStatsDate(addWeeks(statsDate, 1));
                    else if (statsRange === 'month') setStatsDate(addMonths(statsDate, 1));
                    else setStatsDate(addYears(statsDate, 1));
                  }}
                  className="p-2 hover:bg-zinc-100 rounded-full"
                >
                  <ChevronRight size={20} />
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm">
                  <p className="text-zinc-400 text-sm font-medium mb-1">总攀爬条数</p>
                  <p className="text-3xl font-bold">{statsData.reduce((acc, d) => acc + d.total, 0)}</p>
                </div>
                <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm">
                  <p className="text-zinc-400 text-sm font-medium mb-1">抱石总数</p>
                  <p className="text-3xl font-bold text-blue-600">{statsData.reduce((acc, d) => acc + d.bouldering, 0)}</p>
                </div>
                <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm">
                  <p className="text-zinc-400 text-sm font-medium mb-1">难度总数</p>
                  <p className="text-3xl font-bold text-emerald-600">{statsData.reduce((acc, d) => acc + d.lead, 0)}</p>
                </div>
              </div>

              <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm h-[400px]">
                <h3 className="text-lg font-bold mb-6">训练趋势</h3>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={statsData}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f0f0f0" />
                    <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fill: '#a1a1aa', fontSize: 12 }} />
                    <YAxis axisLine={false} tickLine={false} tick={{ fill: '#a1a1aa', fontSize: 12 }} />
                    <Tooltip 
                      cursor={{ fill: '#f4f4f5' }}
                      contentStyle={{ borderRadius: '16px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                    />
                    <Legend iconType="circle" wrapperStyle={{ paddingTop: '20px' }} />
                    <Bar dataKey="bouldering" name="抱石" fill="#3b82f6" radius={[4, 4, 0, 0]} stackId="a" />
                    <Bar dataKey="lead" name="难度" fill="#10b981" radius={[4, 4, 0, 0]} stackId="a" />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm">
                  <h3 className="text-lg font-bold mb-6 flex items-center gap-2">
                    <div className="w-2 h-6 bg-blue-500 rounded-full" />
                    抱石级别分布
                  </h3>
                  {boulderingDist.length > 0 ? (
                    <div className="h-[300px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={boulderingDist} layout="vertical">
                          <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f0f0f0" />
                          <XAxis type="number" hide />
                          <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} width={60} />
                          <Tooltip 
                            cursor={{ fill: '#f4f4f5' }}
                            contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }}
                          />
                          <Bar dataKey="count" name="条数" fill="#3b82f6" radius={[0, 4, 4, 0]} label={{ position: 'right', fill: '#64748b', fontSize: 12 }} />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-[300px] flex items-center justify-center text-zinc-400 italic">
                      暂无抱石记录
                    </div>
                  )}
                </div>

                <div className="bg-white p-6 rounded-3xl border border-zinc-200 shadow-sm">
                  <h3 className="text-lg font-bold mb-6 flex items-center gap-2">
                    <div className="w-2 h-6 bg-emerald-500 rounded-full" />
                    难度级别分布
                  </h3>
                  {leadDist.length > 0 ? (
                    <div className="h-[300px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={leadDist} layout="vertical">
                          <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f0f0f0" />
                          <XAxis type="number" hide />
                          <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} width={60} />
                          <Tooltip 
                            cursor={{ fill: '#f4f4f5' }}
                            contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }}
                          />
                          <Bar dataKey="count" name="条数" fill="#10b981" radius={[0, 4, 4, 0]} label={{ position: 'right', fill: '#64748b', fontSize: 12 }} />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  ) : (
                    <div className="h-[300px] flex items-center justify-center text-zinc-400 italic">
                      暂无难度记录
                    </div>
                  )}
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Mobile Nav */}
      <nav className="md:hidden fixed bottom-0 left-0 right-0 glass border-t border-zinc-200 px-6 py-3 flex justify-between items-center z-40">
        <button 
          onClick={() => { setEditingSession(null); setView('form'); }}
          className={cn("flex flex-col items-center gap-1", view === 'form' ? "text-zinc-900" : "text-zinc-400")}
        >
          <Plus size={24} />
          <span className="text-[10px] font-bold uppercase tracking-widest">记录</span>
        </button>
        <button 
          onClick={() => setView('list')}
          className={cn("flex flex-col items-center gap-1", view === 'list' ? "text-zinc-900" : "text-zinc-400")}
        >
          <History size={24} />
          <span className="text-[10px] font-bold uppercase tracking-widest">历史</span>
        </button>
        <button 
          onClick={() => setView('stats')}
          className={cn("flex flex-col items-center gap-1", view === 'stats' ? "text-zinc-900" : "text-zinc-400")}
        >
          <BarChart3 size={24} />
          <span className="text-[10px] font-bold uppercase tracking-widest">统计</span>
        </button>
      </nav>
    </div>
  );
}
