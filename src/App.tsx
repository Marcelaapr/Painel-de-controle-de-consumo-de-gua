import { useState, FormEvent, useEffect, useMemo } from 'react';
import { Droplet, Save, Calendar, MapPin, Hash, Trash2, BarChart3, Download, Target, TrendingUp, TrendingDown, AlertTriangle, CheckCircle2, Pencil, X, Info, FileSpreadsheet } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend,
} from 'chart.js';
import { Bar } from 'react-chartjs-2';

// Register ChartJS modules
ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend
);

interface WaterRecord {
  id: string;
  date: string;
  sector: string;
  consumption: number; // in m³
  cost?: number; // in R$
}

const SECTORS = ['Geral (Fatura)', 'Cozinha', 'Lavagem', 'Banheiro'];

export default function App() {
  const [records, setRecords] = useState<WaterRecord[]>(() => {
    const saved = localStorage.getItem('quintal_water_records_m3');
    return saved ? JSON.parse(saved) : [];
  });

  const [monthlyGoal, setMonthlyGoal] = useState<string>(() => {
    return localStorage.getItem('quintal_water_goal') || '40';
  });

  const [editingId, setEditingId] = useState<string | null>(null);
  const [date, setDate] = useState(new Date().toISOString().split('T')[0]);
  const [sector, setSector] = useState(SECTORS[0]);
  const [consumption, setConsumption] = useState('');
  const [cost, setCost] = useState('');

  useEffect(() => {
    localStorage.setItem('quintal_water_records_m3', JSON.stringify(records));
  }, [records]);

  useEffect(() => {
    localStorage.setItem('quintal_water_goal', monthlyGoal);
  }, [monthlyGoal]);

  const handleSave = (e: FormEvent) => {
    e.preventDefault();
    if (!date || !sector || !consumption) return;

    const recordData = {
      date,
      sector,
      consumption: parseFloat(consumption),
      cost: cost ? parseFloat(cost) : 0,
    };

    if (editingId) {
      setRecords(records.map(r => 
        r.id === editingId 
          ? { ...r, ...recordData } 
          : r
      ));
      setEditingId(null);
    } else {
      const newRecord: WaterRecord = {
        id: crypto.randomUUID(),
        ...recordData
      };
      setRecords([newRecord, ...records]);
    }

    setConsumption('');
    setCost('');
    setDate(new Date().toISOString().split('T')[0]);
  };

  const startEditing = (record: WaterRecord) => {
    setEditingId(record.id);
    setDate(record.date);
    setSector(record.sector);
    setConsumption(record.consumption.toString());
    setCost(record.cost?.toString() || '');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const cancelEditing = () => {
    setEditingId(null);
    setConsumption('');
    setCost('');
    setDate(new Date().toISOString().split('T')[0]);
  };

  const deleteRecord = (id: string) => {
    if (confirm('Deseja realmente excluir este registro?')) {
      setRecords(records.filter(r => r.id !== id));
      if (editingId === id) cancelEditing();
    }
  };

  const exportToExcel = () => {
    if (records.length === 0) return;
    
    // Prepare data for Excel
    const data = records.map(r => ({
      'Data': new Date(r.date + 'T12:00:00').toLocaleDateString('pt-BR'),
      'Setor': r.sector,
      'Consumo (m³)': r.consumption,
      'Valor (R$)': r.cost || 0
    }));

    // Create worksheet
    const worksheet = XLSX.utils.json_to_sheet(data);
    
    // Create workbook
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Consumo de Água');

    // Automatically adjust column widths
    const max_width = data.reduce((w, r) => Math.max(w, r['Setor'].length), 10);
    worksheet['!cols'] = [
      { wch: 12 }, // Data
      { wch: max_width + 5 }, // Setor
      { wch: 15 }, // Consumo
      { wch: 15 }, // Valor
    ];

    // Generate file and trigger download
    XLSX.writeFile(workbook, `consumo_agua_quintal_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const totalConsumption = records.reduce((sum, r) => sum + r.consumption, 0);
  const totalCost = records.reduce((sum, r) => sum + (r.cost || 0), 0);
  
  // Consumption analysis
  const monthlyStats = useMemo(() => {
    const now = new Date();
    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();

    const lastMonthDate = new Date(currentYear, currentMonth - 1, 1);
    const lastMonth = lastMonthDate.getMonth();
    const lastMonthYear = lastMonthDate.getFullYear();

    const currentTotal = records
      .filter(r => {
        const d = new Date(r.date + 'T12:00:00');
        return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
      })
      .reduce((sum, r) => sum + r.consumption, 0);

    const lastTotal = records
      .filter(r => {
        const d = new Date(r.date + 'T12:00:00');
        return d.getMonth() === lastMonth && d.getFullYear() === lastMonthYear;
      })
      .reduce((sum, r) => sum + r.consumption, 0);

    let variation = 0;
    if (lastTotal > 0) {
      variation = ((currentTotal - lastTotal) / lastTotal) * 100;
    }

    return {
      currentMonthConsumption: currentTotal,
      lastMonthConsumption: lastTotal,
      percentageVariation: variation,
      hasLastMonthData: lastTotal > 0 || records.some(r => {
        const d = new Date(r.date + 'T12:00:00');
        return d.getMonth() === lastMonth && d.getFullYear() === lastMonthYear;
      })
    };
  }, [records]);

  const { currentMonthConsumption, percentageVariation, hasLastMonthData } = monthlyStats;

  const isOverGoal = currentMonthConsumption > parseFloat(monthlyGoal || '0');

  // Group and sort data for the chart
  const chartDataConfig = useMemo(() => {
    const monthlyGroups: { [key: string]: number } = {};
    
    records.forEach(record => {
      const dateObj = new Date(record.date + 'T12:00:00');
      const monthKey = `${dateObj.getFullYear()}-${String(dateObj.getMonth() + 1).padStart(2, '0')}`;
      monthlyGroups[monthKey] = (monthlyGroups[monthKey] || 0) + record.consumption;
    });

    const sortedMonths = Object.keys(monthlyGroups).sort();
    
    const labels = sortedMonths.map(monthStr => {
      const [year, month] = monthStr.split('-');
      const dateObj = new Date(parseInt(year), parseInt(month) - 1);
      return dateObj.toLocaleDateString('pt-BR', { month: 'short', year: '2-digit' }).toUpperCase();
    });

    return {
      labels,
      datasets: [
        {
          label: 'Consumo Mensal (m³)',
          data: sortedMonths.map(month => monthlyGroups[month]),
          backgroundColor: 'rgba(37, 99, 235, 0.6)',
          borderColor: 'rgb(37, 99, 235)',
          borderWidth: 0,
          borderRadius: 8,
          hoverBackgroundColor: 'rgba(37, 99, 235, 0.8)',
        },
      ],
    };
  }, [records]);

  const chartOptions: any = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { display: false },
      tooltip: {
        backgroundColor: '#1a1a1a',
        padding: 12,
        titleFont: { size: 13 },
        bodyFont: { size: 12 },
        displayColors: false,
        callbacks: {
          label: (context: any) => `${context.parsed.y.toLocaleString()} m³`
        }
      },
    },
    scales: {
      y: {
        beginAtZero: true,
        grid: { display: true, color: 'rgba(0, 0, 0, 0.05)' },
        border: { display: false },
        ticks: { font: { size: 10 }, color: '#9ca3af' }
      },
      x: {
        grid: { display: false },
        border: { display: false },
        ticks: { font: { size: 10 }, color: '#6b7280' }
      }
    },
  };

  return (
    <div className="min-h-screen bg-[#f8fafc] text-[#1e293b] font-sans selection:bg-blue-100 p-4 md:p-8">
      <div className="max-w-4xl mx-auto space-y-8">
        {/* Header */}
        <header className="flex flex-col md:flex-row md:items-end justify-between gap-4">
          <div className="space-y-1">
            <div className="flex items-center gap-2 text-blue-600">
              <Droplet className="w-6 h-6" />
              <span className="text-xs font-bold uppercase tracking-widest text-slate-400">Quintal Restô</span>
            </div>
            <h1 id="main-title" className="text-3xl md:text-4xl font-light tracking-tight">
              Acompanhamento de <span className="font-medium text-blue-600">Consumo de Água</span>
            </h1>
          </div>
          
          <div className="flex gap-4">
            <div className="bg-white px-5 py-3 rounded-2xl shadow-sm border border-slate-200">
              <p className="text-[10px] text-slate-400 uppercase tracking-wider font-bold mb-1">Definir Meta (m³)</p>
              <div className="flex items-center gap-2">
                <Target className="w-4 h-4 text-slate-300" />
                <input 
                  type="number"
                  value={monthlyGoal}
                  onChange={(e) => setMonthlyGoal(e.target.value)}
                  className="w-16 bg-transparent border-none font-medium text-lg outline-none focus:text-blue-600 transition-colors"
                />
              </div>
            </div>

            <div className="bg-white px-6 py-3 rounded-2xl shadow-sm border border-slate-200">
              <p className="text-[10px] text-slate-400 uppercase tracking-wider font-bold mb-1">Custo Total</p>
              <p className="text-2xl font-light italic text-blue-600">
                <span className="text-sm font-normal not-italic opacity-50 mr-1">R$</span>{totalCost.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}
              </p>
            </div>

            <div className="bg-white px-6 py-3 rounded-2xl shadow-sm border border-slate-200">
              <p className="text-[10px] text-slate-400 uppercase tracking-wider font-bold mb-1">m³ Total</p>
              <p className="text-2xl font-light italic text-slate-700">
                {totalConsumption.toLocaleString()} <span className="text-sm font-normal not-italic opacity-50">m³</span>
              </p>
            </div>
          </div>
        </header>

        {/* Input Form */}
        <motion.section 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className={`bg-white rounded-[2rem] p-8 shadow-sm border transition-all duration-300 ${editingId ? 'border-blue-200 ring-4 ring-blue-50' : 'border-slate-200'}`}
        >
          <div className="flex items-center justify-between mb-6">
            <h2 className="text-sm font-bold uppercase tracking-widest text-slate-400 flex items-center gap-2">
              {editingId ? <Pencil className="w-4 h-4" /> : <Save className="w-4 h-4" />}
              {editingId ? 'Editando Registro' : 'Lançar Novo Consumo'}
            </h2>
            {editingId && (
              <button 
                onClick={cancelEditing}
                className="text-xs font-bold uppercase tracking-widest text-rose-500 hover:text-rose-600 flex items-center gap-1"
              >
                <X className="w-3 h-3" /> Cancelar
              </button>
            )}
          </div>

          <form onSubmit={handleSave} className="grid grid-cols-1 md:grid-cols-4 gap-6 items-end">
            <div className="space-y-2">
              <label htmlFor="date" className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5">
                <Calendar className="w-3.5 h-3.5" /> Data da Leitura
              </label>
              <input
                id="date"
                type="date"
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/10 transition-all outline-none text-sm"
                required
              />
            </div>

            <div className="space-y-2">
              <label htmlFor="sector" className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5">
                <MapPin className="w-3.5 h-3.5" /> Setor
              </label>
              <select
                id="sector"
                value={sector}
                onChange={(e) => setSector(e.target.value)}
                className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/10 transition-all outline-none appearance-none text-sm"
                required
              >
                {SECTORS.map(s => (
                  <option key={s} value={s}>{s}</option>
                ))}
              </select>
            </div>

            <div className="space-y-2">
              <label htmlFor="consumption" className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5">
                <Hash className="w-3.5 h-3.5" /> Consumo (m³)
              </label>
              <input
                id="consumption"
                type="number"
                step="0.01"
                placeholder="Ex: 40.5"
                value={consumption}
                onChange={(e) => setConsumption(e.target.value)}
                className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/10 transition-all outline-none text-sm"
                required
              />
            </div>

            <div className="space-y-2">
              <label htmlFor="cost" className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5">
                <span className="text-[10px]">R$</span> Valor da Fatura
              </label>
              <input
                id="cost"
                type="number"
                step="0.01"
                placeholder="0,00"
                value={cost}
                onChange={(e) => setCost(e.target.value)}
                className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 focus:ring-2 focus:ring-blue-500/10 transition-all outline-none text-sm"
              />
            </div>

            <button
              id="save-button"
              type="submit"
              className={`${editingId ? 'bg-amber-500 hover:bg-amber-600' : 'bg-blue-600 hover:bg-blue-700'} text-white rounded-xl px-6 py-3 font-medium transition-all flex items-center justify-center gap-2 active:scale-95 shadow-lg ${editingId ? 'shadow-amber-500/20' : 'shadow-blue-500/20'}`}
            >
              {editingId ? <Pencil className="w-4 h-4" /> : <Save className="w-4 h-4" />}
              {editingId ? 'Atualizar' : 'Registrar'}
            </button>
          </form>
        </motion.section>

        {/* Dashboard Sections */}
        <div className="space-y-12">
          {/* Records Table */}
          <section className="space-y-4">
            <div className="flex items-center justify-between px-2">
              <h2 className="text-lg font-medium text-slate-800">Histórico de Consumo</h2>
              <button
                onClick={exportToExcel}
                disabled={records.length === 0}
                className="flex items-center gap-2 text-xs font-bold uppercase tracking-wider text-emerald-600 hover:text-emerald-700 disabled:opacity-30 transition-opacity"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" /> Exportar Planilha
              </button>
            </div>

            <div className="bg-white rounded-[2rem] overflow-hidden shadow-sm border border-slate-200">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50/50 border-b border-slate-100">
                      <th className="px-8 py-5 text-[11px] font-bold uppercase tracking-[0.1em] text-slate-400">Data</th>
                      <th className="px-8 py-5 text-[11px] font-bold uppercase tracking-[0.1em] text-slate-400">Setor/Tipo</th>
                      <th className="px-8 py-5 text-[11px] font-bold uppercase tracking-[0.1em] text-slate-400">Valor (m³)</th>
                      <th className="px-8 py-5 text-[11px] font-bold uppercase tracking-[0.1em] text-slate-400">Total (R$)</th>
                      <th className="px-8 py-5 text-[11px] font-bold uppercase tracking-[0.1em] text-slate-400 text-right">Ações</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    <AnimatePresence mode="popLayout">
                      {records.map((record) => (
                        <motion.tr
                          key={record.id}
                          layout
                          initial={{ opacity: 0, x: -10 }}
                          animate={{ opacity: 1, x: 0 }}
                          exit={{ opacity: 0, scale: 0.95 }}
                          className={`group transition-colors ${editingId === record.id ? 'bg-blue-50/50' : 'hover:bg-slate-50/30'}`}
                        >
                          <td className="px-8 py-4 font-mono text-xs text-slate-500">
                            {new Date(record.date + 'T12:00:00').toLocaleDateString('pt-BR')}
                          </td>
                          <td className="px-8 py-4">
                            <span className={`px-2.5 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider ${
                              record.sector === 'Geral (Fatura)' ? 'bg-blue-50 text-blue-600' :
                              record.sector === 'Cozinha' ? 'bg-orange-50 text-orange-600' :
                              record.sector === 'Lavagem' ? 'bg-cyan-50 text-cyan-600' :
                              'bg-slate-100 text-slate-600'
                            }`}>
                              {record.sector}
                            </span>
                          </td>
                          <td className="px-8 py-4 font-light italic text-slate-700">
                            {record.consumption.toLocaleString()} <span className="text-[10px] font-normal not-italic opacity-40 uppercase">m³</span>
                          </td>
                          <td className="px-8 py-4 font-light italic text-blue-600">
                            <span className="text-[10px] opacity-60 mr-0.5">R$</span> {record.cost?.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}
                          </td>
                          <td className="px-8 py-4 text-right">
                            <div className="flex items-center justify-end gap-2 opacity-0 group-hover:opacity-100 transition-opacity">
                              <button
                                onClick={() => startEditing(record)}
                                className="p-2 text-slate-300 hover:text-blue-500 transition-colors"
                                title="Editar"
                              >
                                <Pencil className="w-4 h-4" />
                              </button>
                              <button
                                onClick={() => deleteRecord(record.id)}
                                className="p-2 text-slate-300 hover:text-red-500 transition-colors"
                                title="Excluir"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </td>
                        </motion.tr>
                      ))}
                    </AnimatePresence>
                    {records.length === 0 && (
                      <tr>
                        <td colSpan={5} className="px-8 py-20 text-center text-slate-400">
                          <div className="flex flex-col items-center gap-3">
                            <Droplet className="w-8 h-8 opacity-10" />
                            <p className="text-sm font-light italic">Sem registros no momento.</p>
                          </div>
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </section>

          {/* Monthly Consumption Chart & Analytics */}
          <section className="space-y-6">
            <div className="flex items-center gap-2 px-2">
              <BarChart3 className="w-5 h-5 text-blue-600" />
              <h2 className="text-lg font-medium text-slate-800">Evolução do Consumo (m³)</h2>
            </div>
            
            <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
              <div className="lg:col-span-2 bg-white rounded-[2rem] p-8 shadow-sm border border-slate-200 min-h-[350px]">
                {records.length > 0 ? (
                  <div className="h-[300px]">
                    <Bar data={chartDataConfig} options={chartOptions} />
                  </div>
                ) : (
                  <div className="h-[300px] flex flex-col items-center justify-center text-gray-400 gap-3">
                    <BarChart3 className="w-10 h-10 opacity-5" />
                    <p className="text-sm font-light italic">O gráfico será gerado automaticamente.</p>
                  </div>
                )}
              </div>

              {/* Goal Status Widget */}
              <div className="space-y-6">
                <div className={`rounded-[2rem] p-8 h-full flex flex-col justify-between border-2 transition-all duration-500 ${
                  isOverGoal 
                  ? 'bg-rose-50 border-rose-100 shadow-rose-200/20' 
                  : 'bg-emerald-50 border-emerald-100 shadow-emerald-200/20'
                }`}>
                  <div className="space-y-4">
                    <div className="flex items-center justify-between">
                      <span className={`text-[10px] font-bold uppercase tracking-[0.2em] ${isOverGoal ? 'text-rose-600' : 'text-emerald-600'}`}>
                        Status do Mês
                      </span>
                      {isOverGoal ? <AlertTriangle className="w-5 h-5 text-rose-500 animate-bounce" /> : <CheckCircle2 className="w-5 h-5 text-emerald-500" />}
                    </div>

                    <div className="space-y-1">
                      <h3 className={`text-2xl font-medium tracking-tight ${isOverGoal ? 'text-rose-800' : 'text-emerald-800'}`}>
                        {isOverGoal ? 'Meta ultrapassada' : 'Dentro da meta'}
                      </h3>
                      <p className={`text-xs opacity-70 italic ${isOverGoal ? 'text-rose-700' : 'text-emerald-700'}`}>
                        {isOverGoal ? 'Reduza o consumo para economizar.' : 'Excelente gestão de recursos.'}
                      </p>
                    </div>
                  </div>

                  <div className="space-y-6 pt-10">
                    {/* Variation Comparison */}
                    <div className="bg-white/50 rounded-2xl p-4 border border-black/5">
                      <p className="text-[9px] font-bold text-slate-400 uppercase tracking-widest mb-1.5 flex items-center gap-1">
                        <Info className="w-3 h-3" /> Comparativo Mensal
                      </p>
                      {hasLastMonthData ? (
                        <div className="flex items-center gap-2">
                          {percentageVariation > 0 ? (
                            <TrendingUp className="w-4 h-4 text-rose-500" />
                          ) : percentageVariation < 0 ? (
                            <TrendingDown className="w-4 h-4 text-emerald-500" />
                          ) : (
                            <Info className="w-4 h-4 text-slate-400" />
                          )}
                          <span className={`text-sm font-bold ${percentageVariation > 0 ? 'text-rose-600' : percentageVariation < 0 ? 'text-emerald-600' : 'text-slate-600'}`}>
                            {percentageVariation > 0 ? '+' : ''}{percentageVariation.toFixed(1)}% 
                          </span>
                          <span className="text-[10px] text-slate-500 italic">em relação ao mês anterior</span>
                        </div>
                      ) : (
                        <p className="text-[10px] text-slate-400 italic">Sem dados comparativos (mês anterior).</p>
                      )}
                    </div>

                    <div className="space-y-1">
                      <div className="flex items-center justify-between text-[11px] font-bold text-slate-400 uppercase tracking-widest">
                        <span>Meta mensal</span>
                        <span className="text-slate-600">{monthlyGoal} m³</span>
                      </div>
                      <div className="h-1.5 w-full bg-slate-200/50 rounded-full overflow-hidden">
                        <motion.div 
                          initial={{ width: 0 }}
                          animate={{ width: `${Math.min((currentMonthConsumption / parseFloat(monthlyGoal || '1')) * 100, 100)}%` }}
                          className={`h-full rounded-full ${isOverGoal ? 'bg-rose-500' : 'bg-emerald-500'}`}
                        />
                      </div>
                    </div>

                    <div className="flex items-end justify-between">
                      <div className="space-y-0.5">
                        <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest block">Consumo Atual</span>
                        <p className={`text-3xl font-light italic ${isOverGoal ? 'text-rose-900' : 'text-emerald-900'}`}>
                          {currentMonthConsumption.toLocaleString()} <span className="text-sm font-normal not-italic opacity-40">m³</span>
                        </p>
                      </div>
                      <TrendingUp className={`w-10 h-10 opacity-10 ${isOverGoal ? 'text-rose-900' : 'text-emerald-900'}`} />
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </section>
        </div>
      </div>

      <footer className="mt-20 text-center text-[10px] text-slate-400 uppercase tracking-widest font-bold pb-8">
        Quintal Restô &copy; {new Date().getFullYear()} — Monitor de Recursos v2.3
      </footer>
    </div>
  );
}


