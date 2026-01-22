
import React, { useState, useEffect, useMemo } from 'react';
import { 
  Plus, 
  Trash2, 
  Download, 
  Search, 
  Share2, 
  CheckCircle, 
  Clock, 
  Info, 
  RotateCcw, 
  Mic, 
  MicOff,
  User as UserIcon,
  LogOut,
  X,
  FileSpreadsheet,
  AlertCircle
} from 'lucide-react';
import { 
  PieChart, 
  Pie, 
  Cell, 
  ResponsiveContainer, 
  Tooltip as RechartsTooltip, 
  Legend 
} from 'recharts';
import * as XLSX from 'xlsx';
import { Activity, ActivityStatus, User, StatusCounts } from './types';

const App: React.FC = () => {
  const [activities, setActivities] = useState<Activity[]>([]);
  const [user, setUser] = useState<User>({ name: '', email: '', isAdmin: false, isLoggedIn: false });
  const [search, setSearch] = useState('');
  const [isObserving, setIsObserving] = useState<{ id: string, type: ActivityStatus } | null>(null);
  const [observationText, setObservationText] = useState('');
  const [isRecording, setIsRecording] = useState(false);
  const [activeInstruction, setActiveInstruction] = useState<Activity | null>(null);
  const [isLoading, setIsLoading] = useState(false);

  // Carregamento inicial do localStorage
  useEffect(() => {
    const saved = localStorage.getItem('executive_activities');
    if (saved) {
      try {
        setActivities(JSON.parse(saved));
      } catch (e) {
        console.error("Erro ao carregar atividades salvas", e);
      }
    }
  }, []);

  // Persistência automática ao mudar atividades
  useEffect(() => {
    if (activities.length > 0) {
      localStorage.setItem('executive_activities', JSON.stringify(activities));
    }
  }, [activities]);

  // Login simulado (conforme solicitado para diferenciar Admin de Visualizadores)
  const toggleLogin = () => {
    if (user.isLoggedIn) {
      setUser({ name: '', email: '', isAdmin: false, isLoggedIn: false });
    } else {
      setUser({ name: 'Administrador', email: 'admin@gestao.com', isAdmin: true, isLoggedIn: true });
    }
  };

  // Processamento real do arquivo Excel/CSV
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!user.isAdmin) return;
    const file = e.target.files?.[0];
    if (!file) return;

    setIsLoading(true);
    const reader = new FileReader();
    
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        
        // Converte planilha para JSON
        const rawData: any[] = XLSX.utils.sheet_to_json(ws);
        
        if (rawData.length === 0) {
            alert("A planilha parece estar vazia.");
            setIsLoading(false);
            return;
        }

        // Mapeamento flexível de colunas solicitado: ATIVIDADES, ORDEM, DATA, EXECUTANTE
        const parsedActivities: Activity[] = rawData.map((row: any, index: number) => {
          const getVal = (keys: string[]) => {
            const found = Object.keys(row).find(k => 
                keys.includes(k.trim().toUpperCase()) || 
                keys.includes(k.trim().toLowerCase())
            );
            return found ? row[found] : '';
          };

          return {
            id: `act-${Date.now()}-${index}`,
            order: String(getVal(['ORDEM', 'ORDER', 'NÚMERO DA ORDEM', 'NUMERO DA ORDEM']) || ''),
            description: String(getVal(['ATIVIDADES', 'ATIVIDADE', 'DESCRIPTION', 'ATIVIDADE DETALHADA']) || ''),
            date: String(getVal(['DATA', 'DATE', 'DADOS']) || ''),
            performer: String(getVal(['EXECUTANTE', 'RESPONSÁVEL', 'RESPONSAVEL', 'NOME DO EXECUTANTE']) || ''),
            status: ActivityStatus.PENDING,
            observations: ''
          };
        }).filter(a => a.description || a.order);

        setActivities(parsedActivities);
        localStorage.setItem('executive_activities', JSON.stringify(parsedActivities));
        alert(`${parsedActivities.length} atividades importadas com sucesso!`);
      } catch (error) {
        console.error("Erro ao processar arquivo:", error);
        alert("Erro ao ler a planilha. Verifique se o formato está correto.");
      } finally {
        setIsLoading(false);
        e.target.value = '';
      }
    };

    reader.onerror = () => {
      alert("Erro na leitura do arquivo.");
      setIsLoading(false);
    };

    reader.readAsBinaryString(file);
  };

  const clearData = () => {
    if (!user.isAdmin) return;
    if (window.confirm('Deseja realmente apagar toda a planilha e carregar uma nova?')) {
      setActivities([]);
      localStorage.removeItem('executive_activities');
    }
  };

  const exportReport = () => {
    const ws = XLSX.utils.json_to_sheet(activities.map(a => ({
      'ORDEM': a.order,
      'ATIVIDADE': a.description,
      'DATA': a.date,
      'EXECUTANTE': a.performer,
      'STATUS': a.status,
      'OBSERVAÇÕES': a.observations || ''
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Atividades");
    XLSX.writeFile(wb, `relatorio-atividades-${new Date().toLocaleDateString('pt-BR').replace(/\//g, '-')}.xlsx`);
  };

  // Funções de Status e Refazer
  const updateStatus = (id: string, status: ActivityStatus, obs: string = '') => {
    setActivities(prev => prev.map(a => a.id === id ? { ...a, status, observations: obs } : a));
    setIsObserving(null);
    setObservationText('');
  };

  const handleRedo = (id: string) => {
    setActivities(prev => prev.map(a => a.id === id ? { ...a, status: ActivityStatus.PENDING, observations: '' } : a));
  };

  // Filtros e Gráficos
  const filteredActivities = useMemo(() => {
    return activities.filter(a => 
      a.description.toLowerCase().includes(search.toLowerCase()) ||
      a.performer.toLowerCase().includes(search.toLowerCase()) ||
      a.order.toLowerCase().includes(search.toLowerCase()) ||
      a.status.toLowerCase().includes(search.toLowerCase())
    );
  }, [activities, search]);

  const stats = useMemo(() => {
    return {
      pending: activities.filter(a => a.status === ActivityStatus.PENDING).length,
      completed: activities.filter(a => a.status === ActivityStatus.COMPLETED).length,
      rescheduled: activities.filter(a => a.status === ActivityStatus.RESCHEDULED).length,
      total: activities.length
    };
  }, [activities]);

  const pieData = [
    { name: 'Pendente', value: stats.pending, color: '#94a3b8' },
    { name: 'Concluído', value: stats.completed, color: '#22c55e' },
    { name: 'Reprogramado', value: stats.rescheduled, color: '#f59e0b' },
  ].filter(d => d.value > 0);

  // Reconhecimento de Voz para Observações
  const startRecording = () => {
    const Recognition = (window as any).webkitSpeechRecognition || (window as any).SpeechRecognition;
    if (!Recognition) {
      alert("Seu navegador não suporta reconhecimento de voz.");
      return;
    }
    
    const recognition = new Recognition();
    recognition.lang = 'pt-BR';
    recognition.continuous = false;
    recognition.interimResults = false;

    recognition.onstart = () => setIsRecording(true);
    recognition.onend = () => setIsRecording(false);
    recognition.onerror = () => setIsRecording(false);
    recognition.onresult = (event: any) => {
      const transcript = event.results[0][0].transcript;
      setObservationText(prev => prev ? prev + ' ' + transcript : transcript);
    };
    recognition.start();
  };

  return (
    <div className="min-h-screen pb-20 flex flex-col font-sans">
      {/* Header Premium */}
      <header className="bg-white border-b sticky top-0 z-30 shadow-sm px-4">
        <div className="max-w-7xl mx-auto h-20 flex items-center justify-between">
          <div className="flex items-center gap-4">
            <div className="w-12 h-12 bg-indigo-600 rounded-2xl flex items-center justify-center shadow-lg shadow-indigo-100 transition-transform hover:rotate-3">
              <FileSpreadsheet className="text-white w-7 h-7" />
            </div>
            <div>
              <h1 className="font-extrabold text-xl text-gray-900 tracking-tight">Gestor de Atividades</h1>
              <p className="text-[10px] text-gray-400 font-bold uppercase tracking-widest">Controle Executivo Diário</p>
            </div>
          </div>

          <div className="flex items-center gap-3">
            {user.isAdmin && (
              <button 
                onClick={clearData}
                className="text-red-500 hover:bg-red-50 p-2.5 rounded-xl transition-all flex items-center gap-2 text-sm font-bold"
                title="Apagar e Carregar Nova"
              >
                <Trash2 size={20} />
                <span className="hidden md:inline">Limpar Planilha</span>
              </button>
            )}
            
            <button 
              onClick={exportReport}
              disabled={activities.length === 0}
              className="text-gray-600 hover:bg-gray-100 disabled:opacity-30 p-2.5 rounded-xl transition-all flex items-center gap-2 text-sm font-bold"
            >
              <Download size={20} />
              <span className="hidden md:inline">Relatórios</span>
            </button>

            <button 
              onClick={toggleLogin}
              className={`flex items-center gap-2 px-6 py-3 rounded-2xl transition-all text-sm font-black shadow-md ${
                user.isLoggedIn 
                  ? 'bg-gray-100 text-gray-700 hover:bg-gray-200' 
                  : 'bg-indigo-600 text-white hover:bg-indigo-700 hover:shadow-indigo-100 hover:-translate-y-0.5'
              }`}
            >
              {user.isLoggedIn ? <LogOut size={18} /> : <UserIcon size={18} />}
              {user.isLoggedIn ? 'Sair' : 'Login Admin'}
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 mt-10 space-y-8 w-full flex-1">
        {/* Dashboard com Gráfico Pizza */}
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
          <div className="bg-white p-8 rounded-[32px] shadow-sm border border-gray-100 flex flex-col items-center">
            <div className="w-full flex justify-between items-center mb-6">
              <h2 className="text-xs font-black text-gray-400 uppercase tracking-widest">Resumo de Status</h2>
              <span className="bg-gray-100 text-gray-600 px-3 py-1 rounded-full text-[10px] font-bold">{stats.total} Atividades</span>
            </div>
            <div className="h-64 w-full">
              {activities.length > 0 ? (
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={pieData}
                      cx="50%"
                      cy="50%"
                      innerRadius={70}
                      outerRadius={95}
                      paddingAngle={5}
                      dataKey="value"
                      stroke="none"
                    >
                      {pieData.map((entry, index) => (
                        <Cell key={`cell-${index}`} fill={entry.color} />
                      ))}
                    </Pie>
                    <RechartsTooltip />
                    <Legend iconType="circle" />
                  </PieChart>
                </ResponsiveContainer>
              ) : (
                <div className="h-full flex flex-col items-center justify-center gap-3 text-gray-300 italic text-sm">
                  <div className="w-16 h-16 bg-gray-50 rounded-full flex items-center justify-center">
                    <Clock size={32} className="opacity-20" />
                  </div>
                  Aguardando dados...
                </div>
              )}
            </div>
          </div>

          <div className="lg:col-span-2 bg-indigo-600 rounded-[32px] p-8 shadow-xl shadow-indigo-100 flex flex-col justify-center text-white relative overflow-hidden">
            <div className="relative z-10 space-y-4">
              <h2 className="text-3xl font-black tracking-tight leading-tight max-w-md">Gerencie sua equipe com precisão executiva.</h2>
              <p className="text-indigo-100 max-w-sm text-sm font-medium">Carregue sua planilha diária, monitore o progresso em tempo real e extraia relatórios detalhados para tomada de decisão.</p>
              <div className="flex flex-wrap gap-4 pt-4">
                <div className="bg-white/10 px-6 py-3 rounded-2xl border border-white/10">
                  <span className="block text-2xl font-black">{stats.completed}</span>
                  <span className="text-[10px] font-bold uppercase tracking-widest opacity-70">Concluídos</span>
                </div>
                <div className="bg-white/10 px-6 py-3 rounded-2xl border border-white/10">
                  <span className="block text-2xl font-black">{stats.pending}</span>
                  <span className="text-[10px] font-bold uppercase tracking-widest opacity-70">Pendentes</span>
                </div>
                <div className="bg-white/10 px-6 py-3 rounded-2xl border border-white/10">
                  <span className="block text-2xl font-black text-amber-300">{stats.rescheduled}</span>
                  <span className="text-[10px] font-bold uppercase tracking-widest opacity-70">Reprogramados</span>
                </div>
              </div>
            </div>
            {/* Elementos Decorativos */}
            <div className="absolute -right-20 -bottom-20 w-80 h-80 bg-white/5 rounded-full blur-3xl"></div>
            <div className="absolute right-10 top-10 opacity-10">
              <FileSpreadsheet size={180} />
            </div>
          </div>
        </div>

        {/* Barra de Filtros e Ações */}
        <div className="flex flex-col md:flex-row gap-4 items-center justify-between">
          <div className="relative w-full md:max-w-lg group">
            <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-gray-400 group-focus-within:text-indigo-500 transition-colors" size={20} />
            <input 
              type="text" 
              placeholder="Localizar por Atividade, Ordem ou Responsável..." 
              className="w-full pl-14 pr-6 py-4.5 bg-white border border-transparent rounded-[24px] focus:ring-4 focus:ring-indigo-50 shadow-sm outline-none transition-all font-semibold text-sm placeholder:text-gray-300"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
          </div>

          <div className="flex items-center gap-4 w-full md:w-auto">
            {user.isAdmin && (
              <label className={`flex-1 md:flex-none flex items-center justify-center gap-3 px-8 py-4.5 bg-indigo-600 text-white rounded-[24px] font-black cursor-pointer hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-200 ${isLoading ? 'opacity-50 pointer-events-none' : ''}`}>
                {isLoading ? <Clock className="animate-spin" size={20} /> : <Plus size={20} />}
                {isLoading ? 'Lendo Arquivo...' : 'Carregar Planilha'}
                <input type="file" className="hidden" accept=".xlsx,.xls,.csv" onChange={handleFileUpload} />
              </label>
            )}
            
            <button 
              onClick={() => {
                navigator.clipboard.writeText(window.location.href);
                alert('Link de acesso compartilhado copiado!');
              }}
              className="flex-1 md:flex-none flex items-center justify-center gap-3 px-8 py-4.5 bg-white text-indigo-600 border-2 border-indigo-50 rounded-[24px] font-black hover:bg-indigo-50 transition-all"
            >
              <Share2 size={20} />
              Compartilhar Link
            </button>
          </div>
        </div>

        {/* Tabela de Atividades */}
        <div className="bg-white rounded-[32px] shadow-sm border border-gray-100 overflow-hidden mb-12">
          <div className="overflow-x-auto scrollbar-thin">
            <table className="w-full text-left">
              <thead className="bg-gray-50/50">
                <tr>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest">Ordem</th>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest">Atividade / Detalhes</th>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest">Executante</th>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest">Data</th>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest text-center">Status</th>
                  <th className="px-8 py-6 text-[11px] font-black text-gray-400 uppercase tracking-widest text-right">Ações</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-50">
                {filteredActivities.length > 0 ? filteredActivities.map(activity => (
                  <tr key={activity.id} className="group hover:bg-indigo-50/30 transition-colors">
                    <td className="px-8 py-6">
                       <span className="font-mono text-xs font-black text-indigo-500 bg-indigo-50 px-3 py-2 rounded-xl border border-indigo-100">
                         {activity.order || '-'}
                       </span>
                    </td>
                    <td className="px-8 py-6 max-w-md">
                      <div className="text-sm font-bold text-gray-900 leading-tight uppercase group-hover:text-indigo-900 transition-colors">
                        {activity.description}
                      </div>
                      {activity.observations && (
                        <div className="mt-3 flex items-start gap-2 text-[11px] text-amber-700 bg-amber-50 p-3 rounded-xl border border-amber-100 font-bold italic">
                          <AlertCircle size={14} className="shrink-0" />
                          <span>{activity.observations}</span>
                        </div>
                      )}
                    </td>
                    <td className="px-8 py-6 whitespace-nowrap">
                      <div className="flex items-center gap-3">
                        <div className="w-10 h-10 rounded-2xl bg-gradient-to-br from-indigo-500 to-purple-500 flex items-center justify-center text-white font-black text-sm shadow-sm">
                          {activity.performer.charAt(0) || '?'}
                        </div>
                        <div className="text-sm font-bold text-gray-700">{activity.performer || 'N/A'}</div>
                      </div>
                    </td>
                    <td className="px-8 py-6 whitespace-nowrap text-xs font-black text-gray-400">
                      {activity.date}
                    </td>
                    <td className="px-8 py-6 whitespace-nowrap text-center">
                      <div className={`inline-flex items-center gap-2 px-4 py-2 rounded-full text-[10px] font-black uppercase tracking-widest border ${
                        activity.status === ActivityStatus.PENDING ? 'bg-blue-50 text-blue-600 border-blue-100' :
                        activity.status === ActivityStatus.COMPLETED ? 'bg-green-50 text-green-600 border-green-100' :
                        'bg-amber-50 text-amber-600 border-amber-100'
                      }`}>
                        {activity.status === ActivityStatus.PENDING && <Clock size={14} />}
                        {activity.status === ActivityStatus.COMPLETED && <CheckCircle size={14} />}
                        {activity.status === ActivityStatus.RESCHEDULED && <AlertCircle size={14} />}
                        {activity.status}
                      </div>
                    </td>
                    <td className="px-8 py-6 whitespace-nowrap text-right">
                      <div className="flex items-center justify-end gap-1 opacity-100 lg:opacity-0 lg:group-hover:opacity-100 transition-all duration-300 scale-90 group-hover:scale-100">
                        {activity.status === ActivityStatus.PENDING ? (
                          <>
                            <button 
                              onClick={() => setIsObserving({ id: activity.id, type: ActivityStatus.COMPLETED })}
                              className="p-3 text-green-600 hover:bg-green-100 rounded-2xl transition-all" 
                              title="Marcar Concluído"
                            >
                              <CheckCircle size={22} />
                            </button>
                            <button 
                              onClick={() => setIsObserving({ id: activity.id, type: ActivityStatus.RESCHEDULED })}
                              className="p-3 text-amber-600 hover:bg-amber-100 rounded-2xl transition-all"
                              title="Reprogramar"
                            >
                              <Clock size={22} />
                            </button>
                          </>
                        ) : (
                          <button 
                            onClick={() => handleRedo(activity.id)}
                            className="p-3 text-indigo-500 hover:bg-indigo-100 rounded-2xl transition-all"
                            title="Refazer Atividade"
                          >
                            <RotateCcw size={22} />
                          </button>
                        )}
                        <button 
                          onClick={() => setActiveInstruction(activity)}
                          className="p-3 text-gray-400 hover:bg-gray-100 rounded-2xl transition-all"
                          title="Instruções de Trabalho"
                        >
                          <Info size={22} />
                        </button>
                      </div>
                    </td>
                  </tr>
                )) : (
                  <tr>
                    <td colSpan={6} className="px-8 py-24 text-center">
                      <div className="flex flex-col items-center justify-center gap-4 text-gray-300">
                        <div className="w-20 h-20 bg-gray-50 rounded-full flex items-center justify-center">
                          <AlertCircle size={40} className="opacity-10" />
                        </div>
                        <p className="text-xl font-black text-gray-400">Nenhum dado encontrado</p>
                        <p className="text-sm font-medium">Use o botão acima para carregar uma nova planilha.</p>
                      </div>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      </main>

      {/* Modal de Observações com Voice-to-Text */}
      {isObserving && (
        <div className="fixed inset-0 bg-gray-950/70 backdrop-blur-xl z-50 flex items-center justify-center p-6">
          <div className="bg-white rounded-[40px] w-full max-w-md shadow-2xl overflow-hidden animate-in zoom-in slide-in-from-bottom-10 duration-500">
            <div className="p-10 pb-6 flex justify-between items-start">
              <div>
                <h3 className="font-black text-2xl text-gray-900 tracking-tight">
                  {isObserving.type === ActivityStatus.COMPLETED ? 'Finalizar Atividade' : 'Reprogramação'}
                </h3>
                <p className="text-[10px] font-black text-gray-400 uppercase tracking-widest mt-1">Registro de Evidências</p>
              </div>
              <button onClick={() => setIsObserving(null)} className="p-2 text-gray-400 hover:text-gray-900 transition-colors">
                <X size={24} />
              </button>
            </div>
            <div className="p-10 pt-2 space-y-8">
              <div className="relative">
                <textarea 
                  className="w-full h-44 p-6 bg-gray-50 border-2 border-transparent rounded-[32px] outline-none focus:bg-white focus:border-indigo-600 transition-all text-sm font-bold text-gray-700 resize-none shadow-inner"
                  placeholder="Relate aqui as observações ou o motivo do reagendamento..."
                  value={observationText}
                  onChange={(e) => setObservationText(e.target.value)}
                />
                <button 
                  onClick={startRecording}
                  className={`absolute bottom-5 right-5 p-5 rounded-2xl transition-all shadow-xl ${
                    isRecording 
                      ? 'bg-red-500 text-white animate-pulse ring-8 ring-red-100' 
                      : 'bg-white text-indigo-600 hover:bg-indigo-600 hover:text-white border-2 border-indigo-50'
                  }`}
                  title="Falar Observação (Voz para Texto)"
                >
                  {isRecording ? <MicOff size={24} /> : <Mic size={24} />}
                </button>
              </div>

              <div className="flex gap-4">
                <button 
                  onClick={() => setIsObserving(null)}
                  className="flex-1 py-5 bg-gray-50 rounded-[24px] font-black text-gray-500 hover:bg-gray-100 transition-colors"
                >
                  Cancelar
                </button>
                <button 
                  onClick={() => updateStatus(isObserving.id, isObserving.type, observationText)}
                  className={`flex-1 py-5 rounded-[24px] font-black text-white shadow-xl shadow-indigo-100 transition-all hover:-translate-y-1 active:scale-95 ${
                    isObserving.type === ActivityStatus.COMPLETED 
                      ? 'bg-green-600' 
                      : 'bg-amber-600'
                  }`}
                >
                  Confirmar
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Modal de Instruções */}
      {activeInstruction && (
        <div className="fixed inset-0 bg-gray-950/70 backdrop-blur-xl z-50 flex items-center justify-center p-6">
          <div className="bg-white rounded-[40px] w-full max-w-xl shadow-2xl overflow-hidden animate-in fade-in zoom-in duration-300">
            <div className="p-10 border-b flex justify-between items-center bg-indigo-600 text-white relative">
              <div className="relative z-10">
                <h3 className="font-black text-2xl">Manual de Execução</h3>
                <p className="text-indigo-200 text-[10px] font-black uppercase tracking-widest mt-1">Procedimentos Padrão</p>
              </div>
              <button onClick={() => setActiveInstruction(null)} className="relative z-10 bg-white/20 p-3 rounded-2xl hover:bg-white/40 transition-colors">
                <X size={20} />
              </button>
              <div className="absolute -right-16 -top-16 w-48 h-48 bg-white/10 rounded-full blur-3xl"></div>
            </div>
            <div className="p-10 space-y-8 max-h-[60vh] overflow-y-auto scrollbar-thin">
              <div className="grid grid-cols-2 gap-8">
                <div className="col-span-2 bg-indigo-50 p-6 rounded-[24px] border border-indigo-100">
                  <span className="text-[10px] font-black text-indigo-400 uppercase tracking-widest block mb-2">Tarefa Selecionada</span>
                  <p className="font-black text-gray-900 text-lg uppercase leading-tight">{activeInstruction.description}</p>
                </div>
                <div className="space-y-1">
                  <span className="text-[10px] font-black text-gray-400 uppercase tracking-widest block">Nº da Ordem</span>
                  <p className="font-mono font-bold text-indigo-600">{activeInstruction.order || 'Sem Identificação'}</p>
                </div>
                <div className="space-y-1">
                  <span className="text-[10px] font-black text-gray-400 uppercase tracking-widest block">Responsável</span>
                  <p className="font-bold text-gray-800">{activeInstruction.performer}</p>
                </div>
              </div>

              <div className="space-y-5">
                <h4 className="text-sm font-black text-gray-900 uppercase tracking-wider border-l-4 border-indigo-600 pl-4">Protocolo de Operação</h4>
                <div className="space-y-3">
                  {[
                    "Confirmar uso completo de EPIs e equipamentos de segurança.",
                    "Isolar e sinalizar o perímetro da atividade operacional.",
                    "Seguir rigorosamente o cronograma de manutenção da ordem.",
                    "Relatar em tempo real qualquer divergência via sistema (botão Voz).",
                    "Garantir a organização total da área após o encerramento."
                  ].map((step, idx) => (
                    <div key={idx} className="flex gap-4 items-center bg-gray-50 p-4 rounded-2xl border border-transparent hover:border-indigo-100 transition-colors">
                      <div className="w-7 h-7 shrink-0 bg-white rounded-lg flex items-center justify-center text-[10px] font-black text-indigo-500 shadow-sm">0{idx+1}</div>
                      <p className="text-sm font-bold text-gray-600 leading-tight">{step}</p>
                    </div>
                  ))}
                </div>
              </div>

              <button 
                onClick={() => setActiveInstruction(null)}
                className="w-full py-5 bg-gray-900 text-white rounded-[24px] font-black uppercase tracking-widest text-xs hover:bg-black transition-all shadow-xl active:scale-95"
              >
                Voltar ao Painel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Footer Branding */}
      <footer className="mt-auto py-12 border-t bg-white">
        <div className="max-w-7xl mx-auto px-4 flex flex-col md:flex-row justify-between items-center gap-6">
          <div className="flex items-center gap-3 opacity-40">
             <FileSpreadsheet size={24} className="text-indigo-600" />
             <span className="font-black text-lg tracking-tighter">GESTOR PRO</span>
          </div>
          <p className="text-[10px] font-black text-gray-300 uppercase tracking-[0.3em]">
            © 2024 MONITORAMENTO EXECUTIVO DIÁRIO - VERSÃO 3.0
          </p>
          <div className="flex items-center gap-6">
             <div className="flex items-center gap-2">
                <div className="w-2 h-2 rounded-full bg-green-500 animate-pulse"></div>
                <span className="text-[10px] font-black text-gray-400 uppercase">Sistema Online</span>
             </div>
          </div>
        </div>
      </footer>
    </div>
  );
};

export default App;
