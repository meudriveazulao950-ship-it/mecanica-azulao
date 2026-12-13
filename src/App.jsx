import React, { useState, useEffect, useMemo } from 'react';
import {
  Search, CheckCircle2, Wifi, WifiOff,
  Wrench, ClipboardList, RotateCcw,
  Smartphone, Download, ChevronRight,
  Plus, Calendar, Award, AlertCircle
} from 'lucide-react';
import { initializeApp } from 'firebase/app';
import {
  getFirestore, collection, doc, onSnapshot, setDoc,
  writeBatch, enableIndexedDbPersistence
} from 'firebase/firestore';
import initialTasksData from './tarefasMecanica.json';
import { firebaseConfig } from './firebaseConfig';

// Inicialização segura do Firebase
let db = null;
const isFirebaseConfigured = firebaseConfig.apiKey && !firebaseConfig.apiKey.includes('COLE_SUA');

if (isFirebaseConfigured) {
  try {
    const app = initializeApp(firebaseConfig);
    db = getFirestore(app);
    enableIndexedDbPersistence(db).catch((err) => {
      console.warn('Aviso persistência offline:', err.code);
    });
  } catch (e) {
    console.error('Erro Firebase:', e);
  }
}

const PERFIS = [
  { id: 'encarregado', label: 'Encarregado de Mecânica', desc: 'Lançamento rápido de avanço (%) em campo (Offline/Online)', podeEditar: true, podeCadastrar: false, podeReabrir: false },
  { id: 'supervisor', label: 'Supervisor de Campo', desc: 'Acompanhamento de frentes, lançamento e cadastro de tarefas', podeEditar: true, podeCadastrar: true, podeReabrir: true },
  { id: 'coordenador', label: 'Coordenador de Campo', desc: 'Gestão de frentes, inclusão de atividades e reabertura', podeEditar: true, podeCadastrar: true, podeReabrir: true },
  { id: 'planejamento', label: 'Planejamento & Controle', desc: 'Controle de cronograma, HH previsto e exportação para Excel', podeEditar: true, podeCadastrar: true, podeReabrir: true },
  { id: 'engenheiro', label: 'Engenheiro', desc: 'Gestão técnica, auditoria e indicadores da Caldeira HRSG #21', podeEditar: true, podeCadastrar: true, podeReabrir: true },
  { id: 'gerencia', label: 'Gerência', desc: 'Visão executiva consolidada e concluídos (somente leitura)', podeEditar: false, podeCadastrar: false, podeReabrir: false },
];

const EQUIPES_PADRAO = [
  'Encarregado 01 — Caldeira Módulos 1 e 2',
  'Encarregado 02 — Caldeira Módulos 3, 4 e 5',
  'Encarregado 03 — Estrutura Externa & Baffles',
  'Encarregado 04 — Tubulação & Válvulas',
];

const SCHEDULE_VERSION_KEY = 'mecanica_azulao_sched_ver_v2_08jan27';

function normalizeDescKey(desc) {
  return String(desc || '')
    .toUpperCase()
    .replace(/\[MOD\.[^\]]+\]/g, '')
    .replace(/[^A-Z0-9]/g, '');
}

function hydrateInitialTasks() {
  return initialTasksData.map((t) => ({
    ...t,
    equipe: '',
    obs: '',
    atualizadoPor: 'Cronograma Calibrado (Meta 08/01/27)',
    atualizadoEm: '13/12/2026',
  }));
}

function mergeSchedulePreservingProgress(existingList) {
  const base = hydrateInitialTasks();
  if (!Array.isArray(existingList) || existingList.length === 0) return base;

  const byDesc = new Map();
  const byId = new Map();
  existingList.forEach((old) => {
    if (old?.id) byId.set(old.id, old);
    const k = normalizeDescKey(old?.descricao);
    if (k && !byDesc.has(k)) byDesc.set(k, old);
  });

  const matchedOldIds = new Set();
  const merged = base.map((item) => {
    const k = normalizeDescKey(item.descricao);
    const prev = byDesc.get(k) || (existingList.length === base.length ? byId.get(item.id) : null);
    if (!prev) return item;
    matchedOldIds.add(prev.id);
    const prevPct = Number(prev.pct) || 0;
    const basePct = Number(item.pct) || 0;
    const hasFieldHistory = prev.atualizadoPor && !String(prev.atualizadoPor).includes('Cronograma Caldeira');
    return {
      ...item,
      pct: hasFieldHistory ? prevPct : Math.max(prevPct, basePct),
      equipe: prev.equipe || item.equipe,
      obs: prev.obs || item.obs,
      atualizadoPor: hasFieldHistory ? prev.atualizadoPor : item.atualizadoPor,
      atualizadoEm: hasFieldHistory ? prev.atualizadoEm : item.atualizadoEm,
    };
  });

  // Preserve custom field-added tasks (TAREFA_N_XXXX)
  const customTasks = existingList.filter(
    (old) => old?.id && /^TAREFA_\d+_\d+$/.test(old.id) && !matchedOldIds.has(old.id)
  );
  return [...customTasks, ...merged];
}

export default function App() {
  // Perfil do usuário
  const [user, setUser] = useState(() => {
    try {
      const saved = localStorage.getItem('mecanica_azulao_user_v1');
      return saved ? JSON.parse(saved) : null;
    } catch {
      return null;
    }
  });
  const [loginRole, setLoginRole] = useState('encarregado');
  const [loginName, setLoginName] = useState('');
  const [loginEquipe, setLoginEquipe] = useState(EQUIPES_PADRAO[0]);
  const [equipesList, setEquipesList] = useState(() => {
    try {
      const saved = localStorage.getItem('mecanica_azulao_equipes');
      return saved ? JSON.parse(saved) : EQUIPES_PADRAO;
    } catch {
      return EQUIPES_PADRAO;
    }
  });
  const [novaEquipeNome, setNovaEquipeNome] = useState('');

  // Lista de atividades (65 tarefas do cronograma calibrado Meta 08/01 + novas cadastradas)
  const [tasks, setTasks] = useState(() => {
    try {
      const cached = localStorage.getItem('mecanica_azulao_tasks_v1');
      const appliedVer = localStorage.getItem(SCHEDULE_VERSION_KEY);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) {
          if (appliedVer !== '1') {
            const migrated = mergeSchedulePreservingProgress(parsed);
            localStorage.setItem('mecanica_azulao_tasks_v1', JSON.stringify(migrated));
            localStorage.setItem(SCHEDULE_VERSION_KEY, '1');
            return migrated;
          }
          return parsed;
        }
      }
    } catch {}
    localStorage.setItem(SCHEDULE_VERSION_KEY, '1');
    return hydrateInitialTasks();
  });

  // Status de rede e fila offline
  const [isOnline, setIsOnline] = useState(navigator.onLine);
  const [simulatedOffline, setSimulatedOffline] = useState(false);
  const effectiveOnline = isOnline && !simulatedOffline;

  const [pendingQueue, setPendingQueue] = useState(() => {
    try {
      const q = localStorage.getItem('mecanica_azulao_queue_v1');
      return q ? JSON.parse(q) : [];
    } catch {
      return [];
    }
  });

  const [auditLogs, setAuditLogs] = useState(() => {
    try {
      const l = localStorage.getItem('mecanica_azulao_logs_v1');
      return l ? JSON.parse(l) : [];
    } catch {
      return [];
    }
  });

  // Navegação e filtros
  const [activeTab, setActiveTab] = useState('campo'); // campo | painel | nova | retrabalho | app
  const [searchQuery, setSearchQuery] = useState('');
  const [filterModulo, setFilterModulo] = useState('TODOS');
  const [filterDisciplina, setFilterDisciplina] = useState('TODAS');
  const [filterArea, setFilterArea] = useState('TODAS'); // TODAS | INTERNO | EXTERNO
  const [filterStatus, setFilterStatus] = useState('PENDENTES'); // TODOS | PENDENTES | ANDAMENTO | CONCLUIDOS

  // Modal de lançamento de avanço (%)
  const [selectedTask, setSelectedTask] = useState(null);
  const [pctInput, setPctInput] = useState(0);
  const [teamInput, setTeamInput] = useState('');
  const [obsInput, setObsInput] = useState('');
  const [toastMsg, setToastMsg] = useState('');
  const [completedBanner, setCompletedBanner] = useState(null);

  // Modal de reabertura / retrabalho
  const [reworkTask, setReworkTask] = useState(null);
  const [reworkPct, setReworkPct] = useState(0);
  const [reworkReason, setReworkReason] = useState('');

  // Formulário de Nova Atividade
  const [newMod, setNewMod] = useState('Mod. 1');
  const [newDisc, setNewDisc] = useState('MECÂNICA');
  const [newDesc, setNewDesc] = useState('');
  const [newInicio, setNewInicio] = useState('');
  const [newTermino, setNewTermino] = useState('');
  const [newHH, setNewHH] = useState('');

  const showToast = (msg) => {
    setToastMsg(msg);
    setTimeout(() => setToastMsg(''), 4000);
  };

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);
    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);
    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem('mecanica_azulao_tasks_v1', JSON.stringify(tasks));
    } catch (e) {
      console.warn('LocalStorage warning:', e);
    }
  }, [tasks]);

  useEffect(() => {
    localStorage.setItem('mecanica_azulao_queue_v1', JSON.stringify(pendingQueue));
  }, [pendingQueue]);

  useEffect(() => {
    localStorage.setItem('mecanica_azulao_logs_v1', JSON.stringify(auditLogs));
  }, [auditLogs]);

  // Escuta em tempo real no Firebase (coleções exclusivas da Mecânica)
  useEffect(() => {
    if (!db) return;
    const unsubTasks = onSnapshot(collection(db, 'mecanica_ute_azulao_atividades'), (snap) => {
      if (snap.empty) return;
      const cloudMap = {};
      snap.forEach((docSnap) => {
        cloudMap[docSnap.id] = docSnap.data();
      });

      setTasks((prev) => {
        const cloudByDesc = new Map();
        Object.values(cloudMap).forEach((c) => {
          const k = normalizeDescKey(c?.descricao);
          if (k && !cloudByDesc.has(k)) cloudByDesc.set(k, c);
        });

        const matchedCloudIds = new Set();
        const updatedExisting = prev.map((t) => {
          const k = normalizeDescKey(t.descricao);
          const c = cloudByDesc.get(k) || (Object.keys(cloudMap).length === prev.length ? cloudMap[t.id] : null);
          if (!c) return t;
          if (c.id) matchedCloudIds.add(c.id);
          const hasFieldUpdate = c.atualizadoPor && !String(c.atualizadoPor).includes('Cronograma Caldeira');
          return {
            ...t,
            pct: hasFieldUpdate ? (Number(c.pct) ?? t.pct) : Math.max(Number(c.pct) || 0, Number(t.pct) || 0),
            equipe: c.equipe || t.equipe,
            obs: c.obs || t.obs,
            atualizadoPor: hasFieldUpdate ? c.atualizadoPor : t.atualizadoPor,
            atualizadoEm: hasFieldUpdate ? c.atualizadoEm : t.atualizadoEm,
          };
        });

        const brandNew = Object.values(cloudMap).filter(
          (c) => c.id && /^TAREFA_\d+_\d+$/.test(c.id) && !matchedCloudIds.has(c.id) && !prev.some((p) => p.id === c.id)
        );
        return [...brandNew, ...updatedExisting];
      });
    });

    const unsubLogs = onSnapshot(collection(db, 'mecanica_ute_azulao_historico'), (snap) => {
      if (snap.empty) return;
      const cloudLogs = [];
      snap.forEach((d) => cloudLogs.push(d.data()));
      cloudLogs.sort((a, b) => (b.timestamp || 0) - (a.timestamp || 0));
      setAuditLogs((prev) => {
        const unsynced = prev.filter((l) => !l.synced);
        const merged = [...unsynced, ...cloudLogs];
        const seen = new Set();
        return merged.filter((x) => {
          if (seen.has(x.id)) return false;
          seen.add(x.id);
          return true;
        }).slice(0, 250);
      });
    });

    return () => {
      unsubTasks();
      unsubLogs();
    };
  }, []);

  // Sincronização automática da fila offline ao voltar o sinal
  useEffect(() => {
    if (!effectiveOnline || pendingQueue.length === 0) return;

    const flushQueue = async () => {
      const queueCopy = [...pendingQueue];
      const nowCloud = new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });

      if (db) {
        try {
          const batch = writeBatch(db);
          queueCopy.forEach((entry) => {
            batch.set(doc(db, 'mecanica_ute_azulao_atividades', entry.taskId), entry.payload, { merge: true });
            if (entry.logEntry) {
              batch.set(doc(db, 'mecanica_ute_azulao_historico', entry.logId), {
                ...entry.logEntry,
                synced: true,
                cloudTime: nowCloud,
              }, { merge: true });
            }
          });
          await batch.commit();
        } catch (err) {
          console.error('Erro sincronização offline:', err);
          return;
        }
      }

      setAuditLogs((prev) =>
        prev.map((log) =>
          queueCopy.some((q) => q.logId === log.id)
            ? { ...log, synced: true, cloudTime: nowCloud }
            : log
        )
      );
      setPendingQueue([]);
      showToast(`✅ ${queueCopy.length} apontamento(s) sincronizado(s) com a nuvem!`);
    };

    flushQueue();
  }, [effectiveOnline, pendingQueue]);

  const handleLogin = (e) => {
    e.preventDefault();
    const perfilObj = PERFIS.find((r) => r.id === loginRole) || PERFIS[0];
    const finalName =
      loginRole === 'encarregado'
        ? loginName.trim() || loginEquipe
        : loginName.trim() || perfilObj.label;

    const newUser = {
      role: perfilObj.id,
      roleLabel: perfilObj.label,
      name: finalName,
      podeEditar: perfilObj.podeEditar,
      podeCadastrar: perfilObj.podeCadastrar,
      podeReabrir: perfilObj.podeReabrir,
    };
    setUser(newUser);
    localStorage.setItem('mecanica_azulao_user_v1', JSON.stringify(newUser));
    if (perfilObj.id === 'gerencia') setActiveTab('painel');
  };

  const handleLogout = () => {
    setUser(null);
    localStorage.removeItem('mecanica_azulao_user_v1');
  };

  // Listas de módulos e disciplinas
  const uniqueModulos = useMemo(() => {
    const s = new Set(tasks.map((t) => t.modulo).filter(Boolean));
    return ['TODOS', ...Array.from(s).sort()];
  }, [tasks]);

  const uniqueDisciplinas = useMemo(() => {
    const s = new Set(tasks.map((t) => t.disciplina).filter(Boolean));
    return ['TODAS', ...Array.from(s).sort()];
  }, [tasks]);

  // Indicadores Gerais (separando escopo próprio Elecnor vs. Terceiros JK Isolamento)
  const kpis = useMemo(() => {
    const total = tasks.length;
    let concluidas = 0;
    let emAndamento = 0;
    let naoIniciadas = 0;
    let somaPct = 0;
    let totalHH = 0;
    let execHH = 0;
    let jkHH = 0;
    let internoTotal = 0;
    let internoConcluidas = 0;

    tasks.forEach((t) => {
      const p = Number(t.pct) || 0;
      const isJK = Boolean(t.terceirizada) || t.disciplina === 'ISOLAMENTO/JK';
      somaPct += p;
      if (p >= 100) concluidas += 1;
      else if (p > 0) emAndamento += 1;
      else naoIniciadas += 1;

      if (t.area === 'INTERNO' || t.meta0801) {
        internoTotal += 1;
        if (p >= 100) internoConcluidas += 1;
      }

      const hh = Number(t.hh) || 0;
      if (isJK) {
        jkHH += hh;
      } else {
        totalHH += hh;
        execHH += (hh * p) / 100;
      }
    });

    const mediaGeral = total > 0 ? somaPct / total : 0;
    const pctPonderadoHH = totalHH > 0 ? (execHH / totalHH) * 100 : mediaGeral;

    return {
      total,
      concluidas,
      emAndamento,
      naoIniciadas,
      mediaGeral,
      totalHH,
      execHH,
      jkHH,
      pctPonderadoHH,
      internoTotal,
      internoConcluidas,
    };
  }, [tasks]);

  // Resumo por Módulo da Caldeira
  const modulosBreakdown = useMemo(() => {
    const groups = {};
    tasks.forEach((t) => {
      const mod = t.modulo || 'GERAL';
      if (!groups[mod]) groups[mod] = { modulo: mod, total: 0, concluidas: 0, somaPct: 0 };
      groups[mod].total += 1;
      groups[mod].somaPct += Number(t.pct) || 0;
      if ((Number(t.pct) || 0) >= 100) groups[mod].concluidas += 1;
    });
    return Object.values(groups).map((g) => ({
      ...g,
      pctMedio: g.total > 0 ? g.somaPct / g.total : 0,
    }));
  }, [tasks]);

  // Filtro da tela de campo
  const filteredTasks = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return tasks.filter((t) => {
      const p = Number(t.pct) || 0;
      if (filterModulo !== 'TODOS' && t.modulo !== filterModulo) return false;
      if (filterDisciplina !== 'TODAS' && t.disciplina !== filterDisciplina) return false;
      if (filterArea === 'INTERNO' && t.area !== 'INTERNO') return false;
      if (filterArea === 'EXTERNO' && t.area === 'INTERNO') return false;
      if (filterStatus === 'PENDENTES' && p >= 100) return false;
      if (filterStatus === 'ANDAMENTO' && (p <= 0 || p >= 100)) return false;
      if (filterStatus === 'CONCLUIDOS' && p < 100) return false;
      if (q) {
        const hay = `${t.tarefa} ${t.descricao} ${t.modulo} ${t.disciplina} ${t.area || ''} ${t.regime || ''} ${t.empresaExecutora || ''}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [tasks, searchQuery, filterModulo, filterDisciplina, filterArea, filterStatus]);

  // Abrir modal de apontamento
  const openTaskModal = (task) => {
    if (!user?.podeEditar) {
      showToast('Perfil Gerência possui acesso somente leitura.');
      return;
    }
    setSelectedTask(task);
    setPctInput(Number(task.pct) || 0);
    setTeamInput(task.equipe || user.name);
    setObsInput(task.obs || '');
  };

  // Confirmar lançamento de avanço (%)
  const handleConfirmProgress = async () => {
    if (!selectedTask) return;
    const novoPct = Math.min(100, Math.max(0, Math.round((Number(pctInput) || 0) * 10) / 10));
    const concluiuAgora = novoPct >= 100 && (Number(selectedTask.pct) || 0) < 100;

    const nowTs = Date.now();
    const horaCampo = new Date(nowTs).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    const dataStr = new Date(nowTs).toLocaleDateString('pt-BR');
    const logId = `MEC-${nowTs}-${Math.random().toString(36).slice(2, 6)}`;

    const payload = {
      pct: novoPct,
      equipe: teamInput.trim() || user.name,
      obs: obsInput.trim(),
      atualizadoPor: `${user.name} (${user.roleLabel})`,
      atualizadoEm: `${dataStr} ${horaCampo}`,
    };

    setTasks((prev) =>
      prev.map((t) => (t.id === selectedTask.id ? { ...t, ...payload } : t))
    );

    const newLog = {
      id: logId,
      timestamp: nowTs,
      taskId: selectedTask.id,
      tarefa: selectedTask.tarefa,
      modulo: selectedTask.modulo,
      descricao: selectedTask.descricao,
      oldPct: selectedTask.pct,
      newPct: novoPct,
      user: user.name,
      role: user.roleLabel,
      fieldTime: `${dataStr} ${horaCampo}`,
      cloudTime: effectiveOnline ? horaCampo : 'Aguardando sinal...',
      synced: effectiveOnline,
      type: concluiuAgora ? 'CONCLUÍDO' : 'AVANÇO',
    };
    setAuditLogs((prev) => [newLog, ...prev.slice(0, 249)]);

    if (effectiveOnline) {
      if (db) {
        try {
          const batch = writeBatch(db);
          batch.set(doc(db, 'mecanica_ute_azulao_atividades', selectedTask.id), payload, { merge: true });
          batch.set(doc(db, 'mecanica_ute_azulao_historico', logId), newLog);
          await batch.commit();
        } catch (err) {
          console.error('Erro Firestore:', err);
          setPendingQueue((prev) => [...prev, { logId, taskId: selectedTask.id, payload, logEntry: newLog }]);
        }
      }
      if (concluiuAgora) {
        setCompletedBanner({
          tarefa: selectedTask.tarefa,
          descricao: selectedTask.descricao,
          modulo: selectedTask.modulo,
          usuario: user.name,
        });
      } else {
        showToast(`✅ ${selectedTask.tarefa} atualizada para ${novoPct}%!`);
      }
    } else {
      setPendingQueue((prev) => [...prev, { logId, taskId: selectedTask.id, payload, logEntry: newLog }]);
      if (concluiuAgora) {
        setCompletedBanner({
          tarefa: selectedTask.tarefa,
          descricao: selectedTask.descricao,
          modulo: selectedTask.modulo,
          usuario: `${user.name} (Salvo Offline)`,
        });
      } else {
        showToast(`📴 Salvo offline (${novoPct}%). Sincronizará ao voltar o sinal.`);
      }
    }

    setSelectedTask(null);
  };

  // Confirmar reabertura / retrabalho
  const handleConfirmRework = async () => {
    if (!reworkTask) return;
    if (!reworkReason.trim()) {
      showToast('⚠️ Informe o motivo técnico da reabertura.');
      return;
    }
    const novoPct = Math.min(99, Math.max(0, Math.round(Number(reworkPct) || 0)));
    const nowTs = Date.now();
    const horaCampo = new Date(nowTs).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    const dataStr = new Date(nowTs).toLocaleDateString('pt-BR');
    const logId = `RWK-${nowTs}-${Math.random().toString(36).slice(2, 6)}`;

    const payload = {
      pct: novoPct,
      obs: `[REABERTO] ${reworkReason.trim()}`,
      atualizadoPor: `${user.name} (${user.roleLabel})`,
      atualizadoEm: `${dataStr} ${horaCampo}`,
    };

    setTasks((prev) =>
      prev.map((t) => (t.id === reworkTask.id ? { ...t, ...payload } : t))
    );

    const newLog = {
      id: logId,
      timestamp: nowTs,
      taskId: reworkTask.id,
      tarefa: reworkTask.tarefa,
      modulo: reworkTask.modulo,
      descricao: reworkTask.descricao,
      oldPct: reworkTask.pct,
      newPct: novoPct,
      user: user.name,
      role: user.roleLabel,
      fieldTime: `${dataStr} ${horaCampo}`,
      cloudTime: effectiveOnline ? horaCampo : 'Aguardando sinal...',
      synced: effectiveOnline,
      type: 'REABERTURA',
    };
    setAuditLogs((prev) => [newLog, ...prev.slice(0, 249)]);

    if (effectiveOnline && db) {
      try {
        const batch = writeBatch(db);
        batch.set(doc(db, 'mecanica_ute_azulao_atividades', reworkTask.id), payload, { merge: true });
        batch.set(doc(db, 'mecanica_ute_azulao_historico', logId), newLog);
        await batch.commit();
      } catch {
        setPendingQueue((prev) => [...prev, { logId, taskId: reworkTask.id, payload, logEntry: newLog }]);
      }
    } else if (!effectiveOnline) {
      setPendingQueue((prev) => [...prev, { logId, taskId: reworkTask.id, payload, logEntry: newLog }]);
    }

    showToast(`🔄 ${reworkTask.tarefa} reaberta para ${novoPct}%.`);
    setReworkTask(null);
    setReworkReason('');
  };

  // Cadastrar Nova Atividade
  const handleAddNewTask = async (e) => {
    e.preventDefault();
    if (!user?.podeCadastrar) {
      showToast('Apenas Supervisor, Coordenador, Planejamento ou Engenheiro podem cadastrar atividades.');
      return;
    }
    if (!newDesc.trim()) {
      showToast('⚠️ Preencha a descrição da atividade.');
      return;
    }

    const nextNum = tasks.length + 1;
    const novaId = `TAREFA_${nextNum}_${Date.now().toString().slice(-4)}`;
    const nowStr = new Date().toLocaleDateString('pt-BR');

    const isExt = newMod.includes('EXTERNA') || newMod.includes('GERAL');
    const novaTarefa = {
      id: novaId,
      tarefa: `Tarefa ${nextNum}`,
      disciplina: newDisc,
      terceirizada: newDisc === 'ISOLAMENTO/JK',
      empresaExecutora: newDisc === 'ISOLAMENTO/JK' ? 'JK Isolamento' : 'Elecnor',
      modulo: newMod,
      area: isExt ? 'EXTERNO' : 'INTERNO',
      descricao: newDesc.trim().toUpperCase(),
      pct: 0,
      duracao: 1,
      inicio: newInicio || nowStr,
      termino: newTermino || nowStr,
      predecessora: '-',
      homens: 3,
      hh: Number(newHH) || 0,
      regime: 'SEQUENCIAL',
      qtdParalelas: 0,
      tarefasParalelas: [],
      meta0801: !isExt,
      necessidade: '',
      equipe: '',
      obs: 'Cadastrada em campo',
      atualizadoPor: `${user.name} (${user.roleLabel})`,
      atualizadoEm: nowStr,
    };

    setTasks((prev) => [novaTarefa, ...prev]);

    if (effectiveOnline && db) {
      try {
        await setDoc(doc(db, 'mecanica_ute_azulao_atividades', novaId), novaTarefa);
      } catch {
        setPendingQueue((prev) => [...prev, { logId: `NEW-${Date.now()}`, taskId: novaId, payload: novaTarefa }]);
      }
    } else {
      setPendingQueue((prev) => [...prev, { logId: `NEW-${Date.now()}`, taskId: novaId, payload: novaTarefa }]);
    }

    setNewDesc('');
    setNewHH('');
    setActiveTab('campo');
    showToast(`✅ Atividade "${novaTarefa.tarefa}" adicionada à lista!`);
  };

  // Exportar CSV para Excel
  const handleExportCSV = () => {
    const header = [
      'TAREFA', 'AREA', 'MODULO_LOCAL', 'DISCIPLINA', 'EMPRESA', 'DESCRICAO_ATIVIDADE',
      'PROGRESSO_PCT', 'STATUS', 'PARALELISMO', 'INICIO_PREV', 'TERMINO_PREV',
      'DURACAO_DIAS', 'QTD_HOMENS', 'HH_PREVISTO', 'EQUIPE', 'ATUALIZADO_POR', 'DATA_HORA', 'OBSERVACAO'
    ];
    const rows = tasks.map((t) => {
      const p = Number(t.pct) || 0;
      const status = p >= 100 ? 'CONCLUÍDO' : p > 0 ? 'EM ANDAMENTO' : 'PENDENTE';
      const par = p >= 100 ? 'CONCLUÍDO' : (t.regime || 'SEQUENCIAL');
      return [
        `"${t.tarefa}"`, `"${t.area || ''}"`, `"${t.modulo}"`, `"${t.disciplina}"`,
        `"${t.empresaExecutora || 'Elecnor'}"`, `"${t.descricao}"`,
        p, status, `"${par}"`, `"${t.inicio}"`, `"${t.termino}"`,
        t.duracao || 0, t.homens || 0, t.hh || 0, `"${t.equipe || ''}"`,
        `"${t.atualizadoPor || ''}"`, `"${t.atualizadoEm || ''}"`, `"${t.obs || ''}"`
      ].join(';');
    });
    const csvContent = '\uFEFF' + [header.join(';'), ...rows].join('\n');
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Controle_Mecanica_UTE_Azulao_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    showToast('📊 Planilha CSV da Mecânica exportada!');
  };

  // ============================================================================
  // TELA DE LOGIN / SELEÇÃO DE PERFIL
  // ============================================================================
  if (!user) {
    return (
      <div className="min-h-screen bg-slate-900 text-white flex flex-col justify-center p-4">
        <div className="max-w-md w-full mx-auto bg-slate-800 border border-slate-700 rounded-2xl p-6 shadow-2xl">
          <div className="flex items-center gap-3 mb-4">
            <div className="w-12 h-12 rounded-xl bg-blue-500/20 border border-blue-400/40 flex items-center justify-center text-blue-400">
              <Wrench className="w-7 h-7" />
            </div>
            <div>
              <span className="text-xs font-bold uppercase tracking-wider text-blue-400">UTE Azulão 950 MW • Caldeira HRSG #21</span>
              <h1 className="text-xl font-extrabold text-white">Controle Mecânica</h1>
            </div>
          </div>

          <p className="text-xs text-slate-300 mb-5 leading-relaxed">
            Acompanhamento de atividades de montagem mecânica e fechamento da Caldeira (<strong>{tasks.length} atividades</strong>). Selecione seu perfil:
          </p>

          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-slate-300 mb-1.5">1. Seu Perfil na Obra</label>
              <div className="grid grid-cols-1 gap-2 max-h-60 overflow-y-auto pr-1">
                {PERFIS.map((r) => (
                  <button
                    type="button"
                    key={r.id}
                    onClick={() => setLoginRole(r.id)}
                    className={`text-left p-3 rounded-xl border transition ${
                      loginRole === r.id
                        ? 'bg-blue-500/20 border-blue-400 text-white'
                        : 'bg-slate-900/60 border-slate-700 text-slate-300 hover:border-slate-500'
                    }`}
                  >
                    <div className="flex items-center justify-between">
                      <span className="font-bold text-sm">{r.label}</span>
                      {loginRole === r.id && <CheckCircle2 className="w-4 h-4 text-blue-400" />}
                    </div>
                    <p className="text-[11px] text-slate-400 mt-0.5">{r.desc}</p>
                  </button>
                ))}
              </div>
            </div>

            {loginRole === 'encarregado' && (
              <div>
                <label className="block text-xs font-semibold text-slate-300 mb-1">2. Frente / Equipe Padrão</label>
                <select
                  value={loginEquipe}
                  onChange={(e) => setLoginEquipe(e.target.value)}
                  className="w-full bg-slate-900 border border-slate-700 rounded-xl px-3 py-2.5 text-sm text-white focus:outline-none focus:border-blue-400"
                >
                  {equipesList.map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
              </div>
            )}

            <div>
              <label className="block text-xs font-semibold text-slate-300 mb-1">
                {loginRole === 'encarregado' ? '3. Seu Nome (Opcional)' : '2. Seu Nome / Identificação'}
              </label>
              <input
                type="text"
                placeholder={loginRole === 'engenheiro' ? 'Ex.: Eng. Ricardo Costa' : 'Digite seu nome'}
                value={loginName}
                onChange={(e) => setLoginName(e.target.value)}
                className="w-full bg-slate-900 border border-slate-700 rounded-xl px-3 py-2.5 text-sm text-white placeholder-slate-500 focus:outline-none focus:border-blue-400"
              />
            </div>

            <button
              type="submit"
              className="w-full bg-blue-500 hover:bg-blue-400 text-slate-950 font-extrabold py-3 rounded-xl text-sm shadow-lg transition flex items-center justify-center gap-2"
            >
              Entrar no Controle Mecânica <ChevronRight className="w-4 h-4" />
            </button>
          </form>

          <div className="mt-4 pt-3 border-t border-slate-700/80 flex items-center justify-between text-[11px] text-slate-400">
            <span>Banco: {isFirebaseConfigured ? 'Nuvem Conectada' : 'Local + Fila Offline'}</span>
            <span>Versão 2.0 • Meta Interno 08/01/27</span>
          </div>
        </div>
      </div>
    );
  }

  // ============================================================================
  // SHELL PRINCIPAL DO APLICATIVO
  // ============================================================================
  return (
    <div className="min-h-screen bg-slate-100 pb-24 flex flex-col">
      {/* BARRA SUPERIOR */}
      <header className="bg-slate-900 text-white sticky top-0 z-30 shadow-md">
        <div className="max-w-5xl mx-auto px-3 py-2.5 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-lg bg-blue-500 text-slate-950 flex items-center justify-center font-black text-xs shrink-0">
              MEC
            </div>
            <div className="truncate">
              <div className="flex items-center gap-1.5">
                <span className="font-bold text-sm truncate">{user.name}</span>
                <span className="text-[10px] bg-slate-800 border border-slate-700 text-blue-400 px-1.5 py-0.5 rounded font-semibold shrink-0">
                  {user.roleLabel}
                </span>
              </div>
              <p className="text-[11px] text-slate-400 truncate">
                Mecânica Caldeira • {kpis.concluidas}/{kpis.total} concluídas ({kpis.mediaGeral.toFixed(1)}%)
              </p>
            </div>
          </div>

          <button
            onClick={handleLogout}
            className="text-xs bg-slate-800 hover:bg-slate-700 text-slate-200 px-2.5 py-1.5 rounded-lg border border-slate-700 shrink-0"
          >
            Trocar Perfil
          </button>
        </div>

        {/* FAIXA DE STATUS OFFLINE / ONLINE */}
        <div
          className={`px-3 py-1.5 text-xs font-semibold flex items-center justify-between ${
            effectiveOnline
              ? 'bg-emerald-950/90 text-emerald-300 border-t border-emerald-800/60'
              : 'bg-amber-600 text-slate-950'
          }`}
        >
          <div className="flex items-center gap-1.5">
            {effectiveOnline ? <Wifi className="w-3.5 h-3.5" /> : <WifiOff className="w-3.5 h-3.5" />}
            <span>
              {effectiveOnline
                ? pendingQueue.length > 0
                  ? `SINCRONIZANDO (${pendingQueue.length} pendentes)...`
                  : isFirebaseConfigured
                  ? 'ONLINE • SINCRONIZADO EM TEMPO REAL'
                  : 'ONLINE • MODO LOCAL'
                : `OFFLINE (SEM SINAL) • ${pendingQueue.length} APONTAMENTO(S) NA FILA`}
            </span>
          </div>

          <button
            onClick={() => setSimulatedOffline((v) => !v)}
            className={`text-[10px] px-2 py-0.5 rounded font-bold underline ${
              effectiveOnline ? 'bg-emerald-900/80 text-emerald-200' : 'bg-slate-900 text-amber-300'
            }`}
          >
            {simulatedOffline ? 'Restaurar Sinal' : 'Simular Sem Sinal'}
          </button>
        </div>
      </header>

      {/* TOAST DE NOTIFICAÇÃO */}
      {toastMsg && (
        <div className="fixed top-24 left-1/2 -translate-x-1/2 z-50 bg-slate-900 text-white text-xs font-bold px-4 py-2.5 rounded-full shadow-xl border border-blue-400/50 max-w-[92vw] text-center">
          {toastMsg}
        </div>
      )}

      {/* AVISO DESTACADO DE ATIVIDADE CONCLUÍDA (100%) */}
      {completedBanner && (
        <div className="fixed inset-0 z-50 bg-slate-950/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white max-w-sm w-full rounded-3xl p-6 text-center shadow-2xl border-2 border-emerald-500 space-y-4">
            <div className="w-16 h-16 rounded-full bg-emerald-100 text-emerald-600 flex items-center justify-center mx-auto">
              <Award className="w-9 h-9" />
            </div>
            <div>
              <span className="inline-block text-xs font-black uppercase tracking-wider bg-emerald-600 text-white px-3 py-1 rounded-full">
                ✔ ATIVIDADE CONCLUÍDA (100%)
              </span>
              <h3 className="font-black text-base text-slate-900 mt-3">{completedBanner.tarefa} • {completedBanner.modulo}</h3>
              <p className="text-xs text-slate-600 mt-1 leading-relaxed">{completedBanner.descricao}</p>
              <p className="text-[11px] text-emerald-700 font-bold mt-2">Finalizada por: {completedBanner.usuario}</p>
            </div>
            <button
              onClick={() => setCompletedBanner(null)}
              className="w-full py-3 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-sm shadow-md"
            >
              Continuar Apontamentos
            </button>
          </div>
        </div>
      )}

      {/* CONTEÚDO PRINCIPAL */}
      <main className="max-w-5xl w-full mx-auto px-3 pt-3 flex-1">
        {/* ==================== ABA 1: CAMPO (ATIVIDADES) ==================== */}
        {activeTab === 'campo' && (
          <div className="space-y-3">
            {/* Barra de Busca e Filtros */}
            <div className="bg-white p-3 rounded-2xl shadow-sm border border-slate-200 space-y-2.5">
              <div className="relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  placeholder="Buscar por número da tarefa, módulo ou descrição da atividade..."
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  className="w-full pl-9 pr-3 py-2.5 bg-slate-50 border border-slate-300 rounded-xl text-sm focus:outline-none focus:border-blue-500"
                />
              </div>

              <div className="flex flex-wrap gap-1.5">
                {[
                  { id: 'PENDENTES', label: `Pendentes (${kpis.naoIniciadas + kpis.emAndamento})` },
                  { id: 'ANDAMENTO', label: `Em Andamento (${kpis.emAndamento})` },
                  { id: 'CONCLUIDOS', label: `Concluídas (${kpis.concluidas})` },
                  { id: 'TODOS', label: `Todas (${kpis.total})` },
                ].map((st) => (
                  <button
                    key={st.id}
                    onClick={() => setFilterStatus(st.id)}
                    className={`px-2.5 py-1.5 rounded-lg text-xs font-bold transition ${
                      filterStatus === st.id
                        ? 'bg-slate-900 text-blue-400'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    {st.label}
                  </button>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                <select
                  value={filterArea}
                  onChange={(e) => setFilterArea(e.target.value)}
                  className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs font-semibold text-slate-700"
                >
                  <option value="TODAS">Área: Todas ({kpis.total})</option>
                  <option value="INTERNO">INTERNO • Meta 08/01 ({kpis.internoTotal})</option>
                  <option value="EXTERNO">EXTERNO / Estrutura ({kpis.total - kpis.internoTotal})</option>
                </select>

                <select
                  value={filterModulo}
                  onChange={(e) => setFilterModulo(e.target.value)}
                  className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs font-semibold text-slate-700"
                >
                  {uniqueModulos.map((m) => (
                    <option key={m} value={m}>{m === 'TODOS' ? 'Módulo / Local: Todos' : m}</option>
                  ))}
                </select>

                <select
                  value={filterDisciplina}
                  onChange={(e) => setFilterDisciplina(e.target.value)}
                  className="bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs font-semibold text-slate-700"
                >
                  {uniqueDisciplinas.map((d) => (
                    <option key={d} value={d}>{d === 'TODAS' ? 'Disciplina: Todas' : d}</option>
                  ))}
                </select>
              </div>
            </div>

            <div className="flex items-center justify-between px-1 text-xs text-slate-500 font-medium">
              <span>Mostrando {filteredTasks.length} atividade(s)</span>
              <span className="text-emerald-700 font-bold">{kpis.concluidas} concluída(s)</span>
            </div>

            {/* Lista de Cards de Atividades */}
            <div className="space-y-2.5">
              {filteredTasks.map((task) => {
                const p = Number(task.pct) || 0;
                const isDone = p >= 100;
                return (
                  <div
                    key={task.id}
                    onClick={() => openTaskModal(task)}
                    className={`bg-white rounded-2xl p-3.5 shadow-sm border transition cursor-pointer active:scale-[0.99] ${
                      isDone
                        ? 'border-emerald-400 bg-emerald-50/40'
                        : p > 0
                        ? 'border-blue-300'
                        : 'border-slate-200 hover:border-slate-400'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2.5">
                      <div className="min-w-0 flex-1">
                        <div className="flex items-center gap-1.5 flex-wrap mb-1.5">
                          <span className="text-[10px] font-black px-2 py-0.5 rounded bg-slate-900 text-white">
                            {task.tarefa}
                          </span>
                          {task.area === 'INTERNO' && (
                            <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-indigo-100 text-indigo-800">
                              INTERNO • 08/01
                            </span>
                          )}
                          <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-blue-100 text-blue-800">
                            {task.modulo}
                          </span>
                          <span
                            className={`text-[10px] font-bold px-2 py-0.5 rounded ${
                              task.terceirizada
                                ? 'bg-slate-200 text-slate-800 border border-slate-300'
                                : String(task.disciplina).includes('ISOLAMENTO')
                                ? 'bg-amber-100 text-amber-900'
                                : 'bg-slate-100 text-slate-600'
                            }`}
                          >
                            {task.disciplina}
                          </span>
                          {isDone ? (
                            <span className="text-[10px] font-black px-2 py-0.5 rounded bg-emerald-600 text-white flex items-center gap-1">
                              <CheckCircle2 className="w-3 h-3" /> CONCLUÍDO
                            </span>
                          ) : task.regime && String(task.regime).startsWith('PARALELA') ? (
                            <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-emerald-100 text-emerald-800">
                              {task.regime}
                            </span>
                          ) : (
                            <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-blue-600 text-white">
                              SEQUENCIAL
                            </span>
                          )}
                        </div>

                        <h3 className="font-bold text-sm text-slate-900 leading-snug">
                          {task.descricao}
                        </h3>

                        <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-slate-500 mt-1.5">
                          <span>Previsto: <strong>{task.inicio}</strong> até <strong>{task.termino}</strong></span>
                          {task.homens > 0 && (
                            <span>
                              Efetivo: <strong>{task.homens}H</strong>
                              {task.terceirizada ? ' (JK Terceiros)' : ''}
                            </span>
                          )}
                          {task.predecessora && task.predecessora !== '-' && (
                            <span>Pred.: <strong>{task.predecessora}</strong></span>
                          )}
                        </div>
                      </div>

                      <div className="text-right shrink-0">
                        <span
                          className={`inline-block text-sm font-black px-2.5 py-1 rounded-xl ${
                            isDone
                              ? 'bg-emerald-600 text-white'
                              : p > 0
                              ? 'bg-blue-600 text-white'
                              : 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          {p}%
                        </span>
                        {task.hh > 0 && (
                          <div className="text-[10px] font-semibold text-slate-400 mt-1">{task.hh} HH</div>
                        )}
                      </div>
                    </div>

                    {/* Barra de Progresso */}
                    <div className="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden mt-2.5">
                      <div
                        className={`h-full transition-all ${isDone ? 'bg-emerald-500' : 'bg-blue-600'}`}
                        style={{ width: `${Math.min(100, p)}%` }}
                      />
                    </div>

                    <div className="flex items-center justify-between text-[11px] text-slate-400 mt-2">
                      <span>{task.equipe ? `Equipe: ${task.equipe}` : 'Toque para lançar avanço (%)'}</span>
                      <span>{task.atualizadoEm}</span>
                    </div>
                  </div>
                );
              })}

              {filteredTasks.length === 0 && (
                <div className="bg-white rounded-2xl p-8 text-center border border-slate-200">
                  <p className="text-sm font-bold text-slate-700">Nenhuma atividade encontrada com esse filtro.</p>
                  <button
                    onClick={() => {
                      setSearchQuery('');
                      setFilterArea('TODAS');
                      setFilterModulo('TODOS');
                      setFilterDisciplina('TODAS');
                      setFilterStatus('TODOS');
                    }}
                    className="mt-3 text-xs font-bold text-blue-600 underline"
                  >
                    Mostrar todas as atividades
                  </button>
                </div>
              )}
            </div>
          </div>
        )}

        {/* ==================== ABA 2: PAINEL / CONTROLE ==================== */}
        {activeTab === 'painel' && (
          <div className="space-y-3">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
              <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-sm">
                <span className="text-[11px] font-semibold text-slate-500">Meta Interno (08/01)</span>
                <p className="text-xl font-black text-indigo-700 mt-0.5">{kpis.internoConcluidas}/{kpis.internoTotal}</p>
                <span className="text-[10px] text-slate-400">Total Geral: {kpis.total} tarefas</span>
              </div>
              <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-sm">
                <span className="text-[11px] font-semibold text-slate-500">Concluídas (100%)</span>
                <p className="text-xl font-black text-emerald-600 mt-0.5">{kpis.concluidas}</p>
                <span className="text-[10px] font-bold text-emerald-700">
                  {kpis.total > 0 ? ((kpis.concluidas / kpis.total) * 100).toFixed(1) : 0}% das tarefas
                </span>
              </div>
              <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-sm">
                <span className="text-[11px] font-semibold text-slate-500">HH Próprio Elecnor</span>
                <p className="text-xl font-black text-blue-600 mt-0.5">{Math.round(kpis.execHH)} / {Math.round(kpis.totalHH)}</p>
                <span className="text-[10px] text-slate-400">JK Terceiros: {Math.round(kpis.jkHH)} HH (fora)</span>
              </div>
              <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-sm">
                <span className="text-[11px] font-semibold text-slate-500">Avanço Ponderado HH</span>
                <p className="text-xl font-black text-slate-900 mt-0.5">{kpis.pctPonderadoHH.toFixed(1)}%</p>
                <span className="text-[10px] text-slate-400">Média simples: {kpis.mediaGeral.toFixed(1)}%</span>
              </div>
            </div>

            {/* Exportação CSV */}
            <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-sm flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="font-extrabold text-sm text-slate-900">Exportar Cronograma Atualizado (Excel)</h3>
                <p className="text-xs text-slate-500">Baixe todas as atividades com percentuais atualizados, status e responsáveis.</p>
              </div>
              <button
                onClick={handleExportCSV}
                className="bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-xs px-4 py-2.5 rounded-xl flex items-center gap-1.5 shadow-sm"
              >
                <Download className="w-4 h-4" /> Baixar Planilha CSV
              </button>
            </div>

            {/* Avanço por Módulo / Frente */}
            <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-sm space-y-3">
              <h3 className="font-extrabold text-sm text-slate-900">Avanço por Módulo / Frente da Caldeira</h3>
              {modulosBreakdown.map((m) => (
                <div key={m.modulo} className="space-y-1">
                  <div className="flex justify-between text-xs">
                    <span className="font-bold text-slate-800">{m.modulo}</span>
                    <span className="font-extrabold text-slate-900">
                      {m.pctMedio.toFixed(1)}% ({m.concluidas}/{m.total} concluídas)
                    </span>
                  </div>
                  <div className="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden">
                    <div
                      className="h-full bg-blue-600 rounded-full"
                      style={{ width: `${Math.min(100, m.pctMedio)}%` }}
                    />
                  </div>
                </div>
              ))}
            </div>

            {/* Histórico Permanente de Movimentos */}
            <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-sm">
              <div className="flex items-center justify-between mb-2">
                <h3 className="font-extrabold text-sm text-slate-900">Histórico de Atualizações em Campo</h3>
                <span className="text-[11px] font-bold text-slate-400">{auditLogs.length} registros</span>
              </div>
              {auditLogs.length === 0 ? (
                <p className="text-xs text-slate-400 py-4 text-center">
                  Nenhuma atualização registrada ainda. Todo lançamento feito em campo fica salvo aqui!
                </p>
              ) : (
                <div className="space-y-2 max-h-80 overflow-y-auto">
                  {auditLogs.map((log) => (
                    <div key={log.id} className="p-2.5 rounded-xl bg-slate-50 border border-slate-200 text-xs flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5">
                          <span
                            className={`text-[10px] font-bold px-1.5 py-0.5 rounded ${
                              log.type === 'CONCLUÍDO'
                                ? 'bg-emerald-600 text-white'
                                : log.type === 'REABERTURA'
                                ? 'bg-red-100 text-red-700'
                                : 'bg-blue-100 text-blue-800'
                            }`}
                          >
                            {log.type}
                          </span>
                          <span className="font-bold text-slate-900">{log.tarefa} • {log.modulo}</span>
                        </div>
                        <p className="text-[11px] text-slate-700 truncate mt-0.5">{log.descricao}</p>
                        <p className="text-[10px] text-slate-500 mt-0.5">
                          Por <strong>{log.user}</strong> • {log.oldPct}% → <strong>{log.newPct}%</strong>
                        </p>
                      </div>
                      <div className="text-right shrink-0 text-[10px] text-slate-500">
                        <div>{log.fieldTime}</div>
                        <div className={log.synced ? 'text-emerald-600 font-bold' : 'text-amber-600 font-bold'}>
                          {log.synced ? `Nuvem: ${log.cloudTime}` : 'Fila Offline'}
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

        {/* ==================== ABA 3: NOVA ATIVIDADE ==================== */}
        {activeTab === 'nova' && (
          <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-sm space-y-4">
            <div>
              <h2 className="font-extrabold text-base text-slate-900">Cadastrar Nova Atividade no Cronograma</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Adicione novas frentes, pendências de punch list ou solicitações da GE Vernova diretamente pelo celular.
              </p>
            </div>

            {!user?.podeCadastrar ? (
              <div className="p-4 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-800 flex items-center gap-2">
                <AlertCircle className="w-4 h-4 shrink-0" />
                <span>Somente Supervisor, Coordenador, Planejamento ou Engenheiro podem cadastrar novas atividades.</span>
              </div>
            ) : (
              <form onSubmit={handleAddNewTask} className="space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">Módulo / Local</label>
                    <select
                      value={newMod}
                      onChange={(e) => setNewMod(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2.5 text-xs font-semibold"
                    >
                      <option value="Mod. 1">Mod. 1</option>
                      <option value="Mod. 2">Mod. 2</option>
                      <option value="Mod. 3">Mod. 3</option>
                      <option value="Mod. 4">Mod. 4</option>
                      <option value="Mod. 5">Mod. 5</option>
                      <option value="Mod. QUEIMADOR">Mod. QUEIMADOR</option>
                      <option value="Mod. ESTRUTURA EXTERNA">Mod. ESTRUTURA EXTERNA</option>
                      <option value="Mod. GERAL / TUBULAÇÃO">Mod. GERAL / TUBULAÇÃO</option>
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">Disciplina</label>
                    <select
                      value={newDisc}
                      onChange={(e) => setNewDisc(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2.5 text-xs font-semibold"
                    >
                      <option value="MECÂNICA">MECÂNICA</option>
                      <option value="ISOLAMENTO/ELECNOR">ISOLAMENTO/ELECNOR</option>
                      <option value="ISOLAMENTO/JK">ISOLAMENTO/JK (Terceiros)</option>
                      <option value="TUBULAÇÃO">TUBULAÇÃO</option>
                      <option value="ELÉTRICA">ELÉTRICA</option>
                    </select>
                  </div>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Descrição da Atividade *</label>
                  <textarea
                    rows={3}
                    placeholder="Ex.: AJUSTE E SOLDAGEM DOS SUPORTES DA LINHA DE VAPOR MÓDULO 2"
                    value={newDesc}
                    onChange={(e) => setNewDesc(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs"
                  />
                </div>

                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="block text-[11px] font-bold text-slate-700 mb-1">Início Prev.</label>
                    <input
                      type="text"
                      placeholder="DD/MM/AAAA"
                      value={newInicio}
                      onChange={(e) => setNewInicio(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-300 rounded-xl px-2.5 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-bold text-slate-700 mb-1">Término Prev.</label>
                    <input
                      type="text"
                      placeholder="DD/MM/AAAA"
                      value={newTermino}
                      onChange={(e) => setNewTermino(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-300 rounded-xl px-2.5 py-2 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-bold text-slate-700 mb-1">HH Previsto</label>
                    <input
                      type="number"
                      placeholder="Ex.: 81"
                      value={newHH}
                      onChange={(e) => setNewHH(e.target.value)}
                      className="w-full bg-slate-50 border border-slate-300 rounded-xl px-2.5 py-2 text-xs"
                    />
                  </div>
                </div>

                <button
                  type="submit"
                  className="w-full py-3 rounded-xl bg-blue-600 hover:bg-blue-500 text-white font-extrabold text-xs shadow-md flex items-center justify-center gap-1.5"
                >
                  <Plus className="w-4 h-4" /> Adicionar Atividade à Lista
                </button>
              </form>
            )}
          </div>
        )}

        {/* ==================== ABA 4: REABRIR / RETRABALHO ==================== */}
        {activeTab === 'retrabalho' && (
          <div className="space-y-3">
            <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-sm">
              <h2 className="font-extrabold text-base text-slate-900">Reabertura de Atividade Concluída ou Avançada</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Caso alguma atividade marcada como concluída precise de retrabalho ou inspeção adicional, reabra com justificativa registrada.
              </p>
            </div>

            <div className="space-y-2">
              {tasks
                .filter((t) => (Number(t.pct) || 0) > 0)
                .map((t) => (
                  <div key={t.id} className="bg-white p-3.5 rounded-2xl border border-slate-200 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <span className="text-[10px] font-bold text-blue-700">{t.tarefa} • {t.modulo}</span>
                      <h4 className="font-bold text-xs text-slate-900 truncate">{t.descricao}</h4>
                      <span className="text-[11px] text-slate-500">Avanço atual: <strong>{t.pct}%</strong></span>
                    </div>
                    <button
                      onClick={() => {
                        if (!user?.podeReabrir) {
                          showToast('Somente Supervisor, Coordenador, Planejamento ou Engenheiro podem reabrir atividades.');
                          return;
                        }
                        setReworkTask(t);
                        setReworkPct(Math.max(0, (Number(t.pct) || 100) - 20));
                      }}
                      className="px-3 py-2 rounded-xl bg-red-50 text-red-700 border border-red-200 hover:bg-red-100 text-xs font-extrabold shrink-0"
                    >
                      Reabrir
                    </button>
                  </div>
                ))}
            </div>
          </div>
        )}

        {/* ==================== ABA 5: INSTALAR NO CELULAR ==================== */}
        {activeTab === 'app' && (
          <div className="space-y-3">
            <div className="bg-slate-900 text-white p-4 rounded-2xl shadow-md space-y-2">
              <span className="text-[10px] font-bold uppercase tracking-wider text-blue-400">Aplicativo Offline no Celular</span>
              <h2 className="text-base font-extrabold">Instalar Mecânica Azulão na Tela Inicial</h2>
              <p className="text-xs text-slate-300 leading-relaxed">
                Abra o link uma vez no Wi-Fi/4G para carregar todas as atividades da Caldeira e instale como aplicativo:
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-2">
                <div className="bg-slate-800 p-3 rounded-xl border border-slate-700 text-xs space-y-1">
                  <div className="font-extrabold text-blue-400">📱 Android (Chrome)</div>
                  <p className="text-slate-300">1. Toque nos <strong>3 pontinhos (⋮)</strong> no canto superior direito.</p>
                  <p className="text-slate-300">2. Toque em <strong>"Adicionar à tela inicial"</strong> ou <strong>"Instalar aplicativo"</strong>.</p>
                </div>
                <div className="bg-slate-800 p-3 rounded-xl border border-slate-700 text-xs space-y-1">
                  <div className="font-extrabold text-blue-400">🍎 iPhone (Safari)</div>
                  <p className="text-slate-300">1. Toque no ícone <strong>Compartilhar</strong> (quadrado com seta).</p>
                  <p className="text-slate-300">2. Selecione <strong>"Adicionar à Tela de Início"</strong>.</p>
                </div>
              </div>
            </div>

            <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-sm space-y-3">
              <h3 className="font-extrabold text-sm text-slate-900">Equipes / Encarregados de Mecânica</h3>
              <div className="flex gap-2">
                <input
                  type="text"
                  placeholder="Ex.: Encarregado 05 — Carlos (Módulo 1)"
                  value={novaEquipeNome}
                  onChange={(e) => setNovaEquipeNome(e.target.value)}
                  className="flex-1 bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs"
                />
                <button
                  onClick={() => {
                    if (!novaEquipeNome.trim()) return;
                    const updated = [...equipesList, novaEquipeNome.trim()];
                    setEquipesList(updated);
                    localStorage.setItem('mecanica_azulao_equipes', JSON.stringify(updated));
                    setNovaEquipeNome('');
                    showToast('Equipe adicionada!');
                  }}
                  className="bg-slate-900 text-blue-400 font-bold text-xs px-3.5 py-2 rounded-xl flex items-center gap-1"
                >
                  <Plus className="w-4 h-4" /> Adicionar
                </button>
              </div>
              <div className="space-y-1.5">
                {equipesList.map((eq, idx) => (
                  <div key={idx} className="text-xs bg-slate-50 px-3 py-2 rounded-lg border border-slate-200 flex items-center justify-between">
                    <span className="font-semibold text-slate-700">{eq}</span>
                    <span className="text-[10px] text-emerald-600 font-bold">Ativa</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}
      </main>

      {/* ==================== MODAL DE LANÇAMENTO EM PORCENTAGEM (%) ==================== */}
      {selectedTask && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-end sm:items-center justify-center p-2 sm:p-4 overflow-y-auto">
          <div className="bg-white w-full max-w-md rounded-2xl p-4 sm:p-5 shadow-2xl border border-slate-200 space-y-3.5 my-auto">
            <div>
              <div className="flex items-center justify-between gap-2">
                <span className="text-[10px] font-black uppercase px-2 py-0.5 rounded bg-blue-100 text-blue-800">
                  {selectedTask.tarefa} • {selectedTask.modulo}
                </span>
                <span className="text-xs font-bold text-slate-500">Atual: {selectedTask.pct}%</span>
              </div>
              <h3 className="font-black text-sm text-slate-900 mt-1.5 leading-snug">{selectedTask.descricao}</h3>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Previsto: {selectedTask.inicio} a {selectedTask.termino}
              </p>
            </div>

            {/* Botões rápidos de porcentagem */}
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5">Selecione o Avanço (%)</label>
              <div className="grid grid-cols-5 gap-1.5">
                {[0, 25, 50, 75, 100].map((v) => (
                  <button
                    key={v}
                    type="button"
                    onClick={() => setPctInput(v)}
                    className={`py-2.5 rounded-xl text-xs font-black transition ${
                      Number(pctInput) === v
                        ? v === 100
                          ? 'bg-emerald-600 text-white shadow-md'
                          : 'bg-slate-900 text-blue-400 shadow-md'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    {v}%
                  </button>
                ))}
              </div>
            </div>

            {/* Campo numérico exato + Botão Concluir 100% */}
            <div className="flex items-center gap-2 bg-slate-50 p-3 rounded-xl border border-slate-200">
              <div className="flex items-center gap-1.5">
                <input
                  type="number"
                  min="0"
                  max="100"
                  step="1"
                  value={pctInput}
                  onChange={(e) => setPctInput(e.target.value)}
                  className="w-20 bg-white border border-slate-300 rounded-xl px-2 py-2 text-base font-black text-center"
                />
                <span className="text-sm font-black text-slate-600">%</span>
              </div>

              <button
                type="button"
                onClick={() => setPctInput(100)}
                className="ml-auto px-3 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-extrabold flex items-center gap-1 shadow-xs"
              >
                <CheckCircle2 className="w-4 h-4" /> Marcar Concluído (100%)
              </button>
            </div>

            {Number(pctInput) >= 100 && (
              <div className="bg-emerald-50 border border-emerald-300 text-emerald-800 px-3 py-2 rounded-xl text-xs font-bold flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                <span>Esta atividade será marcada como CONCLUÍDA ao confirmar.</span>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">Encarregado / Equipe</label>
                <input
                  type="text"
                  value={teamInput}
                  onChange={(e) => setTeamInput(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-300 rounded-xl px-2.5 py-2 text-xs font-semibold"
                />
              </div>
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">Observação (Opcional)</label>
                <input
                  type="text"
                  placeholder="Ex.: Liberado para inspeção..."
                  value={obsInput}
                  onChange={(e) => setObsInput(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-300 rounded-xl px-2.5 py-2 text-xs"
                />
              </div>
            </div>

            <div className="flex gap-2 pt-1">
              <button
                type="button"
                onClick={() => setSelectedTask(null)}
                className="flex-1 py-3 rounded-xl bg-slate-100 text-slate-700 font-bold text-xs"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleConfirmProgress}
                className={`w-2/3 py-3 rounded-xl font-extrabold text-xs shadow-lg flex items-center justify-center gap-1.5 text-white ${
                  Number(pctInput) >= 100
                    ? 'bg-emerald-600 hover:bg-emerald-500'
                    : 'bg-blue-600 hover:bg-blue-500'
                }`}
              >
                <CheckCircle2 className="w-4 h-4" />
                {Number(pctInput) >= 100 ? 'Confirmar Conclusão (100%)' : `Salvar Avanço (${pctInput}%)`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL DE REABERTURA ==================== */}
      {reworkTask && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-end sm:items-center justify-center p-2 sm:p-4">
          <div className="bg-white w-full max-w-md rounded-2xl p-5 shadow-2xl border border-red-200 space-y-4">
            <div>
              <span className="text-[10px] font-extrabold uppercase px-2 py-0.5 rounded bg-red-100 text-red-700">
                Reabertura de Atividade
              </span>
              <h3 className="font-black text-sm text-slate-900 mt-1">{reworkTask.tarefa} • {reworkTask.descricao}</h3>
              <p className="text-xs text-slate-500 mt-0.5">Avanço anterior: <strong>{reworkTask.pct}%</strong></p>
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">Novo Percentual (%)</label>
              <input
                type="number"
                min="0"
                max="99"
                value={reworkPct}
                onChange={(e) => setReworkPct(e.target.value)}
                className="w-28 bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-base font-black text-center"
              />
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">Motivo da Reabertura *</label>
              <input
                type="text"
                placeholder="Ex.: Pendência de solda / ajuste solicitado na inspeção..."
                value={reworkReason}
                onChange={(e) => setReworkReason(e.target.value)}
                className="w-full bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs"
              />
            </div>

            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setReworkTask(null)}
                className="flex-1 py-2.5 rounded-xl bg-slate-100 text-slate-700 font-bold text-xs"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleConfirmRework}
                className="flex-1 py-2.5 rounded-xl bg-red-600 text-white font-extrabold text-xs"
              >
                Confirmar Reabertura
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== BARRA DE NAVEGAÇÃO INFERIOR ==================== */}
      <nav className="fixed bottom-0 inset-x-0 bg-slate-900 text-slate-400 border-t border-slate-800 z-30">
        <div className="max-w-5xl mx-auto grid grid-cols-5">
          {[
            { id: 'campo', label: 'Atividades', icon: Wrench },
            { id: 'painel', label: 'Painel / PCP', icon: ClipboardList },
            { id: 'nova', label: '+ Nova', icon: Plus },
            { id: 'retrabalho', label: 'Reabrir', icon: RotateCcw },
            { id: 'app', label: 'Instalar App', icon: Smartphone },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                className={`py-2.5 flex flex-col items-center justify-center gap-1 transition ${
                  active ? 'text-blue-400 bg-slate-800/70' : 'hover:text-slate-200'
                }`}
              >
                <Icon className="w-5 h-5" />
                <span className="text-[10px] font-bold">{tab.label}</span>
              </button>
            );
          })}
        </div>
      </nav>
    </div>
  );
}
