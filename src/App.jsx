import React, { useState, useEffect, useMemo } from 'react';
import {
  Search, CheckCircle2, Wifi, WifiOff,
  Wrench, ClipboardList, RotateCcw,
  Smartphone, Download, ChevronRight,
  Plus, Award, AlertCircle, History,
  BarChart3, Layers, Users, FileSpreadsheet
} from 'lucide-react';
import { initializeApp } from 'firebase/app';
import {
  getFirestore, collection, doc, onSnapshot, setDoc, deleteDoc,
  writeBatch, enableIndexedDbPersistence
} from 'firebase/firestore';
import { firebaseConfig } from './firebaseConfig';

// Carregador dinâmico de SheetJS (XLSX) via CDN em tempo de execução (evita erro de build no Vite/Vercel)
async function getXLSX() {
  if (window.XLSX) return window.XLSX;
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.onload = () => resolve(window.XLSX);
    script.onerror = () => reject(new Error('Falha ao carregar leitor Excel'));
    document.head.appendChild(script);
  });
}

const INITIAL_TASKS_DATA = [
  {
    "id": "TAREFA_1",
    "tarefa": "Tarefa 1",
    "disciplina": "ISOLAMENTO/JK",
    "terceirizada": true,
    "empresaExecutora": "JK Isolamento",
    "modulo": "GERAL CALDEIRA (HRSG #21)",
    "area": "INTERNO",
    "descricao": "MONTAGEM DOS PYRO BLOCK",
    "pct": 78.0,
    "duracao": 17,
    "inicio": "23/11/2026",
    "termino": "12/12/2026",
    "predecessora": "-",
    "homens": 6,
    "hh": 918.0,
    "regime": "PARALELA (4)",
    "qtdParalelas": 4,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "JK ISOLAMENTO (TERCEIROS)"
  },
  {
    "id": "TAREFA_2",
    "tarefa": "Tarefa 2",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 4",
    "area": "INTERNO",
    "descricao": "[Mod. 4] AJUSTE E SOLDAGEM DOS BAFFLES VERTICAIS MÓDULO 4 INFERIOR",
    "pct": 90.0,
    "duracao": 15,
    "inicio": "23/11/2026",
    "termino": "10/12/2026",
    "predecessora": "-",
    "homens": 3,
    "hh": 405.0,
    "regime": "PARALELA (2)",
    "qtdParalelas": 2,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_3",
    "tarefa": "Tarefa 3",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 3",
    "area": "INTERNO",
    "descricao": "[Mod. 3] AJUSTE E SOLDAGEM DOS BAFFLES VERTICAIS MÓDULO 3 INFERIOR",
    "pct": 75.0,
    "duracao": 15,
    "inicio": "07/12/2026",
    "termino": "26/12/2026",
    "predecessora": "Tarefa 2",
    "homens": 3,
    "hh": 405.0,
    "regime": "PARALELA (31)",
    "qtdParalelas": 31,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "SOLDADORES"
  },
  {
    "id": "TAREFA_4",
    "tarefa": "Tarefa 4",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 5",
    "area": "INTERNO",
    "descricao": "[Mod. 5] MONTAGEM DAS MANTAS DE ISOLAMEMNTO( INSULATION PAD) ENTRE MÓDULOS NA PARTE SUPERIOR MÓDULO 5",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "14/12/2026",
    "termino": "14/12/2026",
    "predecessora": "-",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (5)",
    "qtdParalelas": 5,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_5",
    "tarefa": "Tarefa 5",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 4",
    "area": "INTERNO",
    "descricao": "[Mod. 4] MONTAGEM DAS MANTAS DE ISOLAMEMNTO( INSULATION PAD) ENTRE MÓDULOS NA PARTE SUPERIOR MÓDULO 4",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "15/12/2026",
    "termino": "15/12/2026",
    "predecessora": "Tarefa 4",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (6)",
    "qtdParalelas": 6,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_6",
    "tarefa": "Tarefa 6",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 3",
    "area": "INTERNO",
    "descricao": "[Mod. 3] MONTAGEM DAS MANTAS DE ISOLAMEMNTO( INSULATION PAD) ENTRE MÓDULOS NA PARTE SUPERIOR MÓDULO 3",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "16/12/2026",
    "termino": "16/12/2026",
    "predecessora": "Tarefa 5",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (6)",
    "qtdParalelas": 6,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_7",
    "tarefa": "Tarefa 7",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. QUEIMADOR",
    "area": "INTERNO",
    "descricao": "[Mod. QUEIMADOR] SUBSTITUIÇÃO DAS MANTAS DE ISOLAMENTO DO PISO INFERIOR (ENTRE MÓDULOS 1 E 2)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "26/12/2026",
    "termino": "30/12/2026",
    "predecessora": "-",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (10)",
    "qtdParalelas": 10,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "ISOLADORES (FRENTE QUEIMADOR)"
  },
  {
    "id": "TAREFA_8",
    "tarefa": "Tarefa 8",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. QUEIMADOR",
    "area": "INTERNO",
    "descricao": "[Mod. QUEIMADOR] REMOÇÃO/RECOLOCAÇÃO DAS CHAPAS DO PISO INFERIOR (ENTRE MÓDULOS 1 E 2)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "04/01/2027",
    "termino": "07/01/2027",
    "predecessora": "Tarefa 7",
    "homens": 2,
    "hh": 72.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "MEC/SOLD (FRENTE QUEIMADOR)"
  },
  {
    "id": "TAREFA_9",
    "tarefa": "Tarefa 9",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 5",
    "area": "INTERNO",
    "descricao": "[Mod. 5] LIMPEZA/INSPEÇÃO PARA FECHAMENTO DAS BV'S MÓDULO 5,4 e 3 TOPO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "17/12/2026",
    "termino": "17/12/2026",
    "predecessora": "Tarefa 6",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_10",
    "tarefa": "Tarefa 10",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 5",
    "area": "INTERNO",
    "descricao": "[Mod. 5] APLICAÇÃO DAS MANTAS DE ISOLAMENTO (INSULATION PAD) PARTE INFERIOR MÓDULO 5",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "17/12/2026",
    "termino": "17/12/2026",
    "predecessora": "Tarefa 9",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "DUPLA ISOLAMENTO"
  },
  {
    "id": "TAREFA_11",
    "tarefa": "Tarefa 11",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 5",
    "area": "INTERNO",
    "descricao": "[Mod. 5] FIXAÇÃO/(INSULATION PAD) PARTE INFERIOR MÓDULO 5",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "18/12/2026",
    "termino": "18/12/2026",
    "predecessora": "Tarefa 10",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_12",
    "tarefa": "Tarefa 12",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 4",
    "area": "INTERNO",
    "descricao": "[Mod. 4] APLICAÇÃO DAS MANTAS DE ISOLAMENTO (INSULATION PAD) PARTE INFERIOR MÓDULO 4",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "18/12/2026",
    "termino": "18/12/2026",
    "predecessora": "Tarefa 11",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "DUPLA ISOLAMENTO"
  },
  {
    "id": "TAREFA_13",
    "tarefa": "Tarefa 13",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 4",
    "area": "INTERNO",
    "descricao": "[Mod. 4] FIXAÇÃO/FECHAMENTO DAS MANTAS DE ISOLAMENTO (INSULATION PAD) PARTE INFERIOR MÓDULO 4",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "19/12/2026",
    "termino": "19/12/2026",
    "predecessora": "Tarefa 12",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (6)",
    "qtdParalelas": 6,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_14",
    "tarefa": "Tarefa 14",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 3",
    "area": "INTERNO",
    "descricao": "[Mod. 3] APLICAÇÃO DAS MANTAS DE ISOLAMENTO (INSULATION PAD) PARTE INFERIOR MÓDULO 3",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "21/12/2026",
    "termino": "21/12/2026",
    "predecessora": "Tarefa 13",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "DUPLA ISOLAMENTO"
  },
  {
    "id": "TAREFA_15",
    "tarefa": "Tarefa 15",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 3",
    "area": "INTERNO",
    "descricao": "[Mod. 3] FIXAÇÃO/FECHAMENTO DAS MANTAS DE ISOLAMENTO (INSULATION PAD) PARTE INFERIOR MÓDULO 3",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "22/12/2026",
    "termino": "22/12/2026",
    "predecessora": "Tarefa 14",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (5)",
    "qtdParalelas": 5,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_16",
    "tarefa": "Tarefa 16",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] ISOLAMENTO DAS MODULE LUG PIN ASSEMBLY - RELATÓRIO FOTOGRÁFICO (ISOLAMENTO)",
    "pct": 35.0,
    "duracao": 3,
    "inicio": "16/12/2026",
    "termino": "18/12/2026",
    "predecessora": "Tarefa 19",
    "homens": 2,
    "hh": 54.0,
    "regime": "PARALELA (14)",
    "qtdParalelas": 14,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_17",
    "tarefa": "Tarefa 17",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] FECHAMENTO/AJUSTE MECÂNICO DAS MODULE LUG PIN ASSEMBLY",
    "pct": 100.0,
    "duracao": 1,
    "inicio": "18/12/2026",
    "termino": "18/12/2026",
    "predecessora": "Tarefa 16",
    "homens": 2,
    "hh": 18.0,
    "regime": "CONCLUÍDO",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_18",
    "tarefa": "Tarefa 18",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "INTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] MONTAGEM DE CHAPAS DE FECHAMENTO INTERNO DAS PB'S DOS MÓDULOS 3, 4 E 5 ANTES DO SIGMACLEAN  FECHAMENTO DA BV",
    "pct": 18.0,
    "duracao": 4,
    "inicio": "11/12/2026",
    "termino": "15/12/2026",
    "predecessora": "Tarefa 2",
    "homens": 2,
    "hh": 72.0,
    "regime": "PARALELA (9)",
    "qtdParalelas": 9,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "SOLD/MEC"
  },
  {
    "id": "TAREFA_19",
    "tarefa": "Tarefa 19",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] ISOLAMENTO TÉRMICO INTERNO DAS PB'S NO TOPO DO MÓDULO 1 (9PB'S)",
    "pct": 70.0,
    "duracao": 2,
    "inicio": "14/12/2026",
    "termino": "15/12/2026",
    "predecessora": "-",
    "homens": 3,
    "hh": 54.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "LUCAS SEG. FEIRA"
  },
  {
    "id": "TAREFA_20",
    "tarefa": "Tarefa 20",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] MONTAGEM DAS CHAPAS INTERNAS DAS PB'S NO TOPO DO MÓDULO 1 (9PB'S)",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "16/12/2026",
    "termino": "17/12/2026",
    "predecessora": "Tarefa 19",
    "homens": 2,
    "hh": 36.0,
    "regime": "PARALELA (9)",
    "qtdParalelas": 9,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "LUCAS SEG. FEIRA"
  },
  {
    "id": "TAREFA_21",
    "tarefa": "Tarefa 21",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2 - 3",
    "area": "INTERNO",
    "descricao": "[Mod. 2 - 3] PONTEAMENTO DE PORCAS E PARAFUSOS DO PISO ENTRE MÓDULOS 2 E 3",
    "pct": 95.0,
    "duracao": 2,
    "inicio": "11/12/2026",
    "termino": "12/12/2026",
    "predecessora": "Tarefa 2",
    "homens": 2,
    "hh": 36.0,
    "regime": "PARALELA (3)",
    "qtdParalelas": 3,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "INSPEÇÃO"
  },
  {
    "id": "TAREFA_22",
    "tarefa": "Tarefa 22",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] LIMPEZA INTERNA/INSPEÇÃO PARA FECHAMENTO DAS BV'S PARTE SUPERIOR DO MÓDULO 1",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "18/12/2026",
    "termino": "18/12/2026",
    "predecessora": "Tarefa 20",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_23",
    "tarefa": "Tarefa 23",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] MONTAGEM/SOLDAGEM DE CHAPA DE ISOLAMENTO DO EIXO D PAREDE SUL (MÓDULO 2)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "14/12/2026",
    "termino": "17/12/2026",
    "predecessora": "Tarefa 1",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (14)",
    "qtdParalelas": 14,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "FRENTE EIXO D (3 MEC) MULTIGAS"
  },
  {
    "id": "TAREFA_24",
    "tarefa": "Tarefa 24",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] MONTAGEM/SOLDAGEM DE CHAPA DE ISOLAMENTO DO EIXO D PAREDE NORTE (MÓDULO 2)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "18/12/2026",
    "termino": "22/12/2026",
    "predecessora": "Tarefa 23",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (14)",
    "qtdParalelas": 14,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "FRENTE EIXO D (3 MEC) MULTIGAS"
  },
  {
    "id": "TAREFA_25",
    "tarefa": "Tarefa 25",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] MONTAGEM/SOLDAGEM DE CHAPA DE ISOLAMENTO NA PAREDE NORTE DO EIXO C (MÓDULO 1)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "14/12/2026",
    "termino": "17/12/2026",
    "predecessora": "Tarefa 24",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (14)",
    "qtdParalelas": 14,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "FRENTE EIXO C (3 MEC) MULTIGAS"
  },
  {
    "id": "TAREFA_26",
    "tarefa": "Tarefa 26",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] MONTAGEM/SOLDAGEM DE CHAPA DE ISOLAMENTO NA PAREDE SUL DO EIXO C (MÓDULO 1)",
    "pct": 0.0,
    "duracao": 4,
    "inicio": "17/12/2026",
    "termino": "21/12/2026",
    "predecessora": "Tarefa 25",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (18)",
    "qtdParalelas": 18,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "FRENTE EIXO C (3 MEC) MULTIGAS"
  },
  {
    "id": "TAREFA_27",
    "tarefa": "Tarefa 27",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] LIMPEZA/INSPEÇÃO PARA FECHAMENTO DAS BV'S MÓDULO 2, TOPO E PISO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "29/12/2026",
    "termino": "29/12/2026",
    "predecessora": "Tarefa 29",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (4)",
    "qtdParalelas": 4,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_28",
    "tarefa": "Tarefa 28",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] INSPEÇAO FINAL DOS CHAPA DOS FLOOR BAFFLES - PARTE INFERIOR -MOD-2",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "30/12/2026",
    "termino": "30/12/2026",
    "predecessora": "Tarefa 27",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (4)",
    "qtdParalelas": 4,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_29",
    "tarefa": "Tarefa 29",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] COMPLEMENTO DOS GAPS DOS BUFLES SUPERIORES DO MÓDULO 2 EIXO D e E (SOLICITAÇÃO DE MELHORIA PELA GE VERNOVA)- PENDENTE EMITIR INSTRUÇAO DA GEV",
    "pct": 0.0,
    "duracao": 6,
    "inicio": "19/12/2026",
    "termino": "28/12/2026",
    "predecessora": "Tarefa 22",
    "homens": 2,
    "hh": 108.0,
    "regime": "PARALELA (12)",
    "qtdParalelas": 12,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "MEC/SOLD"
  },
  {
    "id": "TAREFA_30",
    "tarefa": "Tarefa 30",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] REAJUSTE DOS OBLONGOS DAS CHAPAS PERFURADAS DO TEG FLOW (SOLICITAÇÃO DE MELHORIA PELA GE VERNOVA) (14 FUROS POR CHAPA, 24 CHAPAS) - VERIFICAÇAO DIMENSIONAL - APOS DE LEVANTAMENTO - VERIFICAR NECESSIDADE DOS OBLONGOS PARA GARANTIR EXPANSAO",
    "pct": 0.0,
    "duracao": 10,
    "inicio": "19/12/2026",
    "termino": "04/01/2027",
    "predecessora": "Tarefa 22",
    "homens": 2,
    "hh": 180.0,
    "regime": "PARALELA (18)",
    "qtdParalelas": 18,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "3 MECÂNICOS ( NO LOCAL)"
  },
  {
    "id": "TAREFA_31A",
    "tarefa": "Tarefa 31A",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] REMOÇÃO DOS PINOS DE TRAVAMENTO PROVISÓRIO NOS OLHAIS DE FIXAÇÃO NO TOPO DO MÓDULO 1",
    "pct": 100.0,
    "duracao": 1,
    "inicio": "15/12/2026",
    "termino": "15/12/2026",
    "predecessora": "Tarefa 17",
    "homens": 2,
    "hh": 18.0,
    "regime": "CONCLUÍDO",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "2 MECÂNICOS"
  },
  {
    "id": "TAREFA_31B",
    "tarefa": "Tarefa 31B",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] APLICAÇÃO DE MANTAS DE ISOLAMENTO NO TOPO DO MÓDULO 1 (OLHAIS DE FIXAÇÃO)",
    "pct": 70.0,
    "duracao": 1,
    "inicio": "16/12/2026",
    "termino": "16/12/2026",
    "predecessora": "Tarefa 31A",
    "homens": 1,
    "hh": 9.0,
    "regime": "PARALELA (6)",
    "qtdParalelas": 6,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "DUPLA ISOLAMENTO"
  },
  {
    "id": "TAREFA_32",
    "tarefa": "Tarefa 32",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] INSPEÇAO FINAL DOS CHAPA DOS FLOOR BAFFLES - PARTE SUPERIOR -MOD-2",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "29/12/2026",
    "termino": "29/12/2026",
    "predecessora": "Tarefa 29",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (4)",
    "qtdParalelas": 4,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_33",
    "tarefa": "Tarefa 33",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] ISOLAMENTO TÉRMICO INTERNO DAS PB'S NO PISO DO MÓDULO 1 (4PB'S)",
    "pct": 100.0,
    "duracao": 2,
    "inicio": "19/12/2026",
    "termino": "21/12/2026",
    "predecessora": "Tarefa 20",
    "homens": 2,
    "hh": 36.0,
    "regime": "CONCLUÍDO",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_34",
    "tarefa": "Tarefa 34",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] MONTAGEM DAS CHAPAS INTERNAS DAS PB'S NO PISO DO MÓDULO 1 (4PB'S)",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "23/12/2026",
    "termino": "26/12/2026",
    "predecessora": "Tarefa 33",
    "homens": 2,
    "hh": 36.0,
    "regime": "PARALELA (5)",
    "qtdParalelas": 5,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_35",
    "tarefa": "Tarefa 35",
    "disciplina": "ISOLAMENTO/ELECNOR",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] ISOLAMENTO TÉRMICO INTERNO DAS PB'S NO PISO INFERIOR DO MÓDULO 2 (19PB'S)",
    "pct": 100.0,
    "duracao": 4,
    "inicio": "28/12/2026",
    "termino": "02/01/2027",
    "predecessora": "Tarefa 3",
    "homens": 2,
    "hh": 72.0,
    "regime": "CONCLUÍDO",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "2 ISOLADORES ELECNOR"
  },
  {
    "id": "TAREFA_36",
    "tarefa": "Tarefa 36",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] MONTAGEM DAS CHAPAS INTERNAS DAS PB'S NO PISO INFERIOR DO MÓDULO 2 (19PB'S)",
    "pct": 50.0,
    "duracao": 4,
    "inicio": "04/01/2027",
    "termino": "07/01/2027",
    "predecessora": "Tarefa 35",
    "homens": 3,
    "hh": 108.0,
    "regime": "PARALELA (7)",
    "qtdParalelas": 7,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "MEC/SOLD"
  },
  {
    "id": "TAREFA_37",
    "tarefa": "Tarefa 37",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 2",
    "area": "INTERNO",
    "descricao": "[Mod. 2] LIMPEZA INTERNA/INSPEÇÃO PARA FECHAMENTO DAS BV'S PARTE SUPERIOR DO MÓDULO 2",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "30/12/2026",
    "termino": "30/12/2026",
    "predecessora": "Tarefa 32",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (4)",
    "qtdParalelas": 4,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_38",
    "tarefa": "Tarefa 38",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] LIMPEZA INTERNA/INSPEÇÃO PARA FECHAMENTO DAS BV'S PARTE INFERIOR DO MÓDULO 1",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "05/01/2027",
    "termino": "05/01/2027",
    "predecessora": "Tarefa 30",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (2)",
    "qtdParalelas": 2,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_39",
    "tarefa": "Tarefa 39",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 3",
    "area": "INTERNO",
    "descricao": "[Mod. 3] LIMPEZA/INSPEÇÃO PARA FECHAMENTO DAS BV'S MÓDULO 3, PISO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "06/01/2027",
    "termino": "06/01/2027",
    "predecessora": "Tarefa 38",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (3)",
    "qtdParalelas": 3,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_40",
    "tarefa": "Tarefa 40",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] INSPEÇAO FINAL DOS CHAPA DOS FLOOR BAFFLES - PARTE SUPERIOR",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "07/01/2027",
    "termino": "07/01/2027",
    "predecessora": "Tarefa 39",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (3)",
    "qtdParalelas": 3,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_41",
    "tarefa": "Tarefa 41",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] INSPEÇAO FINAL DOS CHAPA DOS FLOOR BAFFLES - PARTE INFERIOR",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "08/01/2027",
    "termino": "08/01/2027",
    "predecessora": "Tarefa 40",
    "homens": 3,
    "hh": 27.0,
    "regime": "PARALELA (2)",
    "qtdParalelas": 2,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_42",
    "tarefa": "Tarefa 42",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "INTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] INSPEÇAO FINAL DOS CHAPA DOS BAFFLES - PARTE INFERIOR -MOD-3-4-5",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "06/01/2027",
    "termino": "06/01/2027",
    "predecessora": "Tarefa 38",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (3)",
    "qtdParalelas": 3,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_43",
    "tarefa": "Tarefa 43",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "INTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] INSPEÇAO FINAL DOS CHAPA DOS BAFFLES - PARTE SUPERIOR -MOD-3-4-5",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "07/01/2027",
    "termino": "07/01/2027",
    "predecessora": "Tarefa 42",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (3)",
    "qtdParalelas": 3,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_44",
    "tarefa": "Tarefa 44",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "INTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] LIMPEZA/INSPEÇÃO PARA FECHAMENTO DAS BV'S MÓDULO 4, PISO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "08/01/2027",
    "termino": "08/01/2027",
    "predecessora": "Tarefa 40",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (2)",
    "qtdParalelas": 2,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_45",
    "tarefa": "Tarefa 45",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "INTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] LIMPEZA/INSPEÇÃO PARA FECHAMENTO DAS BV'S MÓDULO 4, TOPO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "08/01/2027",
    "termino": "08/01/2027",
    "predecessora": "Tarefa 43",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (2)",
    "qtdParalelas": 2,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": ""
  },
  {
    "id": "TAREFA_46",
    "tarefa": "Tarefa 46",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. 1",
    "area": "INTERNO",
    "descricao": "[Mod. 1] MONTAGEM/SOLDAGEM DE CHAPA DE ISOLAMENTO DO EIXO C INFERIOR (MÓDULO 1)",
    "pct": 0.0,
    "duracao": 5,
    "inicio": "21/12/2026",
    "termino": "28/12/2026",
    "predecessora": "Tarefa 26",
    "homens": 3,
    "hh": 135.0,
    "regime": "PARALELA (11)",
    "qtdParalelas": 11,
    "tarefasParalelas": [],
    "meta0801": true,
    "necessidade": "3 MEC/SOLD (FRENTE INFERIOR)"
  },
  {
    "id": "TAREFA_47",
    "tarefa": "Tarefa 47",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] FINALIZAÇÃO DE MONTAGEM DAS GRADES DE PISO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "09/01/2027",
    "termino": "09/01/2027",
    "predecessora": "Tarefa 45",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_48",
    "tarefa": "Tarefa 48",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] ADEQUAÇÃO E MONTAGEM DE GUARDA CORPO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "02/03/2027",
    "termino": "02/03/2027",
    "predecessora": "Tarefa 65",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_49",
    "tarefa": "Tarefa 49",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] APLICAÇÃO DAS CAPAS DE PARAFUSOS NA COBERTURA DA CLADEIRA",
    "pct": 100.0,
    "duracao": 3,
    "inicio": "30/11/2026",
    "termino": "02/12/2026",
    "predecessora": "Tarefa 48",
    "homens": 3,
    "hh": 81.0,
    "regime": "CONCLUÍDO",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_50",
    "tarefa": "Tarefa 50",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] REAJUSTE E MONTAGEM DE GRAPAS DAS GRADES DE PISO",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "11/01/2027",
    "termino": "11/01/2027",
    "predecessora": "Tarefa 47",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_51",
    "tarefa": "Tarefa 51",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] MONTAR EQUIPAMENTOS DE MONITORAMENTOS NOS FLANGES ENTRE MÓDULOS 1 E 2 NA PAREDE SUL- VIEW PORT ASSEMBLY",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "12/01/2027",
    "termino": "12/01/2027",
    "predecessora": "Tarefa 50",
    "homens": 2,
    "hh": 18.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_52",
    "tarefa": "Tarefa 52",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] CONEXAO DOS AR DE SERVIÇO - PIPING PARA VIEW PORT",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "13/01/2027",
    "termino": "14/01/2027",
    "predecessora": "Tarefa 51",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_53",
    "tarefa": "Tarefa 53",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] REMOÇÃO DOS TIRANTES DE TODAS AS PB'S NO TOPO DA CALDEIRA",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "15/01/2027",
    "termino": "15/01/2027",
    "predecessora": "Tarefa 52",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_54",
    "tarefa": "Tarefa 54",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] REMOÇÃO DA ESTRUTURA PROVISÓRIA NO TOPO DO MÓDULO 2",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "16/01/2027",
    "termino": "18/01/2027",
    "predecessora": "Tarefa 53",
    "homens": 4,
    "hh": 72.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_55",
    "tarefa": "Tarefa 55",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] MONTAR CAPS DOS BOCAIS - PONTOS DE TESTE - PENDENTE INSTRUÇAO DA GEV",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "19/01/2027",
    "termino": "19/01/2027",
    "predecessora": "Tarefa 54",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_56",
    "tarefa": "Tarefa 56",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] MONTAR CAPS DOS DREINOS - INFERIOR PISO DOS MODULOS",
    "pct": 0.0,
    "duracao": 5,
    "inicio": "20/01/2027",
    "termino": "25/01/2027",
    "predecessora": "Tarefa 55",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_57",
    "tarefa": "Tarefa 57",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] VERIFICAÇÃO DOS CAP ROSCADOS - LINHA FINA SAÍDA DO INTERNO PARA O EXTERNO",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "26/01/2027",
    "termino": "27/01/2027",
    "predecessora": "Tarefa 56",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_58",
    "tarefa": "Tarefa 58",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] FECHAMENTO DO BV - PRESENÇA DA GE- GERAL- VERIFICA MATERIAIS",
    "pct": 0.0,
    "duracao": 2,
    "inicio": "27/03/2027",
    "termino": "29/03/2027",
    "predecessora": "Tarefa 57",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_59",
    "tarefa": "Tarefa 59",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] VERIFICAR INTERFERÊNCIA DOS ATUADORES COM ISOLAMENTOS",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "30/03/2027",
    "termino": "30/03/2027",
    "predecessora": "Tarefa 58",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_60",
    "tarefa": "Tarefa 60",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. GERAL / TUBULAÇÃO",
    "area": "EXTERNO",
    "descricao": "[Mod. GERAL / TUBULAÇÃO] reparos das valvulas - vazamento gaxeta e conexao roscadas- GEV",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "31/03/2027",
    "termino": "31/03/2027",
    "predecessora": "Tarefa 59",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_61",
    "tarefa": "Tarefa 61",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. GERAL / TUBULAÇÃO",
    "area": "EXTERNO",
    "descricao": "[Mod. GERAL / TUBULAÇÃO] reparo das valvulas - conexao atuador- GEV",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "01/04/2027",
    "termino": "01/04/2027",
    "predecessora": "Tarefa 60",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_62",
    "tarefa": "Tarefa 62",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. GERAL / TUBULAÇÃO",
    "area": "EXTERNO",
    "descricao": "[Mod. GERAL / TUBULAÇÃO] TESTE - LINHA DA GAS",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "02/04/2027",
    "termino": "02/04/2027",
    "predecessora": "Tarefa 61",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_63",
    "tarefa": "Tarefa 63",
    "disciplina": "MECÂNICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. GERAL / TUBULAÇÃO",
    "area": "EXTERNO",
    "descricao": "[Mod. GERAL / TUBULAÇÃO] LIMPEZA DAS LINHAS DA GAS",
    "pct": 0.0,
    "duracao": 1,
    "inicio": "03/04/2027",
    "termino": "03/04/2027",
    "predecessora": "Tarefa 62",
    "homens": 0,
    "hh": 0.0,
    "regime": "SEQUENCIAL",
    "qtdParalelas": 0,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_64",
    "tarefa": "Tarefa 64",
    "disciplina": "ELÉTRICA",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "Mod. ESTRUTURA EXTERNA",
    "area": "EXTERNO",
    "descricao": "[Mod. ESTRUTURA EXTERNA] ATERRAMENTO DOS SILENCIADOR",
    "pct": 0.0,
    "duracao": 3,
    "inicio": "07/12/2026",
    "termino": "10/12/2026",
    "predecessora": "-",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (1)",
    "qtdParalelas": 1,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  },
  {
    "id": "TAREFA_65",
    "tarefa": "Tarefa 65",
    "disciplina": "ISOLAMENTO",
    "terceirizada": false,
    "empresaExecutora": "Elecnor",
    "modulo": "GERAL CALDEIRA (HRSG #21)",
    "area": "EXTERNO",
    "descricao": "ISOLAMENTO TÉRMICO DA CALDEIRA",
    "pct": 27.0,
    "duracao": 80,
    "inicio": "23/11/2026",
    "termino": "01/03/2027",
    "predecessora": "-",
    "homens": 0,
    "hh": 0.0,
    "regime": "PARALELA (11)",
    "qtdParalelas": 11,
    "tarefasParalelas": [],
    "meta0801": false,
    "necessidade": ""
  }
];

let db = null;
const isFirebaseConfigured = firebaseConfig && firebaseConfig.apiKey && !firebaseConfig.apiKey.includes('COLE_SUA');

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

const SCHEDULE_VERSION_KEY = 'mecanica_azulao_sched_ver_v6_hoje_14dez26';

function hydrateInitialTasks() {
  return INITIAL_TASKS_DATA.map((t) => ({
    ...t,
    equipe: '',
    obs: '',
    atualizadoPor: 'Cronograma Revisado (14/12/2026)',
    atualizadoEm: '14/12/2026',
  }));
}

function buildFreshSchedulePreservingCustom(existingList) {
  const base = hydrateInitialTasks();
  if (!Array.isArray(existingList) || existingList.length === 0) return base;

  const byId = new Map();
  existingList.forEach((old) => {
    if (old?.id) byId.set(old.id, old);
  });

  const merged = base.map((item) => {
    const prev = byId.get(item.id);
    if (!prev) return item;
    return {
      ...item,
      equipe: prev.equipe || item.equipe,
      obs: prev.obs || item.obs,
    };
  });

  const customTasks = existingList.filter(
    (old) => old?.id && /^TAREFA_\d+_\d+$/.test(old.id)
  );
  return [...customTasks, ...merged];
}

export default function App() {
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

  const [needsCloudPush, setNeedsCloudPush] = useState(false);

  const [tasks, setTasks] = useState(() => {
    try {
      const cached = localStorage.getItem('mecanica_azulao_tasks_v1');
      const appliedVer = localStorage.getItem(SCHEDULE_VERSION_KEY);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) {
          if (appliedVer !== '1') {
            const migrated = buildFreshSchedulePreservingCustom(parsed);
            localStorage.setItem('mecanica_azulao_tasks_v1', JSON.stringify(migrated));
            localStorage.setItem(SCHEDULE_VERSION_KEY, '1');
            setNeedsCloudPush(true);
            return migrated;
          }
          return parsed;
        }
      }
    } catch {}
    localStorage.setItem(SCHEDULE_VERSION_KEY, '1');
    setNeedsCloudPush(true);
    return hydrateInitialTasks();
  });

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

  const [activeTab, setActiveTab] = useState('campo');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterModulo, setFilterModulo] = useState('TODOS');
  const [filterDisciplina, setFilterDisciplina] = useState('TODAS');
  const [filterArea, setFilterArea] = useState('TODAS');
  const [filterStatus, setFilterStatus] = useState('TODOS');

  const [selectedTask, setSelectedTask] = useState(null);
  const [pctInput, setPctInput] = useState(0);
  const [teamInput, setTeamInput] = useState('');
  const [obsInput, setObsInput] = useState('');
  const [toastMsg, setToastMsg] = useState('');
  const [completedBanner, setCompletedBanner] = useState(null);

  const [reworkTask, setReworkTask] = useState(null);
  const [reworkPct, setReworkPct] = useState(0);
  const [reworkReason, setReworkReason] = useState('');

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

  useEffect(() => {
    if (!db || !effectiveOnline || !needsCloudPush) return;
    const pushNewBaseline = async () => {
      try {
        const batch = writeBatch(db);
        tasks.forEach((t) => {
          batch.set(doc(db, 'mecanica_ute_azulao_atividades', t.id), t, { merge: true });
        });
        await batch.commit();
        await deleteDoc(doc(db, 'mecanica_ute_azulao_atividades', 'TAREFA_31')).catch(() => {});
        setNeedsCloudPush(false);
        showToast('Base atualizada (66 tarefas, 31A e 31B) sincronizada!');
      } catch (err) {
        console.error('Erro ao publicar nova base:', err);
      }
    };
    pushNewBaseline();
  }, [effectiveOnline, needsCloudPush, tasks]);

  useEffect(() => {
    if (!db || needsCloudPush) return;
    const unsubTasks = onSnapshot(collection(db, 'mecanica_ute_azulao_atividades'), (snap) => {
      if (snap.empty) return;
      const cloudMap = {};
      snap.forEach((docSnap) => {
        if (docSnap.id !== 'TAREFA_31') {
          cloudMap[docSnap.id] = docSnap.data();
        }
      });

      setTasks((prev) => {
        const updatedExisting = prev.map((t) => {
          const c = cloudMap[t.id];
          if (!c) return t;
          return {
            ...t,
            pct: c.pct !== undefined ? Number(c.pct) : t.pct,
            equipe: c.equipe !== undefined ? c.equipe : t.equipe,
            obs: c.obs !== undefined ? c.obs : t.obs,
            atualizadoPor: c.atualizadoPor || t.atualizadoPor,
            atualizadoEm: c.atualizadoEm || t.atualizadoEm,
          };
        });

        const brandNew = Object.values(cloudMap).filter(
          (c) => c.id && /^TAREFA_\d+_\d+$/.test(c.id) && !prev.some((p) => p.id === c.id)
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
  }, [needsCloudPush]);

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
      showToast(`${queueCopy.length} apontamento(s) sincronizado(s) com a nuvem!`);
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

  const uniqueModulos = useMemo(() => {
    const s = new Set(tasks.map((t) => t.modulo).filter(Boolean));
    return ['TODOS', ...Array.from(s).sort()];
  }, [tasks]);

  const uniqueDisciplinas = useMemo(() => {
    const s = new Set(tasks.map((t) => t.disciplina).filter(Boolean));
    return ['TODAS', ...Array.from(s).sort()];
  }, [tasks]);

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
        showToast(`${selectedTask.tarefa} atualizada para ${novoPct}%!`);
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
        showToast(`Salvo offline (${novoPct}%). Sincronizará ao voltar o sinal.`);
      }
    }

    setSelectedTask(null);
  };

  const handleConfirmRework = async () => {
    if (!reworkTask) return;
    if (!reworkReason.trim()) {
      showToast('Informe o motivo técnico da reabertura.');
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

    showToast(`${reworkTask.tarefa} reaberta para ${novoPct}%.`);
    setReworkTask(null);
    setReworkReason('');
  };

  const handleAddNewTask = async (e) => {
    e.preventDefault();
    if (!user?.podeCadastrar) {
      showToast('Apenas Supervisor, Coordenador, Planejamento ou Engenheiro podem cadastrar atividades.');
      return;
    }
    if (!newDesc.trim()) {
      showToast('Preencha a descrição da atividade.');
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
    showToast(`Atividade "${novaTarefa.tarefa}" adicionada à lista!`);
  };

  // Exportação Excel (.xlsx) completa com fallback CSV
  const handleExportExcel = async () => {
    const rowsCronograma = tasks.map((t) => {
      const p = Number(t.pct) || 0;
      const status = p >= 100 ? 'CONCLUÍDO' : p > 0 ? 'EM ANDAMENTO' : 'PENDENTE';
      const par = p >= 100 ? 'CONCLUÍDO' : (t.regime || 'SEQUENCIAL');
      return {
        'Tarefa': t.tarefa,
        'Área': t.area || '',
        'Módulo / Local': t.modulo,
        'Disciplina': t.disciplina,
        'Empresa Executora': t.empresaExecutora || 'Elecnor',
        'Descrição da Atividade': t.descricao,
        'Progresso (%)': p,
        'Status': status,
        'Regime / Paralelismo': par,
        'Início Previsto': t.inicio,
        'Término Previsto': t.termino,
        'Duração (dias)': t.duracao || 0,
        'Efetivo (H)': t.homens || 0,
        'HH Previsto': t.hh || 0,
        'Equipe / Encarregado': t.equipe || '',
        'Atualizado Por': t.atualizadoPor || '',
        'Data / Hora': t.atualizadoEm || '',
        'Observação': t.obs || '',
      };
    });

    const rowsModulos = modulosBreakdown.map((m) => ({
      'Módulo / Frente': m.modulo,
      'Total Atividades': m.total,
      'Concluídas (100%)': m.concluidas,
      'Avanço Médio (%)': Number(m.pctMedio.toFixed(1)),
    }));

    const rowsHistorico = auditLogs.map((l) => ({
      'Data / Hora Campo': l.fieldTime,
      'Tipo': l.type,
      'Tarefa': l.tarefa,
      'Módulo': l.modulo,
      'Descrição': l.descricao,
      'Anterior (%)': l.oldPct,
      'Atualizado (%)': l.newPct,
      'Responsável': `${l.user} (${l.role})`,
      'Status Nuvem': l.synced ? `Sincronizado (${l.cloudTime})` : 'Fila Offline',
    }));

    const fileName = `Controle_Mecanica_UTE_Azulao_${new Date().toISOString().slice(0, 10)}`;
    try {
      const XLSX = await getXLSX();
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rowsCronograma), 'Cronograma_Mecanica');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rowsModulos), 'Resumo_Modulos');
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(rowsHistorico.length ? rowsHistorico : [{ Info: 'Sem histórico registrado' }]),
        'Historico_Campo'
      );
      XLSX.writeFile(wb, `${fileName}.xlsx`);
      showToast('Planilha Excel (.xlsx) da Mecânica exportada com sucesso!');
    } catch {
      const headers = Object.keys(rowsCronograma[0]);
      const csvContent =
        '\uFEFF' +
        [headers.join(';'), ...rowsCronograma.map((r) => headers.map((h) => `"${String(r[h] ?? '').replace(/"/g, '""')}"`).join(';'))].join('\n');
      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${fileName}.csv`;
      a.click();
      showToast('Planilha CSV da Mecânica exportada!');
    }
  };

  // ============================================================================
  // TELA DE LOGIN (CINZA RAL + PRATA METÁLICO + AZUL AÇO)
  // ============================================================================
  if (!user) {
    return (
      <div className="min-h-screen bg-[#111418] text-slate-100 flex flex-col justify-center p-4">
        <div className="max-w-md w-full mx-auto bg-[#1a1f26] border border-slate-600/70 rounded-2xl p-6 shadow-2xl">
          <div className="flex items-center gap-3 mb-4">
            <div className="w-12 h-12 rounded-xl bg-gradient-to-br from-slate-600 to-slate-800 border border-slate-300/60 flex items-center justify-center text-sky-300 shadow-lg">
              <Wrench className="w-6 h-6" />
            </div>
            <div>
              <span className="text-[11px] font-bold uppercase tracking-wider text-sky-400">
                UTE Azulão 950 MW • Caldeira HRSG #21
              </span>
              <h1 className="text-xl font-extrabold text-white">Controle Mecânica</h1>
            </div>
          </div>

          <p className="text-xs text-slate-300 mb-5 leading-relaxed">
            Acompanhamento de atividades de montagem mecânica e fechamento da Caldeira (
            <strong className="text-sky-300">{tasks.length} atividades</strong>). Selecione seu perfil:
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
                        ? 'bg-sky-950/70 border-sky-400 text-white shadow-sm'
                        : 'bg-[#13171d] border-slate-700 text-slate-300 hover:border-slate-500'
                    }`}
                  >
                    <div className="flex items-center justify-between">
                      <span className="font-bold text-sm">{r.label}</span>
                      {loginRole === r.id && <CheckCircle2 className="w-4 h-4 text-sky-400" />}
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
                  className="w-full bg-[#13171d] border border-slate-600 rounded-xl px-3 py-2.5 text-sm text-white focus:outline-none focus:border-sky-400"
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
                className="w-full bg-[#13171d] border border-slate-600 rounded-xl px-3 py-2.5 text-sm text-white placeholder-slate-500 focus:outline-none focus:border-sky-400"
              />
            </div>

            <button
              type="submit"
              className="w-full bg-gradient-to-r from-sky-600 to-blue-600 hover:from-sky-500 hover:to-blue-500 text-white font-extrabold py-3 rounded-xl text-sm shadow-lg transition flex items-center justify-center gap-2 border border-sky-400/40"
            >
              Entrar no Controle Mecânica <ChevronRight className="w-4 h-4" />
            </button>
          </form>

          <div className="mt-4 pt-3 border-t border-slate-700/80 flex items-center justify-between text-[11px] text-slate-400">
            <span>Banco: {isFirebaseConfigured ? 'Nuvem Conectada' : 'Local + Fila Offline'}</span>
            <span>Versão 6.0 • {tasks.length} Atividades</span>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#111418] text-slate-100 pb-24 flex flex-col">
      {/* HEADER CINZA RAL + PRATEADO + AZUL AÇO */}
      <header className="bg-[#1a1f26]/95 backdrop-blur text-white sticky top-0 z-30 shadow-lg border-b border-slate-700/80">
        <div className="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-slate-600 to-slate-800 border border-slate-300/60 text-sky-300 flex items-center justify-center font-black text-xs shrink-0 shadow">
              MEC
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="font-extrabold text-sm sm:text-base text-white truncate">
                  Montagem Mecânica & Caldeira HRSG
                </span>
                <span className="text-[10px] bg-sky-950/90 border border-sky-500/40 text-sky-300 px-2 py-0.5 rounded-full font-bold shrink-0">
                  {user.name} • {user.roleLabel}
                </span>
              </div>
              <p className="text-xs text-slate-300 truncate">
                Caldeira HRSG #21 • <strong className="text-sky-300">{kpis.concluidas}/{kpis.total}</strong> concluídas (
                <strong className="text-white">{kpis.mediaGeral.toFixed(1)}%</strong> • Ponderado HH:{' '}
                <strong className="text-sky-300">{kpis.pctPonderadoHH.toFixed(1)}%</strong>)
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              onClick={() => setSimulatedOffline((v) => !v)}
              className={`px-2.5 py-1.5 rounded-lg text-[11px] font-bold border flex items-center gap-1.5 transition ${
                effectiveOnline
                  ? 'bg-sky-950/80 border-sky-500/40 text-sky-300'
                  : 'bg-slate-800 border-slate-300 text-slate-100'
              }`}
              title="Alternar modo online/offline"
            >
              {effectiveOnline ? <Wifi className="w-3.5 h-3.5 text-sky-400" /> : <WifiOff className="w-3.5 h-3.5 text-slate-300" />}
              <span className="hidden sm:inline">
                {effectiveOnline
                  ? pendingQueue.length > 0
                    ? `Sincronizando (${pendingQueue.length})...`
                    : isFirebaseConfigured
                    ? 'Online • Tempo Real'
                    : 'Online • Local'
                  : `Offline (${pendingQueue.length})`}
              </span>
            </button>

            <button
              onClick={handleLogout}
              className="text-xs bg-[#262d37] hover:bg-slate-700 text-slate-200 font-semibold px-3 py-1.5 rounded-lg border border-slate-600 transition"
            >
              Trocar Perfil
            </button>
          </div>
        </div>

        {/* NAVIGATION TABS (DESKTOP + TABLET) */}
        <div className="max-w-6xl mx-auto px-4 hidden sm:flex gap-1 overflow-x-auto border-t border-slate-800">
          {[
            { id: 'campo', label: `Atividades Campo (${kpis.total})`, icon: Wrench },
            { id: 'painel', label: 'Painel / PCP — Visão Geral & KPIs', icon: BarChart3 },
            { id: 'nova', label: '+ Nova Atividade', icon: Plus },
            { id: 'retrabalho', label: 'Reabrir / Retrabalho', icon: RotateCcw },
            { id: 'app', label: 'Equipes & App', icon: Users },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                className={`flex items-center gap-2 px-4 py-2.5 text-xs font-bold border-b-2 whitespace-nowrap transition ${
                  active
                    ? 'border-sky-400 text-white bg-sky-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200 hover:bg-slate-800/40'
                }`}
              >
                <Icon className={`w-4 h-4 ${active ? 'text-sky-400' : ''}`} />
                {tab.label}
              </button>
            );
          })}
        </div>
      </header>

      {/* TOAST */}
      {toastMsg && (
        <div className="fixed top-20 left-1/2 -translate-x-1/2 z-50 bg-[#1f2630] text-white text-xs font-bold px-4 py-2.5 rounded-full shadow-2xl border border-sky-400/60 max-w-[92vw] text-center">
          {toastMsg}
        </div>
      )}

      {/* BANNER DE ATIVIDADE CONCLUÍDA 100% (DESTAQUE VERDE ESMERALDA) */}
      {completedBanner && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-[#1a1f26] max-w-sm w-full rounded-3xl p-6 text-center shadow-2xl border-2 border-emerald-500 space-y-4">
            <div className="w-16 h-16 rounded-full bg-emerald-950 border border-emerald-400/60 text-emerald-400 flex items-center justify-center mx-auto">
              <Award className="w-9 h-9" />
            </div>
            <div>
              <span className="inline-block text-xs font-black uppercase tracking-wider bg-emerald-600 text-white px-3 py-1 rounded-full">
                ✔ ATIVIDADE CONCLUÍDA (100%)
              </span>
              <h3 className="font-black text-base text-white mt-3">
                {completedBanner.tarefa} • {completedBanner.modulo}
              </h3>
              <p className="text-xs text-slate-300 mt-1 leading-relaxed">{completedBanner.descricao}</p>
              <p className="text-[11px] text-emerald-400 font-bold mt-2">Finalizada por: {completedBanner.usuario}</p>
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

      <main className="max-w-6xl w-full mx-auto px-4 pt-4 flex-1">
        {/* ===================================================================== */}
        {/* ABA 1: ATIVIDADES DE CAMPO + SIDEBAR DE ÚLTIMOS LANÇAMENTOS DO TURNO  */}
        {/* ===================================================================== */}
        {activeTab === 'campo' && (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
            {/* COLUNA ESQUERDA (2/3): BUSCA, FILTROS E LISTA DE ATIVIDADES */}
            <div className="lg:col-span-2 space-y-3.5">
              <div className="bg-[#1a1f26] p-3.5 rounded-2xl shadow-md border border-slate-700/80 space-y-3">
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    placeholder="Buscar por número da tarefa (ex: 31A, 31B), módulo ou descrição..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="w-full pl-10 pr-3 py-2.5 bg-[#111418] border border-slate-600 rounded-xl text-sm text-white placeholder-slate-500 focus:outline-none focus:border-sky-400"
                  />
                </div>

                <div className="flex flex-wrap gap-1.5">
                  {[
                    { id: 'TODOS', label: `Todas (${kpis.total})` },
                    { id: 'PENDENTES', label: `Pendentes (${kpis.naoIniciadas + kpis.emAndamento})` },
                    { id: 'ANDAMENTO', label: `Em Andamento (${kpis.emAndamento})` },
                    { id: 'CONCLUIDOS', label: `Concluídas (${kpis.concluidas})` },
                  ].map((st) => (
                    <button
                      key={st.id}
                      onClick={() => setFilterStatus(st.id)}
                      className={`px-3 py-1.5 rounded-lg text-xs font-bold transition ${
                        filterStatus === st.id
                          ? 'bg-sky-600 text-white shadow-xs'
                          : 'bg-[#111418] text-slate-300 border border-slate-700 hover:border-slate-500'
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
                    className="bg-[#111418] border border-slate-700 rounded-xl px-2.5 py-2 text-xs font-semibold text-slate-200"
                  >
                    <option value="TODAS">Área: Todas ({kpis.total})</option>
                    <option value="INTERNO">INTERNO • Meta 08/01 ({kpis.internoTotal})</option>
                    <option value="EXTERNO">EXTERNO / Estrutura ({kpis.total - kpis.internoTotal})</option>
                  </select>

                  <select
                    value={filterModulo}
                    onChange={(e) => setFilterModulo(e.target.value)}
                    className="bg-[#111418] border border-slate-700 rounded-xl px-2.5 py-2 text-xs font-semibold text-slate-200"
                  >
                    {uniqueModulos.map((m) => (
                      <option key={m} value={m}>{m === 'TODOS' ? 'Módulo / Local: Todos' : m}</option>
                    ))}
                  </select>

                  <select
                    value={filterDisciplina}
                    onChange={(e) => setFilterDisciplina(e.target.value)}
                    className="bg-[#111418] border border-slate-700 rounded-xl px-2.5 py-2 text-xs font-semibold text-slate-200"
                  >
                    {uniqueDisciplinas.map((d) => (
                      <option key={d} value={d}>{d === 'TODAS' ? 'Disciplina: Todas' : d}</option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="flex items-center justify-between px-1 text-xs text-slate-400 font-medium">
                <span>Mostrando {filteredTasks.length} atividade(s)</span>
                <span className="text-emerald-400 font-bold">{kpis.concluidas} concluída(s)</span>
              </div>

              <div className="space-y-2.5">
                {filteredTasks.map((task) => {
                  const p = Number(task.pct) || 0;
                  const isDone = p >= 100;
                  const discUpper = String(task.disciplina || '').toUpperCase();
                  const discBadgeClass = task.terceirizada || discUpper.includes('JK')
                    ? 'bg-orange-500/20 text-orange-300 border border-orange-500/40'
                    : discUpper.includes('ISOLAMENTO')
                    ? 'bg-amber-400/20 text-amber-300 border border-amber-400/40'
                    : discUpper.includes('ELÉTRICA') || discUpper.includes('ELETRICA')
                    ? 'bg-yellow-300/20 text-yellow-200 border border-yellow-300/40'
                    : discUpper.includes('TUBULAÇÃO') || discUpper.includes('TUBULACAO')
                    ? 'bg-cyan-500/20 text-cyan-300 border border-cyan-500/40'
                    : 'bg-white text-slate-950 border border-white';

                  return (
                    <div
                      key={task.id}
                      onClick={() => openTaskModal(task)}
                      className={`bg-[#1a1f26] rounded-2xl p-4 shadow-sm border transition cursor-pointer active:scale-[0.99] ${
                        isDone
                          ? 'border-emerald-500/60 bg-emerald-950/15'
                          : p > 0
                          ? 'border-sky-500/60'
                          : 'border-slate-700/80 hover:border-slate-500'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2.5">
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-1.5 flex-wrap mb-1.5">
                            <span className="text-[10px] font-black px-2 py-0.5 rounded bg-slate-200 text-slate-950">
                              {task.tarefa}
                            </span>
                            {task.area === 'INTERNO' && (
                              <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-indigo-500/20 text-indigo-300 border border-indigo-400/40">
                                INTERNO • 08/01
                              </span>
                            )}
                            <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-sky-500/20 text-sky-300 border border-sky-400/40">
                              {task.modulo}
                            </span>
                            <span className={`text-[10px] font-extrabold px-2 py-0.5 rounded ${discBadgeClass}`}>
                              {task.disciplina}
                            </span>
                            {isDone ? (
                              <span className="text-[10px] font-black px-2 py-0.5 rounded bg-emerald-600 text-white flex items-center gap-1 shadow-xs">
                                <CheckCircle2 className="w-3 h-3" /> CONCLUÍDO
                              </span>
                            ) : task.regime && String(task.regime).startsWith('PARALELA') ? (
                              <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-teal-500/20 text-teal-300 border border-teal-400/40">
                                {task.regime}
                              </span>
                            ) : (
                              <span className="text-[10px] font-extrabold px-2 py-0.5 rounded bg-blue-600 text-white">
                                SEQUENCIAL
                              </span>
                            )}
                          </div>

                          <h3 className="font-bold text-sm text-white leading-snug">{task.descricao}</h3>

                          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] text-slate-400 mt-1.5">
                            <span>
                              Previsto: <strong className="text-slate-200">{task.inicio}</strong> até{' '}
                              <strong className="text-slate-200">{task.termino}</strong>
                            </span>
                            {task.homens > 0 && (
                              <span>
                                Efetivo: <strong className="text-slate-200">{task.homens}H</strong>
                                {task.terceirizada ? ' (JK Terceiros)' : ''}
                              </span>
                            )}
                            {task.predecessora && task.predecessora !== '-' && (
                              <span>
                                Pred.: <strong className="text-slate-200">{task.predecessora}</strong>
                              </span>
                            )}
                          </div>
                        </div>

                        <div className="text-right shrink-0">
                          <span
                            className={`inline-block text-sm font-black px-3 py-1 rounded-xl ${
                              isDone
                                ? 'bg-emerald-600 text-white'
                                : p > 0
                                ? 'bg-sky-600 text-white'
                                : 'bg-[#111418] text-slate-300 border border-slate-700'
                            }`}
                          >
                            {p}%
                          </span>
                          {task.hh > 0 && (
                            <div className="text-[10px] font-semibold text-slate-400 mt-1">{task.hh} HH</div>
                          )}
                        </div>
                      </div>

                      <div className="w-full h-2 bg-[#111418] rounded-full overflow-hidden mt-3">
                        <div
                          className={`h-full transition-all ${isDone ? 'bg-emerald-500' : 'bg-sky-500'}`}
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
                  <div className="bg-[#1a1f26] rounded-2xl p-8 text-center border border-slate-700">
                    <p className="text-sm font-bold text-slate-200">Nenhuma atividade encontrada com esse filtro.</p>
                    <button
                      onClick={() => {
                        setSearchQuery('');
                        setFilterArea('TODAS');
                        setFilterModulo('TODOS');
                        setFilterDisciplina('TODAS');
                        setFilterStatus('TODOS');
                      }}
                      className="mt-3 text-xs font-bold text-sky-400 underline"
                    >
                      Mostrar todas as atividades
                    </button>
                  </div>
                )}
              </div>
            </div>

            {/* COLUNA DIREITA (1/3): ÚLTIMOS LANÇAMENTOS DO TURNO */}
            <div className="bg-[#1a1f26] border border-slate-700/80 rounded-2xl p-4 space-y-3 h-fit lg:sticky lg:top-28">
              <div className="flex items-center justify-between border-b border-slate-700/80 pb-2.5">
                <div>
                  <h3 className="text-sm font-extrabold text-white flex items-center gap-1.5">
                    <History className="w-4 h-4 text-sky-400" />
                    Últimos Lançamentos do Turno
                  </h3>
                  <p className="text-[11px] text-slate-400">Acompanhamento ao vivo das frentes</p>
                </div>
                <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-sky-950 text-sky-300 border border-sky-500/40">
                  {auditLogs.length} reg.
                </span>
              </div>

              {auditLogs.length === 0 ? (
                <div className="text-center py-8 px-2 text-xs text-slate-400">
                  Nenhuma atualização recente nesta sessão. Todo lançamento feito em campo aparece aqui automaticamente.
                </div>
              ) : (
                <div className="space-y-2.5 max-h-[620px] overflow-y-auto pr-1">
                  {auditLogs.slice(0, 15).map((log) => (
                    <div key={log.id} className="p-3 rounded-xl bg-[#111418] border border-slate-700/80 text-xs space-y-1">
                      <div className="flex items-center justify-between gap-2">
                        <span
                          className={`text-[10px] font-extrabold px-2 py-0.5 rounded ${
                            log.type === 'CONCLUÍDO'
                              ? 'bg-emerald-600 text-white'
                              : log.type === 'REABERTURA'
                              ? 'bg-red-950 text-red-300 border border-red-500/40'
                              : 'bg-sky-950 text-sky-300 border border-sky-500/40'
                          }`}
                        >
                          {log.type}
                        </span>
                        <span className="text-[10px] text-slate-400 font-mono">{log.fieldTime}</span>
                      </div>
                      <div className="font-bold text-white">
                        {log.tarefa} • <span className="text-sky-300">{log.modulo}</span>
                      </div>
                      <p className="text-[11px] text-slate-300 line-clamp-2">{log.descricao}</p>
                      <div className="flex items-center justify-between text-[11px] pt-1 border-t border-slate-800">
                        <span className="text-slate-400 truncate max-w-[60%]">Por: <strong className="text-slate-200">{log.user}</strong></span>
                        <span className="font-black text-sky-300">{log.oldPct}% → {log.newPct}%</span>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

        {/* ===================================================================== */}
        {/* ABA 2: PAINEL / PCP — VISÃO GERAL & KPIS (CINZA RAL + PRATA + AZUL)   */}
        {/* ===================================================================== */}
        {activeTab === 'painel' && (
          <div className="space-y-5">
            {/* 4 CARDS DE KPI COM CORES DISTINTAS */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5">
              <div className="bg-[#1a1f26] p-4 rounded-2xl border border-indigo-500/40 shadow-sm">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold uppercase text-indigo-300">Meta Interno (08/01)</span>
                  <span className="w-2 h-2 rounded-full bg-indigo-400" />
                </div>
                <p className="text-2xl font-black text-white mt-1">
                  {kpis.internoConcluidas} <span className="text-sm font-normal text-slate-400">/ {kpis.internoTotal}</span>
                </p>
                <span className="text-xs text-indigo-300 font-semibold block mt-1">
                  Total Geral: {kpis.total} tarefas
                </span>
              </div>

              <div className="bg-[#1a1f26] p-4 rounded-2xl border border-emerald-500/40 shadow-sm">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold uppercase text-emerald-400">Concluídas (100%)</span>
                  <span className="w-2 h-2 rounded-full bg-emerald-400" />
                </div>
                <p className="text-2xl font-black text-emerald-400 mt-1">{kpis.concluidas}</p>
                <span className="text-xs font-bold text-emerald-300/90 block mt-1">
                  {kpis.total > 0 ? ((kpis.concluidas / kpis.total) * 100).toFixed(1) : 0}% das atividades
                </span>
              </div>

              <div className="bg-[#1a1f26] p-4 rounded-2xl border border-slate-400/40 shadow-sm">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold uppercase text-slate-200">HH Próprio Elecnor</span>
                  <span className="w-2 h-2 rounded-full bg-slate-200" />
                </div>
                <p className="text-2xl font-black text-white mt-1">
                  {Math.round(kpis.execHH)} <span className="text-sm font-normal text-slate-400">/ {Math.round(kpis.totalHH)}</span>
                </p>
                <span className="text-xs text-orange-300 font-semibold block mt-1">
                  JK Terceiros: {Math.round(kpis.jkHH)} HH (fora)
                </span>
              </div>

              <div className="bg-[#1a1f26] p-4 rounded-2xl border border-sky-500/40 shadow-sm">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold uppercase text-sky-400">Avanço Ponderado HH</span>
                  <span className="w-2 h-2 rounded-full bg-sky-400" />
                </div>
                <p className="text-2xl font-black text-sky-400 mt-1">{kpis.pctPonderadoHH.toFixed(1)}%</p>
                <span className="text-xs text-slate-300 block mt-1">
                  Média simples: {kpis.mediaGeral.toFixed(1)}%
                </span>
              </div>
            </div>

            {/* BARRA DE EXPORTAÇÃO EXCEL */}
            <div className="bg-[#1a1f26] p-4 rounded-2xl border border-slate-700/80 shadow-sm flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="font-extrabold text-sm text-white flex items-center gap-2">
                  <FileSpreadsheet className="w-4 h-4 text-emerald-400" />
                  Exportar Cronograma Atualizado (.xlsx)
                </h3>
                <p className="text-xs text-slate-400">
                  Baixe planilha Excel multi-abas com cronograma atualizado, resumo por módulos e histórico de campo.
                </p>
              </div>
              <button
                onClick={handleExportExcel}
                className="bg-emerald-600 hover:bg-emerald-500 text-white font-extrabold text-xs px-4 py-2.5 rounded-xl flex items-center gap-1.5 shadow border border-emerald-400/40"
              >
                <Download className="w-4 h-4" /> Baixar Planilha Excel (.xlsx)
              </button>
            </div>

            {/* RESUMO POR DISCIPLINA (MESMAS CORES VIVAS DA TELA DE CAMPO) */}
            <div className="bg-[#1a1f26] p-5 rounded-2xl border border-slate-700/80 shadow-sm space-y-3">
              <h3 className="font-extrabold text-sm text-white">Avanço por Disciplina</h3>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                {uniqueDisciplinas.filter((d) => d !== 'TODAS').map((disc) => {
                  const list = tasks.filter((t) => t.disciplina === disc);
                  const done = list.filter((t) => (Number(t.pct) || 0) >= 100).length;
                  const avg = list.length > 0 ? list.reduce((a, b) => a + (Number(b.pct) || 0), 0) / list.length : 0;
                  const dUp = disc.toUpperCase();
                  const styleObj = dUp.includes('JK')
                    ? { badge: 'bg-orange-500/20 text-orange-300 border-orange-500/40', bar: 'bg-orange-500', pctTxt: 'text-orange-300' }
                    : dUp.includes('ISOLAMENTO')
                    ? { badge: 'bg-amber-400/20 text-amber-300 border-amber-400/40', bar: 'bg-amber-400', pctTxt: 'text-amber-300' }
                    : dUp.includes('ELÉTRICA') || dUp.includes('ELETRICA')
                    ? { badge: 'bg-yellow-300/20 text-yellow-200 border-yellow-300/40', bar: 'bg-yellow-300', pctTxt: 'text-yellow-200' }
                    : { badge: 'bg-white text-slate-950 border-white', bar: 'bg-slate-200', pctTxt: 'text-white' };

                  return (
                    <div key={disc} className="bg-[#111418] p-3.5 rounded-xl border border-slate-700/80 space-y-2">
                      <div className="flex items-center justify-between gap-2">
                        <span className={`text-[10px] font-extrabold px-2 py-0.5 rounded border ${styleObj.badge}`}>
                          {disc}
                        </span>
                        <span className={`text-sm font-black ${styleObj.pctTxt}`}>{avg.toFixed(1)}%</span>
                      </div>
                      <div className="w-full h-2 bg-slate-800 rounded-full overflow-hidden">
                        <div className={`h-full rounded-full ${avg >= 100 ? 'bg-emerald-500' : styleObj.bar}`} style={{ width: `${Math.min(100, avg)}%` }} />
                      </div>
                      <div className="text-[11px] text-slate-400 flex justify-between">
                        <span>{list.length} atividade(s)</span>
                        <span className="text-emerald-400 font-bold">{done} concluída(s)</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* AVANÇO POR MÓDULO / FRENTE DA CALDEIRA */}
            <div className="bg-[#1a1f26] p-5 rounded-2xl border border-slate-700/80 shadow-sm space-y-3.5">
              <h3 className="font-extrabold text-sm text-white">Avanço por Módulo / Frente da Caldeira</h3>
              {modulosBreakdown.map((m) => {
                const modDone = m.pctMedio >= 100;
                return (
                  <div key={m.modulo} className="space-y-1.5">
                    <div className="flex justify-between text-xs items-center gap-2">
                      <span className="px-2 py-0.5 rounded bg-sky-500/20 text-sky-300 border border-sky-400/40 font-extrabold">
                        {m.modulo}
                      </span>
                      <span className={`font-extrabold font-mono ${modDone ? 'text-emerald-400' : 'text-sky-300'}`}>
                        {m.pctMedio.toFixed(1)}% ({m.concluidas}/{m.total} concluídas)
                      </span>
                    </div>
                    <div className="w-full h-2.5 bg-[#111418] rounded-full overflow-hidden">
                      <div
                        className={`h-full rounded-full transition-all duration-500 ${
                          modDone ? 'bg-emerald-500' : 'bg-gradient-to-r from-slate-200 to-sky-400'
                        }`}
                        style={{ width: `${Math.min(100, m.pctMedio)}%` }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>

            {/* HISTÓRICO COMPLETO DE ATUALIZAÇÕES EM CAMPO */}
            <div className="bg-[#1a1f26] p-5 rounded-2xl border border-slate-700/80 shadow-sm">
              <div className="flex items-center justify-between mb-3">
                <h3 className="font-extrabold text-sm text-white">Histórico Completo de Atualizações em Campo</h3>
                <span className="text-[11px] font-bold text-slate-400">{auditLogs.length} registros</span>
              </div>
              {auditLogs.length === 0 ? (
                <p className="text-xs text-slate-400 py-4 text-center">
                  Nenhuma atualização registrada ainda. Todo lançamento feito em campo fica salvo aqui!
                </p>
              ) : (
                <div className="space-y-2 max-h-80 overflow-y-auto pr-1">
                  {auditLogs.map((log) => (
                    <div
                      key={log.id}
                      className="p-3 rounded-xl bg-[#111418] border border-slate-700/80 text-xs flex items-start justify-between gap-2"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span
                            className={`text-[10px] font-bold px-2 py-0.5 rounded ${
                              log.type === 'CONCLUÍDO'
                                ? 'bg-emerald-600 text-white'
                                : log.type === 'REABERTURA'
                                ? 'bg-red-950 text-red-300 border border-red-500/40'
                                : 'bg-sky-950 text-sky-300 border border-sky-500/40'
                            }`}
                          >
                            {log.type}
                          </span>
                          <span className="font-bold text-white">
                            {log.tarefa} • <span className="text-sky-300">{log.modulo}</span>
                          </span>
                        </div>
                        <p className="text-[11px] text-slate-300 truncate mt-1">{log.descricao}</p>
                        <p className="text-[10px] text-slate-400 mt-0.5">
                          Por <strong className="text-slate-200">{log.user}</strong> • {log.oldPct}% →{' '}
                          <strong className={log.newPct >= 100 ? 'text-emerald-400' : 'text-sky-300'}>{log.newPct}%</strong>
                        </p>
                      </div>
                      <div className="text-right shrink-0 text-[10px] text-slate-400">
                        <div>{log.fieldTime}</div>
                        <div className={log.synced ? 'text-emerald-400 font-bold' : 'text-amber-400 font-bold'}>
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

        {/* ===================================================================== */}
        {/* ABA 3: CADASTRAR NOVA ATIVIDADE                                       */}
        {/* ===================================================================== */}
        {activeTab === 'nova' && (
          <div className="bg-[#1a1f26] p-5 rounded-2xl border border-slate-700/80 shadow-sm space-y-4 max-w-2xl mx-auto">
            <div>
              <h2 className="font-extrabold text-base text-white">Cadastrar Nova Atividade no Cronograma</h2>
              <p className="text-xs text-slate-400 mt-0.5">
                Adicione novas frentes, pendências de punch list ou solicitações da GE Vernova diretamente pelo celular.
              </p>
            </div>

            {!user?.podeCadastrar ? (
              <div className="p-4 rounded-xl bg-slate-900 border border-slate-600 text-xs text-slate-300 flex items-center gap-2">
                <AlertCircle className="w-4 h-4 text-sky-400 shrink-0" />
                <span>Somente Supervisor, Coordenador, Planejamento ou Engenheiro podem cadastrar novas atividades.</span>
              </div>
            ) : (
              <form onSubmit={handleAddNewTask} className="space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-bold text-slate-300 mb-1">Módulo / Local</label>
                    <select
                      value={newMod}
                      onChange={(e) => setNewMod(e.target.value)}
                      className="w-full bg-[#111418] border border-slate-600 rounded-xl px-3 py-2.5 text-xs font-semibold text-white"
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
                    <label className="block text-xs font-bold text-slate-300 mb-1">Disciplina</label>
                    <select
                      value={newDisc}
                      onChange={(e) => setNewDisc(e.target.value)}
                      className="w-full bg-[#111418] border border-slate-600 rounded-xl px-3 py-2.5 text-xs font-semibold text-white"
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
                  <label className="block text-xs font-bold text-slate-300 mb-1">Descrição da Atividade *</label>
                  <textarea
                    rows={3}
                    placeholder="Ex.: AJUSTE E SOLDAGEM DOS SUPORTES DA LINHA DE VAPOR MÓDULO 2"
                    value={newDesc}
                    onChange={(e) => setNewDesc(e.target.value)}
                    className="w-full bg-[#111418] border border-slate-600 rounded-xl px-3 py-2 text-xs text-white"
                  />
                </div>

                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="block text-[11px] font-bold text-slate-300 mb-1">Início Prev.</label>
                    <input
                      type="text"
                      placeholder="DD/MM/AAAA"
                      value={newInicio}
                      onChange={(e) => setNewInicio(e.target.value)}
                      className="w-full bg-[#111418] border border-slate-600 rounded-xl px-2.5 py-2 text-xs text-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-bold text-slate-300 mb-1">Término Prev.</label>
                    <input
                      type="text"
                      placeholder="DD/MM/AAAA"
                      value={newTermino}
                      onChange={(e) => setNewTermino(e.target.value)}
                      className="w-full bg-[#111418] border border-slate-600 rounded-xl px-2.5 py-2 text-xs text-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-bold text-slate-300 mb-1">HH Previsto</label>
                    <input
                      type="number"
                      placeholder="Ex.: 81"
                      value={newHH}
                      onChange={(e) => setNewHH(e.target.value)}
                      className="w-full bg-[#111418] border border-slate-600 rounded-xl px-2.5 py-2 text-xs text-white"
                    />
                  </div>
                </div>

                <button
                  type="submit"
                  className="w-full py-3 rounded-xl bg-sky-600 hover:bg-sky-500 text-white font-extrabold text-xs shadow-md flex items-center justify-center gap-1.5"
                >
                  <Plus className="w-4 h-4" /> Adicionar Atividade à Lista
                </button>
              </form>
            )}
          </div>
        )}

        {/* ===================================================================== */}
        {/* ABA 4: REABERTURA / RETRABALHO                                        */}
        {/* ===================================================================== */}
        {activeTab === 'retrabalho' && (
          <div className="space-y-3">
            <div className="bg-[#1a1f26] p-4 rounded-2xl border border-slate-700/80 shadow-sm">
              <h2 className="font-extrabold text-base text-white">Reabertura de Atividade Concluída ou Avançada</h2>
              <p className="text-xs text-slate-400 mt-0.5">
                Caso alguma atividade marcada como concluída precise de retrabalho ou inspeção adicional, reabra com justificativa registrada.
              </p>
            </div>

            <div className="space-y-2">
              {tasks
                .filter((t) => (Number(t.pct) || 0) > 0)
                .map((t) => (
                  <div
                    key={t.id}
                    className="bg-[#1a1f26] p-3.5 rounded-2xl border border-slate-700/80 flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <span className="text-[10px] font-bold text-sky-400">
                        {t.tarefa} • {t.modulo}
                      </span>
                      <h4 className="font-bold text-xs text-white truncate">{t.descricao}</h4>
                      <span className="text-[11px] text-slate-400">
                        Avanço atual: <strong className="text-slate-200">{t.pct}%</strong>
                      </span>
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
                      className="px-3 py-2 rounded-xl bg-red-950/70 text-red-300 border border-red-500/40 hover:bg-red-900/70 text-xs font-extrabold shrink-0"
                    >
                      Reabrir
                    </button>
                  </div>
                ))}
            </div>
          </div>
        )}

        {/* ===================================================================== */}
        {/* ABA 5: EQUIPES & INSTALAR APP                                         */}
        {/* ===================================================================== */}
        {activeTab === 'app' && (
          <div className="space-y-4">
            <div className="bg-[#1a1f26] text-white p-5 rounded-2xl border border-slate-700/80 shadow-md space-y-2">
              <span className="text-[10px] font-bold uppercase tracking-wider text-sky-400">
                Aplicativo Offline no Celular
              </span>
              <h2 className="text-base font-extrabold">Instalar Controle Mecânica na Tela Inicial</h2>
              <p className="text-xs text-slate-300 leading-relaxed">
                Abra o link uma vez no Wi-Fi/4G para carregar todas as atividades da Caldeira e instale como aplicativo:
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-2">
                <div className="bg-[#111418] p-3.5 rounded-xl border border-slate-700 text-xs space-y-1">
                  <div className="font-extrabold text-sky-400">Android (Chrome)</div>
                  <p className="text-slate-300">1. Toque nos <strong>3 pontinhos (⋮)</strong> no canto superior direito.</p>
                  <p className="text-slate-300">2. Toque em <strong>"Adicionar à tela inicial"</strong> ou <strong>"Instalar aplicativo"</strong>.</p>
                </div>
                <div className="bg-[#111418] p-3.5 rounded-xl border border-slate-700 text-xs space-y-1">
                  <div className="font-extrabold text-sky-400">iPhone (Safari)</div>
                  <p className="text-slate-300">1. Toque no ícone <strong>Compartilhar</strong> (quadrado com seta).</p>
                  <p className="text-slate-300">2. Selecione <strong>"Adicionar à Tela de Início"</strong>.</p>
                </div>
              </div>
            </div>

            <div className="bg-[#1a1f26] p-5 rounded-2xl border border-slate-700/80 shadow-sm space-y-3">
              <h3 className="font-extrabold text-sm text-white">Equipes / Encarregados de Mecânica</h3>
              <div className="flex gap-2">
                <input
                  type="text"
                  placeholder="Ex.: Encarregado 05 — Carlos (Módulo 1)"
                  value={novaEquipeNome}
                  onChange={(e) => setNovaEquipeNome(e.target.value)}
                  className="flex-1 bg-[#111418] border border-slate-600 rounded-xl px-3 py-2 text-xs text-white"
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
                  className="bg-sky-600 hover:bg-sky-500 text-white font-bold text-xs px-3.5 py-2 rounded-xl flex items-center gap-1"
                >
                  <Plus className="w-4 h-4" /> Adicionar
                </button>
              </div>
              <div className="space-y-1.5">
                {equipesList.map((eq, idx) => (
                  <div
                    key={idx}
                    className="text-xs bg-[#111418] px-3.5 py-2.5 rounded-xl border border-slate-700 flex items-center justify-between"
                  >
                    <span className="font-semibold text-slate-200">{eq}</span>
                    <span className="text-[10px] text-sky-400 font-bold">Ativa</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}
      </main>

      {/* ======================================================================= */}
      {/* MODAL DE APONTAMENTO DE AVANÇO (CINZA RAL + PRATA METÁLICO + AZUL AÇO)  */}
      {/* ======================================================================= */}
      {selectedTask && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-end sm:items-center justify-center p-2 sm:p-4 overflow-y-auto">
          <div className="bg-[#1a1f26] w-full max-w-md rounded-2xl p-4 sm:p-5 shadow-2xl border border-slate-600 space-y-3.5 my-auto">
            <div>
              <div className="flex items-center justify-between gap-2">
                <span className="text-[10px] font-black uppercase px-2 py-0.5 rounded bg-sky-950 text-sky-300 border border-sky-500/40">
                  {selectedTask.tarefa} • {selectedTask.modulo}
                </span>
                <span className="text-xs font-bold text-slate-300">Atual: {selectedTask.pct}%</span>
              </div>
              <h3 className="font-black text-sm text-white mt-1.5 leading-snug">{selectedTask.descricao}</h3>
              <p className="text-[11px] text-slate-400 mt-0.5">
                Previsto: {selectedTask.inicio} a {selectedTask.termino}
              </p>
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1.5">Selecione o Avanço (%)</label>
              <div className="grid grid-cols-5 gap-1.5">
                {[0, 25, 50, 75, 100].map((v) => (
                  <button
                    key={v}
                    type="button"
                    onClick={() => setPctInput(v)}
                    className={`py-2.5 rounded-xl text-xs font-black transition border ${
                      Number(pctInput) === v
                        ? v === 100
                          ? 'bg-emerald-600 text-white border-emerald-400 shadow-md'
                          : 'bg-sky-600 text-white border-sky-400 shadow-md'
                        : 'bg-[#111418] text-slate-300 border-slate-700 hover:border-slate-500'
                    }`}
                  >
                    {v}%
                  </button>
                ))}
              </div>
            </div>

            <div className="flex items-center gap-2 bg-[#111418] p-3 rounded-xl border border-slate-700">
              <div className="flex items-center gap-1.5">
                <input
                  type="number"
                  min="0"
                  max="100"
                  step="1"
                  value={pctInput}
                  onChange={(e) => setPctInput(e.target.value)}
                  className="w-20 bg-[#1a1f26] border border-slate-500 rounded-xl px-2 py-2 text-base font-black text-center text-white"
                />
                <span className="text-sm font-black text-slate-300">%</span>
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
              <div className="bg-sky-950/70 border border-sky-400/50 text-sky-200 px-3 py-2 rounded-xl text-xs font-bold flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 text-sky-300 shrink-0" />
                <span>Esta atividade será marcada como CONCLUÍDA ao confirmar.</span>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <div>
                <label className="block text-[11px] font-bold text-slate-300 mb-1">Encarregado / Equipe</label>
                <input
                  type="text"
                  value={teamInput}
                  onChange={(e) => setTeamInput(e.target.value)}
                  className="w-full bg-[#111418] border border-slate-600 rounded-xl px-2.5 py-2 text-xs font-semibold text-white"
                />
              </div>
              <div>
                <label className="block text-[11px] font-bold text-slate-300 mb-1">Observação (Opcional)</label>
                <input
                  type="text"
                  placeholder="Ex.: Liberado para inspeção..."
                  value={obsInput}
                  onChange={(e) => setObsInput(e.target.value)}
                  className="w-full bg-[#111418] border border-slate-600 rounded-xl px-2.5 py-2 text-xs text-white"
                />
              </div>
            </div>

            <div className="flex gap-2 pt-1">
              <button
                type="button"
                onClick={() => setSelectedTask(null)}
                className="flex-1 py-3 rounded-xl bg-[#262d37] text-slate-300 font-bold text-xs"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleConfirmProgress}
                className={`w-2/3 py-3 rounded-xl font-extrabold text-xs shadow-lg flex items-center justify-center gap-1.5 ${
                  Number(pctInput) >= 100
                    ? 'bg-emerald-600 hover:bg-emerald-500 text-white'
                    : 'bg-sky-600 hover:bg-sky-500 text-white'
                }`}
              >
                <CheckCircle2 className="w-4 h-4" />
                {Number(pctInput) >= 100 ? 'Confirmar Conclusão (100%)' : `Salvar Avanço (${pctInput}%)`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL DE REABERTURA */}
      {reworkTask && (
        <div className="fixed inset-0 z-50 bg-black/80 backdrop-blur-xs flex items-end sm:items-center justify-center p-2 sm:p-4">
          <div className="bg-[#1a1f26] w-full max-w-md rounded-2xl p-5 shadow-2xl border border-red-500/40 space-y-4">
            <div>
              <span className="text-[10px] font-extrabold uppercase px-2 py-0.5 rounded bg-red-950 text-red-300 border border-red-500/40">
                Reabertura de Atividade
              </span>
              <h3 className="font-black text-sm text-white mt-1">
                {reworkTask.tarefa} • {reworkTask.descricao}
              </h3>
              <p className="text-xs text-slate-400 mt-0.5">
                Avanço anterior: <strong className="text-slate-200">{reworkTask.pct}%</strong>
              </p>
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">Novo Percentual (%)</label>
              <input
                type="number"
                min="0"
                max="99"
                value={reworkPct}
                onChange={(e) => setReworkPct(e.target.value)}
                className="w-28 bg-[#111418] border border-slate-600 rounded-xl px-3 py-2 text-base font-black text-center text-white"
              />
            </div>

            <div>
              <label className="block text-xs font-bold text-slate-300 mb-1">Motivo da Reabertura *</label>
              <input
                type="text"
                placeholder="Ex.: Pendência de solda / ajuste solicitado na inspeção..."
                value={reworkReason}
                onChange={(e) => setReworkReason(e.target.value)}
                className="w-full bg-[#111418] border border-slate-600 rounded-xl px-3 py-2 text-xs text-white"
              />
            </div>

            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setReworkTask(null)}
                className="flex-1 py-2.5 rounded-xl bg-[#262d37] text-slate-300 font-bold text-xs"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleConfirmRework}
                className="flex-1 py-2.5 rounded-xl bg-red-600 hover:bg-red-500 text-white font-extrabold text-xs"
              >
                Confirmar Reabertura
              </button>
            </div>
          </div>
        </div>
      )}

      {/* NAVEGAÇÃO INFERIOR MOBILE */}
      <nav className="fixed bottom-0 inset-x-0 bg-[#1a1f26] text-slate-400 border-t border-slate-700/80 z-30 sm:hidden">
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
                  active ? 'text-sky-400 bg-slate-800/80' : 'hover:text-slate-200'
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
