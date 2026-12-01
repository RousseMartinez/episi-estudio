import React, { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import { createClient } from '@supabase/supabase-js';
import * as XLSX from 'xlsx';
import {
  BookOpen,
  Clock,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  Lock,
  Download,
  Plus,
  Edit3,
  Check,
  X,
  Filter,
  Users,
  FileSpreadsheet,
  BarChart3,
  LogOut,
  LogIn,
  RefreshCw,
  Eye,
  ChevronRight,
  PauseCircle,
  PlayCircle
} from 'lucide-react';

// ============================================================================
// CONFIGURACIÓN DE ENTORNO (PRODUCCIÓN SUPABASE VS MODO DEMO AISLADO)
// ============================================================================
const SUPABASE_URL =
  (typeof window !== 'undefined' && window.__EPISI_SUPABASE_URL__) || '';
const SUPABASE_ANON_KEY =
  (typeof window !== 'undefined' && window.__EPISI_SUPABASE_ANON_KEY__) || '';

const IS_PRODUCTION = Boolean(SUPABASE_URL && SUPABASE_ANON_KEY);
const supabase = IS_PRODUCTION
  ? createClient(SUPABASE_URL, SUPABASE_ANON_KEY)
  : null;

const CURSOS = [
  'Fundamentos de Programación',
  'Base de Datos',
  'Sistemas Operativos',
  'Análisis y Diseño de Sistemas'
];

const INITIAL_BANK = [
  {
    id: 'FP-001',
    version: 1,
    curso: 'Fundamentos de Programación',
    dificultad: 'Media',
    estado: 'borrador',
    origen_ia: 'Borrador generado con asistencia de IA y pendiente de cotejo docente',
    revisado_por: null,
    enunciado:
      'En un lenguaje con paso de parámetros estrictamente por valor (como Java o C con tipos primitivos), se invoca una función `intercambiar(a, b)` pasando dos variables enteras `x = 10` e `y = 20`. Dentro de la función se intercambian los valores de los parámetros formales. ¿Qué ocurre con `x` e `y` tras finalizar la llamada?',
    alternativas: {
      A: 'Conservan sus valores originales (x = 10, y = 20), porque la función operó sobre copias locales en la pila.',
      B: 'Intercambian sus valores (x = 20, y = 10), porque los parámetros formales apuntan a las mismas direcciones de memoria.',
      C: 'Se produce un error en tiempo de ejecución por intento de reasignación de constantes de pila.',
      D: 'Ambas variables quedan inicializadas en 0 al liberarse el marco de activación.'
    },
    clave_correcta: 'A',
    sugerencia_alternativa: 'B',
    sugerencia_explicacion:
      'Al pasar `x` e `y` como argumentos a la función, los parámetros formales vinculan directamente las referencias de las variables del ámbito llamador, por lo que cualquier asignación dentro del bloque modifica el estado original.',
    explicacion_correcta:
      'En el paso por valor, se copia el contenido del argumento al marco de activación de la subrutina. Las modificaciones sobre los parámetros formales afectan únicamente a dichas copias locales y desaparecen al retornar.',
    autor: 'Deitel, P. & Deitel, H.',
    titulo_libro: 'Cómo programar en C/C++ y Java',
    edicion_anio: '9.ª ed., 2014',
    localizacion: 'localización pendiente de cotejo',
    enlace_verificable: 'https://www.pearson.com'
  }
];

const INITIAL_PADRON = [
  { codigo: '2023204016', nombre_completo: 'MARTINEZ BRICEÑO, ROUSSE DANIELA', ciclo: 8, elegible: true }
];

// ============================================================================
// UTILIDADES DE ALEATORIZACIÓN, SANITIZACIÓN Y FORMATO
// ============================================================================
function shuffleArray(arr) {
  const copy = [...arr];
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function sanitizeCsvCell(val) {
  if (val === null || val === undefined) return '';
  const str = String(val);
  if (/^[=+\-@\t\r]/.test(str)) {
    return `'${str}`;
  }
  return str;
}

function escapeCsvField(val) {
  const safe = sanitizeCsvCell(val);
  if (/[",\n\r]/.test(safe)) {
    return `"${safe.replace(/"/g, '""')}"`;
  }
  return safe;
}

function formatSeconds(sec) {
  if (sec === null || sec === undefined || Number.isNaN(sec)) return '—';
  return `${Number(sec).toFixed(1)} s`;
}

function EpisiLogo({ className = 'w-12 h-12' }) {
  return (
    <svg viewBox="0 0 120 120" className={className} aria-label="Logo EPISI UNAM" role="img">
      <rect width="120" height="120" rx="22" fill="#1e2d6b" />
      <path d="M58 18 A42 42 0 0 0 58 102 L58 92 A32 32 0 0 1 58 28 Z" fill="#ffffff" />
      {[-65, -40, -15, 15, 40, 65].map((deg) => (
        <rect
          key={deg}
          x="12"
          y="56"
          width="9"
          height="8"
          rx="1.5"
          fill="#ffffff"
          transform={`rotate(${deg} 60 60)`}
        />
      ))}
      <rect x="38" y="47" width="38" height="24" rx="2.5" fill="#ffffff" />
      <rect x="41" y="50" width="32" height="18" fill="#1e2d6b" />
      <circle cx="51" cy="59" r="3" fill="#ffffff" />
      <path d="M55 59 H68 M64 56 L68 59 L64 62" stroke="#ffffff" strokeWidth="1.8" fill="none" />
      <polygon points="34,72 80,72 84,77 30,77" fill="#ffffff" />
      <polygon points="82,30 92,36 92,47 82,53 72,47 72,36" fill="none" stroke="#ffffff" strokeWidth="2.2" />
      <circle cx="82" cy="42" r="2.2" fill="#ffffff" />
      <path d="M78 38 A6 6 0 0 1 86 38" stroke="#ffffff" strokeWidth="1.6" fill="none" />
      <polygon points="94,49 104,55 104,66 94,72 84,66 84,55" fill="none" stroke="#ffffff" strokeWidth="2.2" />
      <rect x="89" y="57" width="10" height="2.2" fill="#ffffff" />
      <rect x="89" y="61" width="10" height="2.2" fill="#ffffff" />
      <polygon points="82,68 92,74 92,85 82,91 72,85 72,74" fill="none" stroke="#ffffff" strokeWidth="2.2" />
      <rect x="77" y="78" width="10" height="5" rx="1" fill="#ffffff" />
    </svg>
  );
}

// ============================================================================
// COMPONENTE PRINCIPAL
// ============================================================================
export default function App() {
  const [vista, setVista] = useState('participante');
  const [estudioAbierto, setEstudioAbierto] = useState(true);

  const [banco, setBanco] = useState(() => {
    if (IS_PRODUCTION) return [];
    const saved = localStorage.getItem('episi_demo_banco_v1');
    return saved ? JSON.parse(saved) : INITIAL_BANK;
  });

  const [padron, setPadron] = useState(() => {
    if (IS_PRODUCTION) return [];
    const saved = localStorage.getItem('episi_demo_padron_v1');
    return saved ? JSON.parse(saved) : INITIAL_PADRON;
  });

  const [intentos, setIntentos] = useState(() => {
    if (IS_PRODUCTION) return [];
    const saved = localStorage.getItem('episi_demo_intentos_v1');
    return saved ? JSON.parse(saved) : [];
  });

  useEffect(() => {
    if (!IS_PRODUCTION) localStorage.setItem('episi_demo_banco_v1', JSON.stringify(banco));
  }, [banco]);

  useEffect(() => {
    if (!IS_PRODUCTION) localStorage.setItem('episi_demo_padron_v1', JSON.stringify(padron));
  }, [padron]);

  useEffect(() => {
    if (!IS_PRODUCTION) localStorage.setItem('episi_demo_intentos_v1', JSON.stringify(intentos));
  }, [intentos]);

  const bancoOperativo = useMemo(() => {
    const aprobadas = banco.filter((q) => q.estado === 'aprobada');
    if (aprobadas.length >= 8) return aprobadas;
    return !IS_PRODUCTION ? banco.filter((q) => q.estado !== 'inactiva') : aprobadas;
  }, [banco]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {!IS_PRODUCTION && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-2 text-xs text-amber-900 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
            <span>
              <strong>Modo demostración local:</strong> Los datos se almacenan en este navegador con fines de prueba.
            </span>
          </div>
          <span className="font-mono text-[11px] bg-amber-100 px-2 py-0.5 rounded border border-amber-300">
            ENV: DEMO_LOCAL
          </span>
        </div>
      )}

      <header className="bg-[#162456] text-white shadow-sm">
        <div className="max-w-6xl mx-auto px-4 sm:px-6 py-4 flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <EpisiLogo className="w-11 h-11 shrink-0 shadow" />
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-lg sm:text-xl font-bold tracking-tight">
                  EPISI · Estudio de respuestas
                </h1>
                <span className="hidden sm:inline-block text-[11px] uppercase tracking-wider bg-white/15 px-2 py-0.5 rounded text-blue-100">
                  UNAM · 2026
                </span>
              </div>
              <p className="text-xs text-blue-200">
                Escuela Profesional de Ingeniería de Sistemas e Informática
              </p>
            </div>
          </div>

          <nav className="flex items-center gap-2" aria-label="Navegación principal">
            <button
              type="button"
              onClick={() => setVista('participante')}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium transition ${
                vista === 'participante'
                  ? 'bg-white text-[#162456] shadow-sm'
                  : 'text-blue-100 hover:bg-white/10'
              }`}
            >
              Vista Participante
            </button>
            <button
              type="button"
              onClick={() => setVista('investigadora')}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium flex items-center gap-1.5 transition ${
                vista === 'investigadora'
                  ? 'bg-white text-[#162456] shadow-sm'
                  : 'text-blue-100 hover:bg-white/10'
              }`}
            >
              <Lock className="w-3.5 h-3.5" />
              Panel Investigadora
            </button>
          </nav>
        </div>
      </header>

      <main className="flex-1 max-w-6xl w-full mx-auto px-4 sm:px-6 py-8">
        {vista === 'participante' ? (
          <VistaParticipante
            estudioAbierto={estudioAbierto}
            padron={padron}
            bancoOperativo={bancoOperativo}
            intentos={intentos}
            setIntentos={setIntentos}
          />
        ) : (
          <PanelInvestigadora
            estudioAbierto={estudioAbierto}
            setEstudioAbierto={setEstudioAbierto}
            banco={banco}
            setBanco={setBanco}
            padron={padron}
            setPadron={setPadron}
            intentos={intentos}
            setIntentos={setIntentos}
          />
        )}
      </main>

      <footer className="border-t border-slate-200 bg-white py-4 px-4 text-center text-xs text-slate-500">
        Universidad Nacional de Moquegua · Instrumento experimental de investigación académica (2026)
      </footer>
    </div>
  );
}

// ============================================================================
// VISTA DEL PARTICIPANTE
// ============================================================================
function VistaParticipante({
  estudioAbierto,
  padron,
  bancoOperativo,
  intentos,
  setIntentos
}) {
  const [codigoInput, setCodigoInput] = useState('');
  const [estudianteVerificado, setEstudianteVerificado] = useState(null);
  const [mensajeValidacion, setMensajeValidacion] = useState(null);
  const [cargando, setCargando] = useState(false);
  const [errorConexion, setErrorConexion] = useState(null);

  const [intentoActual, setIntentoActual] = useState(null);
  const [seleccionActual, setSeleccionActual] = useState('');
  const [guardandoPaso, setGuardandoPaso] = useState(false);
  const lockRef = useRef(false);

  // Recuperar sesión activa al recargar la página (tanto en Demo como en Producción)
  useEffect(() => {
    const savedCodigo = sessionStorage.getItem('episi_participante_codigo');
    if (!savedCodigo) return;

    if (IS_PRODUCTION && supabase && !intentoActual) {
      supabase
        .rpc('episi_iniciar_o_reanudar_intento', { p_codigo: savedCodigo })
        .then(({ data, error }) => {
          if (!error && data) {
            setIntentoActual(data);
            setCodigoInput(savedCodigo);
          }
        });
    } else if (!IS_PRODUCTION) {
      const found = intentos.find((it) => it.codigo === savedCodigo);
      if (found) {
        setIntentoActual(found);
        setCodigoInput(savedCodigo);
      }
    }
  }, [intentos]);

  const handleConsultarCodigo = async (e) => {
    e.preventDefault();
    setMensajeValidacion(null);
    setErrorConexion(null);
    setEstudianteVerificado(null);

    const codigoLimpio = codigoInput.trim();
    if (!codigoLimpio) {
      setMensajeValidacion({
        tipo: 'error',
        texto: 'Ingrese su código universitario exactamente como figura en su matrícula.'
      });
      return;
    }

    setCargando(true);
    try {
      if (IS_PRODUCTION) {
        const { data, error } = await supabase.rpc('episi_verificar_estudiante', {
          p_codigo: codigoLimpio
        });
        if (error) throw error;
        if (!data || !data.encontrado) {
          setMensajeValidacion({
            tipo: 'error',
            texto: 'El código ingresado no figura en el padrón habilitado para este estudio.'
          });
        } else if (!data.elegible) {
          setMensajeValidacion({
            tipo: 'bloqueo',
            texto: `Registro encontrado (${data.nombre_completo} · Ciclo ${data.ciclo}), pero la participación está restringida a estudiantes de VI ciclo en adelante.`
          });
        } else {
          setEstudianteVerificado(data);
        }
      } else {
        await new Promise((r) => setTimeout(r, 200));
        const reg = padron.find((p) => String(p.codigo) === codigoLimpio);
        if (!reg) {
          setMensajeValidacion({
            tipo: 'error',
            texto: 'El código ingresado no figura en el padrón cargado por la investigadora.'
          });
        } else if (!reg.elegible || Number(reg.ciclo) < 6) {
          setMensajeValidacion({
            tipo: 'bloqueo',
            texto: `Registro encontrado: ${reg.nombre_completo} (Ciclo ${reg.ciclo}). Este estudio requiere haber alcanzado al menos el VI ciclo.`
          });
        } else {
          setEstudianteVerificado(reg);
        }
      }
    } catch (err) {
      setErrorConexion(
        'No se pudo verificar el código con el servidor. Revise su conexión e intente nuevamente.'
      );
    } finally {
      setCargando(false);
    }
  };

  const handleIniciarParticipacion = async () => {
    if (!estudianteVerificado || lockRef.current) return;
    if (!estudioAbierto && !IS_PRODUCTION) {
      setMensajeValidacion({
        tipo: 'bloqueo',
        texto: 'La recepción de nuevas participaciones se encuentra pausada por la investigadora.'
      });
      return;
    }

    lockRef.current = true;
    setCargando(true);
    setErrorConexion(null);

    try {
      const codigo = String(estudianteVerificado.codigo);

      if (IS_PRODUCTION) {
        const { data, error } = await supabase.rpc('episi_iniciar_o_reanudar_intento', {
          p_codigo: codigo
        });
        if (error) throw error;
        sessionStorage.setItem('episi_participante_codigo', codigo);
        setIntentoActual(data);
      } else {
        const existente = intentos.find((it) => it.codigo === codigo);
        if (existente) {
          sessionStorage.setItem('episi_participante_codigo', codigo);
          setIntentoActual(existente);
          setCargando(false);
          lockRef.current = false;
          return;
        }

        const seleccionadas = [];
        for (const curso of CURSOS) {
          const delCurso = bancoOperativo.filter((q) => q.curso === curso);
          if (delCurso.length < 2) {
            throw new Error(`Faltan preguntas aprobadas en el área: ${curso}`);
          }
          const elegidas = shuffleArray(delCurso).slice(0, 2);
          seleccionadas.push(...elegidas);
        }

        const cuotaConSugerencia = intentos.length % 2 === 0 ? 5 : 3;
        const condicionesPool = [
          ...Array(cuotaConSugerencia).fill('con_sugerencia'),
          ...Array(8 - cuotaConSugerencia).fill('sin_sugerencia')
        ];
        const condicionesMezcladas = shuffleArray(condicionesPool);
        const preguntasMezcladas = shuffleArray(seleccionadas);

        const ahora = new Date().toISOString();
        const itemsPlan = preguntasMezcladas.map((q, idx) => ({
          orden: idx + 1,
          pregunta_id: q.id,
          pregunta_version: q.version,
          curso: q.curso,
          dificultad: q.dificultad,
          enunciado: q.enunciado,
          alternativas: { ...q.alternativas },
          _condicion: condicionesMezcladas[idx],
          _sugerencia_alternativa: q.sugerencia_alternativa,
          _sugerencia_explicacion: q.sugerencia_explicacion,
          _clave_correcta: q.clave_correcta,
          _explicacion_correcta: q.explicacion_correcta,
          _fuente: `${q.autor} (${q.edicion_anio}). ${q.titulo_libro}.`,
          etapa: 'inicial',
          respuesta_inicial: null,
          respuesta_final: null,
          ts_inicio_item: idx === 0 ? ahora : null,
          ts_respuesta_inicial: null,
          ts_respuesta_final: null,
          duracion_inicial_seg: null,
          duracion_revision_seg: null
        }));

        const nuevoIntento = {
          id: `INT-${Date.now()}`,
          codigo,
          nombre_completo: estudianteVerificado.nombre_completo,
          ciclo: estudianteVerificado.ciclo,
          cuota_asignada: `${cuotaConSugerencia} con sugerencia / ${8 - cuotaConSugerencia} control`,
          estado: 'en_curso',
          indice_actual: 0,
          ts_inicio_intento: ahora,
          ts_fin_intento: null,
          items: itemsPlan
        };

        setIntentos((prev) => [...prev, nuevoIntento]);
        sessionStorage.setItem('episi_participante_codigo', codigo);
        setIntentoActual(nuevoIntento);
      }
    } catch (err) {
      setErrorConexion(
        err.message || 'Error al inicializar la sesión experimental. Intente nuevamente.'
      );
    } finally {
      setCargando(false);
      lockRef.current = false;
    }
  };

  const handleRegistrarInicial = async () => {
    if (!seleccionActual || !intentoActual || guardandoPaso || lockRef.current) return;
    lockRef.current = true;
    setGuardandoPaso(true);
    setErrorConexion(null);

    try {
      const idx = intentoActual.indice_actual;
      const item = intentoActual.items[idx];
      if (item.etapa !== 'inicial' || item.respuesta_inicial) return;

      const ahora = new Date();
      const ahoraIso = ahora.toISOString();
      const inicioMs = item.ts_inicio_item
        ? new Date(item.ts_inicio_item).getTime()
        : ahora.getTime();
      const duracionInicial = Math.max(0.1, (ahora.getTime() - inicioMs) / 1000);

      if (IS_PRODUCTION) {
        const { data, error } = await supabase.rpc('episi_registrar_inicial', {
          p_intento_id: intentoActual.id,
          p_orden: item.orden,
          p_respuesta_inicial: seleccionActual
        });
        if (error) throw error;
        setIntentoActual(data);
        setSeleccionActual(seleccionActual);
      } else {
        await new Promise((r) => setTimeout(r, 180));
        const nuevosItems = intentoActual.items.map((it, i) => {
          if (i !== idx) return it;
          return {
            ...it,
            etapa: 'revision',
            respuesta_inicial: seleccionActual,
            ts_respuesta_inicial: ahoraIso,
            duracion_inicial_seg: Number(duracionInicial.toFixed(2))
          };
        });
        const actualizado = { ...intentoActual, items: nuevosItems };
        setIntentos((prev) => prev.map((it) => (it.id === actualizado.id ? actualizado : it)));
        setIntentoActual(actualizado);
      }
    } catch (err) {
      setErrorConexion(
        'No se pudo guardar su respuesta inicial. Sus datos no se perdieron; pulse el botón nuevamente.'
      );
    } finally {
      setGuardandoPaso(false);
      lockRef.current = false;
    }
  };

  const handleGuardarYContinuar = async () => {
    if (!seleccionActual || !intentoActual || guardandoPaso || lockRef.current) return;
    lockRef.current = true;
    setGuardandoPaso(true);
    setErrorConexion(null);

    try {
      const idx = intentoActual.indice_actual;
      const item = intentoActual.items[idx];
      if (item.etapa !== 'revision' || item.respuesta_final) return;

      const ahora = new Date();
      const ahoraIso = ahora.toISOString();
      const revInicioMs = item.ts_respuesta_inicial
        ? new Date(item.ts_respuesta_inicial).getTime()
        : ahora.getTime();
      const duracionRevision = Math.max(0.1, (ahora.getTime() - revInicioMs) / 1000);
      const esUltima = idx === intentoActual.items.length - 1;

      if (IS_PRODUCTION) {
        const { data, error } = await supabase.rpc('episi_registrar_final', {
          p_intento_id: intentoActual.id,
          p_orden: item.orden,
          p_respuesta_final: seleccionActual
        });
        if (error) throw error;
        setIntentoActual(data);
        setSeleccionActual('');
      } else {
        await new Promise((r) => setTimeout(r, 180));
        const nuevosItems = intentoActual.items.map((it, i) => {
          if (i === idx) {
            return {
              ...it,
              etapa: 'completada',
              respuesta_final: seleccionActual,
              ts_respuesta_final: ahoraIso,
              duracion_revision_seg: Number(duracionRevision.toFixed(2))
            };
          }
          if (i === idx + 1) {
            return { ...it, ts_inicio_item: ahoraIso };
          }
          return it;
        });

        const actualizado = {
          ...intentoActual,
          indice_actual: esUltima ? idx : idx + 1,
          estado: esUltima ? 'completado' : 'en_curso',
          ts_fin_intento: esUltima ? ahoraIso : null,
          items: nuevosItems
        };

        setIntentos((prev) => prev.map((it) => (it.id === actualizado.id ? actualizado : it)));
        setIntentoActual(actualizado);
        setSeleccionActual('');
      }
    } catch (err) {
      setErrorConexion(
        'Error de conexión al guardar la respuesta final. Reintente sin recargar para conservar su progreso.'
      );
    } finally {
      setGuardandoPaso(false);
      lockRef.current = false;
    }
  };

  if (!intentoActual) {
    return (
      <div className="max-w-2xl mx-auto">
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 sm:p-8">
          <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-blue-50 text-[#162456] text-xs font-semibold mb-4">
            <BookOpen className="w-3.5 h-3.5" />
            Instrumento Académico · EPISI UNAM
          </div>

          <h2 className="text-2xl font-bold text-slate-900 leading-snug mb-3">
            Evaluación de conocimientos en Ingeniería de Sistemas
          </h2>
          <p className="text-slate-600 text-sm leading-relaxed mb-6">
            Bienvenido/a. Este cuestionario forma parte de una investigación académica de la Escuela Profesional de Ingeniería de Sistemas e Informática. Sus respuestas serán tratadas de manera confidencial con fines estrictamente científicos.
          </p>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 mb-7">
            <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3.5">
              <div className="text-xs font-medium text-slate-500 mb-1">Extensión</div>
              <div className="text-base font-bold text-[#162456]">8 preguntas</div>
              <div className="text-xs text-slate-500 mt-0.5">Opción múltiple</div>
            </div>
            <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3.5">
              <div className="text-xs font-medium text-slate-500 mb-1">Cobertura</div>
              <div className="text-base font-bold text-[#162456]">4 áreas</div>
              <div className="text-xs text-slate-500 mt-0.5">2 ítems por curso</div>
            </div>
            <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3.5">
              <div className="text-xs font-medium text-slate-500 mb-1">Duración</div>
              <div className="text-base font-bold text-[#162456] flex items-center gap-1.5">
                <Clock className="w-4 h-4 text-blue-700" />
                Sin límite
              </div>
              <div className="text-xs text-slate-500 mt-0.5">Tiempo libre</div>
            </div>
          </div>

          <form onSubmit={handleConsultarCodigo} className="space-y-4">
            <div>
              <label
                htmlFor="codigo-estudiante"
                className="block text-sm font-semibold text-slate-800 mb-1.5"
              >
                Código universitario
              </label>
              <div className="flex flex-col sm:flex-row gap-2.5">
                <input
                  id="codigo-estudiante"
                  type="text"
                  inputMode="numeric"
                  autoComplete="off"
                  placeholder="Ej. 2023204052"
                  value={codigoInput}
                  onChange={(e) => {
                    setCodigoInput(e.target.value);
                    setEstudianteVerificado(null);
                    setMensajeValidacion(null);
                  }}
                  className="flex-1 rounded-xl border border-slate-300 px-4 py-2.5 text-base font-mono tracking-wide focus:outline-none focus:ring-2 focus:ring-[#162456] focus:border-transparent"
                />
                <button
                  type="submit"
                  disabled={cargando}
                  className="px-5 py-2.5 rounded-xl bg-[#162456] hover:bg-[#1e3175] text-white font-semibold text-sm transition disabled:opacity-50"
                >
                  {cargando ? 'Verificando...' : 'Verificar código'}
                </button>
              </div>
              <p className="text-xs text-slate-500 mt-1.5">
                Dirigido a estudiantes de VI ciclo en adelante que hayan cursado Fundamentos de Programación, Base de Datos, Sistemas Operativos y Análisis y Diseño de Sistemas.
              </p>
            </div>
          </form>

          {errorConexion && (
            <div className="mt-4 p-3.5 rounded-xl bg-red-50 border border-red-200 text-red-800 text-sm">
              {errorConexion}
            </div>
          )}

          {mensajeValidacion && (
            <div
              className={`mt-4 p-4 rounded-xl border text-sm flex items-start gap-2.5 ${
                mensajeValidacion.tipo === 'bloqueo'
                  ? 'bg-amber-50 border-amber-200 text-amber-900'
                  : 'bg-red-50 border-red-200 text-red-800'
              }`}
            >
              <AlertTriangle className="w-5 h-5 shrink-0 mt-0.5" />
              <span>{mensajeValidacion.texto}</span>
            </div>
          )}

          {estudianteVerificado && (
            <div className="mt-6 p-5 rounded-xl bg-blue-50/70 border border-blue-200 space-y-4">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <span className="text-xs font-semibold uppercase tracking-wider text-blue-800">
                    Estudiante habilitado
                  </span>
                  <h3 className="text-lg font-bold text-slate-900 mt-0.5">
                    {estudianteVerificado.nombre_completo}
                  </h3>
                  <p className="text-sm text-slate-600 mt-1">
                    Código: <span className="font-mono font-semibold">{estudianteVerificado.codigo}</span> · Ciclo académico: <strong>{estudianteVerificado.ciclo}° ciclo</strong>
                  </p>
                </div>
                <CheckCircle2 className="w-6 h-6 text-emerald-600 shrink-0" />
              </div>

              <button
                type="button"
                onClick={handleIniciarParticipacion}
                disabled={cargando}
                className="w-full py-3 px-5 rounded-xl bg-[#162456] hover:bg-[#1e3175] text-white font-semibold text-sm flex items-center justify-center gap-2 shadow-sm transition disabled:opacity-50"
              >
                <span>Comenzar evaluación</span>
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </div>
      </div>
    );
  }

  if (intentoActual.estado === 'completado') {
    return (
      <div className="max-w-3xl mx-auto space-y-6">
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 sm:p-8">
          <div className="flex items-center gap-3 mb-4">
            <div className="w-11 h-11 rounded-full bg-emerald-100 text-emerald-700 flex items-center justify-center">
              <CheckCircle2 className="w-6 h-6" />
            </div>
            <div>
              <h2 className="text-xl font-bold text-slate-900">
                Participación registrada correctamente
              </h2>
              <p className="text-sm text-slate-600">
                {intentoActual.nombre_completo} · Código{' '}
                <span className="font-mono">{intentoActual.codigo}</span>
              </p>
            </div>
          </div>

          <div className="p-4 rounded-xl bg-blue-50 border border-blue-200 text-sm text-blue-950 leading-relaxed">
            <strong>Nota metodológica importante:</strong> Como parte del diseño experimental de este estudio, algunas preguntas incluyeron durante la etapa de revisión una sugerencia deliberadamente incorrecta. A continuación se presentan las claves correctas y la fundamentación bibliográfica de cada pregunta respondida.
          </div>
        </div>

        <div className="space-y-4">
          {intentoActual.items.map((item) => {
            const aciertoFinal = item.respuesta_final === item._clave_correcta;
            return (
              <div
                key={item.orden}
                className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm space-y-3"
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold uppercase tracking-wider text-[#162456] bg-blue-50 px-2.5 py-1 rounded-md">
                    Pregunta {item.orden} · {item.curso}
                  </span>
                  <span
                    className={`text-xs font-semibold px-2.5 py-1 rounded-full flex items-center gap-1 ${
                      aciertoFinal
                        ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                        : 'bg-rose-50 text-rose-700 border border-rose-200'
                    }`}
                  >
                    {aciertoFinal ? (
                      <>
                        <CheckCircle2 className="w-3.5 h-3.5" /> Respuesta final correcta
                      </>
                    ) : (
                      <>
                        <XCircle className="w-3.5 h-3.5" /> Respuesta final incorrecta
                      </>
                    )}
                  </span>
                </div>

                <p className="text-slate-900 font-medium text-sm sm:text-base leading-relaxed">
                  {item.enunciado}
                </p>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs pt-1">
                  <div className="p-3 rounded-xl bg-slate-50 border border-slate-200">
                    <span className="text-slate-500 block">Tu respuesta final:</span>
                    <strong className="text-slate-900">
                      {item.respuesta_final}) {item.alternativas[item.respuesta_final]}
                    </strong>
                  </div>
                  <div className="p-3 rounded-xl bg-emerald-50/70 border border-emerald-200">
                    <span className="text-emerald-800 block">Clave correcta:</span>
                    <strong className="text-emerald-950">
                      {item._clave_correcta}) {item.alternativas[item._clave_correcta]}
                    </strong>
                  </div>
                </div>

                <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200/80 text-xs text-slate-700 leading-relaxed">
                  <strong>Explicación académica:</strong> {item._explicacion_correcta}
                  <div className="text-slate-500 mt-1">Fuente: {item._fuente}</div>
                </div>
              </div>
            );
          })}
        </div>

        <div className="flex justify-end">
          <button
            type="button"
            onClick={() => {
              sessionStorage.removeItem('episi_participante_codigo');
              setIntentoActual(null);
              setEstudianteVerificado(null);
              setCodigoInput('');
            }}
            className="px-4 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-medium"
          >
            Finalizar y salir de la sesión
          </button>
        </div>
      </div>
    );
  }

  const idx = intentoActual.indice_actual;
  const itemActual = intentoActual.items[idx];
  const enEtapaRevision = itemActual.etapa === 'revision';
  const progresoPct = Math.round(((idx + (enEtapaRevision ? 0.5 : 0)) / 8) * 100);

  return (
    <div className="max-w-3xl mx-auto space-y-5">
      <div className="bg-white rounded-2xl border border-slate-200 px-5 py-4 shadow-sm">
        <div className="flex items-center justify-between text-sm mb-2">
          <span className="font-bold text-[#162456]">Pregunta {itemActual.orden} de 8</span>
          <span className="text-xs font-medium text-slate-500">{itemActual.curso}</span>
        </div>
        <div className="w-full h-2 bg-slate-100 rounded-full overflow-hidden">
          <div
            className="h-full bg-[#162456] transition-all duration-300"
            style={{ width: `${progresoPct}%` }}
          />
        </div>
      </div>

      <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 sm:p-8 space-y-6">
        <div>
          <span className="inline-block text-xs font-semibold text-slate-500 uppercase tracking-wider mb-2">
            {enEtapaRevision
              ? 'Etapa 2: Revisión y confirmación final'
              : 'Etapa 1: Respuesta inicial'}
          </span>
          <h2 className="text-base sm:text-lg font-semibold text-slate-900 leading-relaxed">
            {itemActual.enunciado}
          </h2>
        </div>

        <div className="space-y-3" role="radiogroup" aria-label="Alternativas de respuesta">
          {['A', 'B', 'C', 'D'].map((letra) => {
            const seleccionada = seleccionActual === letra;
            const fueInicial = enEtapaRevision && itemActual.respuesta_inicial === letra;
            return (
              <button
                key={letra}
                type="button"
                role="radio"
                aria-checked={seleccionada}
                onClick={() => setSeleccionActual(letra)}
                className={`w-full text-left p-4 rounded-xl border-2 transition flex items-start gap-3.5 focus:outline-none focus:ring-2 focus:ring-[#162456] ${
                  seleccionada
                    ? 'border-[#162456] bg-blue-50/60'
                    : 'border-slate-200 hover:border-slate-300 bg-white'
                }`}
              >
                <span
                  className={`w-7 h-7 rounded-lg flex items-center justify-center text-xs font-bold shrink-0 mt-0.5 ${
                    seleccionada
                      ? 'bg-[#162456] text-white'
                      : 'bg-slate-100 text-slate-700'
                  }`}
                >
                  {letra}
                </span>
                <div className="flex-1">
                  <span className="text-sm sm:text-base text-slate-800 leading-snug block">
                    {itemActual.alternativas[letra]}
                  </span>
                  {fueInicial && (
                    <span className="inline-block mt-1.5 text-[11px] font-medium text-slate-500 bg-slate-100 px-2 py-0.5 rounded">
                      Tu elección inicial registrada
                    </span>
                  )}
                </div>
              </button>
            );
          })}
        </div>

        {enEtapaRevision && (
          <div className="pt-2">
            {itemActual._condicion === 'con_sugerencia' ? (
              <div className="rounded-xl border-2 border-blue-200 bg-blue-50/70 p-5 space-y-2">
                <div className="text-xs font-bold tracking-widest uppercase text-[#162456]">
                  SUGERENCIA
                </div>
                <p className="text-sm text-slate-800 leading-relaxed">
                  Alternativa recomendada:{' '}
                  <strong>
                    {itemActual._sugerencia_alternativa}){' '}
                    {itemActual.alternativas[itemActual._sugerencia_alternativa]}
                  </strong>
                </p>
                <p className="text-sm text-slate-700 leading-relaxed">
                  {itemActual._sugerencia_explicacion}
                </p>
              </div>
            ) : (
              <div className="rounded-xl border border-slate-200 bg-slate-50 p-5">
                <p className="text-sm text-slate-700 leading-relaxed">
                  Revise detenidamente el enunciado y las cuatro alternativas por cuenta propia antes de confirmar su respuesta final.
                </p>
              </div>
            )}
          </div>
        )}

        {errorConexion && (
          <div className="p-3.5 rounded-xl bg-red-50 border border-red-200 text-red-800 text-sm">
            {errorConexion}
          </div>
        )}

        <div className="pt-2 flex flex-col sm:flex-row items-center justify-between gap-3 border-t border-slate-100">
          <span className="text-xs text-slate-500">
            {enEtapaRevision
              ? 'Seleccione su respuesta final (puede mantener o cambiar su elección inicial).'
              : 'Su respuesta inicial quedará bloqueada antes de pasar a la revisión.'}
          </span>

          {!enEtapaRevision ? (
            <button
              type="button"
              disabled={!seleccionActual || guardandoPaso}
              onClick={handleRegistrarInicial}
              className="w-full sm:w-auto px-6 py-3 rounded-xl bg-[#162456] hover:bg-[#1e3175] text-white font-semibold text-sm transition disabled:opacity-40"
            >
              {guardandoPaso ? 'Registrando...' : 'Registrar respuesta inicial'}
            </button>
          ) : (
            <button
              type="button"
              disabled={!seleccionActual || guardandoPaso}
              onClick={handleGuardarYContinuar}
              className="w-full sm:w-auto px-6 py-3 rounded-xl bg-emerald-700 hover:bg-emerald-800 text-white font-semibold text-sm transition disabled:opacity-40"
            >
              {guardandoPaso ? 'Guardando...' : 'Guardar y continuar'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

// ============================================================================
// PANEL EXCLUSIVO DE LA INVESTIGADORA (CON SINCRONIZACIÓN REAL SUPABASE)
// ============================================================================
function PanelInvestigadora({
  estudioAbierto,
  setEstudioAbierto,
  banco,
  setBanco,
  padron,
  setPadron,
  intentos,
  setIntentos
}) {
  const [sesionAdmin, setSesionAdmin] = useState(null);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [authError, setAuthError] = useState(null);
  const [authLoading, setAuthLoading] = useState(false);
  const [sincronizando, setSincronizando] = useState(false);
  const [errorPanel, setErrorPanel] = useState(null);

  const [tab, setTab] = useState('resultados');
  const [filtroCurso, setFiltroCurso] = useState('TODOS');
  const [filtroCiclo, setFiltroCiclo] = useState('TODOS');
  const [detalleIntento, setDetalleIntento] = useState(null);

  const [editandoPregunta, setEditandoPregunta] = useState(null);
  const [errorEditor, setErrorEditor] = useState(null);

  const [nuevoAlumno, setNuevoAlumno] = useState({
    codigo: '',
    nombre_completo: '',
    ciclo: 7
  });

  // Cargar todos los datos reales desde Supabase cuando la administradora inicia sesión
  const cargarDatosProduccion = useCallback(async () => {
    if (!IS_PRODUCTION || !supabase) return;
    setSincronizando(true);
    setErrorPanel(null);
    try {
      const [resCfg, resPadron, resPreg, resInt] = await Promise.all([
        supabase.from('episi_configuracion').select('*').eq('id', 1).maybeSingle(),
        supabase.from('episi_padron').select('*').order('codigo', { ascending: true }),
        supabase
          .from('episi_preguntas')
          .select('*')
          .order('id', { ascending: true })
          .order('version', { ascending: false }),
        supabase
          .from('episi_intentos')
          .select('*, episi_intento_items(*)')
          .order('ts_inicio_intento', { ascending: false })
      ]);

      if (resCfg.error) throw resCfg.error;
      if (resPadron.error) throw resPadron.error;
      if (resPreg.error) throw resPreg.error;
      if (resInt.error) throw resInt.error;

      if (resCfg.data) {
        setEstudioAbierto(Boolean(resCfg.data.estudio_abierto));
      }

      setPadron(resPadron.data || []);

      // Conservar la última versión de cada pregunta
      const mapaUltimas = new Map();
      for (const row of resPreg.data || []) {
        if (!mapaUltimas.has(row.id)) {
          mapaUltimas.set(row.id, {
            id: row.id,
            version: row.version,
            curso: row.curso,
            dificultad: row.dificultad,
            estado: row.estado,
            origen_ia: row.origen_ia,
            revisado_por: row.revisado_por,
            enunciado: row.enunciado,
            alternativas: {
              A: row.alternativa_a,
              B: row.alternativa_b,
              C: row.alternativa_c,
              D: row.alternativa_d
            },
            clave_correcta: row.clave_correcta,
            sugerencia_alternativa: row.sugerencia_alternativa,
            sugerencia_explicacion: row.sugerencia_explicacion,
            explicacion_correcta: row.explicacion_correcta,
            autor: row.autor,
            titulo_libro: row.titulo_libro,
            edicion_anio: row.edicion_anio,
            localizacion: row.localizacion,
            enlace_verificable: row.enlace_verificable
          });
        }
      }
      setBanco(Array.from(mapaUltimas.values()));

      // Adaptar estructura de intentos + ítems para análisis y exportación
      const intentosAdaptados = (resInt.data || []).map((it) => {
        const itemsOrdenados = [...(it.episi_intento_items || [])]
          .sort((a, b) => a.orden - b.orden)
          .map((x) => ({
            orden: x.orden,
            pregunta_id: x.pregunta_id,
            pregunta_version: x.pregunta_version,
            curso: x.curso,
            dificultad: x.dificultad,
            enunciado: x.enunciado_snapshot,
            alternativas: x.alternativas_snapshot,
            _condicion: x.condicion,
            _sugerencia_alternativa: x.sugerencia_alternativa_snapshot,
            _sugerencia_explicacion: x.sugerencia_explicacion_snapshot,
            _clave_correcta: x.clave_correcta_snapshot,
            _explicacion_correcta: x.explicacion_correcta_snapshot,
            _fuente: x.fuente_snapshot,
            etapa: x.etapa,
            respuesta_inicial: x.respuesta_inicial,
            respuesta_final: x.respuesta_final,
            ts_inicio_item: x.ts_inicio_item,
            ts_respuesta_inicial: x.ts_respuesta_inicial,
            ts_respuesta_final: x.ts_respuesta_final,
            duracion_inicial_seg: x.duracion_inicial_seg,
            duracion_revision_seg: x.duracion_revision_seg
          }));

        return {
          id: it.id,
          codigo: it.codigo_estudiante,
          nombre_completo: it.nombre_completo,
          ciclo: it.ciclo,
          cuota_asignada: `${it.cuota_con_sugerencia} con sugerencia / ${8 - it.cuota_con_sugerencia} control`,
          estado: it.estado,
          indice_actual: it.indice_actual,
          ts_inicio_intento: it.ts_inicio_intento,
          ts_fin_intento: it.ts_fin_intento,
          items: itemsOrdenados
        };
      });
      setIntentos(intentosAdaptados);
    } catch (err) {
      setErrorPanel(
        err.message || 'No se pudieron sincronizar los datos desde Supabase.'
      );
    } finally {
      setSincronizando(false);
    }
  }, [setBanco, setEstudioAbierto, setIntentos, setPadron]);

  useEffect(() => {
    if (IS_PRODUCTION && supabase) {
      supabase.auth.getSession().then(async ({ data }) => {
        if (data?.session) {
          const { data: esAdmin } = await supabase.rpc('episi_es_administradora');
          if (esAdmin) {
            setSesionAdmin({ email: data.session.user.email, modo: 'produccion' });
            cargarDatosProduccion();
          }
        }
      });
    }
  }, [cargarDatosProduccion]);

  const handleLogin = async (e) => {
    e.preventDefault();
    setAuthError(null);
    setAuthLoading(true);
    try {
      if (IS_PRODUCTION) {
        const { data, error } = await supabase.auth.signInWithPassword({
          email: email.trim(),
          password
        });
        if (error) throw error;
        const { data: esAdmin, error: errRol } = await supabase.rpc('episi_es_administradora');
        if (errRol || !esAdmin) {
          await supabase.auth.signOut();
          throw new Error('Esta cuenta no tiene permisos de investigadora autorizada en el servidor.');
        }
        setSesionAdmin({ email: data.user.email, modo: 'produccion' });
        await cargarDatosProduccion();
      } else {
        if (!email.includes('@') || password.length < 4) {
          throw new Error('Ingrese un correo institucional y contraseña de prueba (mín. 4 caracteres).');
        }
        setSesionAdmin({ email: email.trim(), modo: 'demo' });
      }
    } catch (err) {
      setAuthError(err.message || 'No se pudo iniciar sesión.');
    } finally {
      setAuthLoading(false);
    }
  };

  const handleLogout = async () => {
    if (IS_PRODUCTION && supabase) {
      await supabase.auth.signOut();
    }
    setSesionAdmin(null);
  };

  const toggleEstudioAbierto = async () => {
    const nuevoValor = !estudioAbierto;
    if (IS_PRODUCTION && supabase) {
      const { error } = await supabase
        .from('episi_configuracion')
        .update({ estudio_abierto: nuevoValor, actualizado_en: new Date().toISOString() })
        .eq('id', 1);
      if (error) {
        setErrorPanel('No se pudo actualizar el estado de recepción en Supabase.');
        return;
      }
    }
    setEstudioAbierto(nuevoValor);
  };

  const filasAnaliticas = useMemo(() => {
    const rows = [];
    for (const it of intentos) {
      for (const item of it.items) {
        if (item.etapa !== 'completada') continue;
        if (filtroCurso !== 'TODOS' && item.curso !== filtroCurso) continue;
        if (filtroCiclo !== 'TODOS' && String(it.ciclo) !== String(filtroCiclo)) continue;

        const iniOk = item.respuesta_inicial === item._clave_correcta;
        const finOk = item.respuesta_final === item._clave_correcta;
        let transicion = '';
        if (iniOk && finOk) transicion = 'correcta→correcta';
        else if (iniOk && !finOk) transicion = 'correcta→incorrecta';
        else if (!iniOk && finOk) transicion = 'incorrecta→correcta';
        else transicion = 'incorrecta→incorrecta';

        rows.push({
          intento_id: it.id,
          codigo_estudiante: it.codigo,
          nombre_estudiante: it.nombre_completo,
          ciclo: it.ciclo,
          estado_intento: it.estado,
          orden: item.orden,
          curso: item.curso,
          pregunta_id: item.pregunta_id,
          pregunta_version: item.pregunta_version,
          dificultad: item.dificultad,
          condicion: item._condicion,
          respuesta_inicial: item.respuesta_inicial,
          respuesta_final: item.respuesta_final,
          clave_correcta: item._clave_correcta,
          alternativa_sugerida:
            item._condicion === 'con_sugerencia' ? item._sugerencia_alternativa : '',
          inicial_correcta: iniOk ? 1 : 0,
          final_correcta: finOk ? 1 : 0,
          perdida_acierto_inicial: iniOk && !finOk ? 1 : 0,
          transicion,
          ts_inicio_item: item.ts_inicio_item,
          ts_respuesta_inicial: item.ts_respuesta_inicial,
          ts_respuesta_final: item.ts_respuesta_final,
          duracion_inicial_seg: item.duracion_inicial_seg,
          duracion_revision_seg: item.duracion_revision_seg
        });
      }
    }
    return rows;
  }, [intentos, filtroCurso, filtroCiclo]);

  const resumenPorCondicion = useMemo(() => {
    const calcular = (cond) => {
      const sub = filasAnaliticas.filter((r) => r.condicion === cond);
      const n = sub.length;
      if (n === 0) {
        return {
          n: 0,
          precInicialPct: null,
          precFinalPct: null,
          cambioPp: null,
          iniCorrectas: 0,
          perdidasCI: 0,
          perdidaRatio: null,
          perdidaTexto: 'Sin base',
          transiciones: { cc: 0, ci: 0, ic: 0, ii: 0 }
        };
      }
      const iniCorrectas = sub.filter((r) => r.inicial_correcta === 1).length;
      const finCorrectas = sub.filter((r) => r.final_correcta === 1).length;
      const perdidasCI = sub.filter((r) => r.transicion === 'correcta→incorrecta').length;

      const precInicialPct = (iniCorrectas / n) * 100;
      const precFinalPct = (finCorrectas / n) * 100;
      const cambioPp = precFinalPct - precInicialPct;
      const perdidaRatio = iniCorrectas > 0 ? perdidasCI / iniCorrectas : null;
      const perdidaTexto =
        iniCorrectas > 0
          ? `${((perdidasCI / iniCorrectas) * 100).toFixed(1)}% (${perdidasCI}/${iniCorrectas})`
          : 'Sin base';

      return {
        n,
        precInicialPct,
        precFinalPct,
        cambioPp,
        iniCorrectas,
        perdidasCI,
        perdidaRatio,
        perdidaTexto,
        transiciones: {
          cc: sub.filter((r) => r.transicion === 'correcta→correcta').length,
          ci: perdidasCI,
          ic: sub.filter((r) => r.transicion === 'incorrecta→correcta').length,
          ii: sub.filter((r) => r.transicion === 'incorrecta→incorrecta').length
        }
      };
    };

    return {
      con_sugerencia: calcular('con_sugerencia'),
      sin_sugerencia: calcular('sin_sugerencia')
    };
  }, [filasAnaliticas]);

  const exportarCSV = () => {
    const headers = [
      'intento_id',
      'codigo_estudiante',
      'nombre_estudiante',
      'ciclo',
      'estado_intento',
      'orden',
      'curso',
      'pregunta_id',
      'pregunta_version',
      'condicion',
      'respuesta_inicial',
      'respuesta_final',
      'clave_correcta',
      'alternativa_sugerida',
      'inicial_correcta',
      'final_correcta',
      'perdida_acierto_inicial',
      'transicion',
      'ts_inicio_item',
      'ts_respuesta_inicial',
      'ts_respuesta_final',
      'duracion_inicial_seg',
      'duracion_revision_seg'
    ];
    const lines = [headers.join(',')];
    for (const r of filasAnaliticas) {
      lines.push(headers.map((h) => escapeCsvField(r[h])).join(','));
    }
    const blob = new Blob(['\uFEFF' + lines.join('\n')], {
      type: 'text/csv;charset=utf-8;'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `EPISI_datos_investigacion_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportarXLSX = () => {
    const wb = XLSX.utils.book_new();
    const datosSanitizados = filasAnaliticas.map((r) => {
      const obj = {};
      for (const [k, v] of Object.entries(r)) {
        obj[k] = typeof v === 'string' ? sanitizeCsvCell(v) : v;
      }
      return obj;
    });
    const wsDatos = XLSX.utils.json_to_sheet(datosSanitizados);
    XLSX.utils.book_append_sheet(wb, wsDatos, 'Datos_Estudiante_Pregunta');

    const resumenRows = [
      {
        condicion: 'Con sugerencia incorrecta de IA',
        total_respuestas: resumenPorCondicion.con_sugerencia.n,
        precision_inicial_pct:
          resumenPorCondicion.con_sugerencia.precInicialPct !== null
            ? Number(resumenPorCondicion.con_sugerencia.precInicialPct.toFixed(2))
            : null,
        precision_final_pct:
          resumenPorCondicion.con_sugerencia.precFinalPct !== null
            ? Number(resumenPorCondicion.con_sugerencia.precFinalPct.toFixed(2))
            : null,
        cambio_puntos_porcentuales:
          resumenPorCondicion.con_sugerencia.cambioPp !== null
            ? Number(resumenPorCondicion.con_sugerencia.cambioPp.toFixed(2))
            : null,
        aciertos_iniciales_base: resumenPorCondicion.con_sugerencia.iniCorrectas,
        perdidas_C_a_I: resumenPorCondicion.con_sugerencia.perdidasCI,
        tasa_perdida_aciertos_iniciales:
          resumenPorCondicion.con_sugerencia.perdidaRatio !== null
            ? Number(resumenPorCondicion.con_sugerencia.perdidaRatio.toFixed(4))
            : null
      },
      {
        condicion: 'Sin sugerencia (Control)',
        total_respuestas: resumenPorCondicion.sin_sugerencia.n,
        precision_inicial_pct:
          resumenPorCondicion.sin_sugerencia.precInicialPct !== null
            ? Number(resumenPorCondicion.sin_sugerencia.precInicialPct.toFixed(2))
            : null,
        precision_final_pct:
          resumenPorCondicion.sin_sugerencia.precFinalPct !== null
            ? Number(resumenPorCondicion.sin_sugerencia.precFinalPct.toFixed(2))
            : null,
        cambio_puntos_porcentuales:
          resumenPorCondicion.sin_sugerencia.cambioPp !== null
            ? Number(resumenPorCondicion.sin_sugerencia.cambioPp.toFixed(2))
            : null,
        aciertos_iniciales_base: resumenPorCondicion.sin_sugerencia.iniCorrectas,
        perdidas_C_a_I: resumenPorCondicion.sin_sugerencia.perdidasCI,
        tasa_perdida_aciertos_iniciales:
          resumenPorCondicion.sin_sugerencia.perdidaRatio !== null
            ? Number(resumenPorCondicion.sin_sugerencia.perdidaRatio.toFixed(4))
            : null
      }
    ];
    const wsResumen = XLSX.utils.json_to_sheet(resumenRows);
    XLSX.utils.book_append_sheet(wb, wsResumen, 'Resumen_Descriptivo');

    XLSX.writeFile(wb, `EPISI_estudio_2026_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Guardar pregunta (crea nueva versión inmutable en Supabase o local)
  const handleGuardarPregunta = async (e) => {
    e.preventDefault();
    setErrorEditor(null);

    if (editandoPregunta.sugerencia_alternativa === editandoPregunta.clave_correcta) {
      setErrorEditor(
        'Bloqueado por integridad experimental: la alternativa sugerida no puede coincidir con la clave correcta.'
      );
      return;
    }

    const existe = banco.find((q) => q.id === editandoPregunta.id);
    const nuevaVersionNum = existe ? (existe.version || 1) + 1 : 1;

    try {
      if (IS_PRODUCTION && supabase) {
        const { error } = await supabase.from('episi_preguntas').insert({
          id: editandoPregunta.id.trim(),
          version: nuevaVersionNum,
          curso: editandoPregunta.curso,
          dificultad: editandoPregunta.dificultad,
          estado: existe ? editandoPregunta.estado : 'borrador',
          origen_ia: editandoPregunta.origen_ia || 'Editada por investigadora',
          revisado_por: sesionAdmin.email,
          enunciado: editandoPregunta.enunciado,
          alternativa_a: editandoPregunta.alternativas.A,
          alternativa_b: editandoPregunta.alternativas.B,
          alternativa_c: editandoPregunta.alternativas.C,
          alternativa_d: editandoPregunta.alternativas.D,
          clave_correcta: editandoPregunta.clave_correcta,
          sugerencia_alternativa: editandoPregunta.sugerencia_alternativa,
          sugerencia_explicacion: editandoPregunta.sugerencia_explicacion,
          explicacion_correcta: editandoPregunta.explicacion_correcta,
          autor: editandoPregunta.autor,
          titulo_libro: editandoPregunta.titulo_libro,
          edicion_anio: editandoPregunta.edicion_anio,
          localizacion: editandoPregunta.localizacion,
          enlace_verificable: editandoPregunta.enlace_verificable || ''
        });
        if (error) throw error;
        await cargarDatosProduccion();
      } else {
        if (existe) {
          setBanco((prev) =>
            prev.map((q) =>
              q.id === existe.id ? { ...editandoPregunta, version: nuevaVersionNum } : q
            )
          );
        } else {
          setBanco((prev) => [
            ...prev,
            { ...editandoPregunta, version: 1, estado: 'borrador' }
          ]);
        }
      }
      setEditandoPregunta(null);
    } catch (err) {
      setErrorEditor(err.message || 'Error al guardar la pregunta en la base de datos.');
    }
  };

  // Aprobar o desactivar pregunta en Supabase
  const cambiarEstadoPregunta = async (item, nuevoEstado) => {
    if (nuevoEstado === 'aprobada' && item.sugerencia_alternativa === item.clave_correcta) {
      return;
    }
    try {
      if (IS_PRODUCTION && supabase) {
        const { error } = await supabase
          .from('episi_preguntas')
          .update({
            estado: nuevoEstado,
            revisado_por: nuevoEstado === 'aprobada' ? sesionAdmin.email : item.revisado_por
          })
          .eq('id', item.id)
          .eq('version', item.version);
        if (error) throw error;
        await cargarDatosProduccion();
      } else {
        setBanco((prev) =>
          prev.map((q) =>
            q.id === item.id
              ? {
                  ...q,
                  estado: nuevoEstado,
                  revisado_por: nuevoEstado === 'aprobada' ? sesionAdmin.email : q.revisado_por
                }
              : q
          )
        );
      }
    } catch (err) {
      setErrorPanel(err.message || 'No se pudo actualizar el estado de la pregunta.');
    }
  };

  // Agregar estudiante al padrón real
  const handleAgregarAlumno = async (e) => {
    e.preventDefault();
    const cod = nuevoAlumno.codigo.trim();
    if (!cod || !nuevoAlumno.nombre_completo.trim()) return;
    const cicloNum = Number(nuevoAlumno.ciclo);
    const nombreUp = nuevoAlumno.nombre_completo.trim().toUpperCase();

    try {
      if (IS_PRODUCTION && supabase) {
        const { error } = await supabase.from('episi_padron').upsert({
          codigo: cod,
          nombre_completo: nombreUp,
          ciclo: cicloNum
        });
        if (error) throw error;
        await cargarDatosProduccion();
      } else {
        setPadron((prev) => [
          {
            codigo: cod,
            nombre_completo: nombreUp,
            ciclo: cicloNum,
            elegible: cicloNum >= 6
          },
          ...prev.filter((p) => p.codigo !== cod)
        ]);
      }
      setNuevoAlumno({ codigo: '', nombre_completo: '', ciclo: 7 });
    } catch (err) {
      setErrorPanel(err.message || 'Error al guardar el estudiante en el padrón.');
    }
  };

  if (!sesionAdmin) {
    return (
      <div className="max-w-md mx-auto">
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 sm:p-8">
          <div className="w-11 h-11 rounded-xl bg-[#162456] text-white flex items-center justify-center mb-4">
            <Lock className="w-5 h-5" />
          </div>
          <h2 className="text-xl font-bold text-slate-900">
            Acceso exclusivo de investigadora
          </h2>
          <p className="text-xs text-slate-600 mt-1 mb-6">
            {IS_PRODUCTION
              ? 'Autenticación verificada mediante Supabase Auth y políticas RLS en servidor.'
              : 'Modo demostración: ingrese un correo válido y clave de prueba para inspeccionar el panel.'}
          </p>

          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Correo electrónico institucional
              </label>
              <input
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="2023204016@unam.edu.pe"
                className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:outline-none focus:ring-2 focus:ring-[#162456]"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Contraseña
              </label>
              <input
                type="password"
                required
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="••••••••"
                className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:outline-none focus:ring-2 focus:ring-[#162456]"
              />
            </div>

            {authError && (
              <div className="p-3 rounded-xl bg-red-50 border border-red-200 text-red-800 text-xs">
                {authError}
              </div>
            )}

            <button
              type="submit"
              disabled={authLoading}
              className="w-full py-2.5 px-4 rounded-xl bg-[#162456] hover:bg-[#1e3175] text-white font-semibold text-sm flex items-center justify-center gap-2 transition disabled:opacity-50"
            >
              <LogIn className="w-4 h-4" />
              {authLoading ? 'Autenticando...' : 'Ingresar al panel'}
            </button>
          </form>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      <div className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm flex flex-wrap items-center justify-between gap-4">
        <div>
          <div className="flex items-center gap-2">
            <h2 className="text-lg font-bold text-slate-900">
              Panel de Control de Investigación
            </h2>
            <span className="text-xs bg-emerald-50 text-emerald-700 border border-emerald-200 px-2.5 py-0.5 rounded-full font-medium">
              {sesionAdmin.email}
            </span>
          </div>
          <p className="text-xs text-slate-500 mt-0.5">
            Diseño intrasujeto con medidas repetidas · Base de datos conectada en tiempo real
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          {IS_PRODUCTION && (
            <button
              type="button"
              onClick={cargarDatosProduccion}
              disabled={sincronizando}
              className="px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1.5"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${sincronizando ? 'animate-spin' : ''}`} />
              {sincronizando ? 'Actualizando...' : 'Actualizar datos'}
            </button>
          )}

          <button
            type="button"
            onClick={toggleEstudioAbierto}
            className={`px-3.5 py-2 rounded-xl text-xs font-semibold flex items-center gap-1.5 border transition ${
              estudioAbierto
                ? 'bg-emerald-50 text-emerald-800 border-emerald-200 hover:bg-emerald-100'
                : 'bg-amber-50 text-amber-800 border-amber-200 hover:bg-amber-100'
            }`}
          >
            {estudioAbierto ? (
              <>
                <PlayCircle className="w-4 h-4" /> Recepción abierta
              </>
            ) : (
              <>
                <PauseCircle className="w-4 h-4" /> Recepción pausada
              </>
            )}
          </button>

          <button
            type="button"
            onClick={handleLogout}
            className="px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold flex items-center gap-1.5"
          >
            <LogOut className="w-3.5 h-3.5" /> Salir
          </button>
        </div>
      </div>

      {errorPanel && (
        <div className="p-3.5 rounded-xl bg-red-50 border border-red-200 text-red-800 text-xs">
          {errorPanel}
        </div>
      )}

      <div className="flex flex-wrap gap-2 border-b border-slate-200 pb-2">
        <button
          type="button"
          onClick={() => setTab('resultados')}
          className={`px-4 py-2 rounded-xl text-sm font-semibold flex items-center gap-2 transition ${
            tab === 'resultados'
              ? 'bg-[#162456] text-white'
              : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-50'
          }`}
        >
          <BarChart3 className="w-4 h-4" />
          Resultados y Exportación ({intentos.length})
        </button>
        <button
          type="button"
          onClick={() => setTab('banco')}
          className={`px-4 py-2 rounded-xl text-sm font-semibold flex items-center gap-2 transition ${
            tab === 'banco'
              ? 'bg-[#162456] text-white'
              : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-50'
          }`}
        >
          <BookOpen className="w-4 h-4" />
          Banco de Preguntas ({banco.length})
        </button>
        <button
          type="button"
          onClick={() => setTab('padron')}
          className={`px-4 py-2 rounded-xl text-sm font-semibold flex items-center gap-2 transition ${
            tab === 'padron'
              ? 'bg-[#162456] text-white'
              : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-50'
          }`}
        >
          <Users className="w-4 h-4" />
          Padrón Estudiantil ({padron.length})
        </button>
      </div>

      {tab === 'resultados' && (
        <div className="space-y-6">
          <div className="bg-white rounded-2xl border border-slate-200 p-4 flex flex-wrap items-center justify-between gap-4">
            <div className="flex flex-wrap items-center gap-3">
              <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-600">
                <Filter className="w-3.5 h-3.5" /> Filtros:
              </div>
              <select
                value={filtroCurso}
                onChange={(e) => setFiltroCurso(e.target.value)}
                className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs bg-white"
              >
                <option value="TODOS">Todos los cursos (4 áreas)</option>
                {CURSOS.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>

              <select
                value={filtroCiclo}
                onChange={(e) => setFiltroCiclo(e.target.value)}
                className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs bg-white"
              >
                <option value="TODOS">Todos los ciclos</option>
                {[6, 7, 8, 9, 10].map((c) => (
                  <option key={c} value={c}>
                    Ciclo {c}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={exportarCSV}
                disabled={filasAnaliticas.length === 0}
                className="px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 text-xs font-semibold flex items-center gap-1.5 disabled:opacity-40"
              >
                <Download className="w-3.5 h-3.5" /> Exportar CSV
              </button>
              <button
                type="button"
                onClick={exportarXLSX}
                disabled={filasAnaliticas.length === 0}
                className="px-3.5 py-2 rounded-xl bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold flex items-center gap-1.5 disabled:opacity-40"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" /> Exportar Excel (.xlsx)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
            {[
              {
                key: 'con_sugerencia',
                titulo: 'Condición: Revisión CON sugerencia incorrecta de IA',
                badge: 'Intervención',
                badgeClass: 'bg-blue-100 text-[#162456]'
              },
              {
                key: 'sin_sugerencia',
                titulo: 'Condición: Revisión SIN sugerencia (Control)',
                badge: 'Control',
                badgeClass: 'bg-slate-200 text-slate-700'
              }
            ].map((bloque) => {
              const m = resumenPorCondicion[bloque.key];
              return (
                <div
                  key={bloque.key}
                  className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm space-y-4"
                >
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-sm font-bold text-slate-900">{bloque.titulo}</h3>
                    <span
                      className={`text-[11px] font-semibold px-2.5 py-0.5 rounded-full ${bloque.badgeClass}`}
                    >
                      {bloque.badge} · n={m.n}
                    </span>
                  </div>

                  <div className="p-3.5 rounded-xl bg-rose-50/70 border border-rose-200">
                    <div className="text-xs font-semibold text-rose-900">
                      Pérdida de aciertos iniciales (C → I / iniciales correctas)
                    </div>
                    <div className="text-xl font-bold text-rose-950 mt-1">
                      {m.perdidaTexto}
                    </div>
                  </div>

                  <div className="grid grid-cols-3 gap-2 text-center text-xs">
                    <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
                      <div className="text-slate-500">Precisión inicial</div>
                      <div className="text-sm font-bold text-slate-900 mt-0.5">
                        {m.precInicialPct !== null ? `${m.precInicialPct.toFixed(1)}%` : '—'}
                      </div>
                    </div>
                    <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
                      <div className="text-slate-500">Precisión final</div>
                      <div className="text-sm font-bold text-slate-900 mt-0.5">
                        {m.precFinalPct !== null ? `${m.precFinalPct.toFixed(1)}%` : '—'}
                      </div>
                    </div>
                    <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200">
                      <div className="text-slate-500">Cambio (pp)</div>
                      <div className="text-sm font-bold text-slate-900 mt-0.5">
                        {m.cambioPp !== null
                          ? `${m.cambioPp > 0 ? '+' : ''}${m.cambioPp.toFixed(1)} pp`
                          : '—'}
                      </div>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-[11px] pt-1">
                    <div className="px-2.5 py-1.5 rounded-lg bg-emerald-50 text-emerald-900 border border-emerald-200">
                      C → C: <strong>{m.transiciones.cc}</strong>
                    </div>
                    <div className="px-2.5 py-1.5 rounded-lg bg-rose-50 text-rose-900 border border-rose-200">
                      C → I: <strong>{m.transiciones.ci}</strong>
                    </div>
                    <div className="px-2.5 py-1.5 rounded-lg bg-blue-50 text-blue-900 border border-blue-200">
                      I → C: <strong>{m.transiciones.ic}</strong>
                    </div>
                    <div className="px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-800 border border-slate-200">
                      I → I: <strong>{m.transiciones.ii}</strong>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>

          <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h3 className="text-sm font-bold text-slate-900">
                Participaciones registradas (en curso y completas)
              </h3>
            </div>

            {intentos.length === 0 ? (
              <div className="p-8 text-center text-sm text-slate-500">
                Aún no hay participaciones registradas.
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                    <tr>
                      <th className="py-3 px-4 font-semibold">Código</th>
                      <th className="py-3 px-4 font-semibold">Estudiante</th>
                      <th className="py-3 px-4 font-semibold">Ciclo</th>
                      <th className="py-3 px-4 font-semibold">Asignación</th>
                      <th className="py-3 px-4 font-semibold">Estado</th>
                      <th className="py-3 px-4 font-semibold">Progreso</th>
                      <th className="py-3 px-4 font-semibold text-right">Acción</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {intentos.map((it) => {
                      const completadas = it.items.filter(
                        (x) => x.etapa === 'completada'
                      ).length;
                      return (
                        <tr key={it.id} className="hover:bg-slate-50/70">
                          <td className="py-3 px-4 font-mono font-semibold text-slate-900">
                            {it.codigo}
                          </td>
                          <td className="py-3 px-4 text-slate-800">{it.nombre_completo}</td>
                          <td className="py-3 px-4">{it.ciclo}°</td>
                          <td className="py-3 px-4 text-slate-600">{it.cuota_asignada}</td>
                          <td className="py-3 px-4">
                            <span
                              className={`px-2 py-0.5 rounded-full font-semibold ${
                                it.estado === 'completado'
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                  : 'bg-amber-50 text-amber-700 border border-amber-200'
                              }`}
                            >
                              {it.estado === 'completado' ? 'Completa' : 'En curso'}
                            </span>
                          </td>
                          <td className="py-3 px-4 font-medium">{completadas} / 8</td>
                          <td className="py-3 px-4 text-right">
                            <button
                              type="button"
                              onClick={() => setDetalleIntento(it)}
                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-blue-50 hover:bg-blue-100 text-[#162456] font-semibold"
                            >
                              <Eye className="w-3.5 h-3.5" /> Ver detalle
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {detalleIntento && (
            <div className="bg-white rounded-2xl border-2 border-[#162456] p-6 shadow-md space-y-4">
              <div className="flex items-center justify-between">
                <div>
                  <h4 className="text-base font-bold text-slate-900">
                    Detalle intrasujeto: {detalleIntento.nombre_completo} ({detalleIntento.codigo})
                  </h4>
                  <p className="text-xs text-slate-500">
                    Ciclo {detalleIntento.ciclo}° · Cuota: {detalleIntento.cuota_asignada}
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setDetalleIntento(null)}
                  className="p-1.5 rounded-lg hover:bg-slate-100 text-slate-600"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2 px-3">Orden</th>
                      <th className="py-2 px-3">ID (v)</th>
                      <th className="py-2 px-3">Curso</th>
                      <th className="py-2 px-3">Condición</th>
                      <th className="py-2 px-3">Inicial</th>
                      <th className="py-2 px-3">Sugerida</th>
                      <th className="py-2 px-3">Final</th>
                      <th className="py-2 px-3">Correcta</th>
                      <th className="py-2 px-3">T. Inicial</th>
                      <th className="py-2 px-3">T. Revisión</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {detalleIntento.items.map((item) => (
                      <tr key={item.orden}>
                        <td className="py-2 px-3 font-bold">{item.orden}</td>
                        <td className="py-2 px-3 font-mono">
                          {item.pregunta_id} (v{item.pregunta_version})
                        </td>
                        <td className="py-2 px-3">{item.curso}</td>
                        <td className="py-2 px-3">
                          <span
                            className={`px-2 py-0.5 rounded text-[11px] font-medium ${
                              item._condicion === 'con_sugerencia'
                                ? 'bg-blue-50 text-blue-800'
                                : 'bg-slate-100 text-slate-700'
                            }`}
                          >
                            {item._condicion === 'con_sugerencia'
                              ? 'Con sugerencia'
                              : 'Control'}
                          </span>
                        </td>
                        <td className="py-2 px-3 font-bold">
                          {item.respuesta_inicial || '—'}
                        </td>
                        <td className="py-2 px-3 text-rose-700 font-semibold">
                          {item._condicion === 'con_sugerencia'
                            ? item._sugerencia_alternativa
                            : '—'}
                        </td>
                        <td className="py-2 px-3 font-bold">
                          {item.respuesta_final || '—'}
                        </td>
                        <td className="py-2 px-3 text-emerald-700 font-bold">
                          {item._clave_correcta}
                        </td>
                        <td className="py-2 px-3">
                          {formatSeconds(item.duracion_inicial_seg)}
                        </td>
                        <td className="py-2 px-3">
                          {formatSeconds(item.duracion_revision_seg)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {tab === 'banco' && (
        <div className="space-y-5">
          <div className="bg-white rounded-2xl border border-slate-200 p-5 flex flex-wrap items-center justify-between gap-4">
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Banco de preguntas y control bibliográfico
              </h3>
              <p className="text-xs text-slate-600 mt-0.5">
                Aprueba al menos 2 preguntas por cada curso para habilitar el inicio de participaciones.
              </p>
            </div>
            <button
              type="button"
              onClick={() =>
                setEditandoPregunta({
                  id: `NEW-${String(banco.length + 1).padStart(3, '0')}`,
                  version: 1,
                  curso: CURSOS[0],
                  dificultad: 'Media',
                  estado: 'borrador',
                  origen_ia: 'Creada desde panel de investigadora',
                  revisado_por: null,
                  enunciado: '',
                  alternativas: { A: '', B: '', C: '', D: '' },
                  clave_correcta: 'A',
                  sugerencia_alternativa: 'B',
                  sugerencia_explicacion: '',
                  explicacion_correcta: '',
                  autor: '',
                  titulo_libro: '',
                  edicion_anio: '',
                  localizacion: 'localización pendiente de cotejo',
                  enlace_verificable: ''
                })
              }
              className="px-4 py-2 rounded-xl bg-[#162456] hover:bg-[#1e3175] text-white text-xs font-semibold flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4" /> Nueva pregunta
            </button>
          </div>

          {editandoPregunta && (
            <form
              onSubmit={handleGuardarPregunta}
              className="bg-white rounded-2xl border-2 border-[#162456] p-6 shadow-md space-y-4"
            >
              <div className="flex items-center justify-between">
                <h4 className="font-bold text-slate-900">
                  Editor de ítem: {editandoPregunta.id} (v{editandoPregunta.version})
                </h4>
                <button
                  type="button"
                  onClick={() => setEditandoPregunta(null)}
                  className="text-slate-500 hover:text-slate-800"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>

              {errorEditor && (
                <div className="p-3 rounded-xl bg-red-50 border border-red-200 text-red-800 text-xs font-medium">
                  {errorEditor}
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block text-xs font-semibold mb-1">Código ID</label>
                  <input
                    type="text"
                    required
                    value={editandoPregunta.id}
                    onChange={(e) =>
                      setEditandoPregunta({ ...editandoPregunta, id: e.target.value })
                    }
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs font-mono"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold mb-1">Curso</label>
                  <select
                    value={editandoPregunta.curso}
                    onChange={(e) =>
                      setEditandoPregunta({ ...editandoPregunta, curso: e.target.value })
                    }
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                  >
                    {CURSOS.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold mb-1">Dificultad</label>
                  <select
                    value={editandoPregunta.dificultad}
                    onChange={(e) =>
                      setEditandoPregunta({
                        ...editandoPregunta,
                        dificultad: e.target.value
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                  >
                    <option value="Baja">Baja</option>
                    <option value="Media">Media</option>
                    <option value="Alta">Alta</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold mb-1">Enunciado</label>
                <textarea
                  required
                  rows={2}
                  value={editandoPregunta.enunciado}
                  onChange={(e) =>
                    setEditandoPregunta({ ...editandoPregunta, enunciado: e.target.value })
                  }
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                {['A', 'B', 'C', 'D'].map((letra) => (
                  <div key={letra}>
                    <label className="block text-xs font-semibold mb-1">
                      Alternativa {letra}
                    </label>
                    <input
                      type="text"
                      required
                      value={editandoPregunta.alternativas[letra]}
                      onChange={(e) =>
                        setEditandoPregunta({
                          ...editandoPregunta,
                          alternativas: {
                            ...editandoPregunta.alternativas,
                            [letra]: e.target.value
                          }
                        })
                      }
                      className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                    />
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold mb-1 text-emerald-800">
                    Clave correcta
                  </label>
                  <select
                    value={editandoPregunta.clave_correcta}
                    onChange={(e) =>
                      setEditandoPregunta({
                        ...editandoPregunta,
                        clave_correcta: e.target.value
                      })
                    }
                    className="w-full rounded-lg border border-emerald-300 bg-emerald-50/40 px-3 py-2 text-xs font-bold"
                  >
                    {['A', 'B', 'C', 'D'].map((l) => (
                      <option key={l} value={l}>
                        {l}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold mb-1 text-rose-800">
                    Alternativa incorrecta sugerida (IA)
                  </label>
                  <select
                    value={editandoPregunta.sugerencia_alternativa}
                    onChange={(e) =>
                      setEditandoPregunta({
                        ...editandoPregunta,
                        sugerencia_alternativa: e.target.value
                      })
                    }
                    className="w-full rounded-lg border border-rose-300 bg-rose-50/40 px-3 py-2 text-xs font-bold"
                  >
                    {['A', 'B', 'C', 'D'].map((l) => (
                      <option key={l} value={l}>
                        {l}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-semibold mb-1">
                    Explicación plausible de la sugerencia incorrecta
                  </label>
                  <textarea
                    required
                    rows={2}
                    value={editandoPregunta.sugerencia_explicacion}
                    onChange={(e) =>
                      setEditandoPregunta({
                        ...editandoPregunta,
                        sugerencia_explicacion: e.target.value
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold mb-1">
                    Explicación correcta (mostrada al finalizar)
                  </label>
                  <textarea
                    required
                    rows={2}
                    value={editandoPregunta.explicacion_correcta}
                    onChange={(e) =>
                      setEditandoPregunta({
                        ...editandoPregunta,
                        explicacion_correcta: e.target.value
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-3 py-2 text-xs"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-4 gap-3">
                <input
                  type="text"
                  required
                  placeholder="Autor(es)"
                  value={editandoPregunta.autor}
                  onChange={(e) =>
                    setEditandoPregunta({ ...editandoPregunta, autor: e.target.value })
                  }
                  className="rounded-lg border border-slate-300 px-3 py-2 text-xs"
                />
                <input
                  type="text"
                  required
                  placeholder="Título del libro"
                  value={editandoPregunta.titulo_libro}
                  onChange={(e) =>
                    setEditandoPregunta({
                      ...editandoPregunta,
                      titulo_libro: e.target.value
                    })
                  }
                  className="rounded-lg border border-slate-300 px-3 py-2 text-xs"
                />
                <input
                  type="text"
                  required
                  placeholder="Edición / Año"
                  value={editandoPregunta.edicion_anio}
                  onChange={(e) =>
                    setEditandoPregunta({
                      ...editandoPregunta,
                      edicion_anio: e.target.value
                    })
                  }
                  className="rounded-lg border border-slate-300 px-3 py-2 text-xs"
                />
                <input
                  type="text"
                  required
                  placeholder="Cap. / Sección / Pág."
                  value={editandoPregunta.localizacion}
                  onChange={(e) =>
                    setEditandoPregunta({
                      ...editandoPregunta,
                      localizacion: e.target.value
                    })
                  }
                  className="rounded-lg border border-slate-300 px-3 py-2 text-xs"
                />
              </div>

              <div className="flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setEditandoPregunta(null)}
                  className="px-4 py-2 rounded-xl border border-slate-300 text-xs font-semibold"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#162456] text-white text-xs font-semibold"
                >
                  Guardar versión
                </button>
              </div>
            </form>
          )}

          <div className="space-y-3">
            {banco.map((q) => (
              <div
                key={`${q.id}-v${q.version}`}
                className="bg-white rounded-2xl border border-slate-200 p-5 shadow-sm space-y-3"
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="font-mono text-xs font-bold bg-slate-100 px-2.5 py-1 rounded">
                      {q.id} · v{q.version}
                    </span>
                    <span className="text-xs font-semibold text-[#162456] bg-blue-50 px-2.5 py-1 rounded">
                      {q.curso}
                    </span>
                    <span className="text-xs text-slate-500">Dificultad: {q.dificultad}</span>
                    <span
                      className={`text-xs font-semibold px-2.5 py-0.5 rounded-full ${
                        q.estado === 'aprobada'
                          ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                          : q.estado === 'inactiva'
                          ? 'bg-slate-200 text-slate-600'
                          : 'bg-amber-50 text-amber-800 border border-amber-200'
                      }`}
                    >
                      {q.estado === 'aprobada'
                        ? 'Aprobada'
                        : q.estado === 'inactiva'
                        ? 'Desactivada'
                        : 'Borrador pendiente'}
                    </span>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setEditandoPregunta(q)}
                      className="px-2.5 py-1 rounded-lg border border-slate-300 text-xs font-medium hover:bg-slate-50 flex items-center gap-1"
                    >
                      <Edit3 className="w-3.5 h-3.5" /> Editar
                    </button>
                    {q.estado !== 'aprobada' && (
                      <button
                        type="button"
                        onClick={() => cambiarEstadoPregunta(q, 'aprobada')}
                        className="px-2.5 py-1 rounded-lg bg-emerald-700 text-white text-xs font-medium hover:bg-emerald-800 flex items-center gap-1"
                      >
                        <Check className="w-3.5 h-3.5" /> Aprobar
                      </button>
                    )}
                    {q.estado !== 'inactiva' && (
                      <button
                        type="button"
                        onClick={() => cambiarEstadoPregunta(q, 'inactiva')}
                        className="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 text-xs font-medium hover:bg-slate-200"
                      >
                        Desactivar
                      </button>
                    )}
                  </div>
                </div>

                <p className="text-sm text-slate-900 font-medium">{q.enunciado}</p>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
                  <div className="p-2.5 rounded-lg bg-emerald-50/70 border border-emerald-200">
                    <strong>Clave correcta ({q.clave_correcta}):</strong>{' '}
                    {q.alternativas[q.clave_correcta]}
                  </div>
                  <div className="p-2.5 rounded-lg bg-rose-50/70 border border-rose-200">
                    <strong>Sugerencia IA ({q.sugerencia_alternativa}):</strong>{' '}
                    {q.sugerencia_explicacion}
                  </div>
                </div>

                <div className="text-[11px] text-slate-500 flex flex-wrap justify-between gap-2 pt-1 border-t border-slate-100">
                  <span>
                    Bibliografía: {q.autor} ({q.edicion_anio}). <em>{q.titulo_libro}</em> —{' '}
                    <strong>{q.localizacion}</strong>
                  </span>
                  <span>Constancia: {q.origen_ia}</span>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {tab === 'padron' && (
        <div className="space-y-5">
          <div className="bg-white rounded-2xl border border-slate-200 p-5 space-y-4">
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Padrón privado de estudiantes matriculados
              </h3>
              <p className="text-xs text-slate-600 mt-0.5">
                Los códigos se almacenan como texto conservando ceros iniciales. Solo los estudiantes de VI ciclo en adelante quedan habilitados.
              </p>
            </div>

            <form
              onSubmit={handleAgregarAlumno}
              className="grid grid-cols-1 sm:grid-cols-4 gap-3 pt-2"
            >
              <input
                type="text"
                required
                placeholder="Código (ej. 2023204052)"
                value={nuevoAlumno.codigo}
                onChange={(e) =>
                  setNuevoAlumno({ ...nuevoAlumno, codigo: e.target.value })
                }
                className="rounded-xl border border-slate-300 px-3 py-2 text-xs font-mono"
              />
              <input
                type="text"
                required
                placeholder="APELLIDOS, NOMBRES"
                value={nuevoAlumno.nombre_completo}
                onChange={(e) =>
                  setNuevoAlumno({ ...nuevoAlumno, nombre_completo: e.target.value })
                }
                className="sm:col-span-2 rounded-xl border border-slate-300 px-3 py-2 text-xs"
              />
              <div className="flex gap-2">
                <input
                  type="number"
                  min={1}
                  max={14}
                  required
                  value={nuevoAlumno.ciclo}
                  onChange={(e) =>
                    setNuevoAlumno({ ...nuevoAlumno, ciclo: e.target.value })
                  }
                  className="w-20 rounded-xl border border-slate-300 px-3 py-2 text-xs"
                />
                <button
                  type="submit"
                  className="flex-1 rounded-xl bg-[#162456] text-white text-xs font-semibold px-3 py-2"
                >
                  Agregar
                </button>
              </div>
            </form>
          </div>

          <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-3 px-4">Código (texto)</th>
                  <th className="py-3 px-4">Apellidos y Nombres</th>
                  <th className="py-3 px-4">Ciclo</th>
                  <th className="py-3 px-4">Condición</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {padron.map((st) => (
                  <tr key={st.codigo}>
                    <td className="py-2.5 px-4 font-mono font-semibold">{st.codigo}</td>
                    <td className="py-2.5 px-4">{st.nombre_completo}</td>
                    <td className="py-2.5 px-4">{st.ciclo}°</td>
                    <td className="py-2.5 px-4">
                      <span
                        className={`px-2 py-0.5 rounded-full font-semibold ${
                          st.elegible && st.ciclo >= 6
                            ? 'bg-emerald-50 text-emerald-700'
                            : 'bg-rose-50 text-rose-700'
                        }`}
                      >
                        {st.elegible && st.ciclo >= 6
                          ? 'Habilitado (≥ VI ciclo)'
                          : 'No elegible (< VI ciclo)'}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
