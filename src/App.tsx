import React, { useState, useEffect } from 'react';
import { 
  FileText, Save, Download, Plus, Trash2, ChevronRight, ChevronLeft, 
  CheckCircle, AlertCircle, Printer, FileSpreadsheet, FileType, 
  LayoutDashboard, ListChecks, Calendar, Users, Briefcase, Target, 
  ClipboardList, Settings, HelpCircle, History
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { jsPDF } from 'jspdf';
import 'jspdf-autotable';
import { Document, Packer, Paragraph, Table, TableRow, TableCell, WidthType, TextRun, AlignmentType, BorderStyle } from 'docx';
import { saveAs } from 'file-saver';
import * as XLSX from 'xlsx';

// --- Types ---
interface ProgramData {
  id?: number;
  institution_name: string;
  amie_code: string;
  school_year: string;
  responsible: string;
  position: string;
  creation_date: string;
  approved_by: string;
  general_data: {
    program_name: string;
    beneficiaries: string;
    total_teachers: string;
    levels: string;
    modality: string;
    duration: string;
    total_hours: string;
  };
  justification: string;
  objectives: {
    general: string;
    specifics: string[];
  };
  needs_diagnosis: {
    areas: {
      area: string;
      priority: string;
      teachers_count: string;
      instrument: string;
    }[];
    applied_instruments: string[];
  };
  thematic_axes: {
    id: number;
    axis: string;
    description: string;
  }[];
  schedule: {
    id: number;
    topic: string;
    axis: string;
    date: string;
    time: string;
    duration: string;
    modality: string;
    facilitator: string;
    target: string;
  }[];
  methodology: {
    strategy: string;
    description: string;
    frequency: string;
  }[];
  resources: {
    type: string;
    detail: string;
    budget: string;
  }[];
  evaluation: {
    indicator: string;
    instrument: string;
    responsible: string;
    frequency: string;
  }[];
  attendance: {
    id: number;
    name: string;
    area: string;
    observations: string;
  }[];
  commitments: {
    id: number;
    training: string;
    product: string;
    deadline: string;
  }[];
}

const INITIAL_DATA: ProgramData = {
  institution_name: '',
  amie_code: '',
  school_year: '2025 – 2026',
  responsible: '',
  position: '',
  creation_date: new Date().toISOString().split('T')[0],
  approved_by: '',
  general_data: {
    program_name: 'Programa de Capacitación Continua Docente',
    beneficiaries: 'Personal docente de la institución',
    total_teachers: '',
    levels: 'Inicial / Básica / Bachillerato',
    modality: 'Presencial / Virtual / Híbrida',
    duration: 'Octubre 2025 – Julio 2026',
    total_hours: '',
  },
  justification: 'La formación permanente del profesorado constituye un pilar fundamental para la mejora de la calidad educativa. Este programa responde a la necesidad de actualizar competencias pedagógicas, disciplinares, tecnológicas y socioemocionales del cuerpo docente, alineándose con los estándares de calidad educativa y las demandas del contexto actual.',
  objectives: {
    general: 'Fortalecer las competencias profesionales del personal docente mediante un sistema de capacitación continua, planificado y evaluable durante el año lectivo 2025–2026.',
    specifics: [
      'Actualizar las metodologías de enseñanza-aprendizaje con enfoque en pedagogías activas e innovadoras.',
      'Desarrollar competencias digitales para la integración efectiva de tecnología en el aula.',
      'Fortalecer habilidades socioemocionales y de convivencia escolar.',
      'Promover la investigación educativa y la reflexión sobre la práctica docente.',
      'Garantizar el cumplimiento de la normativa vigente en materia de inclusión, evaluación y currículo.'
    ],
  },
  needs_diagnosis: {
    areas: [
      { area: 'Metodologías activas e innovadoras', priority: 'Alta', teachers_count: '', instrument: 'Encuesta' },
      { area: 'Competencias digitales / TIC', priority: 'Media', teachers_count: '', instrument: 'Observación' },
      { area: 'Evaluación formativa', priority: 'Media', teachers_count: '', instrument: 'Autoevaluación' },
      { area: 'Educación inclusiva y NEE', priority: 'Alta', teachers_count: '', instrument: 'Resultados académicos' },
    ],
    applied_instruments: ['Encuesta', 'Observación áulica'],
  },
  thematic_axes: [
    { id: 1, axis: 'Innovación Pedagógica', description: 'ABP, aula invertida, gamificación, aprendizaje cooperativo' },
    { id: 2, axis: 'Competencias Digitales', description: 'Herramientas TIC, IA en educación, plataformas LMS' },
    { id: 3, axis: 'Evaluación para el Aprendizaje', description: 'Evaluación formativa, rúbricas, retroalimentación efectiva' },
    { id: 4, axis: 'Educación Inclusiva', description: 'Adaptaciones curriculares, DUA, atención a la diversidad' },
    { id: 5, axis: 'Convivencia y Bienestar', description: 'Disciplina positiva, habilidades socioemocionales, prevención de violencia' },
    { id: 6, axis: 'Currículo y Planificación', description: 'Microplanificación, interdisciplinariedad, proyectos integradores' },
    { id: 7, axis: 'Investigación y Práctica Reflexiva', description: 'Investigación-acción, comunidades de aprendizaje profesional' },
  ],
  schedule: [
    { id: 1, topic: '', axis: 'Innovación Pedagógica', date: '', time: '', duration: '', modality: 'Presencial', facilitator: '', target: 'Todos los docentes' }
  ],
  methodology: [
    { strategy: 'Talleres prácticos', description: 'Sesiones vivenciales con producción de materiales aplicables al aula', frequency: 'Mensual' },
    { strategy: 'Seminarios temáticos', description: 'Exposiciones especializadas con ponentes internos o externos', frequency: 'Bimestral' },
    { strategy: 'Comunidades de aprendizaje profesional (CAP)', description: 'Grupos de docentes que investigan y reflexionan sobre su práctica', frequency: 'Quincenal' },
    { strategy: 'Observación entre pares', description: 'Visitas áulicas formativas con retroalimentación colaborativa', frequency: 'Trimestral' },
    { strategy: 'Autoformación guiada', description: 'Cursos en línea, lecturas dirigidas, portafolio de evidencias', frequency: 'Permanente' },
    { strategy: 'Mentoría / Acompañamiento', description: 'Docentes experimentados guían a docentes nuevos o en formación', frequency: 'Permanente' },
  ],
  resources: [
    { type: 'Humanos', detail: 'Facilitadores internos y externos, coordinador del programa', budget: '' },
    { type: 'Tecnológicos', detail: 'Computadoras, proyector, plataforma virtual, conectividad', budget: '' },
    { type: 'Materiales', detail: 'Papelería, material impreso, guías, manuales', budget: '' },
    { type: 'Espacios', detail: 'Sala de reuniones, aula de capacitación, laboratorio TIC', budget: '' },
    { type: 'Financieros', detail: 'Honorarios de ponentes externos, certificaciones, refrigerios', budget: '' },
  ],
  evaluation: [
    { indicator: 'Nivel de satisfacción de los participantes', instrument: 'Encuesta de satisfacción', responsible: 'Coordinador del programa', frequency: 'Después de cada sesión' },
    { indicator: 'Nivel de aprendizaje adquirido', instrument: 'Evaluación escrita / producto', responsible: 'Facilitador', frequency: 'Después de cada sesión' },
    { indicator: 'Transferencia al aula', instrument: 'Observación áulica / portafolio', responsible: 'Coordinador pedagógico', frequency: 'Trimestral' },
    { indicator: 'Impacto en resultados de aprendizaje', instrument: 'Análisis comparativo de calificaciones', responsible: 'Junta académica', frequency: 'Quimestral / Semestral' },
  ],
  attendance: [
    { id: 1, name: '', area: '', observations: '' }
  ],
  commitments: [
    { id: 1, training: '', product: '', deadline: '' }
  ]
};

// --- Components ---

const SectionCard = ({ title, icon: Icon, children, active, onClick }: { title: string, icon: any, children: React.ReactNode, active: boolean, onClick: () => void }) => (
  <motion.div 
    layout
    className={`bg-white rounded-2xl border transition-all duration-300 overflow-hidden ${active ? 'border-fuchsia-500 shadow-xl shadow-fuchsia-100' : 'border-slate-200 hover:border-fuchsia-200'}`}
  >
    <button 
      onClick={onClick}
      className="w-full px-6 py-4 flex items-center justify-between text-left focus:outline-none"
    >
      <div className="flex items-center gap-3">
        <div className={`p-2 rounded-lg ${active ? 'bg-gradient-to-br from-fuchsia-500 to-violet-600 text-white' : 'bg-slate-100 text-slate-500'}`}>
          <Icon size={20} />
        </div>
        <h3 className={`font-semibold ${active ? 'text-fuchsia-900' : 'text-slate-700'}`}>{title}</h3>
      </div>
      <ChevronRight size={20} className={`text-slate-400 transition-transform ${active ? 'rotate-90' : ''}`} />
    </button>
    <AnimatePresence>
      {active && (
        <motion.div 
          initial={{ height: 0, opacity: 0 }}
          animate={{ height: 'auto', opacity: 1 }}
          exit={{ height: 0, opacity: 0 }}
          className="px-6 pb-6"
        >
          <div className="pt-2 border-t border-slate-100">
            {children}
          </div>
        </motion.div>
      )}
    </AnimatePresence>
  </motion.div>
);

const InputField = ({ label, value, onChange, placeholder, type = "text" }: { label: string, value: string, onChange: (val: string) => void, placeholder?: string, type?: string }) => (
  <div className="space-y-1.5">
    <label className="text-sm font-medium text-slate-600 ml-1">{label}</label>
    <input 
      type={type}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      placeholder={placeholder}
      className="w-full px-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-fuchsia-500/20 focus:border-fuchsia-500 outline-none transition-all text-slate-800 placeholder:text-slate-400"
    />
  </div>
);

const TextAreaField = ({ label, value, onChange, placeholder, rows = 3 }: { label: string, value: string, onChange: (val: string) => void, placeholder?: string, rows?: number }) => (
  <div className="space-y-1.5">
    <label className="text-sm font-medium text-slate-600 ml-1">{label}</label>
    <textarea 
      value={value}
      onChange={(e) => onChange(e.target.value)}
      placeholder={placeholder}
      rows={rows}
      className="w-full px-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-fuchsia-500/20 focus:border-fuchsia-500 outline-none transition-all text-slate-800 placeholder:text-slate-400 resize-none"
    />
  </div>
);

export default function App() {
  const [data, setData] = useState<ProgramData>(INITIAL_DATA);
  const [activeSection, setActiveSection] = useState<number>(0);
  const [savedPrograms, setSavedPrograms] = useState<ProgramData[]>([]);
  const [isSaving, setIsSaving] = useState(false);
  const [showHistory, setShowHistory] = useState(false);

  useEffect(() => {
    fetchPrograms();
  }, []);

  const fetchPrograms = async () => {
    try {
      const res = await fetch('/api/programs');
      const programs = await res.json();
      setSavedPrograms(programs);
    } catch (error) {
      console.error("Error fetching programs:", error);
    }
  };

  const handleSave = async () => {
    setIsSaving(true);
    try {
      const res = await fetch('/api/programs', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(data),
      });
      if (res.ok) {
        alert("Programa guardado exitosamente");
        fetchPrograms();
      }
    } catch (error) {
      console.error("Error saving program:", error);
      alert("Error al guardar el programa");
    } finally {
      setIsSaving(false);
    }
  };

  const exportToPDF = () => {
    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4'
    });
    const pageWidth = doc.internal.pageSize.getWidth();
    const margin = 20;
    const contentWidth = pageWidth - (margin * 2);

    // Header
    doc.setFontSize(16);
    doc.setFont("helvetica", "bold");
    doc.text("PROGRAMA DE CAPACITACIÓN CONTINUA DOCENTE", pageWidth / 2, 20, { align: 'center' });
    doc.setFontSize(14);
    doc.text(`AÑO LECTIVO ${data.school_year}`, pageWidth / 2, 28, { align: 'center' });
    
    // 1. Datos Institucionales
    doc.setFontSize(11);
    doc.setFont("helvetica", "bold");
    doc.text("1. DATOS INSTITUCIONALES", margin, 40);
    doc.setFontSize(10);
    doc.setFont("helvetica", "normal");
    doc.text(`Institución Educativa: ${data.institution_name}`, margin + 5, 46);
    doc.text(`Código AMIE: ${data.amie_code}`, margin + 5, 52);
    doc.text(`Responsable: ${data.responsible}`, margin + 5, 58);
    doc.text(`Cargo: ${data.position}`, margin + 5, 64);
    doc.text(`Fecha de Elaboración: ${data.creation_date}`, margin + 5, 70);
    doc.text(`Aprobado por: ${data.approved_by}`, margin + 5, 76);

    // 2. Datos Generales
    (doc as any).autoTable({
      startY: 82,
      head: [[{ content: '2. DATOS GENERALES', colSpan: 2, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }]],
      body: [
        ['Nombre del Programa', data.general_data.program_name],
        ['Población beneficiaria', data.general_data.beneficiaries],
        ['Número total de docentes', data.general_data.total_teachers],
        ['Niveles educativos atendidos', data.general_data.levels],
        ['Modalidad', data.general_data.modality],
        ['Duración', data.general_data.duration],
        ['Horas totales', data.general_data.total_hours],
      ],
      theme: 'grid',
      styles: { fontSize: 9, cellPadding: 3 },
      columnStyles: { 0: { fontStyle: 'bold', width: 60 } }
    });

    // 3. Justificación
    let currentY = (doc as any).lastAutoTable.finalY + 10;
    doc.setFont("helvetica", "bold");
    doc.setFontSize(11);
    doc.text("3. JUSTIFICACIÓN", margin, currentY);
    currentY += 6;
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    const splitJust = doc.splitTextToSize(data.justification, contentWidth);
    doc.text(splitJust, margin, currentY);
    currentY += (splitJust.length * 5) + 10;

    // 4. Objetivos
    doc.setFont("helvetica", "bold");
    doc.setFontSize(11);
    doc.text("4. OBJETIVOS", margin, currentY);
    currentY += 6;
    doc.setFontSize(9);
    doc.text("Objetivo General:", margin, currentY);
    doc.setFont("helvetica", "normal");
    const splitObjGen = doc.splitTextToSize(data.objectives.general, contentWidth - 35);
    doc.text(splitObjGen, margin + 35, currentY);
    currentY += (splitObjGen.length * 5) + 5;

    doc.setFont("helvetica", "bold");
    doc.text("Objetivos Específicos:", margin, currentY);
    doc.setFont("helvetica", "normal");
    currentY += 5;
    data.objectives.specifics.forEach(obj => {
      const splitObj = doc.splitTextToSize(`• ${obj}`, contentWidth - 10);
      doc.text(splitObj, margin + 5, currentY);
      currentY += (splitObj.length * 5);
    });

    // 5. Diagnóstico
    (doc as any).autoTable({
      startY: currentY + 10,
      head: [[{ content: '5. DIAGNÓSTICO DE NECESIDADES', colSpan: 4, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Área de Necesidad', 'Prioridad', 'N.° Docentes', 'Instrumento']],
      body: data.needs_diagnosis.areas.map(a => [a.area, a.priority, a.teachers_count, a.instrument]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 6. Ejes Temáticos
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '6. EJES TEMÁTICOS', colSpan: 2, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Eje', 'Descripción']],
      body: data.thematic_axes.map(a => [a.axis, a.description]),
      theme: 'grid',
      styles: { fontSize: 8 },
      columnStyles: { 0: { fontStyle: 'bold', width: 50 } }
    });

    // 7. Cronograma
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '7. CRONOGRAMA DE CAPACITACIONES', colSpan: 5, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Tema', 'Eje', 'Fecha', 'Duración', 'Modalidad']],
      body: data.schedule.map(s => [s.topic, s.axis, s.date, s.duration, s.modality]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 8. Metodología
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '8. METODOLOGÍA', colSpan: 3, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Estrategia', 'Descripción', 'Frecuencia']],
      body: data.methodology.map(m => [m.strategy, m.description, m.frequency]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 9. Recursos
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '9. RECURSOS', colSpan: 3, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Tipo de Recurso', 'Detalle', 'Presupuesto']],
      body: data.resources.map(r => [r.type, r.detail, r.budget]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 10. Evaluación
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '10. EVALUACIÓN Y SEGUIMIENTO', colSpan: 4, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Indicador', 'Instrumento', 'Responsable', 'Frecuencia']],
      body: data.evaluation.map(e => [e.indicator, e.instrument, e.responsible, e.frequency]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 11. Asistencia
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '11. REGISTRO DE ASISTENCIA (RESUMEN)', colSpan: 2, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Nombre del Docente', 'Área / Asignatura']],
      body: data.attendance.map(a => [a.name, a.area]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // 12. Compromisos
    (doc as any).autoTable({
      startY: (doc as any).lastAutoTable.finalY + 10,
      head: [[{ content: '12. COMPROMISOS Y PRODUCTOS', colSpan: 3, styles: { halign: 'left', fillColor: [240, 240, 240], textColor: [0, 0, 0], fontStyle: 'bold' } }],
             ['Capacitación', 'Producto / Evidencia', 'Fecha Entrega']],
      body: data.commitments.map(c => [c.training, c.product, c.deadline]),
      theme: 'grid',
      styles: { fontSize: 8 }
    });

    // Signatures
    let finalY = (doc as any).lastAutoTable.finalY + 30;
    if (finalY > 260) {
      doc.addPage();
      finalY = 40;
    }
    
    doc.line(margin, finalY, margin + 60, finalY);
    doc.setFont("helvetica", "bold");
    doc.text("Responsable del Programa", margin, finalY + 5);
    doc.setFont("helvetica", "normal");
    doc.text(data.responsible, margin, finalY + 10);

    doc.line(pageWidth - margin - 60, finalY, pageWidth - margin, finalY);
    doc.setFont("helvetica", "bold");
    doc.text("Aprobado por", pageWidth - margin - 60, finalY + 5);
    doc.setFont("helvetica", "normal");
    doc.text(data.approved_by, pageWidth - margin - 60, finalY + 10);

    doc.save(`Programa_Capacitacion_${data.institution_name || 'Docente'}.pdf`);
  };

  const exportToExcel = () => {
    const wb = XLSX.utils.book_new();
    
    // Sheet 1: General Info & Objectives (Items 1, 2, 3, 4)
    const generalInfo = [
      ["PROGRAMA DE CAPACITACIÓN CONTINUA DOCENTE"],
      [`AÑO LECTIVO ${data.school_year}`],
      [""],
      ["1. DATOS INSTITUCIONALES"],
      ["Institución", data.institution_name],
      ["AMIE", data.amie_code],
      ["Responsable", data.responsible],
      ["Cargo", data.position],
      ["Fecha", data.creation_date],
      ["Aprobado por", data.approved_by],
      [""],
      ["2. DATOS GENERALES"],
      ["Campo", "Descripción"],
      ["Nombre del Programa", data.general_data.program_name],
      ["Población beneficiaria", data.general_data.beneficiaries],
      ["Número total de docentes", data.general_data.total_teachers],
      ["Niveles educativos", data.general_data.levels],
      ["Modalidad", data.general_data.modality],
      ["Duración", data.general_data.duration],
      ["Horas totales", data.general_data.total_hours],
      [""],
      ["3. JUSTIFICACIÓN"],
      [data.justification],
      [""],
      ["4. OBJETIVOS"],
      ["General", data.objectives.general],
      ["Específicos"],
      ...data.objectives.specifics.map(obj => ["", obj])
    ];
    const ws1 = XLSX.utils.aoa_to_sheet(generalInfo);
    XLSX.utils.book_append_sheet(wb, ws1, "1-4 Info General");

    // Sheet 2: Diagnosis (Item 5)
    const diagnosisData = [
      ["5. DIAGNÓSTICO DE NECESIDADES"],
      [""],
      ["Área", "Prioridad", "N.° Docentes", "Instrumento"],
      ...data.needs_diagnosis.areas.map(a => [a.area, a.priority, a.teachers_count, a.instrument]),
      [""],
      ["Instrumentos Aplicados"],
      ...data.needs_diagnosis.applied_instruments.map(i => [i])
    ];
    const ws2 = XLSX.utils.aoa_to_sheet(diagnosisData);
    XLSX.utils.book_append_sheet(wb, ws2, "5 Diagnóstico");

    // Sheet 3: Thematic Axes (Item 6)
    const axesData = [
      ["6. EJES TEMÁTICOS"],
      [""],
      ["Eje", "Descripción"],
      ...data.thematic_axes.map(a => [a.axis, a.description])
    ];
    const ws3 = XLSX.utils.aoa_to_sheet(axesData);
    XLSX.utils.book_append_sheet(wb, ws3, "6 Ejes Temáticos");

    // Sheet 4: Schedule (Item 7)
    const scheduleData = [
      ["7. CRONOGRAMA DE CAPACITACIONES"],
      [""],
      ["Tema", "Eje Temático", "Fecha", "Horario", "Duración", "Modalidad", "Facilitador", "Dirigido a"],
      ...data.schedule.map(s => [s.topic, s.axis, s.date, s.time, s.duration, s.modality, s.facilitator, s.target])
    ];
    const ws4 = XLSX.utils.aoa_to_sheet(scheduleData);
    XLSX.utils.book_append_sheet(wb, ws4, "7 Cronograma");

    // Sheet 5: Methodology & Resources (Items 8, 9)
    const methResData = [
      ["8. METODOLOGÍA"],
      [""],
      ["Estrategia", "Descripción", "Frecuencia"],
      ...data.methodology.map(m => [m.strategy, m.description, m.frequency]),
      [""],
      ["9. RECURSOS"],
      [""],
      ["Tipo", "Detalle", "Presupuesto"],
      ...data.resources.map(r => [r.type, r.detail, r.budget])
    ];
    const ws5 = XLSX.utils.aoa_to_sheet(methResData);
    XLSX.utils.book_append_sheet(wb, ws5, "8-9 Metodología y Rec");

    // Sheet 6: Evaluation (Item 10)
    const evalData = [
      ["10. EVALUACIÓN Y SEGUIMIENTO"],
      [""],
      ["Indicador", "Instrumento", "Responsable", "Frecuencia"],
      ...data.evaluation.map(e => [e.indicator, e.instrument, e.responsible, e.frequency])
    ];
    const ws6 = XLSX.utils.aoa_to_sheet(evalData);
    XLSX.utils.book_append_sheet(wb, ws6, "10 Evaluación");

    // Sheet 7: Attendance (Item 11)
    const attendanceData = [
      ["11. REGISTRO DE ASISTENCIA"],
      [""],
      ["Nombres y Apellidos", "Área / Asignatura", "Observaciones"],
      ...data.attendance.map(a => [a.name, a.area, a.observations])
    ];
    const ws7 = XLSX.utils.aoa_to_sheet(attendanceData);
    XLSX.utils.book_append_sheet(wb, ws7, "11 Asistencia");

    // Sheet 8: Commitments (Item 12)
    const commitmentsData = [
      ["12. COMPROMISOS Y PRODUCTOS"],
      [""],
      ["Capacitación", "Producto / Evidencia", "Fecha Entrega"],
      ...data.commitments.map(c => [c.training, c.product, c.deadline])
    ];
    const ws8 = XLSX.utils.aoa_to_sheet(commitmentsData);
    XLSX.utils.book_append_sheet(wb, ws8, "12 Compromisos");

    XLSX.writeFile(wb, `Programa_Capacitacion_${data.institution_name || 'Docente'}.xlsx`);
  };

  const exportToWord = async () => {
    const doc = new Document({
      sections: [{
        properties: {
          page: {
            size: {
              width: 11906, // A4 width in twips
              height: 16838, // A4 height in twips
            },
            margin: {
              top: 1440,
              right: 1440,
              bottom: 1440,
              left: 1440,
            }
          }
        },
        children: [
          new Paragraph({
            children: [new TextRun({ text: "PROGRAMA DE CAPACITACIÓN CONTINUA DOCENTE", bold: true, size: 32 })],
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 }
          }),
          new Paragraph({
            children: [new TextRun({ text: `AÑO LECTIVO ${data.school_year}`, bold: true, size: 28 })],
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 }
          }),
          
          new Paragraph({ children: [new TextRun({ text: "1. DATOS INSTITUCIONALES", bold: true, size: 24 })], spacing: { before: 200, after: 200 } }),
          new Paragraph({ children: [new TextRun({ text: `INSTITUCIÓN EDUCATIVA: ${data.institution_name}`, bold: true })] }),
          new Paragraph({ children: [new TextRun({ text: `CÓDIGO AMIE: ${data.amie_code}` })] }),
          new Paragraph({ children: [new TextRun({ text: `RESPONSABLE: ${data.responsible}` })] }),
          new Paragraph({ children: [new TextRun({ text: `CARGO: ${data.position}` })] }),
          new Paragraph({ children: [new TextRun({ text: `FECHA: ${data.creation_date}` })] }),
          new Paragraph({ children: [new TextRun({ text: `APROBADO POR: ${data.approved_by}` })], spacing: { after: 400 } }),
          
          // 2. Datos Generales
          new Paragraph({ children: [new TextRun({ text: "2. DATOS GENERALES", bold: true, size: 24 })], spacing: { before: 200, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Campo", bold: true })] })] }), new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Descripción", bold: true })] })] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Nombre del Programa")] }), new TableCell({ children: [new Paragraph(data.general_data.program_name)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Población beneficiaria")] }), new TableCell({ children: [new Paragraph(data.general_data.beneficiaries)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Número total de docentes")] }), new TableCell({ children: [new Paragraph(data.general_data.total_teachers)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Niveles educativos")] }), new TableCell({ children: [new Paragraph(data.general_data.levels)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Modalidad")] }), new TableCell({ children: [new Paragraph(data.general_data.modality)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Duración")] }), new TableCell({ children: [new Paragraph(data.general_data.duration)] })] }),
              new TableRow({ children: [new TableCell({ children: [new Paragraph("Horas totales")] }), new TableCell({ children: [new Paragraph(data.general_data.total_hours)] })] }),
            ]
          }),

          // 3. Justificación
          new Paragraph({ children: [new TextRun({ text: "3. JUSTIFICACIÓN", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Paragraph({ children: [new TextRun({ text: data.justification })], spacing: { after: 200 } }),

          // 4. Objetivos
          new Paragraph({ children: [new TextRun({ text: "4. OBJETIVOS", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Paragraph({ children: [new TextRun({ text: "Objetivo General:", bold: true })], spacing: { after: 100 } }),
          new Paragraph({ children: [new TextRun({ text: data.objectives.general })], spacing: { after: 200 } }),
          new Paragraph({ children: [new TextRun({ text: "Objetivos Específicos:", bold: true })], spacing: { after: 100 } }),
          ...data.objectives.specifics.map(obj => new Paragraph({ children: [new TextRun({ text: `• ${obj}` })], spacing: { after: 50 } })),

          // 5. Diagnóstico
          new Paragraph({ children: [new TextRun({ text: "5. DIAGNÓSTICO DE NECESIDADES", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Área", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Prioridad", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "N.° Docentes", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Instrumento", bold: true })] })] }),
              ]}),
              ...data.needs_diagnosis.areas.map(a => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(a.area)] }),
                new TableCell({ children: [new Paragraph(a.priority)] }),
                new TableCell({ children: [new Paragraph(a.teachers_count)] }),
                new TableCell({ children: [new Paragraph(a.instrument)] }),
              ]}))
            ]
          }),

          // 6. Ejes Temáticos
          new Paragraph({ children: [new TextRun({ text: "6. EJES TEMÁTICOS", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Eje", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Descripción", bold: true })] })] }),
              ]}),
              ...data.thematic_axes.map(a => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(a.axis)] }),
                new TableCell({ children: [new Paragraph(a.description)] }),
              ]}))
            ]
          }),

          // 7. Cronograma
          new Paragraph({ children: [new TextRun({ text: "7. CRONOGRAMA DE CAPACITACIONES", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tema", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Eje", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Fecha", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Horas", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Modalidad", bold: true })] })] }),
              ]}),
              ...data.schedule.map(s => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(s.topic)] }),
                new TableCell({ children: [new Paragraph(s.axis)] }),
                new TableCell({ children: [new Paragraph(s.date)] }),
                new TableCell({ children: [new Paragraph(s.duration)] }),
                new TableCell({ children: [new Paragraph(s.modality)] }),
              ]}))
            ]
          }),

          // 8. Metodología
          new Paragraph({ children: [new TextRun({ text: "8. METODOLOGÍA", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Estrategia", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Descripción", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Frecuencia", bold: true })] })] }),
              ]}),
              ...data.methodology.map(m => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(m.strategy)] }),
                new TableCell({ children: [new Paragraph(m.description)] }),
                new TableCell({ children: [new Paragraph(m.frequency)] }),
              ]}))
            ]
          }),

          // 9. Recursos
          new Paragraph({ children: [new TextRun({ text: "9. RECURSOS", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Tipo", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Detalle", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Presupuesto", bold: true })] })] }),
              ]}),
              ...data.resources.map(r => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(r.type)] }),
                new TableCell({ children: [new Paragraph(r.detail)] }),
                new TableCell({ children: [new Paragraph(r.budget)] }),
              ]}))
            ]
          }),

          // 10. Evaluación
          new Paragraph({ children: [new TextRun({ text: "10. EVALUACIÓN Y SEGUIMIENTO", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Indicador", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Instrumento", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Responsable", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Frecuencia", bold: true })] })] }),
              ]}),
              ...data.evaluation.map(e => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(e.indicator)] }),
                new TableCell({ children: [new Paragraph(e.instrument)] }),
                new TableCell({ children: [new Paragraph(e.responsible)] }),
                new TableCell({ children: [new Paragraph(e.frequency)] }),
              ]}))
            ]
          }),

          // 11. Asistencia
          new Paragraph({ children: [new TextRun({ text: "11. REGISTRO DE ASISTENCIA", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Nombre", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Área", bold: true })] })] }),
              ]}),
              ...data.attendance.map(a => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(a.name)] }),
                new TableCell({ children: [new Paragraph(a.area)] }),
              ]}))
            ]
          }),

          // 12. Compromisos
          new Paragraph({ children: [new TextRun({ text: "12. COMPROMISOS Y PRODUCTOS", bold: true, size: 24 })], spacing: { before: 400, after: 200 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Capacitación", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Producto", bold: true })] })] }),
                new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Fecha", bold: true })] })] }),
              ]}),
              ...data.commitments.map(c => new TableRow({ children: [
                new TableCell({ children: [new Paragraph(c.training)] }),
                new TableCell({ children: [new Paragraph(c.product)] }),
                new TableCell({ children: [new Paragraph(c.deadline)] }),
              ]}))
            ]
          }),

          // Signatures
          new Paragraph({ children: [new TextRun({ text: "" })], spacing: { before: 800 } }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.NONE },
              bottom: { style: BorderStyle.NONE },
              left: { style: BorderStyle.NONE },
              right: { style: BorderStyle.NONE },
              insideHorizontal: { style: BorderStyle.NONE },
              insideVertical: { style: BorderStyle.NONE },
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    children: [
                      new Paragraph({ border: { top: { color: "auto", space: 1, style: BorderStyle.SINGLE, size: 6 } }, children: [new TextRun({ text: "Responsable del Programa" })] }),
                      new Paragraph({ children: [new TextRun({ text: data.responsible })] }),
                    ],
                  }),
                  new TableCell({
                    children: [
                      new Paragraph({ border: { top: { color: "auto", space: 1, style: BorderStyle.SINGLE, size: 6 } }, children: [new TextRun({ text: "Aprobado por" })] }),
                      new Paragraph({ children: [new TextRun({ text: data.approved_by })] }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Programa_Capacitacion_${data.institution_name || 'Docente'}.docx`);
  };

  const addScheduleItem = () => {
    setData({
      ...data,
      schedule: [...data.schedule, { id: Date.now(), topic: '', axis: 'Innovación Pedagógica', date: '', time: '', duration: '', modality: 'Presencial', facilitator: '', target: 'Todos los docentes' }]
    });
  };

  const removeScheduleItem = (id: number) => {
    setData({ ...data, schedule: data.schedule.filter(s => s.id !== id) });
  };

  const addAttendanceItem = () => {
    setData({
      ...data,
      attendance: [...data.attendance, { id: Date.now(), name: '', area: '', observations: '' }]
    });
  };

  const removeAttendanceItem = (id: number) => {
    setData({ ...data, attendance: data.attendance.filter(a => a.id !== id) });
  };

  const sections = [
    { title: "Información Institucional", icon: Briefcase },
    { title: "Datos Generales", icon: LayoutDashboard },
    { title: "Justificación y Objetivos", icon: Target },
    { title: "Diagnóstico de Necesidades", icon: ClipboardList },
    { title: "Ejes Temáticos", icon: ListChecks },
    { title: "Cronograma de Capacitaciones", icon: Calendar },
    { title: "Metodología y Recursos", icon: Settings },
    { title: "Evaluación y Seguimiento", icon: CheckCircle },
    { title: "Registro de Asistencia", icon: Users },
    { title: "Compromisos", icon: History },
  ];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans pb-20 relative overflow-hidden">
      {/* Background Decorative Elements */}
      <div className="absolute top-0 left-0 w-full h-full pointer-events-none overflow-hidden z-0">
        <div className="absolute -top-24 -left-24 w-96 h-96 bg-fuchsia-500/5 rounded-full blur-3xl" />
        <div className="absolute top-1/2 -right-24 w-96 h-96 bg-violet-500/5 rounded-full blur-3xl" />
        <div className="absolute -bottom-24 left-1/2 w-96 h-96 bg-emerald-500/5 rounded-full blur-3xl" />
      </div>

      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-md">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-20 flex items-center justify-between">
          <div className="flex items-center gap-4">
            <div className="bg-gradient-to-br from-fuchsia-600 to-violet-700 p-2.5 rounded-xl text-white shadow-fuchsia-200 shadow-lg">
              <FileText size={24} />
            </div>
            <div>
              <h1 className="text-xl font-black text-slate-900 leading-tight tracking-tight">Capacitación Docente</h1>
              <p className="text-[10px] font-black text-fuchsia-600 uppercase tracking-[0.2em]">Año Lectivo 2025 – 2026</p>
            </div>
          </div>
          
          <div className="hidden md:flex items-center gap-3">
            <button 
              onClick={() => setShowHistory(!showHistory)}
              className="flex items-center gap-2 px-4 py-2 text-slate-600 hover:bg-slate-100 rounded-xl transition-all font-bold"
            >
              <History size={18} />
              Historial
            </button>
            <button 
              onClick={handleSave}
              disabled={isSaving}
              className="flex items-center gap-2 px-6 py-2.5 bg-gradient-to-r from-fuchsia-600 to-violet-600 text-white rounded-xl hover:shadow-lg hover:shadow-fuchsia-200 transition-all font-black shadow-md disabled:opacity-50"
            >
              <Save size={18} />
              {isSaving ? 'Guardando...' : 'Guardar'}
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* Sidebar Navigation */}
          <div className="lg:col-span-4 space-y-3">
            <div className="bg-white p-5 rounded-3xl border border-slate-200 shadow-sm mb-6">
              <h2 className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em] mb-4 px-2">Secciones del Programa</h2>
              <div className="space-y-1.5">
                {sections.map((section, idx) => (
                  <button
                    key={idx}
                    onClick={() => setActiveSection(idx)}
                    className={`w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl transition-all text-left ${activeSection === idx ? 'bg-gradient-to-r from-fuchsia-50 to-violet-50 text-fuchsia-600 font-black shadow-sm' : 'text-slate-600 hover:bg-slate-50'}`}
                  >
                    <section.icon size={18} className={activeSection === idx ? 'text-fuchsia-600' : 'text-slate-400'} />
                    <span className="text-sm">{section.title}</span>
                    {activeSection === idx && <motion.div layoutId="active-pill" className="ml-auto w-2 h-2 rounded-full bg-fuchsia-600 shadow-lg shadow-fuchsia-200" />}
                  </button>
                ))}
              </div>
            </div>

            <div className="bg-gradient-to-br from-slate-900 via-violet-950 to-fuchsia-950 rounded-3xl p-8 text-white shadow-2xl shadow-violet-200 relative overflow-hidden group">
              <div className="absolute top-0 right-0 w-32 h-32 bg-fuchsia-500/10 rounded-full -mr-16 -mt-16 blur-3xl group-hover:bg-fuchsia-500/20 transition-all duration-700" />
              <div className="absolute bottom-0 left-0 w-32 h-32 bg-violet-500/10 rounded-full -ml-16 -mb-16 blur-3xl group-hover:bg-violet-500/20 transition-all duration-700" />
              
              <h3 className="font-black text-xl mb-2 relative z-10">Exportar Documento</h3>
              <p className="text-violet-200 text-sm mb-8 relative z-10 font-medium">Descarga el programa completo en el formato que prefieras.</p>
              <div className="grid grid-cols-3 gap-4 relative z-10">
                <button onClick={exportToPDF} className="flex flex-col items-center gap-3 p-4 bg-white/5 hover:bg-white/10 rounded-2xl transition-all border border-white/10 hover:border-fuchsia-500/30 group/btn">
                  <FileType size={28} className="text-fuchsia-400 group-hover/btn:scale-110 transition-transform" />
                  <span className="text-[9px] font-black uppercase tracking-widest text-fuchsia-200">PDF</span>
                </button>
                <button onClick={exportToWord} className="flex flex-col items-center gap-3 p-4 bg-white/5 hover:bg-white/10 rounded-2xl transition-all border border-white/10 hover:border-violet-500/30 group/btn">
                  <FileText size={28} className="text-violet-400 group-hover/btn:scale-110 transition-transform" />
                  <span className="text-[9px] font-black uppercase tracking-widest text-violet-200">Word</span>
                </button>
                <button onClick={exportToExcel} className="flex flex-col items-center gap-3 p-4 bg-white/5 hover:bg-white/10 rounded-2xl transition-all border border-white/10 hover:border-emerald-500/30 group/btn">
                  <FileSpreadsheet size={28} className="text-emerald-400 group-hover/btn:scale-110 transition-transform" />
                  <span className="text-[9px] font-black uppercase tracking-widest text-emerald-200">Excel</span>
                </button>
              </div>
            </div>
          </div>

          {/* Form Content */}
          <div className="lg:col-span-8 space-y-6">
            <AnimatePresence mode="wait">
              <motion.div
                key={activeSection}
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                transition={{ duration: 0.2 }}
                className="bg-white rounded-[2.5rem] border border-slate-200 shadow-xl shadow-slate-200/50 p-10 relative overflow-hidden"
              >
                <div className="absolute top-0 left-0 w-full h-1.5 bg-gradient-to-r from-fuchsia-500 via-violet-500 to-emerald-500" />
                
                <div className="flex items-center gap-4 mb-10">
                  <div className="p-4 bg-gradient-to-br from-fuchsia-100 to-violet-100 text-fuchsia-600 rounded-2xl shadow-inner">
                    {React.createElement(sections[activeSection].icon, { size: 32 })}
                  </div>
                  <div>
                    <h2 className="text-3xl font-black text-slate-900 tracking-tight">{sections[activeSection].title}</h2>
                    <p className="text-slate-400 text-sm font-medium">Completa los campos requeridos para esta sección.</p>
                  </div>
                </div>

                {activeSection === 0 && (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                    <InputField label="Institución Educativa" value={data.institution_name} onChange={(v) => setData({...data, institution_name: v})} placeholder="Nombre de la escuela/colegio" />
                    <InputField label="Código AMIE" value={data.amie_code} onChange={(v) => setData({...data, amie_code: v})} placeholder="Ej: 17H00000" />
                    <InputField label="Año Lectivo" value={data.school_year} onChange={(v) => setData({...data, school_year: v})} />
                    <InputField label="Responsable del Programa" value={data.responsible} onChange={(v) => setData({...data, responsible: v})} />
                    <InputField label="Cargo" value={data.position} onChange={(v) => setData({...data, position: v})} />
                    <InputField label="Aprobado por" value={data.approved_by} onChange={(v) => setData({...data, approved_by: v})} />
                  </div>
                )}

                {activeSection === 1 && (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                    <InputField label="Nombre del Programa" value={data.general_data.program_name} onChange={(v) => setData({...data, general_data: {...data.general_data, program_name: v}})} />
                    <InputField label="Población Beneficiaria" value={data.general_data.beneficiaries} onChange={(v) => setData({...data, general_data: {...data.general_data, beneficiaries: v}})} />
                    <InputField label="Número Total de Docentes" value={data.general_data.total_teachers} onChange={(v) => setData({...data, general_data: {...data.general_data, total_teachers: v}})} type="number" />
                    <InputField label="Niveles Educativos" value={data.general_data.levels} onChange={(v) => setData({...data, general_data: {...data.general_data, levels: v}})} />
                    <InputField label="Modalidad" value={data.general_data.modality} onChange={(v) => setData({...data, general_data: {...data.general_data, modality: v}})} />
                    <InputField label="Duración Total" value={data.general_data.duration} onChange={(v) => setData({...data, general_data: {...data.general_data, duration: v}})} />
                    <InputField label="Horas Totales" value={data.general_data.total_hours} onChange={(v) => setData({...data, general_data: {...data.general_data, total_hours: v}})} type="number" />
                  </div>
                )}

                {activeSection === 2 && (
                  <div className="space-y-6">
                    <TextAreaField label="Justificación" value={data.justification} onChange={(v) => setData({...data, justification: v})} rows={6} />
                    <TextAreaField label="Objetivo General" value={data.objectives.general} onChange={(v) => setData({...data, objectives: {...data.objectives, general: v}})} rows={3} />
                    <div className="space-y-3">
                      <label className="text-sm font-medium text-slate-600 ml-1">Objetivos Específicos</label>
                      {data.objectives.specifics.map((obj, idx) => (
                        <div key={idx} className="flex gap-2">
                          <input 
                            value={obj} 
                            onChange={(e) => {
                              const newSpecs = [...data.objectives.specifics];
                              newSpecs[idx] = e.target.value;
                              setData({...data, objectives: {...data.objectives, specifics: newSpecs}});
                            }}
                            className="flex-1 px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500/20 outline-none"
                          />
                          <button 
                            onClick={() => {
                              const newSpecs = data.objectives.specifics.filter((_, i) => i !== idx);
                              setData({...data, objectives: {...data.objectives, specifics: newSpecs}});
                            }}
                            className="p-2 text-rose-500 hover:bg-rose-50 rounded-lg transition-all"
                          >
                            <Trash2 size={18} />
                          </button>
                        </div>
                      ))}
                      <button 
                        onClick={() => setData({...data, objectives: {...data.objectives, specifics: [...data.objectives.specifics, '']}})}
                        className="flex items-center gap-2 text-sm font-bold text-indigo-600 hover:text-indigo-700 mt-2"
                      >
                        <Plus size={16} /> Agregar Objetivo
                      </button>
                    </div>
                  </div>
                )}

                {activeSection === 3 && (
                  <div className="space-y-8">
                    <div className="space-y-4">
                      <h3 className="text-lg font-bold text-slate-800">Áreas de Necesidad</h3>
                      <div className="overflow-x-auto">
                        <table className="w-full text-sm">
                          <thead>
                            <tr className="text-slate-400 border-b border-slate-100">
                              <th className="text-left py-3 font-bold uppercase tracking-wider">Área</th>
                              <th className="text-left py-3 font-bold uppercase tracking-wider">Prioridad</th>
                              <th className="text-left py-3 font-bold uppercase tracking-wider">N.° Docentes</th>
                              <th className="text-left py-3 font-bold uppercase tracking-wider">Instrumento</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-50">
                            {data.needs_diagnosis.areas.map((area, idx) => (
                              <tr key={idx}>
                                <td className="py-4 pr-4 font-medium text-slate-700">{area.area}</td>
                                <td className="py-4 pr-4">
                                  <select 
                                    value={area.priority}
                                    onChange={(e) => {
                                      const newAreas = [...data.needs_diagnosis.areas];
                                      newAreas[idx].priority = e.target.value;
                                      setData({...data, needs_diagnosis: {...data.needs_diagnosis, areas: newAreas}});
                                    }}
                                    className="bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 text-xs"
                                  >
                                    <option value="Alta">Alta</option>
                                    <option value="Media">Media</option>
                                    <option value="Baja">Baja</option>
                                  </select>
                                </td>
                                <td className="py-4 pr-4">
                                  <input 
                                    type="number"
                                    value={area.teachers_count}
                                    onChange={(e) => {
                                      const newAreas = [...data.needs_diagnosis.areas];
                                      newAreas[idx].teachers_count = e.target.value;
                                      setData({...data, needs_diagnosis: {...data.needs_diagnosis, areas: newAreas}});
                                    }}
                                    className="w-20 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 text-xs"
                                  />
                                </td>
                                <td className="py-4">
                                  <input 
                                    value={area.instrument}
                                    onChange={(e) => {
                                      const newAreas = [...data.needs_diagnosis.areas];
                                      newAreas[idx].instrument = e.target.value;
                                      setData({...data, needs_diagnosis: {...data.needs_diagnosis, areas: newAreas}});
                                    }}
                                    className="w-full bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 text-xs"
                                  />
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                    <div className="space-y-3">
                      <h3 className="text-lg font-bold text-slate-800">Instrumentos Aplicados</h3>
                      <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
                        {['Encuesta', 'Entrevista', 'Observación áulica', 'Autoevaluación docente', 'Resultados académicos'].map(inst => (
                          <label key={inst} className="flex items-center gap-2 p-3 bg-slate-50 rounded-xl border border-slate-100 cursor-pointer hover:bg-indigo-50 transition-all">
                            <input 
                              type="checkbox"
                              checked={data.needs_diagnosis.applied_instruments.includes(inst)}
                              onChange={(e) => {
                                const newInsts = e.target.checked 
                                  ? [...data.needs_diagnosis.applied_instruments, inst]
                                  : data.needs_diagnosis.applied_instruments.filter(i => i !== inst);
                                setData({...data, needs_diagnosis: {...data.needs_diagnosis, applied_instruments: newInsts}});
                              }}
                              className="w-4 h-4 text-indigo-600 rounded focus:ring-indigo-500"
                            />
                            <span className="text-xs font-medium text-slate-600">{inst}</span>
                          </label>
                        ))}
                      </div>
                    </div>
                  </div>
                )}

                {activeSection === 4 && (
                  <div className="space-y-4">
                    {data.thematic_axes.map((axis, idx) => (
                      <div key={axis.id} className="p-4 bg-slate-50 rounded-2xl border border-slate-100 space-y-2">
                        <div className="flex items-center justify-between">
                          <span className="text-xs font-bold text-indigo-600 uppercase tracking-widest">Eje {axis.id}</span>
                        </div>
                        <input 
                          value={axis.axis}
                          onChange={(e) => {
                            const newAxes = [...data.thematic_axes];
                            newAxes[idx].axis = e.target.value;
                            setData({...data, thematic_axes: newAxes});
                          }}
                          className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-900 font-bold text-lg"
                        />
                        <textarea 
                          value={axis.description}
                          onChange={(e) => {
                            const newAxes = [...data.thematic_axes];
                            newAxes[idx].description = e.target.value;
                            setData({...data, thematic_axes: newAxes});
                          }}
                          rows={2}
                          className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-500 text-sm resize-none"
                        />
                      </div>
                    ))}
                  </div>
                )}

                {activeSection === 5 && (
                  <div className="space-y-6">
                    <div className="overflow-x-auto -mx-8 px-8">
                      <table className="w-full text-sm">
                        <thead>
                          <tr className="text-slate-400 border-b border-slate-100">
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Tema</th>
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Eje</th>
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Fecha</th>
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Horas</th>
                            <th className="py-3 w-10"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50">
                          {data.schedule.map((item, idx) => (
                            <tr key={item.id}>
                              <td className="py-4 pr-4">
                                <input 
                                  value={item.topic} 
                                  onChange={(e) => {
                                    const newSchedule = [...data.schedule];
                                    newSchedule[idx].topic = e.target.value;
                                    setData({...data, schedule: newSchedule});
                                  }}
                                  placeholder="Tema de capacitación"
                                  className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-800 font-medium"
                                />
                              </td>
                              <td className="py-4 pr-4">
                                <select 
                                  value={item.axis}
                                  onChange={(e) => {
                                    const newSchedule = [...data.schedule];
                                    newSchedule[idx].axis = e.target.value;
                                    setData({...data, schedule: newSchedule});
                                  }}
                                  className="bg-transparent border-none focus:ring-0 p-0 text-indigo-600 font-semibold"
                                >
                                  {data.thematic_axes.map(axis => <option key={axis.id} value={axis.axis}>{axis.axis}</option>)}
                                </select>
                              </td>
                              <td className="py-4 pr-4">
                                <input 
                                  type="date"
                                  value={item.date}
                                  onChange={(e) => {
                                    const newSchedule = [...data.schedule];
                                    newSchedule[idx].date = e.target.value;
                                    setData({...data, schedule: newSchedule});
                                  }}
                                  className="bg-transparent border-none focus:ring-0 p-0 text-slate-600"
                                />
                              </td>
                              <td className="py-4 pr-4">
                                <input 
                                  value={item.duration}
                                  onChange={(e) => {
                                    const newSchedule = [...data.schedule];
                                    newSchedule[idx].duration = e.target.value;
                                    setData({...data, schedule: newSchedule});
                                  }}
                                  placeholder="Ej: 4h"
                                  className="w-16 bg-transparent border-none focus:ring-0 p-0 text-slate-600"
                                />
                              </td>
                              <td className="py-4">
                                <button onClick={() => removeScheduleItem(item.id)} className="text-slate-300 hover:text-rose-500 transition-all">
                                  <Trash2 size={16} />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                    <button 
                      onClick={addScheduleItem}
                      className="w-full py-3 border-2 border-dashed border-slate-200 rounded-2xl text-slate-400 hover:border-indigo-300 hover:text-indigo-500 transition-all flex items-center justify-center gap-2 font-bold"
                    >
                      <Plus size={20} /> Agregar Sesión al Cronograma
                    </button>
                  </div>
                )}

                {activeSection === 6 && (
                  <div className="space-y-8">
                    <div className="space-y-4">
                      <h3 className="text-lg font-bold text-slate-800">Metodología de Capacitación</h3>
                      <div className="grid grid-cols-1 gap-4">
                        {data.methodology.map((m, idx) => (
                          <div key={idx} className="p-4 bg-slate-50 rounded-2xl border border-slate-100 grid grid-cols-1 md:grid-cols-3 gap-4">
                            <InputField label="Estrategia" value={m.strategy} onChange={(v) => {
                              const newM = [...data.methodology];
                              newM[idx].strategy = v;
                              setData({...data, methodology: newM});
                            }} />
                            <InputField label="Frecuencia" value={m.frequency} onChange={(v) => {
                              const newM = [...data.methodology];
                              newM[idx].frequency = v;
                              setData({...data, methodology: newM});
                            }} />
                            <div className="md:col-span-3">
                              <TextAreaField label="Descripción" value={m.description} onChange={(v) => {
                                const newM = [...data.methodology];
                                newM[idx].description = v;
                                setData({...data, methodology: newM});
                              }} rows={2} />
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                    <div className="space-y-4">
                      <h3 className="text-lg font-bold text-slate-800">Recursos Necesarios</h3>
                      <div className="grid grid-cols-1 gap-4">
                        {data.resources.map((r, idx) => (
                          <div key={idx} className="p-4 bg-slate-50 rounded-2xl border border-slate-100 grid grid-cols-1 md:grid-cols-3 gap-4">
                            <div className="md:col-span-1">
                              <p className="text-xs font-bold text-indigo-600 uppercase mb-1">{r.type}</p>
                              <InputField label="Detalle" value={r.detail} onChange={(v) => {
                                const newR = [...data.resources];
                                newR[idx].detail = v;
                                setData({...data, resources: newR});
                              }} />
                            </div>
                            <div className="md:col-span-2">
                              <InputField label="Presupuesto Estimado" value={r.budget} onChange={(v) => {
                                const newR = [...data.resources];
                                newR[idx].budget = v;
                                setData({...data, resources: newR});
                              }} placeholder="$ 0.00" />
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>
                )}

                {activeSection === 7 && (
                  <div className="space-y-8">
                    <div className="space-y-4">
                      <h3 className="text-lg font-bold text-slate-800">Evaluación de las Capacitaciones</h3>
                      <div className="grid grid-cols-1 gap-4">
                        {data.evaluation.map((e, idx) => (
                          <div key={idx} className="p-4 bg-slate-50 rounded-2xl border border-slate-100 grid grid-cols-1 md:grid-cols-2 gap-4">
                            <InputField label="Indicador" value={e.indicator} onChange={(v) => {
                              const newE = [...data.evaluation];
                              newE[idx].indicator = v;
                              setData({...data, evaluation: newE});
                            }} />
                            <InputField label="Instrumento" value={e.instrument} onChange={(v) => {
                              const newE = [...data.evaluation];
                              newE[idx].instrument = v;
                              setData({...data, evaluation: newE});
                            }} />
                            <InputField label="Responsable" value={e.responsible} onChange={(v) => {
                              const newE = [...data.evaluation];
                              newE[idx].responsible = v;
                              setData({...data, evaluation: newE});
                            }} />
                            <InputField label="Frecuencia" value={e.frequency} onChange={(v) => {
                              const newE = [...data.evaluation];
                              newE[idx].frequency = v;
                              setData({...data, evaluation: newE});
                            }} />
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>
                )}

                {activeSection === 8 && (
                  <div className="space-y-6">
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
                      <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-1">Total Docentes</p>
                        <p className="text-2xl font-bold text-slate-900">{data.attendance.length}</p>
                      </div>
                    </div>
                    <div className="space-y-4">
                      {data.attendance.map((item, idx) => (
                        <div key={item.id} className="flex flex-wrap md:flex-nowrap gap-4 p-4 bg-slate-50 rounded-2xl border border-slate-100 items-center">
                          <div className="w-8 h-8 bg-white rounded-full flex items-center justify-center text-xs font-bold text-slate-400 border border-slate-200">
                            {idx + 1}
                          </div>
                          <div className="flex-1 min-w-[200px]">
                            <input 
                              value={item.name}
                              onChange={(e) => {
                                const newAtt = [...data.attendance];
                                newAtt[idx].name = e.target.value;
                                setData({...data, attendance: newAtt});
                              }}
                              placeholder="Nombres y Apellidos"
                              className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-800 font-semibold"
                            />
                          </div>
                          <div className="flex-1 min-w-[150px]">
                            <input 
                              value={item.area}
                              onChange={(e) => {
                                const newAtt = [...data.attendance];
                                newAtt[idx].area = e.target.value;
                                setData({...data, attendance: newAtt});
                              }}
                              placeholder="Área / Asignatura"
                              className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-500 text-sm"
                            />
                          </div>
                          <button onClick={() => removeAttendanceItem(item.id)} className="p-2 text-slate-300 hover:text-rose-500 transition-all">
                            <Trash2 size={18} />
                          </button>
                        </div>
                      ))}
                    </div>
                    <button 
                      onClick={addAttendanceItem}
                      className="w-full py-3 border-2 border-dashed border-slate-200 rounded-2xl text-slate-400 hover:border-indigo-300 hover:text-indigo-500 transition-all flex items-center justify-center gap-2 font-bold"
                    >
                      <Plus size={20} /> Registrar Nuevo Docente
                    </button>
                  </div>
                )}

                {activeSection === 9 && (
                  <div className="space-y-6">
                    <div className="overflow-x-auto">
                      <table className="w-full text-sm">
                        <thead>
                          <tr className="text-slate-400 border-b border-slate-100">
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Capacitación</th>
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Producto / Evidencia</th>
                            <th className="text-left py-3 font-bold uppercase tracking-wider">Fecha Entrega</th>
                            <th className="py-3 w-10"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50">
                          {data.commitments.map((item, idx) => (
                            <tr key={item.id}>
                              <td className="py-4 pr-4">
                                <input 
                                  value={item.training} 
                                  onChange={(e) => {
                                    const newCom = [...data.commitments];
                                    newCom[idx].training = e.target.value;
                                    setData({...data, commitments: newCom});
                                  }}
                                  placeholder="Nombre capacitación"
                                  className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-800 font-medium"
                                />
                              </td>
                              <td className="py-4 pr-4">
                                <input 
                                  value={item.product} 
                                  onChange={(e) => {
                                    const newCom = [...data.commitments];
                                    newCom[idx].product = e.target.value;
                                    setData({...data, commitments: newCom});
                                  }}
                                  placeholder="Evidencia esperada"
                                  className="w-full bg-transparent border-none focus:ring-0 p-0 text-slate-600"
                                />
                              </td>
                              <td className="py-4 pr-4">
                                <input 
                                  type="date"
                                  value={item.deadline}
                                  onChange={(e) => {
                                    const newCom = [...data.commitments];
                                    newCom[idx].deadline = e.target.value;
                                    setData({...data, commitments: newCom});
                                  }}
                                  className="bg-transparent border-none focus:ring-0 p-0 text-slate-600"
                                />
                              </td>
                              <td className="py-4">
                                <button 
                                  onClick={() => setData({...data, commitments: data.commitments.filter(c => c.id !== item.id)})}
                                  className="text-slate-300 hover:text-rose-500 transition-all"
                                >
                                  <Trash2 size={16} />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                    <button 
                      onClick={() => setData({...data, commitments: [...data.commitments, { id: Date.now(), training: '', product: '', deadline: '' }]})}
                      className="w-full py-3 border-2 border-dashed border-slate-200 rounded-2xl text-slate-400 hover:border-indigo-300 hover:text-indigo-500 transition-all flex items-center justify-center gap-2 font-bold"
                    >
                      <Plus size={20} /> Agregar Compromiso
                    </button>
                  </div>
                )}

                {/* Navigation Buttons */}
                <div className="flex items-center justify-between mt-12 pt-8 border-t border-slate-100">
                  <button 
                    disabled={activeSection === 0}
                    onClick={() => setActiveSection(activeSection - 1)}
                    className="flex items-center gap-2 px-6 py-3 text-slate-400 hover:text-fuchsia-600 disabled:opacity-30 transition-all font-black uppercase text-xs tracking-widest"
                  >
                    <ChevronLeft size={20} /> Anterior
                  </button>
                  <div className="flex gap-2">
                    {sections.map((_, i) => (
                      <div key={i} className={`w-2 h-2 rounded-full transition-all duration-500 ${activeSection === i ? 'bg-fuchsia-600 w-8 shadow-lg shadow-fuchsia-200' : 'bg-slate-200'}`} />
                    ))}
                  </div>
                  <button 
                    disabled={activeSection === sections.length - 1}
                    onClick={() => setActiveSection(activeSection + 1)}
                    className="flex items-center gap-2 px-8 py-3 bg-slate-900 text-white rounded-2xl hover:bg-fuchsia-600 hover:shadow-xl hover:shadow-fuchsia-200 disabled:opacity-30 transition-all font-black uppercase text-xs tracking-widest"
                  >
                    Siguiente <ChevronRight size={20} />
                  </button>
                </div>
              </motion.div>
            </AnimatePresence>
          </div>
        </div>
      </main>

      {/* History Modal */}
      <AnimatePresence>
        {showHistory && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setShowHistory(false)}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="relative bg-white w-full max-w-2xl rounded-3xl shadow-2xl overflow-hidden"
            >
              <div className="p-8 border-b border-slate-100 flex items-center justify-between bg-gradient-to-r from-fuchsia-50 to-violet-50">
                <h3 className="text-2xl font-black text-slate-900 flex items-center gap-3">
                  <div className="p-2 bg-white rounded-xl shadow-sm">
                    <History className="text-fuchsia-600" />
                  </div>
                  Programas Guardados
                </h3>
                <button onClick={() => setShowHistory(false)} className="p-2 hover:bg-white hover:text-fuchsia-600 rounded-full transition-all bg-slate-100 text-slate-400 shadow-sm">
                  <Plus className="rotate-45" size={24} />
                </button>
              </div>
              <div className="max-h-[60vh] overflow-y-auto p-8 space-y-4">
                {savedPrograms.length === 0 ? (
                  <div className="text-center py-16">
                    <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center mx-auto mb-6">
                      <AlertCircle size={40} className="text-slate-200" />
                    </div>
                    <p className="text-slate-400 font-bold uppercase tracking-widest text-xs">No hay programas guardados aún.</p>
                  </div>
                ) : (
                  savedPrograms.map((p) => (
                    <div 
                      key={p.id} 
                      className="group flex items-center justify-between p-5 bg-white hover:bg-gradient-to-r hover:from-fuchsia-50 hover:to-violet-50 rounded-[2rem] border border-slate-100 hover:border-fuchsia-200 transition-all cursor-pointer shadow-sm hover:shadow-md" 
                      onClick={() => { setData(p); setShowHistory(false); }}
                    >
                      <div className="flex items-center gap-5">
                        <div className="w-14 h-14 bg-gradient-to-br from-fuchsia-500 to-violet-600 rounded-2xl flex items-center justify-center text-white shadow-lg shadow-fuchsia-100 group-hover:scale-110 transition-transform">
                          <FileText size={24} />
                        </div>
                        <div>
                          <p className="font-black text-slate-900 text-lg group-hover:text-fuchsia-700 transition-colors">{p.institution_name || 'Sin nombre'}</p>
                          <p className="text-xs text-slate-400 font-bold uppercase tracking-wider">{p.school_year} • {new Date(p.creation_date).toLocaleDateString()}</p>
                        </div>
                      </div>
                      <div className="w-10 h-10 rounded-full bg-slate-50 flex items-center justify-center text-slate-300 group-hover:bg-fuchsia-600 group-hover:text-white transition-all">
                        <ChevronRight size={20} />
                      </div>
                    </div>
                  ))
                )}
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Footer Info */}
      <footer className="fixed bottom-0 left-0 right-0 bg-white/80 backdrop-blur-md border-t border-slate-200 py-3 px-8 text-center z-20">
        <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em]">
          Ministerio de Educación • Programa de Capacitación Continua 2025–2026
        </p>
      </footer>
    </div>
  );
}
