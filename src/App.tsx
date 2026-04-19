/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, useEffect } from 'react';
import { 
  Plus, Minus, Book, Pencil, Eye, Layout, ChevronDown, 
  Download, FileText, Search, Image as ImageIcon, 
  Sparkles, RefreshCcw, CheckCircle2, GraduationCap,
  Calculator, Languages, Leaf, Heart, Palette, Trash2
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { GoogleGenAI, Type } from "@google/genai";
import { jsPDF } from "jspdf";
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  AlignmentType, 
  HeadingLevel,
  BorderStyle
} from "docx";
import html2canvas from 'html2canvas';

import { cn } from './lib/utils';

// --- Constants & Types ---

const GRADES = [1, 2, 3, 4, 5];
const EXAM_TYPES = [
  { id: 'mid_hk1', label: 'Giữa HK1' },
  { id: 'end_hk1', label: 'Cuối HK1' },
  { id: 'mid_hk2', label: 'Giữa HK2' },
  { id: 'end_hk2', label: 'Cuối HK2' },
];

const SUBJECTS = [
  { id: 'math', label: 'Toán', icon: Calculator, color: 'bg-emerald-50 text-primary border-emerald-100' },
  { id: 'language', label: 'Tiếng Việt', icon: Book, color: 'bg-secondary/10 text-secondary border-secondary/20' },
  { id: 'english', label: 'Tiếng Anh', icon: Languages, color: 'bg-blue-50 text-blue-600 border-blue-100' },
  { id: 'science', label: 'Tự nhiên & Xã hội', icon: Leaf, color: 'bg-primary/10 text-primary border-primary/20' },
  { id: 'ethics', label: 'Đạo đức', icon: Heart, color: 'bg-amber-50 text-amber-600 border-amber-100' },
  { id: 'arts', label: 'Nghệ thuật', icon: Palette, color: 'bg-accent/20 text-ink border-accent/30' },
];

const DIFFICULTIES = [
  { id: 'easy', label: 'Dễ' },
  { id: 'medium', label: 'Trung bình' },
  { id: 'hard', label: 'Khó' },
];

interface Question {
  id: string;
  type: 'multiple_choice' | 'essay';
  content: string;
  options?: string[];
  answer: string;
  explanation: string;
  svg?: string; // For geometric shapes
}

interface ExamSet {
  id: string;
  title: string;
  questions: Question[];
  metadata: {
    grade: number;
    subject: string;
    examType: string;
    year: string;
    difficulty: string;
  };
}

// --- App Component ---

export default function App() {
  const [activeTab, setActiveTab] = useState<'create' | 'sample' | 'view'>('create');
  const [year, setYear] = useState('2024-2025');
  const [selectedExamType, setSelectedExamType] = useState('end_hk1');
  const [selectedGrade, setSelectedGrade] = useState(3);
  const [selectedSubject, setSelectedSubject] = useState('math');
  const [difficulty, setDifficulty] = useState('medium');
  const [mcCount, setMcCount] = useState(8);
  const [essayCount, setEssayCount] = useState(4);
  const [variantCount, setVariantCount] = useState(3);
  const [useWebSearch, setUseWebSearch] = useState(true);
  const [generateIllustrations, setGenerateIllustrations] = useState(true);
  const [isGenerating, setIsGenerating] = useState(false);
  const [generatedExams, setGeneratedExams] = useState<ExamSet[]>([]);
  const [selectedExamIndex, setSelectedExamIndex] = useState(0);
  const [showAnswers, setShowAnswers] = useState(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const scrollRef = useRef<HTMLDivElement>(null);
  const examPreviewRef = useRef<HTMLDivElement>(null);

  const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

  // --- Functions ---

  const handleCreateExams = async () => {
    setIsGenerating(true);
    setActiveTab('view');
    setGeneratedExams([]);

    try {
      const subjectLabel = SUBJECTS.find(s => s.id === selectedSubject)?.label;
      const examTypeLabel = EXAM_TYPES.find(t => t.id === selectedExamType)?.label;

      const prompt = `
        Tạo ${variantCount} đề thi khác nhau cho môn ${subjectLabel}, lớp ${selectedGrade}, kì thi ${examTypeLabel}, năm học ${year}.
        Chương trình: Kết nối tri thức với cuộc sống (Việt Nam).
        Cấu trúc mỗi đề:
        - Số câu trắc nghiệm: ${mcCount}
        - Số câu tự luận: ${essayCount}
        Độ khó: ${difficulty}.
        
        Yêu cầu đặc biệt:
        1. Nội dung bám sát kiến thức trọng tâm của chương trình Kết nối tri thức.
        2. Nếu là môn Toán, hãy tạo các bài toán có thể bao gồm hình học (mô tả bằng mã SVG đơn giản nếu cần minh họa, ví dụ hình tam giác ABC, hình vuông, hình tròn có bán kính...).
        3. Nếu người dùng có gửi ảnh đính kèm, hãy phân tích đề thi trong ảnh và tạo các đề tương tự về mức độ kiến thức và phong cách câu hỏi.
        4. Câu hỏi phong phú, tránh lặp lại giữa các đề.
        5. Trả về định dạng JSON theo schema:
           {
             "exams": [
               {
                 "title": "Đề thi số ...",
                 "questions": [
                   {
                     "type": "multiple_choice" | "essay",
                     "content": "Nội dung câu hỏi...",
                     "options": ["A...", "B...", "C...", "D..."] (chỉ cho trắc nghiệm),
                     "answer": "Đáp án đúng",
                     "explanation": "Giải thích chi tiết",
                     "svg": "<svg>...</svg>" (nếu có hình vẽ hoặc minh họa con vật bằng hình học đơn giản)
                   }
                 ]
               }
             ]
           }
      `;

      let contents: any[] = [{ text: prompt }];

      // Handle file uploads
      if (fileInputRef.current?.files && fileInputRef.current.files.length > 0) {
        const files = Array.from(fileInputRef.current.files);
        for (const file of files) {
          const base64 = await new Promise<string>((resolve) => {
            const reader = new FileReader();
            reader.onload = () => resolve((reader.result as string).split(',')[1]);
            reader.readAsDataURL(file);
          });
          contents.push({
            inlineData: {
              mimeType: file.type,
              data: base64
            }
          });
        }
      }

      const response = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: { parts: contents },
        config: {
          responseMimeType: "application/json",
          tools: useWebSearch ? [{ googleSearch: {} }] : undefined,
          toolConfig: { includeServerSideToolInvocations: true }
        }
      });

      const data = JSON.parse(response.text);
      if (data.exams) {
        const formattedExams: ExamSet[] = data.exams.map((e: any, idx: number) => ({
          id: `exam-${Date.now()}-${idx}`,
          title: e.title || `ĐỀ KIỂM TRA MÔN ${subjectLabel.toUpperCase()} - LỚP ${selectedGrade}`,
          questions: e.questions.map((q: any, qIdx: number) => ({
            ...q,
            id: `q-${qIdx}`
          })),
          metadata: {
            grade: selectedGrade,
            subject: selectedSubject,
            examType: selectedExamType,
            year: year,
            difficulty: difficulty
          }
        }));
        setGeneratedExams(formattedExams);
        setSelectedExamIndex(0);
      }
    } catch (error) {
      console.error("Lỗi khi tạo đề:", error);
      alert("Đã có lỗi xảy ra. Hãy thử lại!");
    } finally {
      setIsGenerating(false);
    }
  };

  const downloadPDF = async () => {
    if (!examPreviewRef.current) return;
    
    const doc = new jsPDF('p', 'pt', 'a4');
    const element = examPreviewRef.current;
    
    // Simple implementation using html2canvas
    const canvas = await html2canvas(element, { scale: 2 });
    const imgData = canvas.toDataURL('image/png');
    const imgProps = doc.getImageProperties(imgData);
    const pdfWidth = doc.internal.pageSize.getWidth();
    const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
    
    doc.addImage(imgData, 'PNG', 0, 0, pdfWidth, pdfHeight);
    doc.save(`${generatedExams[selectedExamIndex].title}.pdf`);
  };

  const downloadWord = async () => {
    const exam = generatedExams[selectedExamIndex];
    if (!exam) return;

    const sections = [];
    
    // Header
    sections.push(new Paragraph({
      children: [
        new TextRun({ text: "BỘ GIÁO DỤC VÀ ĐÀO TẠO", bold: true, size: 24 }),
      ],
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 }
    }));

    sections.push(new Paragraph({
      children: [
        new TextRun({ text: exam.title.toUpperCase(), bold: true, size: 32 }),
      ],
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 }
    }));

    sections.push(new Paragraph({
      children: [
        new TextRun({ text: `Năm học: ${year} | Đối tượng: Lớp ${exam.metadata.grade}`, size: 24 }),
      ],
      alignment: AlignmentType.CENTER,
      spacing: { after: 400 }
    }));

    // Questions
    exam.questions.forEach((q, idx) => {
      sections.push(new Paragraph({
        children: [
          new TextRun({ text: `Câu ${idx + 1}: ${q.content}`, bold: true, size: 24 }),
        ],
        spacing: { before: 200, after: 100 }
      }));

      if (q.type === 'multiple_choice' && q.options) {
        q.options.forEach((opt, oIdx) => {
          sections.push(new Paragraph({
            children: [
              new TextRun({ text: `   ${['A', 'B', 'C', 'D'][oIdx]}. ${opt}`, size: 24 }),
            ],
            spacing: { after: 50 }
          }));
        });
      }

      sections.push(new Paragraph({ text: "", spacing: { after: 200 } }));
    });

    const doc = new Document({
      sections: [{
        properties: {},
        children: sections,
      }],
    });

    const blob = await Packer.toBlob(doc);
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${exam.title}.docx`;
    a.click();
  };

  // --- Sub-components ---

  const Sidebar = () => (
    <div className="w-full lg:w-80 bg-white rounded-3xl p-6 shadow-warm border border-line flex flex-col gap-6 overflow-y-auto max-h-[85vh]">
      <section>
        <h3 className="text-ink font-bold flex items-center gap-2 mb-4">
          <Layout className="w-5 h-5 text-primary" />
          Cài đặt đề thi
        </h3>
        
        <div className="space-y-4">
          <div>
            <label className="text-xs font-bold text-secondary uppercase tracking-wider mb-2 block">NĂM HỌC</label>
            <div className="relative">
              <select 
                value={year}
                onChange={(e) => setYear(e.target.value)}
                className="w-full bg-app-bg border border-line rounded-xl px-4 py-3 text-ink outline-none ring-2 ring-transparent focus:ring-primary transition-all appearance-none font-medium"
              >
                <option>2024-2025</option>
                <option>2023-2024</option>
                <option>2022-2023</option>
              </select>
              <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-secondary pointer-events-none" />
            </div>
          </div>

          <div>
            <label className="text-xs font-bold text-secondary uppercase tracking-wider mb-2 block">KỲ KIỂM TRA</label>
            <div className="grid grid-cols-2 gap-2">
              {EXAM_TYPES.map(type => (
                <button
                  key={type.id}
                  onClick={() => setSelectedExamType(type.id)}
                  className={cn(
                    "px-3 py-2.5 rounded-xl text-sm font-medium transition-all duration-200 border",
                    selectedExamType === type.id 
                      ? "bg-primary text-white border-primary shadow-lg shadow-primary/20" 
                      : "bg-white text-ink border-line hover:border-primary hover:text-primary"
                  )}
                >
                  {type.label}
                </button>
              ))}
            </div>
          </div>

          <div>
            <label className="text-xs font-bold text-secondary uppercase tracking-wider mb-2 block">LỚP</label>
            <div className="flex gap-2">
              {GRADES.map(grade => (
                <button
                  key={grade}
                  onClick={() => setSelectedGrade(grade)}
                  className={cn(
                    "flex-1 py-2.5 rounded-xl text-sm font-bold transition-all border",
                    selectedGrade === grade
                      ? "bg-primary text-white border-primary shadow-lg shadow-primary/20"
                      : "bg-white text-ink border-line hover:border-primary/50"
                  )}
                >
                  {grade}
                </button>
              ))}
            </div>
          </div>

          <div>
            <label className="text-xs font-bold text-secondary uppercase tracking-wider mb-2 block">MÔN HỌC</label>
            <div className="space-y-2">
              {SUBJECTS.map(subject => (
                <button
                  key={subject.id}
                  onClick={() => setSelectedSubject(subject.id)}
                  className={cn(
                    "w-full flex items-center gap-3 p-3 rounded-xl border-2 transition-all group font-medium",
                    selectedSubject === subject.id
                      ? subject.color
                      : "bg-white border-line text-ink hover:border-primary/50"
                  )}
                >
                  <div className={cn(
                    "p-2 rounded-lg transition-colors",
                    selectedSubject === subject.id ? "bg-white/50" : "bg-app-bg group-hover:bg-line/20"
                  )}>
                    <subject.icon className="w-5 h-5" />
                  </div>
                  {subject.label}
                </button>
              ))}
            </div>
          </div>

          <div>
            <label className="text-xs font-bold text-secondary uppercase tracking-wider mb-2 block">ĐỘ KHÓ</label>
            <div className="flex gap-2 p-1 bg-app-bg rounded-xl border border-line">
              {DIFFICULTIES.map(d => (
                <button
                  key={d.id}
                  onClick={() => setDifficulty(d.id)}
                  className={cn(
                    "flex-1 py-1.5 rounded-lg text-xs font-bold transition-all",
                    difficulty === d.id
                      ? "bg-primary text-white shadow-md shadow-primary/10"
                      : "text-secondary hover:text-ink"
                  )}
                >
                  {d.label}
                </button>
              ))}
            </div>
          </div>
        </div>
      </section>

      <section className="space-y-4 pt-4 border-t border-slate-100">
        <div className="flex items-center justify-between">
          <label className="text-xs font-bold text-slate-400 uppercase">SỐ CÂU HỎI</label>
        </div>
        
        <div className="flex gap-4">
          <div className="flex-1 space-y-2">
            <span className="text-[10px] font-bold text-rose-500">TRẮC NGHIỆM</span>
            <div className="flex items-center gap-2">
              <button 
                onClick={() => setMcCount(prev => Math.max(0, prev - 1))}
                className="w-8 h-8 rounded-lg bg-rose-50 text-rose-500 flex items-center justify-center hover:bg-rose-100"
              >
                <Minus className="w-4 h-4" />
              </button>
              <div className="flex-1 text-center font-bold text-slate-700 bg-slate-50 py-1.5 rounded-lg border border-slate-100">
                {mcCount}
              </div>
              <button 
                onClick={() => setMcCount(prev => Math.min(30, prev + 1))}
                className="w-8 h-8 rounded-lg bg-rose-50 text-rose-500 flex items-center justify-center hover:bg-rose-100"
              >
                <Plus className="w-4 h-4" />
              </button>
            </div>
          </div>

          <div className="flex-1 space-y-2">
            <span className="text-[10px] font-bold text-secondary">TỰ LUẬN</span>
            <div className="flex items-center gap-2">
              <button 
                onClick={() => setEssayCount(prev => Math.max(0, prev - 1))}
                className="w-8 h-8 rounded-lg bg-secondary/10 text-secondary flex items-center justify-center hover:bg-secondary/20"
              >
                <Minus className="w-4 h-4" />
              </button>
              <div className="flex-1 text-center font-bold text-ink bg-app-bg py-1.5 rounded-lg border border-line">
                {essayCount}
              </div>
              <button 
                onClick={() => setEssayCount(prev => Math.min(20, prev + 1))}
                className="w-8 h-8 rounded-lg bg-secondary/10 text-secondary flex items-center justify-center hover:bg-secondary/20"
              >
                <Plus className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>

        <div>
          <div className="flex justify-between items-center mb-2">
            <label className="text-xs font-bold text-secondary uppercase">SỐ ĐỀ TẠO</label>
            <span className="text-sm font-bold text-primary">{variantCount}</span>
          </div>
          <input 
            type="range" 
            min="1" 
            max="20" 
            value={variantCount}
            onChange={(e) => setVariantCount(parseInt(e.target.value))}
            className="w-full accent-primary h-1.5 bg-line rounded-lg appearance-none cursor-pointer"
          />
          <div className="flex justify-between text-[10px] text-secondary mt-1 font-medium">
            <span>1</span>
            <span>10</span>
            <span>20</span>
          </div>
        </div>

        <div 
          onClick={() => fileInputRef.current?.click()}
          className="group border-2 border-dashed border-line hover:border-primary rounded-2xl p-4 transition-all cursor-pointer bg-white/50 hover:bg-primary/5"
        >
          <input type="file" ref={fileInputRef} className="hidden" accept="image/*" multiple />
          <div className="flex flex-col items-center gap-2 text-center">
            <ImageIcon className="w-6 h-6 text-secondary group-hover:text-primary transition-colors" />
            <p className="text-xs font-medium text-secondary group-hover:text-ink leading-tight">
              <span className="text-primary font-bold text-sm">Chọn ảnh mẫu</span><br />
              <span className="text-[10px]">AI sẽ tạo đề tương tự phong cách</span>
            </p>
          </div>
        </div>

        <div className="space-y-2">
          <label className={cn(
            "flex items-center gap-3 p-3 rounded-xl border transition-all cursor-pointer font-medium text-xs",
            useWebSearch ? "bg-primary/10 border-primary/20 text-primary" : "bg-app-bg border-line text-secondary"
          )}>
            <input type="checkbox" checked={useWebSearch} onChange={() => setUseWebSearch(!useWebSearch)} className="hidden" />
            <div className={cn("w-4 h-4 rounded border-2 flex items-center justify-center", useWebSearch ? "bg-primary border-primary" : "border-line")}>
              {useWebSearch && <CheckCircle2 className="w-3 h-3 text-white" />}
            </div>
            <Search className="w-4 h-4" />
            Tra cứu web (đúng chương trình)
          </label>

          <label className={cn(
            "flex items-center gap-3 p-3 rounded-xl border transition-all cursor-pointer font-medium text-xs",
            generateIllustrations ? "bg-secondary/10 border-secondary/20 text-secondary" : "bg-app-bg border-line text-secondary"
          )}>
            <input type="checkbox" checked={generateIllustrations} onChange={() => setGenerateIllustrations(!generateIllustrations)} className="hidden" />
            <div className={cn("w-4 h-4 rounded border-2 flex items-center justify-center", generateIllustrations ? "bg-secondary border-secondary" : "border-line")}>
              {generateIllustrations && <CheckCircle2 className="w-3 h-3 text-white" />}
            </div>
            <Palette className="w-4 h-4" />
            Tạo hình minh họa (hình học...)
          </label>
        </div>

        <button 
          onClick={handleCreateExams}
          disabled={isGenerating}
          className="w-full bg-primary hover:bg-primary/90 text-white font-bold py-4 rounded-2xl shadow-xl shadow-primary/20 transition-all flex items-center justify-center gap-3 group relative overflow-hidden"
        >
          {isGenerating ? (
            <RefreshCcw className="w-5 h-5 animate-spin" />
          ) : (
            <>
              <Sparkles className="w-5 h-5 group-hover:scale-110 transition-transform" />
              TẠO {variantCount} ĐỀ THI
            </>
          )}
        </button>
      </section>
    </div>
  );

  return (
    <div className="min-h-screen bg-app-bg text-ink font-sans selection:bg-primary/20 selection:text-ink">
      {/* Header */}
      <header className="bg-white text-primary p-6 md:px-12 sticky top-0 z-40 shadow-sm border-b border-line">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row md:items-center justify-between gap-6">
          <div className="flex items-center gap-4">
            <div className="bg-primary p-3 rounded-2xl shadow-lg rotate-3">
              <GraduationCap className="w-8 h-8 text-white" />
            </div>
            <div>
              <h1 className="text-2xl font-black tracking-tight flex items-center gap-3">
                ĐỀ THI TIỂU HỌC AI
                <span className="text-[10px] font-bold bg-primary/10 px-2 py-0.5 rounded-full uppercase tracking-widest text-primary border border-primary/20">Beta</span>
              </h1>
              <p className="text-xs font-semibold text-secondary flex items-center gap-2 mt-1">
                <Layout className="w-3 h-3 text-accent" />
                Kết nối tri thức với cuộc sống • Lớp 1–5
              </p>
            </div>
          </div>

          <nav className="flex items-center bg-app-bg p-1 rounded-2xl border border-line">
            <button 
              onClick={() => setActiveTab('create')}
              className={cn(
                "flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold transition-all",
                activeTab === 'create' ? "bg-primary text-white shadow-lg" : "text-secondary hover:text-primary hover:bg-white"
              )}
            >
              <Pencil className="w-4 h-4" />
              Tạo đề
            </button>
            <button 
              onClick={() => setActiveTab('sample')}
              className={cn(
                "flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold transition-all",
                activeTab === 'sample' ? "bg-secondary text-white shadow-lg" : "text-secondary hover:text-primary hover:bg-white"
              )}
            >
              <Book className="w-4 h-4" />
              Đề mẫu
            </button>
            <button 
              onClick={() => {
                if (generatedExams.length > 0) setActiveTab('view');
              }}
              className={cn(
                "flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold transition-all",
                activeTab === 'view' ? "bg-primary text-white shadow-lg" : "text-secondary hover:text-primary hover:bg-white",
                generatedExams.length === 0 && "opacity-50 cursor-not-allowed"
              )}
            >
              <Eye className="w-4 h-4" />
              Xem đề
            </button>
          </nav>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto p-4 md:p-8 flex flex-col lg:flex-row gap-8">
        {/* Sidebar */}
        <Sidebar />

        {/* Content Area */}
        <div className="flex-1 flex flex-col gap-6 min-h-[70vh]">
          {activeTab === 'create' && (
            <div className="bg-white rounded-[2rem] p-12 shadow-warm flex flex-col items-center justify-center text-center gap-8 min-h-full border border-line">
              <div className="relative">
                <div className="absolute -inset-4 bg-primary/10 blur-3xl rounded-full animate-pulse" />
                <GraduationCap className="w-32 h-32 text-primary relative" />
              </div>
              <div className="max-w-md">
                <h2 className="text-3xl font-black text-ink mb-4 leading-tight">Chào mừng đến với Đề Thi Tiểu Học AI</h2>
                <p className="text-secondary font-medium leading-relaxed">
                  Chọn năm học, khối lớp và môn học ở thanh bên để bắt đầu tạo những bộ đề thi chuẩn kiến thức chỉ trong giây lát.
                </p>
              </div>
              <div className="flex flex-wrap justify-center gap-4 mt-4">
                <div className="bg-primary/10 px-4 py-2 rounded-xl text-primary text-xs font-bold border border-primary/20">AI Thông Minh</div>
                <div className="bg-secondary/10 px-4 py-2 rounded-xl text-secondary text-xs font-bold border border-secondary/20">Xuất PDF/Word</div>
                <div className="bg-accent/20 px-4 py-2 rounded-xl text-ink text-xs font-bold border border-accent/30">Bám Sát Chương Trình</div>
              </div>
            </div>
          )}

          {activeTab === 'view' && generatedExams.length > 0 && (
            <motion.div 
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="flex flex-col gap-6"
            >
              {/* Exam Variant Selector */}
              <div className="flex items-center gap-4 overflow-x-auto pb-2 scrollbar-hide">
                {generatedExams.map((exam, idx) => (
                  <button
                    key={exam.id}
                    onClick={() => setSelectedExamIndex(idx)}
                    className={cn(
                      "flex-none px-6 py-3 rounded-2xl text-sm font-bold transition-all border-2",
                      selectedExamIndex === idx 
                        ? "bg-primary text-white border-primary shadow-xl shadow-primary/10 scale-105" 
                        : "bg-white text-secondary border-line hover:border-primary/30"
                    )}
                  >
                    Đề {idx + 1}
                  </button>
                ))}
              </div>

              {/* Actions */}
              <div className="bg-white rounded-2xl p-4 flex flex-wrap items-center justify-between gap-4 shadow-warm border border-line">
                <div className="flex items-center gap-2">
                  <span className="text-sm font-bold text-secondary px-3">Thao tác:</span>
                  <button 
                    onClick={downloadPDF}
                    className="flex items-center gap-2 px-4 py-2 rounded-xl bg-app-bg text-primary border border-primary/20 font-bold hover:bg-primary/5 transition-colors text-sm"
                  >
                    <FileText className="w-4 h-4" /> PDF
                  </button>
                  <button 
                    onClick={downloadWord}
                    className="flex items-center gap-2 px-4 py-2 rounded-xl bg-app-bg text-secondary border border-secondary/20 font-bold hover:bg-secondary/5 transition-colors text-sm"
                  >
                    <Download className="w-4 h-4" /> Word
                  </button>
                </div>
                <div className="flex items-center gap-3">
                  <label className="flex items-center gap-2 cursor-pointer group">
                    <span className="text-sm font-bold text-secondary group-hover:text-ink transition-colors">Hiện đáp án</span>
                    <button 
                      onClick={() => setShowAnswers(!showAnswers)}
                      className={cn(
                        "w-12 h-6 rounded-full p-1 transition-all",
                        showAnswers ? "bg-primary" : "bg-line"
                      )}
                    >
                      <div className={cn("w-4 h-4 bg-white rounded-full transition-transform", showAnswers ? "translate-x-6" : "translate-x-0")} />
                    </button>
                  </label>
                  <button 
                    onClick={() => setGeneratedExams([])}
                    className="p-2 rounded-xl text-secondary hover:text-primary hover:bg-primary/10 transition-all"
                  >
                    <Trash2 className="w-5 h-5" />
                  </button>
                </div>
              </div>

              {/* Exam View */}
              <div ref={examPreviewRef} className="bg-white rounded-[2rem] p-12 shadow-warm border border-line min-h-[800px] relative overflow-hidden">
                {/* Decorative background */}
                <div className="absolute top-0 right-0 w-32 h-32 bg-primary/5 rounded-bl-full opacity-50" />
                <div className="absolute bottom-0 left-0 w-48 h-48 bg-secondary/5 rounded-tr-full opacity-50" />

                <div className="relative z-10">
                  {/* Exam Header */}
                  <div className="text-center mb-12 space-y-4">
                    <div className="flex justify-between items-start mb-8 border-b-2 border-line pb-6 text-left">
                      <div className="space-y-1">
                        <p className="font-bold text-ink uppercase tracking-widest text-xs">TRƯỜNG TIỂU HỌC ....................</p>
                        <p className="text-xs font-bold text-secondary">Mã đề: {selectedExamIndex + 1}0{selectedExamIndex + 1}</p>
                      </div>
                      <div className="text-right space-y-1">
                        <p className="font-bold text-ink uppercase text-xs">KIỂM TRA {EXAM_TYPES.find(t => t.id === selectedExamType)?.label.toUpperCase()}</p>
                        <p className="text-xs font-bold text-secondary">Năm học: {year}</p>
                      </div>
                    </div>
                    
                    <h1 className="text-2xl font-black text-ink leading-tight uppercase underline underline-offset-8 decoration-primary/50">
                      MÔN {SUBJECTS.find(s => s.id === selectedSubject)?.label.toUpperCase()} - LỚP {selectedGrade}
                    </h1>
                    <p className="text-secondary font-bold italic text-sm">(Thời gian làm bài: 40 phút)</p>
                    
                    <div className="flex items-center justify-center gap-8 mt-6">
                      <div className="px-8 py-3 bg-app-bg rounded-2xl border border-line">
                        <span className="text-[10px] font-bold text-secondary block mb-1">HỌ VÀ TÊN HỌC SINH</span>
                        <div className="w-48 h-px bg-line mt-4" />
                      </div>
                      <div className="px-8 py-3 bg-primary/10 rounded-2xl border border-primary/20">
                        <span className="text-[10px] font-bold text-primary block mb-1 uppercase tracking-wider">ĐIỂM SỐ</span>
                        <div className="text-2xl font-black text-primary pt-2">/ 10</div>
                      </div>
                    </div>
                  </div>

                  {/* Questions Section */}
                  <div className="space-y-10">
                    <div>
                      <h3 className="text-lg font-black text-slate-900 mb-6 flex items-center gap-3">
                        <span className="w-10 h-10 rounded-full bg-rose-500 text-white flex items-center justify-center text-sm shadow-lg shadow-rose-100">I</span>
                        PHẦN TRẮC NGHIỆM
                      </h3>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-x-12 gap-y-8">
                        {generatedExams[selectedExamIndex].questions
                          .filter(q => q.type === 'multiple_choice')
                          .map((q, idx) => (
                            <div key={q.id} className="space-y-4">
                              <div className="font-bold text-slate-800 leading-relaxed">
                                <span className="text-rose-500 mr-2 uppercase text-sm font-black">Câu {idx + 1}:</span>
                                {q.content}
                              </div>
                              {q.svg && (
                                <div className="bg-slate-50 rounded-xl p-4 flex justify-center border border-slate-100" dangerouslySetInnerHTML={{ __html: q.svg }} />
                              )}
                              <div className="grid grid-cols-2 gap-3">
                                {q.options?.map((opt, oIdx) => (
                                  <div key={oIdx} className="flex items-center gap-3 text-sm font-medium text-slate-600 bg-slate-50/50 p-2 rounded-lg border border-transparent hover:border-indigo-200 transition-all">
                                    <span className="w-7 h-7 rounded-lg bg-white shadow-sm flex items-center justify-center border border-slate-200 font-bold text-indigo-500">
                                      {['A', 'B', 'C', 'D'][oIdx]}
                                    </span>
                                    {opt}
                                  </div>
                                ))}
                              </div>
                              {showAnswers && (
                                <motion.div 
                                  initial={{ opacity: 0, height: 0 }}
                                  animate={{ opacity: 1, height: 'auto' }}
                                  className="p-3 rounded-xl bg-emerald-50 border border-emerald-100 text-emerald-700 text-xs font-bold"
                                >
                                  <span className="text-emerald-500 mr-2">✓ Đáp án:</span> {q.answer}
                                </motion.div>
                              )}
                            </div>
                          ))}
                      </div>
                    </div>

                    <div className="pt-8 border-t border-slate-100">
                      <h3 className="text-lg font-black text-slate-900 mb-6 flex items-center gap-3">
                        <span className="w-10 h-10 rounded-full bg-indigo-500 text-white flex items-center justify-center text-sm shadow-lg shadow-indigo-100">II</span>
                        PHẦN TỰ LUẬN
                      </h3>
                      <div className="space-y-8">
                        {generatedExams[selectedExamIndex].questions
                          .filter(q => q.type === 'essay')
                          .map((q, idx) => (
                            <div key={q.id} className="space-y-5">
                              <div className="font-bold text-slate-800 leading-relaxed text-lg">
                                <span className="text-indigo-500 mr-2 uppercase text-sm font-black">Câu {idx + 1}:</span>
                                {q.content}
                              </div>
                              {q.svg && (
                                <div className="bg-slate-50 rounded-xl p-6 flex justify-center border border-slate-100" dangerouslySetInnerHTML={{ __html: q.svg }} />
                              )}
                              <div className="space-y-4">
                                <div className="h-px bg-slate-200 w-full" />
                                <div className="h-px bg-slate-200 w-full opacity-50" />
                                <div className="h-px bg-slate-200 w-full opacity-30" />
                              </div>
                              {showAnswers && (
                                <motion.div 
                                  initial={{ opacity: 0, height: 0 }}
                                  animate={{ opacity: 1, height: 'auto' }}
                                  className="p-4 rounded-xl bg-emerald-50 border border-emerald-100 text-emerald-700 text-sm"
                                >
                                  <p className="font-black mb-2 flex items-center gap-2">
                                    <CheckCircle2 className="w-4 h-4" /> Hướng dẫn giải:
                                  </p>
                                  <p className="font-medium">{q.explanation}</p>
                                  <p className="mt-2 font-bold italic">Đáp số: {q.answer}</p>
                                </motion.div>
                              )}
                            </div>
                          ))}
                      </div>
                    </div>
                  </div>

                  <div className="mt-20 pt-12 border-t-2 border-slate-100 text-center">
                    <p className="text-slate-400 font-bold text-xs uppercase tracking-[0.2em]">-- Hết đề thi --</p>
                    <p className="text-slate-300 text-[10px] mt-2 font-medium">Bản quyền thuộc về Đề Thi Tiểu Học AI • Kết nối tri thức với cuộc sống</p>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'sample' && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              {[1, 2, 3, 4].map(idx => (
                <div key={idx} className="bg-white rounded-3xl p-8 shadow-xl border border-slate-100 group hover:border-indigo-400 transition-all cursor-pointer">
                  <div className="flex items-start justify-between mb-6">
                    <div className="p-4 rounded-2xl bg-indigo-50 text-indigo-500 group-hover:bg-indigo-500 group-hover:text-white transition-all">
                      <Book className="w-8 h-8" />
                    </div>
                    <span className="px-4 py-2 rounded-full bg-slate-50 text-slate-500 text-xs font-bold uppercase">Mẫu tham khảo</span>
                  </div>
                  <h3 className="text-xl font-black text-slate-800 mb-2">Đề thi mẫu Toán {idx + 1}</h3>
                  <p className="text-sm font-medium text-slate-500 mb-6 leading-relaxed">Bộ đề thi mẫu bám sát theo chương trình chuẩn năm học 2024-2025 giúp giáo viên dễ dàng biên soạn.</p>
                  <button className="w-full py-4 rounded-2xl bg-slate-50 text-slate-800 font-bold group-hover:bg-indigo-500 group-hover:text-white transition-all flex items-center justify-center gap-2">
                    <Layout className="w-4 h-4" /> Sử dụng mẫu này
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
      </main>

      {/* Footer */}
      <footer className="mt-20 bg-white border-t border-slate-100 py-12 px-6">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row justify-between items-center gap-8">
          <div className="flex items-center gap-3">
             <div className="bg-slate-900 p-2 rounded-xl">
               <GraduationCap className="w-6 h-6 text-white" />
             </div>
             <span className="font-black text-slate-900 tracking-tight">ĐỀ THI TIỂU HỌC AI</span>
          </div>
          <p className="text-slate-400 text-xs font-medium">© 2026 AI Primary Exam Solution. Tất cả các quyền được bảo lưu.</p>
          <div className="flex gap-6">
            <a href="#" className="text-slate-400 hover:text-indigo-500 transition-colors"><Search className="w-5 h-5" /></a>
            <a href="#" className="text-slate-400 hover:text-indigo-500 transition-colors"><Pencil className="w-5 h-5" /></a>
            <a href="#" className="text-slate-400 hover:text-indigo-500 transition-colors"><GraduationCap className="w-5 h-5" /></a>
          </div>
        </div>
      </footer>

      {/* Loading Overlay */}
      <AnimatePresence>
        {isGenerating && (
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 bg-[#03112E]/90 backdrop-blur-md z-50 flex flex-col items-center justify-center p-8 text-center"
          >
            <motion.div 
              animate={{ 
                scale: [1, 1.1, 1],
                rotate: [0, 5, -5, 0]
              }}
              transition={{ duration: 2, repeat: Infinity }}
              className="bg-white p-6 rounded-3xl shadow-2xl mb-8"
            >
              <GraduationCap className="w-20 h-20 text-indigo-500" />
            </motion.div>
            <h2 className="text-4xl font-black text-white mb-4">Trí tuệ nhân tạo đang làm việc...</h2>
            <p className="text-indigo-200 text-lg font-medium max-w-md">
              Hệ thống đang tra cứu cơ sở dữ liệu và biên soạn {variantCount} bộ đề thi bám sát chương trình Kết nối tri thức. Vui lòng chờ trong giây lát!
            </p>
            <div className="mt-12 flex gap-3">
               <div className="w-3 h-3 rounded-full bg-rose-500 animate-bounce" style={{ animationDelay: '0s' }} />
               <div className="w-3 h-3 rounded-full bg-indigo-500 animate-bounce" style={{ animationDelay: '0.2s' }} />
               <div className="w-3 h-3 rounded-full bg-emerald-500 animate-bounce" style={{ animationDelay: '0.4s' }} />
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}
