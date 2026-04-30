import React, { useState, useRef } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  BookOpen, 
  FileText, 
  Layout, 
  Send, 
  Download, 
  Copy, 
  RefreshCw, 
  Printer, 
  GraduationCap,
  AlertCircle,
  CheckCircle2,
  ChevronRight,
  BrainCircuit,
  Upload,
  FileDown,
  X
} from 'lucide-react';
import ReactMarkdown from 'react-markdown';
import { generateExamFromMatrix } from './services/geminiService';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import * as pdfjs from 'pdfjs-dist/build/pdf.mjs';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import { saveAs } from 'file-saver';

// Set up PDF.js worker
pdfjs.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjs.version}/pdf.worker.min.mjs`;

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [matrixText, setMatrixText] = useState('');
  const [subject, setSubject] = useState('Toán');
  const [grade, setGrade] = useState('Lớp 1');
  const [duration, setDuration] = useState('40 phút');
  const [isGenerating, setIsGenerating] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [examContent, setExamContent] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<'input' | 'preview'>('input');
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsExtracting(true);
    setError(null);

    try {
      const extension = file.name.split('.').pop()?.toLowerCase();

      if (extension === 'docx') {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        setMatrixText(prev => prev + (prev ? '\n\n' : '') + result.value);
      } 
      else if (extension === 'xlsx' || extension === 'xls') {
        const arrayBuffer = await file.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer);
        let combinedText = '';
        workbook.SheetNames.forEach(sheetName => {
          const worksheet = workbook.Sheets[sheetName];
          combinedText += XLSX.utils.sheet_to_txt(worksheet) + '\n';
        });
        setMatrixText(prev => prev + (prev ? '\n\n' : '') + combinedText);
      } 
      else if (extension === 'pdf') {
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjs.getDocument({ data: arrayBuffer }).promise;
        let fullText = '';
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageText = textContent.items.map((item: any) => item.str).join(' ');
          fullText += pageText + '\n';
        }
        setMatrixText(prev => prev + (prev ? '\n\n' : '') + fullText);
      } 
      else {
        setError('Định dạng file không được hỗ trợ. Vui lòng sử dụng .docx, .pdf, .xlsx hoặc .xls');
      }
    } catch (err) {
      console.error('Error extracting file:', err);
      setError('Không thể đọc tệp tin. Vui lòng kiểm tra lại định dạng tệp.');
    } finally {
      setIsExtracting(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleGenerate = async () => {
    if (!matrixText.trim()) {
      setError('Vui lòng cung cấp nội dung ma trận đề thi.');
      return;
    }
    
    setIsGenerating(true);
    setError(null);
    setActiveTab('preview');
    
    try {
      const content = await generateExamFromMatrix(matrixText, subject, grade, duration);
      setExamContent(content);
    } catch (err: any) {
      setError(err.message || 'Có lỗi xảy ra trong quá trình tạo đề.');
    } finally {
      setIsGenerating(false);
    }
  };

  const exportToWord = async () => {
    if (!examContent) return;

    // Simple markdown to docx conversion
    // For a real app, this would be more robust
    const sections = examContent.split('\n');
    const children = sections.map(line => {
      if (line.startsWith('## ')) {
        return new Paragraph({
          text: line.replace('## ', ''),
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 400, after: 200 }
        });
      }
      if (line.startsWith('### ')) {
        return new Paragraph({
          text: line.replace('### ', ''),
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 300, after: 150 }
        });
      }
      if (line.startsWith('- ')) {
        return new Paragraph({
          text: line.replace('- ', ''),
          bullet: { level: 0 },
          spacing: { before: 100 }
        });
      }
      return new Paragraph({
        children: [new TextRun(line)],
        spacing: { before: 120 }
      });
    });

    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            text: `ĐỀ KIỂM TRA MÔN ${subject.toUpperCase()}`,
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 }
          }),
          new Paragraph({
            text: `KHỐI: ${grade.toUpperCase()} - THỜI GIAN: ${duration}`,
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 }
          }),
          ...children
        ]
      }]
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `De_thi_${subject}_${grade}.docx`);
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(examContent);
    alert('Đã sao chép vào bộ nhớ tạm!');
  };

  const printExam = () => {
    window.print();
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-50 px-6 py-4 flex items-center justify-between shadow-sm print:hidden">
        <div className="flex items-center gap-3">
          <div className="bg-indigo-600 p-2 rounded-xl text-white">
            <GraduationCap size={24} />
          </div>
          <div>
            <h1 className="text-xl font-bold text-slate-900 tracking-tight">VietExam Master</h1>
            <p className="text-xs text-slate-500 font-medium uppercase tracking-wider">Trợ lý Soạn đề Tiểu học</p>
          </div>
        </div>
        
        <div className="flex items-center gap-2">
           <button 
             onClick={() => {
               setMatrixText('');
               setExamContent('');
               setError(null);
             }}
             className="text-sm font-medium text-slate-600 hover:text-slate-900 px-3 py-2 rounded-lg hover:bg-slate-100 transition-colors"
           >
             Làm mới
           </button>
           <a 
             href="https://ai.studio" 
             target="_blank" 
             rel="noreferrer"
             className="bg-indigo-50 text-indigo-700 text-sm font-semibold px-4 py-2 rounded-lg border border-indigo-100 hover:bg-indigo-100 transition-all flex items-center gap-2"
           >
             <BrainCircuit size={16} />
             Powered by Google Gemini
           </a>
        </div>
      </header>

      <main className="flex-1 flex flex-col lg:flex-row max-w-[1600px] mx-auto w-full p-4 lg:p-6 gap-6">
        {/* Input Sidebar */}
        <div className={cn(
          "w-full lg:w-[450px] flex flex-col gap-6 print:hidden",
          activeTab === 'preview' && "hidden lg:flex"
        )}>
          {/* Configuration Card */}
          <section className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
            <h2 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
              <Layout size={18} className="text-indigo-600" />
              Cấu hình đề thi
            </h2>
            
            <div className="grid grid-cols-2 gap-4">
              <div className="space-y-1.5">
                <label className="text-sm font-semibold text-slate-700">Môn học</label>
                <select 
                  value={subject} 
                  onChange={(e) => setSubject(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 transition-all outline-none"
                >
                  <option>Toán</option>
                  <option>Tiếng Việt</option>
                  <option>Khoa học</option>
                  <option>Lịch sử & Địa lý</option>
                  <option>Đạo đức</option>
                  <option>Tin học</option>
                  <option>Tiếng Anh</option>
                </select>
              </div>
              <div className="space-y-1.5">
                <label className="text-sm font-semibold text-slate-700">Khối lớp</label>
                <select 
                  value={grade} 
                  onChange={(e) => setGrade(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 transition-all outline-none"
                >
                  <option>Lớp 1</option>
                  <option>Lớp 2</option>
                  <option>Lớp 3</option>
                  <option>Lớp 4</option>
                  <option>Lớp 5</option>
                </select>
              </div>
              <div className="space-y-1.5 col-span-2">
                <label className="text-sm font-semibold text-slate-700">Thời gian làm bài</label>
                <input 
                  type="text" 
                  value={duration}
                  onChange={(e) => setDuration(e.target.value)}
                  placeholder="VD: 40 phút, 60 phút..."
                  className="w-full bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 transition-all outline-none"
                />
              </div>
            </div>
          </section>

          {/* Matrix Input Card */}
          <section className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 flex-1 flex flex-col min-h-[400px]">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2">
                <FileText size={18} className="text-indigo-600" />
                Ma trận đề thi
              </h2>
              <button 
                onClick={() => setMatrixText('Ví dụ ma trận:\n- Mạch kiến thức: Số học (4 câu trắc nghiệm NB, 2 câu trắc nghiệm TH, 1 câu tự luận VD)\n- Hình học: (2 câu trắc nghiệm NB, 1 câu tự luận VDC)')}
                className="text-xs text-indigo-600 font-semibold hover:underline"
              >
                Tải ví dụ
              </button>
            </div>

            {/* File Upload Area */}
            <div 
              onClick={() => fileInputRef.current?.click()}
              className="mb-4 bg-indigo-50 border-2 border-dashed border-indigo-200 rounded-xl p-4 flex flex-col items-center justify-center cursor-pointer hover:bg-indigo-100/50 transition-all group"
            >
              <input 
                type="file" 
                ref={fileInputRef} 
                onChange={handleFileUpload}
                accept=".docx,.pdf,.xlsx,.xls"
                className="hidden" 
              />
              {isExtracting ? (
                <div className="flex flex-col items-center gap-2">
                  <RefreshCw size={24} className="text-indigo-600 animate-spin" />
                  <span className="text-xs font-bold text-indigo-600">Đang trích xuất văn bản...</span>
                </div>
              ) : (
                <>
                  <Upload size={24} className="text-indigo-400 group-hover:text-indigo-600 group-hover:-translate-y-1 transition-all" />
                  <span className="text-xs font-bold text-indigo-700 mt-2">Đính kèm ma trận</span>
                  <span className="text-[10px] text-slate-500 mt-1">Hỗ trợ Word, PDF, Excel</span>
                </>
              )}
            </div>
            
            <div className="relative flex-1 flex flex-col">
              <textarea
                className="flex-1 w-full p-4 text-sm bg-slate-50 border border-slate-200 rounded-xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none resize-none font-sans min-h-[150px]"
                placeholder="Dán hoặc tải file ma trận đề thi..."
                value={matrixText}
                onChange={(e) => setMatrixText(e.target.value)}
              />
              {matrixText && (
                <button 
                  onClick={() => setMatrixText('')}
                  className="absolute top-2 right-2 p-1 bg-slate-200 rounded-full text-slate-600 hover:bg-slate-300 transition-all"
                >
                  <X size={14} />
                </button>
              )}
            </div>
            
            <p className="text-[11px] text-slate-500 mt-3 leading-tight italic">
              * AI sẽ phân tích các mạch kiến thức, mức độ nhận thức (NB, TH, VD, VDC) để sinh đề.
            </p>

            <button
              onClick={handleGenerate}
              disabled={isGenerating || isExtracting}
              className={cn(
                "w-full mt-6 py-3.5 px-6 rounded-xl font-bold flex items-center justify-center gap-2 transition-all shadow-md active:scale-95",
                isGenerating 
                  ? "bg-slate-100 text-slate-400 cursor-not-allowed" 
                  : "bg-indigo-600 text-white hover:bg-indigo-700 shadow-indigo-100"
              )}
            >
              {isGenerating ? (
                <>
                  <RefreshCw size={18} className="animate-spin" />
                  Đang phân tích & soạn đề...
                </>
              ) : (
                <>
                  <Send size={18} />
                  Bắt đầu soạn đề
                </>
              )}
            </button>
          </section>
        </div>

        {/* Desktop Switcher for Mobile */}
        <div className="lg:hidden flex bg-white p-1 rounded-xl shadow-sm border border-slate-200 mb-4 print:hidden">
          <button 
            onClick={() => setActiveTab('input')}
            className={cn(
              "flex-1 py-2 text-sm font-bold rounded-lg transition-all",
              activeTab === 'input' ? "bg-indigo-600 text-white shadow-md font-display" : "text-slate-600"
            )}
          >
            Nhập liệu
          </button>
          <button 
            onClick={() => setActiveTab('preview')}
            className={cn(
              "flex-1 py-2 text-sm font-bold rounded-lg transition-all",
              activeTab === 'preview' ? "bg-indigo-600 text-white shadow-md font-display" : "text-slate-600"
            )}
          >
            Xem kết quả
          </button>
        </div>

        {/* Content Area */}
        <div className={cn(
          "flex-1 flex flex-col gap-6",
          activeTab === 'input' && "hidden lg:flex"
        )}>
          {isGenerating ? (
            <div className="flex-1 bg-white rounded-2xl shadow-sm border border-slate-200 p-12 flex flex-col items-center justify-center text-center">
              <div className="relative mb-8">
                <div className="w-20 h-20 border-4 border-indigo-100 border-t-indigo-600 rounded-full animate-spin"></div>
                <div className="absolute inset-0 flex items-center justify-center">
                  <BrainCircuit className="text-indigo-600" size={32} />
                </div>
              </div>
              <h3 className="text-xl font-bold text-slate-800 mb-2">Đang suy luận...</h3>
              <p className="text-slate-500 max-w-sm">
                Tôi đang phân tích ma trận để đảm bảo các câu hỏi phù hợp với chuẩn GDPT 2018 và đặc điểm tâm sinh lý học sinh {grade}.
              </p>
              
              <div className="mt-8 space-y-3 w-full max-w-xs">
                <div className="h-1 bg-slate-100 rounded-full overflow-hidden">
                  <motion.div 
                    className="h-full bg-indigo-600" 
                    animate={{ width: ["0%", "100%"] }} 
                    transition={{ duration: 4, repeat: Infinity, ease: "easeInOut" }}
                  />
                </div>
                <div className="flex justify-between text-[10px] text-slate-400 font-bold uppercase tracking-widest">
                  <span>Phân tích</span>
                  <span>Soạn thảo</span>
                  <span>Kiểm tra</span>
                </div>
              </div>
            </div>
          ) : error ? (
            <div className="flex-1 bg-white rounded-2xl shadow-sm border border-red-100 p-12 flex flex-col items-center justify-center text-center">
              <div className="bg-red-50 p-4 rounded-full text-red-600 mb-4">
                <AlertCircle size={40} />
              </div>
              <h3 className="text-xl font-bold text-slate-800 mb-2">Đã xảy ra lỗi</h3>
              <p className="text-slate-500 max-w-md mb-6">{error}</p>
              <button 
                onClick={handleGenerate}
                className="bg-slate-900 text-white px-6 py-2 rounded-xl font-bold hover:bg-slate-800 transition-all"
              >
                Thử lại
              </button>
            </div>
          ) : examContent ? (
            <div className="flex-1 flex flex-col gap-6">
              {/* Toolbar */}
              <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-200 flex flex-wrap items-center justify-between gap-4 print:hidden">
                <div className="flex items-center gap-2">
                  <div className="bg-green-100 text-green-700 p-2 rounded-lg">
                    <CheckCircle2 size={20} />
                  </div>
                  <div>
                    <p className="text-xs text-slate-500 font-bold uppercase">Trạng thái</p>
                    <p className="text-sm font-bold text-slate-900">Đã hoàn thành đề thi</p>
                  </div>
                </div>
                
                <div className="flex items-center flex-wrap gap-2">
                  <button 
                    onClick={copyToClipboard}
                    className="flex items-center gap-2 px-3 py-2 text-sm font-bold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg hover:bg-slate-100 transition-all active:scale-95"
                  >
                    <Copy size={16} />
                    <span>Sao chép</span>
                  </button>
                  <button 
                    onClick={printExam}
                    className="flex items-center gap-2 px-3 py-2 text-sm font-bold text-slate-700 bg-slate-50 border border-slate-200 rounded-lg hover:bg-slate-100 transition-all active:scale-95"
                  >
                    <Printer size={16} />
                    <span>In nhanh</span>
                  </button>
                  <button 
                    onClick={exportToWord}
                    className="flex items-center gap-2 px-4 py-2 text-sm font-bold text-white bg-indigo-600 rounded-lg hover:bg-indigo-700 transition-all shadow-md shadow-indigo-100 active:scale-95 border-b-2 border-indigo-800"
                  >
                    <FileDown size={16} />
                    <span>Xuất file Word (.docx)</span>
                  </button>
                </div>
              </div>

              {/* Exam Content */}
              <div 
                ref={contentRef}
                className="flex-1 bg-white rounded-2xl shadow-lg border border-slate-200 p-10 overflow-auto max-h-[80vh] markdown-body"
              >
                <ReactMarkdown>{examContent}</ReactMarkdown>
              </div>
              
              <div className="bg-amber-50 border border-amber-200 p-4 rounded-xl flex gap-3 print:hidden">
                <AlertCircle className="text-amber-600 shrink-0" size={20} />
                <p className="text-sm text-amber-900">
                  <span className="font-bold">Lưu ý:</span> Đề thi được tạo tự động bởi AI. Thầy cô vui lòng kiểm tra lại nội dung để đảm bảo tính chính xác tuyệt đối trước khi sử dụng chính thức.
                </p>
              </div>
            </div>
          ) : (
            <div className="flex-1 bg-white rounded-2xl shadow-sm border border-slate-200 p-12 flex flex-col items-center justify-center text-center opacity-70">
              <div className="bg-indigo-50 p-6 rounded-3xl text-indigo-400 mb-6">
                <BookOpen size={48} />
              </div>
              <h3 className="text-xl font-bold text-slate-800 mb-2">Chưa có nội dung đề thi</h3>
              <p className="text-slate-500 max-w-sm mb-8">
                Vui lòng điền thông tin ma trận và cấu hình ở cột bên trái, sau đó nhấn "Bắt đầu soạn đề" để tôi hỗ trợ bạn.
              </p>
              
              <div className="flex items-center gap-8 justify-center">
                <div className="flex flex-col items-center gap-2">
                  <div className="w-8 h-8 rounded-full bg-slate-100 flex items-center justify-center text-xs font-bold text-slate-400">1</div>
                  <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider">Nhập ma trận</span>
                </div>
                <ChevronRight className="text-slate-200" size={16} />
                <div className="flex flex-col items-center gap-2">
                  <div className="w-8 h-8 rounded-full bg-slate-100 flex items-center justify-center text-xs font-bold text-slate-400">2</div>
                  <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider">Chọn cấu hình</span>
                </div>
                <ChevronRight className="text-slate-200" size={16} />
                <div className="flex flex-col items-center gap-2">
                  <div className="w-8 h-8 rounded-full bg-slate-100 flex items-center justify-center text-xs font-bold text-slate-400">3</div>
                  <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider">Sinh đề</span>
                </div>
              </div>
            </div>
          )}
        </div>
      </main>

      {/* Footer */}
      <footer className="px-6 py-4 border-t border-slate-200 text-center text-[11px] text-slate-400 font-medium uppercase tracking-[0.2em] print:hidden">
        © 2024 VietExam Master • AI for Vietnamese Primary Education
      </footer>
    </div>
  );
}
