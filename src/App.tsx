/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileSpreadsheet, ListTodo, Play, User, Hash, MessageSquare, AlertCircle, Search } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';

interface Student {
  stt: string | number;
  name: string;
}

interface DistributionResult {
  stt: string | number;
  name: string;
  questions: string[];
}

export default function App() {
  const [students, setStudents] = useState<Student[]>([]);
  const [questionCount, setQuestionCount] = useState<number | string>('');
  const [results, setResults] = useState<DistributionResult[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [isDistributing, setIsDistributing] = useState(false);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    setError(null);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result as string;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws) as any[];

        const extractedStudents: Student[] = data
          .map((row) => {
            const sttKey = Object.keys(row).find(k => k.toLowerCase() === 'stt');
            const nameKey = Object.keys(row).find(k => k.toLowerCase() === 'họ và tên' || k.toLowerCase() === 'ho va ten');
            
            if (sttKey && nameKey) {
              return {
                stt: row[sttKey],
                name: row[nameKey]
              };
            }
            return null;
          })
          .filter((s): s is Student => s !== null);

        if (extractedStudents.length === 0) {
          setError('Không tìm thấy cột "STT" và "Họ và tên" trong file Excel.');
        } else {
          setStudents(extractedStudents);
        }
      } catch (err) {
        setError('Lỗi khi đọc file Excel. Vui lòng kiểm tra lại định dạng.');
        console.error(err);
      }
    };
    reader.readAsBinaryString(file);
  };

  const shuffleArray = <T,>(array: T[]): T[] => {
    const newArr = [...array];
    for (let i = newArr.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [newArr[i], newArr[j]] = [newArr[j], newArr[i]];
    }
    return newArr;
  };

  const distributeQuestions = useCallback(() => {
    if (students.length === 0) {
      setError('Vui lòng tải lên danh sách học sinh trước.');
      return;
    }

    const count = parseInt(questionCount.toString());
    if (isNaN(count) || count <= 0) {
      setError('Vui lòng nhập số lượng câu hỏi hợp lệ (lớn hơn 0).');
      return;
    }

    setIsDistributing(true);
    setError(null);

    // Simulate a small delay for "crafting" feel
    setTimeout(() => {
      const rawQuestions = Array.from({ length: count }, (_, i) => `Câu ${i + 1}`);
      const shuffledQuestions: string[] = shuffleArray(rawQuestions);
      
      const distribution: DistributionResult[] = students.map(s => ({
        ...s,
        questions: []
      }));

      shuffledQuestions.forEach((question, index) => {
        const studentIndex = index % students.length;
        distribution[studentIndex].questions.push(question);
      });

      setResults(distribution);
      setIsDistributing(false);
      
      // Scroll to results
      setTimeout(() => {
        document.getElementById('results-section')?.scrollIntoView({ behavior: 'smooth' });
      }, 100);
    }, 800);
  }, [students, questionCount]);

  const badgeColors = [
    'bg-indigo-50 text-indigo-600 border-indigo-100',
    'bg-emerald-50 text-emerald-600 border-emerald-100',
    'bg-violet-50 text-violet-600 border-violet-100',
    'bg-amber-50 text-amber-600 border-amber-100',
    'bg-rose-50 text-rose-600 border-rose-100',
    'bg-sky-50 text-sky-600 border-sky-100',
  ];

  return (
    <div className="min-h-screen py-16 px-4 sm:px-6 lg:px-8">
      <div className="max-w-6xl mx-auto">
        {/* Hero Section */}
        <header className="relative mb-20 text-center">
          <motion.div
            initial={{ opacity: 0, scale: 0.9 }}
            animate={{ opacity: 1, scale: 1 }}
            className="inline-block px-4 py-1.5 mb-6 rounded-full bg-brand-50 border border-brand-100 text-brand-600 text-xs font-semibold tracking-widest uppercase"
          >
            Smart Education Tool
          </motion.div>
          <motion.h1 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="text-5xl md:text-7xl font-serif font-medium text-slate-900 mb-6 tracking-tight"
          >
            Chia Câu Hỏi <span className="italic text-brand-600">Thông Minh</span>
          </motion.h1>
          <motion.p 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ delay: 0.2 }}
            className="text-lg text-slate-500 max-w-2xl mx-auto font-light leading-relaxed"
          >
            Giải pháp chuyên nghiệp giúp giáo viên phân phối câu hỏi ngẫu nhiên, 
            đảm bảo tính công bằng và minh bạch tuyệt đối cho mọi học sinh.
          </motion.p>
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-10 mb-20">
          {/* Left Column: Configuration */}
          <div className="lg:col-span-5 space-y-8">
            {/* Step 1: Upload */}
            <motion.div 
              initial={{ opacity: 0, x: -20 }}
              animate={{ opacity: 1, x: 0 }}
              className="glass-card p-8 rounded-3xl"
            >
              <div className="flex items-center justify-between mb-6">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-2xl bg-emerald-500 flex items-center justify-center text-white shadow-lg shadow-emerald-200">
                    <FileSpreadsheet size={20} />
                  </div>
                  <h2 className="text-xl font-semibold text-slate-800">Danh sách lớp</h2>
                </div>
                <span className="text-xs font-bold text-slate-300 uppercase tracking-widest">Step 01</span>
              </div>
              
              <label className="relative flex flex-col items-center justify-center w-full h-48 border-2 border-dashed border-slate-200 rounded-2xl cursor-pointer hover:border-emerald-400 hover:bg-emerald-50/30 transition-all group">
                <div className="flex flex-col items-center justify-center p-6 text-center">
                  <div className="w-12 h-12 mb-4 rounded-full bg-slate-50 flex items-center justify-center group-hover:scale-110 transition-transform">
                    <Upload className="text-slate-400 group-hover:text-emerald-500 transition-colors" size={24} />
                  </div>
                  <p className="text-sm text-slate-600 font-medium mb-1">Kéo thả file Excel vào đây</p>
                  <p className="text-xs text-slate-400">Hỗ trợ .xlsx, .xls</p>
                  {fileName && (
                    <motion.div 
                      initial={{ opacity: 0, scale: 0.9 }}
                      animate={{ opacity: 1, scale: 1 }}
                      className="mt-4 px-3 py-1 bg-emerald-500 text-white text-xs rounded-full font-medium shadow-md"
                    >
                      {fileName}
                    </motion.div>
                  )}
                </div>
                <input type="file" className="hidden" accept=".xlsx, .xls" onChange={handleFileUpload} />
              </label>
              
              {students.length > 0 && (
                <motion.div 
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  className="mt-4 flex items-center gap-2 text-xs font-semibold text-emerald-600 bg-emerald-50 px-3 py-2 rounded-xl"
                >
                  <User size={14} /> Đã nhận diện {students.length} học sinh
                </motion.div>
              )}
            </motion.div>

            {/* Step 2: Question Count */}
            <motion.div 
              initial={{ opacity: 0, x: -20 }}
              animate={{ opacity: 1, x: 0 }}
              transition={{ delay: 0.1 }}
              className="glass-card p-8 rounded-3xl"
            >
              <div className="flex items-center justify-between mb-6">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-2xl bg-brand-500 flex items-center justify-center text-white shadow-lg shadow-brand-200">
                    <ListTodo size={20} />
                  </div>
                  <h2 className="text-xl font-semibold text-slate-800">Số lượng câu</h2>
                </div>
                <span className="text-xs font-bold text-slate-300 uppercase tracking-widest">Step 02</span>
              </div>
              
              <div className="relative group">
                <input
                  type="number"
                  min="1"
                  className="w-full p-5 pl-14 bg-slate-50 border border-slate-100 rounded-2xl focus:ring-2 focus:ring-brand-500 focus:bg-white outline-none transition-all text-2xl font-serif font-bold text-slate-800"
                  placeholder="00"
                  value={questionCount}
                  onChange={(e) => setQuestionCount(e.target.value)}
                />
                <Hash className="absolute left-5 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-brand-500 transition-colors" size={24} />
              </div>
              <p className="mt-4 text-xs text-slate-400 leading-relaxed font-medium">
                Hệ thống sẽ tự động tạo và xáo trộn các câu hỏi từ 1 đến số lượng bạn nhập.
              </p>
            </motion.div>

            {/* Action Button */}
            <motion.button
              whileHover={{ scale: 1.02 }}
              whileTap={{ scale: 0.98 }}
              onClick={distributeQuestions}
              disabled={isDistributing}
              className={`w-full py-5 rounded-2xl font-bold text-lg shadow-2xl transition-all flex items-center justify-center gap-3 ${
                isDistributing 
                ? 'bg-slate-200 text-slate-400 cursor-not-allowed' 
                : 'bg-slate-900 text-white hover:bg-brand-600 shadow-brand-200'
              }`}
            >
              {isDistributing ? (
                <div className="w-6 h-6 border-3 border-white/30 border-t-white rounded-full animate-spin" />
              ) : (
                <>
                  <Play size={20} fill="currentColor" />
                  Bắt đầu chia câu hỏi
                </>
              )}
            </motion.button>
          </div>

          {/* Right Column: Preview/Illustration */}
          <div className="lg:col-span-7">
            <motion.div 
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              className="h-full min-h-[400px] rounded-3xl bg-slate-900 overflow-hidden relative group"
            >
              <img 
                src="https://picsum.photos/seed/education/1200/800?blur=2" 
                className="absolute inset-0 w-full h-full object-cover opacity-40 group-hover:scale-110 transition-transform duration-1000"
                alt="Education background"
                referrerPolicy="no-referrer"
              />
              <div className="absolute inset-0 bg-gradient-to-t from-slate-900 via-slate-900/40 to-transparent" />
              
              <div className="absolute bottom-0 left-0 p-10 w-full">
                <div className="flex gap-4 mb-6">
                  <div className="w-12 h-12 rounded-full bg-white/10 backdrop-blur-md flex items-center justify-center text-white border border-white/20">
                    <Search size={20} />
                  </div>
                  <div className="w-12 h-12 rounded-full bg-white/10 backdrop-blur-md flex items-center justify-center text-white border border-white/20">
                    <User size={20} />
                  </div>
                </div>
                <h3 className="text-3xl font-serif text-white mb-4 leading-tight">
                  Tự động hóa quy trình <br/><span className="text-brand-400 italic">giảng dạy của bạn</span>
                </h3>
                <p className="text-slate-400 text-sm max-w-md font-light">
                  Tiết kiệm thời gian soạn thảo và đảm bảo tính khách quan trong việc giao bài tập cho học sinh.
                </p>
              </div>

              {/* Decorative floating elements */}
              <motion.div 
                animate={{ y: [0, -10, 0] }}
                transition={{ duration: 4, repeat: Infinity }}
                className="absolute top-10 right-10 p-4 glass-card rounded-2xl bg-white/10 text-white border-white/10"
              >
                <div className="flex items-center gap-3">
                  <div className="w-8 h-8 rounded-lg bg-emerald-500/20 flex items-center justify-center text-emerald-400">
                    <Hash size={16} />
                  </div>
                  <div>
                    <p className="text-[10px] uppercase tracking-widest opacity-60">Status</p>
                    <p className="text-xs font-bold">Ready to process</p>
                  </div>
                </div>
              </motion.div>
            </motion.div>
          </div>
        </div>

        {/* Error Message */}
        <AnimatePresence>
          {error && (
            <motion.div 
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 10 }}
              className="mb-12 p-5 bg-rose-50 border border-rose-100 text-rose-600 rounded-2xl flex items-center gap-4 shadow-lg shadow-rose-100/50"
            >
              <div className="w-10 h-10 rounded-full bg-rose-100 flex items-center justify-center shrink-0">
                <AlertCircle size={20} />
              </div>
              <p className="font-medium">{error}</p>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Results Section */}
        <div id="results-section">
          <AnimatePresence>
            {results.length > 0 && (
              <motion.div
                initial={{ opacity: 0, y: 40 }}
                animate={{ opacity: 1, y: 0 }}
                className="glass-card rounded-[2.5rem] overflow-hidden"
              >
                <div className="p-10 border-b border-slate-100 bg-slate-50/30 flex flex-col md:flex-row md:items-center justify-between gap-8">
                  <div>
                    <h2 className="text-3xl font-serif font-medium text-slate-900 mb-2">Bảng Kết Quả</h2>
                    <p className="text-slate-400 text-sm font-medium">Danh sách phân phối câu hỏi ngẫu nhiên</p>
                  </div>
                  
                  <div className="relative max-w-md w-full group">
                    <input
                      type="text"
                      placeholder="Tìm tên học sinh..."
                      className="w-full pl-14 pr-6 py-4 bg-white border border-slate-100 rounded-2xl text-slate-700 shadow-sm focus:ring-2 focus:ring-brand-500 focus:border-transparent outline-none transition-all"
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                    />
                    <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-brand-500 transition-colors" size={20} />
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50/50 text-slate-400 text-[10px] uppercase tracking-[0.2em] font-bold">
                        <th className="px-10 py-6 border-b border-slate-100">STT</th>
                        <th className="px-10 py-6 border-b border-slate-100">Học sinh</th>
                        <th className="px-10 py-6 border-b border-slate-100">Câu hỏi được giao</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {results
                        .filter(row => row.name.toLowerCase().includes(searchTerm.toLowerCase()))
                        .map((row, idx) => (
                        <motion.tr 
                          key={idx}
                          initial={{ opacity: 0 }}
                          animate={{ opacity: 1 }}
                          transition={{ delay: idx * 0.01 }}
                          className="hover:bg-brand-50/30 transition-colors group"
                        >
                          <td className="px-10 py-8 text-sm font-mono text-slate-400">{row.stt}</td>
                          <td className="px-10 py-8">
                            <div className="flex items-center gap-4">
                              <div className="w-10 h-10 rounded-full bg-slate-100 flex items-center justify-center text-slate-400 group-hover:bg-brand-100 group-hover:text-brand-600 transition-colors">
                                <User size={18} />
                              </div>
                              <span className="font-semibold text-slate-800">{row.name}</span>
                            </div>
                          </td>
                          <td className="px-10 py-8">
                            <div className="flex flex-wrap gap-2">
                              {row.questions.length > 0 ? (
                                row.questions.map((q, qIdx) => (
                                  <motion.span 
                                    key={qIdx}
                                    whileHover={{ y: -2 }}
                                    className={`px-4 py-1.5 rounded-full text-xs font-bold border shadow-sm ${badgeColors[idx % badgeColors.length]}`}
                                  >
                                    {q}
                                  </motion.span>
                                ))
                              ) : (
                                <span className="text-xs text-slate-300 italic font-medium">Chưa được giao</span>
                              )}
                            </div>
                          </td>
                        </motion.tr>
                      ))}
                    </tbody>
                  </table>
                  
                  {results.filter(row => row.name.toLowerCase().includes(searchTerm.toLowerCase())).length === 0 && (
                    <div className="py-20 text-center">
                      <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center mx-auto mb-4 text-slate-300">
                        <Search size={32} />
                      </div>
                      <p className="text-slate-400 font-medium">Không tìm thấy học sinh nào phù hợp</p>
                    </div>
                  )}
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>

        {/* Footer */}
        <footer className="mt-32 border-t border-slate-100 pt-12 pb-20">
          <div className="flex flex-col md:flex-row justify-between items-center gap-8">
            <div className="flex items-center gap-3">
              <div className="w-8 h-8 rounded-lg bg-slate-900 flex items-center justify-center text-white">
                <Play size={14} fill="currentColor" />
              </div>
              <span className="font-serif font-bold text-slate-900 tracking-tight">SmartDistribute</span>
            </div>
            <div className="text-center md:text-left">
              <p className="text-slate-400 text-xs font-medium tracking-widest uppercase mb-1">
                © 2024 Crafted for Educators with Passion
              </p>
              <p className="text-slate-300 text-[10px] font-bold tracking-[0.3em] uppercase">
                cre:huydznhatvutru
              </p>
            </div>
            <div className="flex gap-6">
              <div className="w-8 h-8 rounded-full border border-slate-100 flex items-center justify-center text-slate-400 hover:text-brand-600 hover:border-brand-200 transition-all cursor-pointer">
                <Hash size={14} />
              </div>
              <div className="w-8 h-8 rounded-full border border-slate-100 flex items-center justify-center text-slate-400 hover:text-brand-600 hover:border-brand-200 transition-all cursor-pointer">
                <User size={14} />
              </div>
            </div>
          </div>
        </footer>
      </div>
    </div>
  );
}
