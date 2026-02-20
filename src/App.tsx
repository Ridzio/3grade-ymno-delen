/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import pptxgen from "pptxgenjs";
import { generateMathImage } from './services/imageService';
import { 
  BookOpen, 
  Calculator, 
  CheckCircle2, 
  ChevronRight, 
  ChevronLeft, 
  RotateCcw, 
  HelpCircle,
  Divide,
  X,
  Download,
  Presentation,
  FileText,
  Image as ImageIcon,
  Loader2
} from 'lucide-react';

// --- Types ---

type AppMode = 'theory' | 'multiply' | 'divide' | 'practice' | 'presentation';

interface ColumnStep {
  type: 'multiply' | 'divide';
  num1: number;
  num2: number;
}

// --- Components ---

const Header = ({ mode, setMode }: { mode: AppMode; setMode: (m: AppMode) => void }) => (
  <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
    <div className="max-w-5xl mx-auto px-4 h-16 flex items-center justify-between">
      <div className="flex items-center gap-2">
        <div className="bg-indigo-600 p-2 rounded-lg text-white">
          <Calculator size={20} />
        </div>
        <h1 className="font-bold text-slate-900 hidden sm:block">Математика 3 класс</h1>
      </div>
      <nav className="flex gap-1 sm:gap-4">
        {[
          { id: 'theory', label: 'Теория', icon: BookOpen },
          { id: 'presentation', label: 'Алгоритм', icon: Presentation },
          { id: 'multiply', label: 'Умножение', icon: X },
          { id: 'divide', label: 'Деление', icon: Divide },
          { id: 'practice', label: 'Задачи', icon: HelpCircle },
        ].map((item) => (
          <button
            key={item.id}
            onClick={() => setMode(item.id as AppMode)}
            className={`flex items-center gap-1.5 px-3 py-1.5 rounded-full text-sm font-medium transition-colors ${
              mode === item.id 
                ? 'bg-indigo-50 text-indigo-700' 
                : 'text-slate-600 hover:bg-slate-50'
            }`}
          >
            <item.icon size={16} />
            <span className="hidden xs:inline">{item.label}</span>
          </button>
        ))}
      </nav>
    </div>
  </header>
);

const PresentationSection = () => {
  const [slide, setSlide] = useState(0);
  const [images, setImages] = useState<{ [key: string]: string }>({});
  const [loadingImages, setLoadingImages] = useState(false);
  
  const slides = [
    {
      id: 'multiply',
      title: "Алгоритм умножения в столбик",
      steps: [
        "1. Записываем числа друг под другом: единицы под единицами, десятки под десятками.",
        "2. Умножаем единицы первого числа на множитель. Пишем результат под единицами. Если получилось больше 9, запоминаем десятки.",
        "3. Умножаем десятки первого числа на множитель. Прибавляем число, которое запомнили. Пишем результат под десятками.",
        "4. Умножаем сотни первого числа на множитель. Прибавляем число, которое запомнили. Пишем результат под сотнями."
      ],
      color: "bg-indigo-600",
      prompt: "multiplication in columns math diagram for kids"
    },
    {
      id: 'divide',
      title: "Алгоритм деления в столбик",
      steps: [
        "1. Начинаем деление с высшего разряда (сотни). Находим первое неполное делимое.",
        "2. Делим его на делитель, записываем первую цифру в частное.",
        "3. Умножаем цифру частного на делитель и вычитаем из неполного делимого. Находим остаток.",
        "4. Сносим следующую цифру (десятки) к остатку. Повторяем процесс деления.",
        "5. Сносим единицы и завершаем деление. Остаток должен быть меньше делителя."
      ],
      color: "bg-emerald-600",
      prompt: "long division math diagram for kids"
    }
  ];

  useEffect(() => {
    const loadImages = async () => {
      setLoadingImages(true);
      const newImages: { [key: string]: string } = {};
      for (const s of slides) {
        const img = await generateMathImage(s.prompt);
        if (img) newImages[s.id] = img;
      }
      setImages(newImages);
      setLoadingImages(false);
    };
    loadImages();
  }, []);

  const downloadPPTX = () => {
    const pres = new pptxgen();
    
    slides.forEach((s) => {
      const slideObj = pres.addSlide();
      slideObj.background = { color: "F8FAFC" };
      
      // Title
      slideObj.addText(s.title, {
        x: 0.5, y: 0.5, w: "90%", h: 1,
        fontSize: 24, bold: true, color: s.color.includes('indigo') ? "4F46E5" : "059669",
        align: "center"
      });

      // Steps
      s.steps.forEach((step, idx) => {
        slideObj.addText(step, {
          x: 0.5, y: 1.5 + (idx * 0.8), w: "50%", h: 0.7,
          fontSize: 14, color: "334155",
          bullet: true
        });
      });

      // Image if available
      if (images[s.id]) {
        slideObj.addImage({
          data: images[s.id],
          x: 5.5, y: 1.5, w: 4, h: 3
        });
      }
    });

    pres.writeFile({ fileName: "Алгоритмы_Математика_3_класс.pptx" });
  };

  const downloadAlgorithm = () => {
    const content = `
АЛГОРИТМЫ МАТЕМАТИКИ (3 КЛАСС)

${slides[0].title}
${slides[0].steps.map((s, i) => `${i+1}. ${s}`).join('\n')}

${slides[1].title}
${slides[1].steps.map((s, i) => `${i+1}. ${s}`).join('\n')}
    `;
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'algorithm_math_3.txt';
    link.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="max-w-5xl mx-auto py-8 px-4">
      <div className="bg-white rounded-3xl border border-slate-200 shadow-2xl overflow-hidden min-h-[600px] flex flex-col">
        <div className={`${slides[slide].color} p-8 text-white flex flex-col sm:flex-row justify-between items-center gap-4`}>
          <h2 className="text-2xl sm:text-3xl font-bold">{slides[slide].title}</h2>
          <div className="flex gap-2">
            <button 
              onClick={downloadPPTX}
              className="bg-white/20 hover:bg-white/30 p-3 rounded-full transition-colors flex items-center gap-2 text-xs font-bold"
              title="Скачать PPTX"
            >
              <FileText size={18} /> PPTX
            </button>
            <button 
              onClick={downloadAlgorithm}
              className="bg-white/20 hover:bg-white/30 p-3 rounded-full transition-colors flex items-center gap-2 text-xs font-bold"
              title="Скачать TXT"
            >
              <Download size={18} /> TXT
            </button>
          </div>
        </div>
        
        <div className="p-8 sm:p-12 flex-1 flex flex-col lg:flex-row gap-12 items-center">
          <div className="flex-1 space-y-6">
            {slides[slide].steps.map((step, i) => (
              <motion.div 
                key={i}
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                transition={{ delay: i * 0.1 }}
                className="flex gap-4 items-start"
              >
                <div className={`w-8 h-8 rounded-full ${slides[slide].color} text-white flex items-center justify-center font-bold shrink-0 shadow-md text-sm`}>
                  {i + 1}
                </div>
                <p className="text-lg text-slate-700 leading-relaxed pt-0.5">{step}</p>
              </motion.div>
            ))}
          </div>

          <div className="w-full lg:w-[400px] shrink-0">
            <div className="aspect-video bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200 flex items-center justify-center overflow-hidden relative group">
              {loadingImages ? (
                <div className="flex flex-col items-center gap-2 text-slate-400">
                  <Loader2 className="animate-spin" size={32} />
                  <span className="text-xs font-medium">Создаём иллюстрацию...</span>
                </div>
              ) : images[slides[slide].id] ? (
                <img 
                  src={images[slides[slide].id]} 
                  alt="Алгоритм" 
                  className="w-full h-full object-cover transition-transform group-hover:scale-105"
                  referrerPolicy="no-referrer"
                />
              ) : (
                <div className="flex flex-col items-center gap-2 text-slate-300">
                  <ImageIcon size={48} />
                  <span className="text-xs font-medium">Иллюстрация не загружена</span>
                </div>
              )}
              <div className="absolute bottom-2 right-2 bg-black/50 text-white text-[10px] px-2 py-1 rounded backdrop-blur-sm opacity-0 group-hover:opacity-100 transition-opacity">
                AI Иллюстрация
              </div>
            </div>
          </div>
        </div>

        <div className="p-8 border-t border-slate-100 flex justify-between items-center bg-slate-50">
          <button 
            onClick={() => setSlide(Math.max(0, slide - 1))}
            disabled={slide === 0}
            className="flex items-center gap-2 text-slate-600 font-bold disabled:opacity-30 transition-all hover:translate-x-[-4px]"
          >
            <ChevronLeft /> Назад
          </button>
          <div className="flex gap-2">
            {slides.map((_, i) => (
              <div key={i} className={`w-3 h-3 rounded-full transition-all duration-300 ${slide === i ? slides[slide].color + ' w-8' : 'bg-slate-300'}`} />
            ))}
          </div>
          <button 
            onClick={() => setSlide(Math.min(slides.length - 1, slide + 1))}
            disabled={slide === slides.length - 1}
            className="flex items-center gap-2 text-slate-600 font-bold disabled:opacity-30 transition-all hover:translate-x-[4px]"
          >
            Вперед <ChevronRight />
          </button>
        </div>
      </div>
    </div>
  );
};

const TheorySection = () => (
  <div className="max-w-3xl mx-auto py-8 px-4 space-y-12">
    <section className="space-y-4">
      <h2 className="text-2xl font-bold text-slate-900 border-l-4 border-indigo-500 pl-4">Умножение трёхзначных чисел</h2>
      <p className="text-slate-600 leading-relaxed">
        Умножать трёхзначное число на однозначное можно устно. Рассмотрим несколько способов.
      </p>
      
      <div className="grid gap-6">
        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
          <h3 className="font-semibold text-slate-800 mb-3">Способ 1: Замена разрядов</h3>
          <p className="text-slate-600 mb-2">Число 410 умножить на 2 можно, заменив 410 единиц на 41 десяток:</p>
          <div className="bg-slate-50 p-3 rounded-lg font-mono text-indigo-700">
            410 ⋅ 2 = 41 дес. ⋅ 2 = 82 дес. = 820
          </div>
        </div>

        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
          <h3 className="font-semibold text-slate-800 mb-3">Способ 2: Распределительный закон</h3>
          <p className="text-slate-600 mb-2">Представим 410 в виде суммы чисел 400 и 10:</p>
          <div className="bg-slate-50 p-3 rounded-lg font-mono text-indigo-700">
            410 ⋅ 2 = (400 + 10) ⋅ 2 = 400 ⋅ 2 + 10 ⋅ 2 = 800 + 20 = 820
          </div>
          <p className="text-slate-600 mt-4 mb-2">Умножение 312 на 3:</p>
          <div className="bg-slate-50 p-3 rounded-lg font-mono text-indigo-700">
            312 ⋅ 3 = (300 + 10 + 2) ⋅ 3 = 300 ⋅ 3 + 10 ⋅ 3 + 2 ⋅ 3 = 900 + 30 + 6 = 936
          </div>
        </div>
      </div>
    </section>

    <section className="space-y-4">
      <h2 className="text-2xl font-bold text-slate-900 border-l-4 border-emerald-500 pl-4">Деление трёхзначных чисел</h2>
      <p className="text-slate-600 leading-relaxed">
        Делить трёхзначное число на однозначное можно устно, представляя его в виде удобных слагаемых.
      </p>
      
      <div className="grid gap-6">
        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
          <h3 className="font-semibold text-slate-800 mb-3">Пример: 840 : 2</h3>
          <div className="bg-slate-50 p-3 rounded-lg font-mono text-emerald-700">
            840 : 2 = (800 + 40) : 2 = 800 : 2 + 40 : 2 = 400 + 20 = 420
          </div>
        </div>

        <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
          <h3 className="font-semibold text-slate-800 mb-3">Пример: 980 : 7</h3>
          <p className="text-slate-600 mb-2">Представим 980 в виде суммы 700 и 280:</p>
          <div className="bg-slate-50 p-3 rounded-lg font-mono text-emerald-700">
            980 : 7 = (700 + 280) : 7 = 700 : 7 + 280 : 7 = 100 + 40 = 140
          </div>
        </div>
      </div>
    </section>
  </div>
);

const MultiplicationTrainer = () => {
  const [num1, setNum1] = useState(368);
  const [num2, setNum2] = useState(2);
  const [step, setStep] = useState(0); // 0: input, 1: units, 2: tens, 3: hundreds, 4: result
  const [inputs, setInputs] = useState({ u: '', t: '', h: '', cu: '', ct: '' });
  const [feedback, setFeedback] = useState('');

  const digits1 = num1.toString().padStart(3, '0').split('').map(Number);
  const multiplier = num2;

  const reset = () => {
    setStep(0);
    setInputs({ u: '', t: '', h: '', cu: '', ct: '' });
    setFeedback('');
  };

  const checkStep = () => {
    const u_val = (digits1[2] * multiplier) % 10;
    const u_carry = Math.floor((digits1[2] * multiplier) / 10);
    
    const t_total = digits1[1] * multiplier + u_carry;
    const t_val = t_total % 10;
    const t_carry = Math.floor(t_total / 10);

    const h_total = digits1[0] * multiplier + t_carry;
    const h_val = h_total; // For 3-digit * 1-digit, we might get more than 9 in hundreds if result is 4-digit

    if (step === 0) {
      setStep(1);
      return;
    }

    if (step === 1) {
      if (parseInt(inputs.u) === u_val && (u_carry === 0 || parseInt(inputs.cu) === u_carry)) {
        setStep(2);
        setFeedback('Верно! Теперь умножаем десятки.');
      } else {
        setFeedback('Ошибка. Проверь умножение единиц.');
      }
    } else if (step === 2) {
      if (parseInt(inputs.t) === t_val && (t_carry === 0 || parseInt(inputs.ct) === t_carry)) {
        setStep(3);
        setFeedback('Отлично! Теперь сотни.');
      } else {
        setFeedback('Ошибка. Не забудь прибавить то, что запомнили.');
      }
    } else if (step === 3) {
      if (parseInt(inputs.h) === h_val) {
        setStep(4);
        setFeedback('Поздравляю! Пример решён правильно.');
      } else {
        setFeedback('Ошибка в сотнях.');
      }
    }
  };

  return (
    <div className="max-w-2xl mx-auto py-8 px-4">
      <div className="bg-white rounded-3xl border border-slate-200 shadow-xl overflow-hidden">
        <div className="bg-indigo-600 p-6 text-white">
          <h2 className="text-xl font-bold flex items-center gap-2">
            <Calculator size={24} />
            Умножение в столбик
          </h2>
          <p className="text-indigo-100 text-sm mt-1">Интерактивный тренажёр</p>
        </div>

        <div className="p-8 flex flex-col items-center">
          {step === 0 ? (
            <div className="space-y-6 w-full max-w-xs">
              <div className="space-y-2">
                <label className="text-sm font-medium text-slate-500 uppercase tracking-wider">Первое число</label>
                <input 
                  type="number" 
                  value={num1} 
                  onChange={(e) => setNum1(Math.min(999, Math.max(100, parseInt(e.target.value) || 0)))}
                  className="w-full text-3xl font-mono p-4 bg-slate-50 border-2 border-slate-200 rounded-2xl focus:border-indigo-500 outline-none transition-all"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-medium text-slate-500 uppercase tracking-wider">Второе число</label>
                <input 
                  type="number" 
                  value={num2} 
                  onChange={(e) => setNum2(Math.min(9, Math.max(1, parseInt(e.target.value) || 0)))}
                  className="w-full text-3xl font-mono p-4 bg-slate-50 border-2 border-slate-200 rounded-2xl focus:border-indigo-500 outline-none transition-all"
                />
              </div>
              <button 
                onClick={() => setStep(1)}
                className="w-full bg-indigo-600 text-white py-4 rounded-2xl font-bold hover:bg-indigo-700 transition-colors shadow-lg shadow-indigo-200"
              >
                Начать решение
              </button>
            </div>
          ) : (
            <div className="w-full flex flex-col items-center">
              <div className="relative font-mono text-5xl text-slate-800">
                {/* Carries */}
                <div className="flex justify-end mb-2 h-10 text-xl text-orange-500 font-bold">
                  <div className="w-12 flex justify-center">
                    <input 
                      className={`w-8 h-8 text-center bg-orange-50 border border-orange-300 rounded text-sm outline-none focus:border-orange-500 ${step >= 2 ? 'opacity-100' : 'opacity-0'}`}
                      value={inputs.ct}
                      onChange={(e) => setInputs({...inputs, ct: e.target.value})}
                      placeholder=" "
                    />
                  </div>
                  <div className="w-12 flex justify-center">
                    <input 
                      className={`w-8 h-8 text-center bg-orange-50 border border-orange-300 rounded text-sm outline-none focus:border-orange-500 ${step >= 1 ? 'opacity-100' : 'opacity-0'}`}
                      value={inputs.cu}
                      onChange={(e) => setInputs({...inputs, cu: e.target.value})}
                      placeholder=" "
                    />
                  </div>
                  <div className="w-12"></div>
                </div>

                <div className="flex justify-end">
                  {num1.toString().split('').map((digit, i) => (
                    <div key={i} className="w-12 flex justify-center">{digit}</div>
                  ))}
                </div>
                <div className="flex justify-end relative">
                  <span className="absolute left-0 top-0 text-slate-400">×</span>
                  <div className="w-12 flex justify-center">{num2}</div>
                </div>
                <div className="h-1 bg-slate-800 w-full my-4"></div>
                
                {/* Answer Inputs */}
                <div className="flex justify-end">
                  <div className="w-12 flex justify-center">
                    {step >= 3 ? (
                      <input 
                        className={`w-12 text-center bg-transparent border-b-2 outline-none ${step === 3 ? 'border-indigo-500 animate-pulse' : 'border-transparent'}`}
                        value={inputs.h}
                        onChange={(e) => setInputs({...inputs, h: e.target.value})}
                        disabled={step !== 3}
                        autoFocus
                      />
                    ) : <div className="w-12"></div>}
                  </div>
                  <div className="w-12 flex justify-center">
                    {step >= 2 ? (
                      <input 
                        className={`w-12 text-center bg-transparent border-b-2 outline-none ${step === 2 ? 'border-indigo-500 animate-pulse' : 'border-transparent'}`}
                        value={inputs.t}
                        onChange={(e) => setInputs({...inputs, t: e.target.value})}
                        disabled={step !== 2}
                        autoFocus
                      />
                    ) : <div className="w-12"></div>}
                  </div>
                  <div className="w-12 flex justify-center">
                    {step >= 1 ? (
                      <input 
                        className={`w-12 text-center bg-transparent border-b-2 outline-none ${step === 1 ? 'border-indigo-500 animate-pulse' : 'border-transparent'}`}
                        value={inputs.u}
                        onChange={(e) => setInputs({...inputs, u: e.target.value})}
                        disabled={step !== 1}
                        autoFocus
                      />
                    ) : <div className="w-12"></div>}
                  </div>
                </div>
              </div>

              <div className="mt-12 w-full space-y-4">
                {feedback && (
                  <div className={`p-4 rounded-xl text-center font-medium ${feedback.includes('Ошибка') ? 'bg-red-50 text-red-700' : 'bg-green-50 text-green-700'}`}>
                    {feedback}
                  </div>
                )}
                
                <div className="flex gap-4">
                  <button 
                    onClick={reset}
                    className="flex-1 bg-slate-100 text-slate-600 py-3 rounded-xl font-bold hover:bg-slate-200 transition-colors flex items-center justify-center gap-2"
                  >
                    <RotateCcw size={18} /> Сброс
                  </button>
                  {step < 4 && (
                    <button 
                      onClick={checkStep}
                      className="flex-[2] bg-indigo-600 text-white py-3 rounded-xl font-bold hover:bg-indigo-700 transition-colors shadow-lg shadow-indigo-100 flex items-center justify-center gap-2"
                    >
                      Проверить <ChevronRight size={18} />
                    </button>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

const DivisionTrainer = () => {
  const [num1, setNum1] = useState(714);
  const [num2, setNum2] = useState(3);
  const [step, setStep] = useState(0); // 0: input, 1: hundreds, 2: tens, 3: units, 4: done
  const [inputs, setInputs] = useState({ q1: '', r1: '', q2: '', r2: '', q3: '', r3: '' });
  const [feedback, setFeedback] = useState('');

  const reset = () => {
    setStep(0);
    setInputs({ q1: '', r1: '', q2: '', r2: '', q3: '', r3: '' });
    setFeedback('');
  };

  const checkStep = () => {
    const d1 = Math.floor(num1 / 100);
    const q1 = Math.floor(d1 / num2);
    const r1 = d1 % num2;

    const d2 = r1 * 10 + Math.floor((num1 % 100) / 10);
    const q2 = Math.floor(d2 / num2);
    const r2 = d2 % num2;

    const d3 = r2 * 10 + (num1 % 10);
    const q3 = Math.floor(d3 / num2);
    const r3 = d3 % num2;

    if (step === 1) {
      if (parseInt(inputs.q1) === q1 && parseInt(inputs.r1) === r1) {
        setStep(2);
        setFeedback('Верно! Сносим десятки.');
      } else {
        setFeedback('Ошибка. Проверь деление сотен.');
      }
    } else if (step === 2) {
      if (parseInt(inputs.q2) === q2 && parseInt(inputs.r2) === r2) {
        setStep(3);
        setFeedback('Отлично! Сносим единицы.');
      } else {
        setFeedback('Ошибка. Проверь деление десятков.');
      }
    } else if (step === 3) {
      if (parseInt(inputs.q3) === q3 && parseInt(inputs.r3) === r3) {
        setStep(4);
        setFeedback('Пример решён полностью!');
      } else {
        setFeedback('Ошибка в единицах.');
      }
    }
  };

  return (
    <div className="max-w-2xl mx-auto py-8 px-4">
      <div className="bg-white rounded-3xl border border-slate-200 shadow-xl overflow-hidden">
        <div className="bg-emerald-600 p-6 text-white">
          <h2 className="text-xl font-bold flex items-center gap-2">
            <Divide size={24} />
            Деление уголком
          </h2>
          <p className="text-emerald-100 text-sm mt-1">Интерактивный тренажёр</p>
        </div>

        <div className="p-8 flex flex-col items-center">
          {step === 0 ? (
            <div className="space-y-6 w-full max-w-xs">
              <div className="space-y-2">
                <label className="text-sm font-medium text-slate-500 uppercase tracking-wider">Делимое</label>
                <input 
                  type="number" 
                  value={num1} 
                  onChange={(e) => setNum1(Math.min(999, Math.max(100, parseInt(e.target.value) || 0)))}
                  className="w-full text-3xl font-mono p-4 bg-slate-50 border-2 border-slate-200 rounded-2xl focus:border-emerald-500 outline-none transition-all"
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-medium text-slate-500 uppercase tracking-wider">Делитель</label>
                <input 
                  type="number" 
                  value={num2} 
                  onChange={(e) => setNum2(Math.min(9, Math.max(1, parseInt(e.target.value) || 0)))}
                  className="w-full text-3xl font-mono p-4 bg-slate-50 border-2 border-slate-200 rounded-2xl focus:border-emerald-500 outline-none transition-all"
                />
              </div>
              <button 
                onClick={() => setStep(1)}
                className="w-full bg-emerald-600 text-white py-4 rounded-2xl font-bold hover:bg-emerald-700 transition-colors shadow-lg shadow-emerald-200"
              >
                Начать деление
              </button>
            </div>
          ) : (
            <div className="w-full flex justify-center">
              <div className="flex font-mono text-4xl text-slate-800">
                <div className="relative">
                  {/* Left side: Dividend and subtractions */}
                  <div className="pr-8 border-r-2 border-slate-800 space-y-4">
                    <div className="flex">
                      {num1.toString().split('').map((d, i) => (
                        <div key={i} className="w-10 flex justify-center">{d}</div>
                      ))}
                    </div>
                    
                    {/* Step 1 Subtraction */}
                    {step >= 1 && (
                      <div className="text-slate-400 relative">
                        <div className="flex">
                          <span className="absolute left-[-1.5rem]">-</span>
                          <div className="w-10 flex justify-center">{Math.floor(num1 / 100 / num2) * num2}</div>
                        </div>
                        <div className="h-0.5 bg-slate-300 w-10"></div>
                        <div className="flex items-center">
                          <div className="w-10 flex justify-center">
                            <input 
                              className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 1 ? 'border-emerald-500' : 'border-transparent'}`}
                              value={inputs.r1}
                              onChange={(e) => setInputs({...inputs, r1: e.target.value})}
                              disabled={step !== 1}
                            />
                          </div>
                          {step >= 2 && (
                            <div className="w-10 flex justify-center text-slate-800">
                              {Math.floor((num1 % 100) / 10)}
                            </div>
                          )}
                        </div>
                      </div>
                    )}

                    {/* Step 2 Subtraction */}
                    {step >= 2 && (
                      <div className="text-slate-400 relative ml-10">
                        <div className="flex">
                          <span className="absolute left-[-1.5rem]">-</span>
                          <div className="w-10 flex justify-center">
                            {Math.floor(( (parseInt(inputs.r1)||0)*10 + Math.floor((num1%100)/10) ) / num2) * num2}
                          </div>
                        </div>
                        <div className="h-0.5 bg-slate-300 w-10"></div>
                        <div className="flex items-center">
                          <div className="w-10 flex justify-center">
                            <input 
                              className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 2 ? 'border-emerald-500' : 'border-transparent'}`}
                              value={inputs.r2}
                              onChange={(e) => setInputs({...inputs, r2: e.target.value})}
                              disabled={step !== 2}
                            />
                          </div>
                          {step >= 3 && (
                            <div className="w-10 flex justify-center text-slate-800">
                              {num1 % 10}
                            </div>
                          )}
                        </div>
                      </div>
                    )}

                    {/* Step 3 Subtraction */}
                    {step >= 3 && (
                      <div className="text-slate-400 relative ml-20">
                        <div className="flex">
                          <span className="absolute left-[-1.5rem]">-</span>
                          <div className="w-10 flex justify-center">
                            {Math.floor(( (parseInt(inputs.r2)||0)*10 + (num1%10) ) / num2) * num2}
                          </div>
                        </div>
                        <div className="h-0.5 bg-slate-300 w-10"></div>
                        <div className="flex items-center">
                          <div className="w-10 flex justify-center">
                            <input 
                              className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 3 ? 'border-emerald-500' : 'border-transparent'}`}
                              value={inputs.r3}
                              onChange={(e) => setInputs({...inputs, r3: e.target.value})}
                              disabled={step !== 3}
                            />
                          </div>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Right side: Divisor and Quotient */}
                  <div className="absolute left-full top-0 pl-4">
                    <div className="border-b-2 border-slate-800 pb-1 flex">
                      <div className="w-10 flex justify-center">{num2}</div>
                    </div>
                    <div className="flex pt-2">
                      <div className="w-10 flex justify-center">
                        <input 
                          className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 1 ? 'border-emerald-500' : 'border-transparent'}`}
                          value={inputs.q1}
                          onChange={(e) => setInputs({...inputs, q1: e.target.value})}
                          disabled={step !== 1}
                          autoFocus
                        />
                      </div>
                      <div className="w-10 flex justify-center">
                        <input 
                          className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 2 ? 'border-emerald-500' : 'border-transparent'}`}
                          value={inputs.q2}
                          onChange={(e) => setInputs({...inputs, q2: e.target.value})}
                          disabled={step !== 2}
                        />
                      </div>
                      <div className="w-10 flex justify-center">
                        <input 
                          className={`w-10 text-center bg-transparent border-b-2 outline-none ${step === 3 ? 'border-emerald-500' : 'border-transparent'}`}
                          value={inputs.q3}
                          onChange={(e) => setInputs({...inputs, q3: e.target.value})}
                          disabled={step !== 3}
                        />
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="mt-24 w-full space-y-4">
                {feedback && (
                  <div className={`p-4 rounded-xl text-center font-medium ${feedback.includes('Ошибка') ? 'bg-red-50 text-red-700' : 'bg-green-50 text-green-700'}`}>
                    {feedback}
                  </div>
                )}
                
                <div className="flex gap-4">
                  <button 
                    onClick={reset}
                    className="flex-1 bg-slate-100 text-slate-600 py-3 rounded-xl font-bold hover:bg-slate-200 transition-colors flex items-center justify-center gap-2"
                  >
                    <RotateCcw size={18} /> Сброс
                  </button>
                  {step < 4 && (
                    <button 
                      onClick={checkStep}
                      className="flex-[2] bg-emerald-600 text-white py-3 rounded-xl font-bold hover:bg-emerald-700 transition-colors shadow-lg shadow-emerald-100 flex items-center justify-center gap-2"
                    >
                      Проверить <ChevronRight size={18} />
                    </button>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

const PracticeSection = () => {
  const [problems, setProblems] = useState<any[]>([]);
  const [answers, setAnswers] = useState<string[]>([]);
  const [results, setResults] = useState<boolean[]>([]);

  const generateProblems = () => {
    const newProblems = Array.from({ length: 5 }, () => {
      const type = Math.random() > 0.5 ? 'multiply' : 'divide';
      if (type === 'multiply') {
        const n1 = Math.floor(Math.random() * 800) + 100;
        const n2 = Math.floor(Math.random() * 8) + 2;
        return { type, n1, n2, ans: n1 * n2 };
      } else {
        const n2 = Math.floor(Math.random() * 8) + 2;
        const q = Math.floor(Math.random() * 200) + 50;
        const n1 = q * n2;
        return { type, n1, n2, ans: q };
      }
    });
    setProblems(newProblems);
    setAnswers(new Array(5).fill(''));
    setResults([]);
  };

  useEffect(() => {
    generateProblems();
  }, []);

  const checkAnswers = () => {
    const newResults = problems.map((p, i) => parseInt(answers[i]) === p.ans);
    setResults(newResults);
  };

  return (
    <div className="max-w-3xl mx-auto py-8 px-4">
      <div className="bg-white rounded-3xl border border-slate-200 shadow-xl p-8">
        <div className="flex items-center justify-between mb-8">
          <h2 className="text-2xl font-bold text-slate-900">Задачник</h2>
          <button 
            onClick={generateProblems}
            className="text-indigo-600 hover:text-indigo-700 font-medium flex items-center gap-1"
          >
            <RotateCcw size={16} /> Новые задачи
          </button>
        </div>

        <div className="space-y-6">
          {problems.map((p, i) => (
            <div key={i} className="flex items-center justify-between p-4 bg-slate-50 rounded-2xl border border-slate-100">
              <div className="text-xl font-mono text-slate-700">
                {p.n1} {p.type === 'multiply' ? '⋅' : ':'} {p.n2} =
              </div>
              <div className="flex items-center gap-3">
                <input 
                  type="number"
                  value={answers[i]}
                  onChange={(e) => {
                    const newAns = [...answers];
                    newAns[i] = e.target.value;
                    setAnswers(newAns);
                  }}
                  className={`w-24 text-center p-2 rounded-xl border-2 outline-none transition-all font-mono text-lg ${
                    results.length > 0 
                      ? results[i] ? 'border-green-500 bg-green-50' : 'border-red-500 bg-red-50'
                      : 'border-slate-200 focus:border-indigo-500'
                  }`}
                />
                {results.length > 0 && (
                  results[i] ? <CheckCircle2 className="text-green-500" /> : <X className="text-red-500" />
                )}
              </div>
            </div>
          ))}
        </div>

        <button 
          onClick={checkAnswers}
          className="w-full mt-8 bg-slate-900 text-white py-4 rounded-2xl font-bold hover:bg-slate-800 transition-colors shadow-lg"
        >
          Проверить ответы
        </button>
      </div>
    </div>
  );
};

export default function App() {
  const [mode, setMode] = useState<AppMode>('theory');

  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900">
      <Header mode={mode} setMode={setMode} />
      
      <main className="pb-20">
        <AnimatePresence mode="wait">
          <motion.div
            key={mode}
            initial={{ opacity: 0, y: 10 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -10 }}
            transition={{ duration: 0.2 }}
          >
            {mode === 'theory' && <TheorySection />}
            {mode === 'presentation' && <PresentationSection />}
            {mode === 'multiply' && <MultiplicationTrainer />}
            {mode === 'divide' && <DivisionTrainer />}
            {mode === 'practice' && <PracticeSection />}
          </motion.div>
        </AnimatePresence>
      </main>

      <footer className="fixed bottom-0 w-full bg-white/80 backdrop-blur-md border-t border-slate-200 py-3 text-center text-xs text-slate-400">
        Математический тренажёр для 3 класса • 2026
      </footer>
    </div>
  );
}
