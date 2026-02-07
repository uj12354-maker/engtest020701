
import React, { useState, useEffect, useMemo, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import { Upload, Plus, Minus, Menu, X, RotateCcw, Folder, Layers, ChevronLeft, ChevronRight, Search, CornerDownRight, BookOpen, Volume2, Quote, Keyboard, GraduationCap, CheckCircle2, XCircle, Settings, Gauge } from 'lucide-react';
import * as XLSX from 'xlsx';

// --- Types ---

interface CardSection {
  type: 'definition' | 'collocation' | 'example' | 'word_family' | 'other';
  title: string;
  content: string;
}

interface ParsedCard {
  id: string;
  category: string;
  front: string; // The Word
  backOriginal: string;
  parsed: {
    pos: string[];
    sections: CardSection[];
  };
}

type StudyMode = 'review' | 'quiz' | 'typing';
type AudioSpeed = 'normal' | 'slow';

// --- Helpers ---

const parseCSVLine = (line: string): string[] => {
  const result: string[] = [];
  let current = '';
  let inQuote = false;
  
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    
    if (char === '"') {
      if (inQuote && line[i + 1] === '"') {
        current += '"'; 
        i++;
      } else {
        inQuote = !inQuote;
      }
    } else if (char === ',' && !inQuote) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  result.push(current.trim());
  return result;
};

const getEnglishTextOnly = (text: string) => {
  return text.replace(/[\u4e00-\u9fa5\u3000-\u303f\uff01-\uff5e]/g, '').trim();
};

const getDefinitionText = (card: ParsedCard): string => {
  const defSection = card.parsed.sections.find(s => s.type === 'definition');
  if (defSection) return defSection.content;
  const otherSection = card.parsed.sections.find(s => s.type === 'other');
  if (otherSection) return otherSection.content;
  if (card.parsed.sections.length > 0) return card.parsed.sections[0].content;
  return card.backOriginal;
};

const parseBackContent = (text: string, front: string) => {
  if (!text) return { pos: [], sections: [] };
  const cleanText = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const posRegex = /\b(n\.|v\.|adj\.|adv\.|vt\.|vi\.|prep\.|conj\.|interj\.|pron\.|noun|verb|adjective|adverb)\b/gi;
  let pos: string[] = [];
  const frontPosMatch = front.match(/\((.*?)\)/);
  if (frontPosMatch && posRegex.test(frontPosMatch[1])) {
      pos.push(frontPosMatch[1]);
  }

  const sections: CardSection[] = [];
  if (cleanText.includes('【')) {
      const rawParts = cleanText.split(/(?=【(?:中文|搭配詞|例句|詞性變化)】)/);
      rawParts.forEach(part => {
          const trimmed = part.trim();
          if (!trimmed) return;
          const match = trimmed.match(/^【(.*?)】([\s\S]*)/);
          if (match) {
              const title = match[1].trim();
              const content = match[2].trim();
              let type: CardSection['type'] = 'other';
              if (title === '中文') type = 'definition';
              else if (title === '搭配詞') type = 'collocation';
              else if (title === '例句') type = 'example';
              else if (title === '詞性變化') type = 'word_family';
              sections.push({ type, title, content });
          } else {
             if (trimmed.length > 0) sections.push({ type: 'definition', title: '', content: trimmed });
          }
      });
  } else {
      sections.push({ type: 'definition', title: '', content: cleanText.trim() });
  }
  return { pos, sections };
};

// --- Custom Hooks ---

const useAudioPlayer = (speed: AudioSpeed) => {
  const [isCooldown, setIsCooldown] = useState(false);
  const lastPlayTimeRef = useRef(0);

  const playAudio = (text: string) => {
    if (!('speechSynthesis' in window)) {
      console.error("Speech synthesis not supported in this browser.");
      return;
    }

    const now = Date.now();
    if (now - lastPlayTimeRef.current < 2000) {
      console.debug("Audio cooldown in progress...");
      return;
    }

    const cleanText = getEnglishTextOnly(text.replace(/[\(\[\{].*?[\)\]\}]/g, ''));
    if (!cleanText) return;

    // Start Cooldown
    lastPlayTimeRef.current = now;
    setIsCooldown(true);
    setTimeout(() => setIsCooldown(false), 2000);

    // Speech logic
    window.speechSynthesis.cancel();
    const utterance = new SpeechSynthesisUtterance(cleanText);
    utterance.lang = 'en-US';
    // Set rate based on speed prop: 0.9 for normal (natural), 0.5 for slow
    utterance.rate = speed === 'normal' ? 0.9 : 0.5;
    
    // Improved Voice Selection for Offline Support
    const voices = window.speechSynthesis.getVoices();
    
    // Filter for English voices
    const englishVoices = voices.filter(v => v.lang.startsWith('en'));
    
    // Sort to prioritize "Local" (offline) voices first
    englishVoices.sort((a, b) => {
        // @ts-ignore - localService is standard but sometimes missing in strict TS types
        const aLocal = a.localService === true;
        // @ts-ignore
        const bLocal = b.localService === true;
        
        if (aLocal && !bLocal) return -1;
        if (!aLocal && bLocal) return 1;
        return 0;
    });

    if (englishVoices.length > 0) {
        utterance.voice = englishVoices[0];
    } else {
        const googleVoice = voices.find(v => v.name.includes('Google') && v.lang.startsWith('en'));
        if (googleVoice) utterance.voice = googleVoice;
    }

    window.speechSynthesis.speak(utterance);
  };

  return { playAudio, isCooldown };
};

// --- Components ---

const FileUploader = ({ onUpload }: { onUpload: (data: ParsedCard[]) => void }) => {
  const [dragActive, setDragActive] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const processFile = (file: File) => {
    setErrorMsg(null);
    const reader = new FileReader();
    reader.onload = (e) => {
      const buffer = e.target?.result as ArrayBuffer;
      const isExcel = file.name.toLowerCase().endsWith('.xlsx') || file.name.toLowerCase().endsWith('.xls');
      const cards: ParsedCard[] = [];
      let lastCard: ParsedCard | null = null;

      if (isExcel) {
        try {
          const workbook = XLSX.read(buffer, { type: 'array' });
          const worksheet = workbook.Sheets[workbook.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][];
          rows.forEach((row, index) => {
            const cols = row.map(cell => cell === null || cell === undefined ? '' : String(cell).trim());
            while (cols.length > 0 && !cols[cols.length - 1]) cols.pop();
            if (cols.length === 0) return;
            if (index === 0) {
                 const rowStr = cols.join(' ').toLowerCase();
                 if ((rowStr.includes('class') && rowStr.includes('word')) || (rowStr.includes('category') && rowStr.includes('front'))) return;
            }
            let category = '', front = '', back = '';
            if (cols.length === 1 && lastCard) {
                 const content = cols[0];
                 if (content.startsWith('【') || content.startsWith('-') || content.startsWith('(') || /^[A-Za-z]/.test(content)) {
                     lastCard.backOriginal += '\n' + content;
                     lastCard.parsed = parseBackContent(lastCard.backOriginal, lastCard.front);
                     return;
                 }
            }
            if (cols.length >= 3) { category = cols[0]; front = cols[1]; back = cols.slice(2).join(', '); }
            else if (cols.length === 2) { front = cols[0]; back = cols[1]; }
            else if (cols.length === 1) { front = cols[0]; }
            if (front) {
                const newCard = { id: `card-${index}`, category, front, backOriginal: back, parsed: parseBackContent(back, front) };
                cards.push(newCard);
                lastCard = newCard;
            }
          });
        } catch (err) { setErrorMsg("Failed to parse Excel file."); return; }
      } else {
        let text = '';
        try { text = new TextDecoder('utf-8', { fatal: true }).decode(buffer); } 
        catch { try { text = new TextDecoder('big5').decode(buffer); } catch { text = new TextDecoder('utf-8').decode(buffer); } }
        const lines = text.split(/\r?\n/);
        lines.forEach((line, index) => {
          if (!line.trim()) return;
          if (index === 0 && (line.toLowerCase().includes('class') || line.toLowerCase().includes('category'))) return;
          let cols = parseCSVLine(line);
          if (cols.length === 1 && lastCard) {
              const content = cols[0].trim();
              if (content.startsWith('【') || content.startsWith('-') || content.startsWith('(') || /^[A-Za-z]/.test(content)) {
                  lastCard.backOriginal += '\n' + content;
                  lastCard.parsed = parseBackContent(lastCard.backOriginal, lastCard.front);
                  return;
              }
          }
          let category = '', front = '', back = '';
          if (cols.length >= 3) { category = cols[0].trim(); front = cols[1]; back = cols.slice(2).join(', '); }
          else if (cols.length === 2) { front = cols[0]; back = cols[1]; }
          else if (cols.length === 1) { front = cols[0]; }
          if (front) {
            const newCard = { id: `card-${index}`, category, front: front.trim(), backOriginal: back, parsed: parseBackContent(back, front) };
            cards.push(newCard);
            lastCard = newCard;
          }
        });
      }
      if (cards.length === 0) setErrorMsg("No valid cards found."); else onUpload(cards);
    };
    reader.onerror = () => setErrorMsg("Error reading file.");
    reader.readAsArrayBuffer(file);
  };

  return (
    <div 
      className={`h-full flex flex-col items-center justify-center p-12 border-2 border-dashed rounded-3xl transition-all duration-300 ${dragActive ? 'border-indigo-500 bg-indigo-50' : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50'}`}
      onDragEnter={(e) => { e.preventDefault(); setDragActive(true); }}
      onDragLeave={(e) => { e.preventDefault(); setDragActive(false); }}
      onDragOver={(e) => e.preventDefault()}
      onDrop={(e) => { e.preventDefault(); setDragActive(false); if (e.dataTransfer.files?.[0]) processFile(e.dataTransfer.files[0]); }}
    >
      <div className="w-20 h-20 bg-indigo-100 rounded-full flex items-center justify-center mb-6 text-indigo-600"><Upload size={32} /></div>
      <h3 className="text-2xl font-bold text-slate-800 mb-2">Upload Flashcards</h3>
      <p className="text-slate-500 mb-8 text-center max-w-md text-sm">Upload CSV or Excel (.xlsx).<br/>Format: Classification, Word, Definition</p>
      {errorMsg && <div className="mb-6 px-4 py-2 bg-red-50 text-red-600 rounded-lg text-sm">{errorMsg}</div>}
      <label className="bg-indigo-600 hover:bg-indigo-700 text-white px-8 py-3 rounded-xl cursor-pointer font-medium transition-colors shadow-lg shadow-indigo-200">
        Browse Files
        <input type="file" accept=".csv,.txt,.xlsx,.xls" className="hidden" onChange={(e) => e.target.files?.[0] && processFile(e.target.files[0])} />
      </label>
    </div>
  );
};

const QuizView = ({ card, allCards, onNext, audioSpeed }: { card: ParsedCard, allCards: ParsedCard[], onNext: () => void, audioSpeed: AudioSpeed }) => {
  const [options, setOptions] = useState<string[]>([]);
  const [selected, setSelected] = useState<string | null>(null);
  const [isCorrect, setIsCorrect] = useState<boolean | null>(null);
  const { playAudio, isCooldown } = useAudioPlayer(audioSpeed);

  const correctWord = useMemo(() => card.front.replace(/\s*[\(\[（].*?[\)\]）]$/, '').trim(), [card]);

  useEffect(() => {
    setSelected(null); setIsCorrect(null);
    const otherCards = allCards.filter(c => c.id !== card.id);
    const distractors: string[] = [];
    const shuffled = [...otherCards].sort(() => 0.5 - Math.random());
    for (const c of shuffled) {
        if (distractors.length >= 3) break;
        const cleanFront = c.front.replace(/\s*[\(\[（].*?[\)\]）]$/, '').trim();
        if (cleanFront !== correctWord && !distractors.includes(cleanFront)) distractors.push(cleanFront);
    }
    while (distractors.length < 3) distractors.push("Option " + (distractors.length + 1));
    setOptions([correctWord, ...distractors].sort(() => 0.5 - Math.random()));
  }, [card, allCards, correctWord]);

  const handleSelect = (option: string) => {
    if (selected) return;
    setSelected(option);
    if (option === correctWord) {
        setIsCorrect(true);
        playAudio(correctWord);
        setTimeout(() => onNext(), 1500);
    } else {
        setIsCorrect(false);
    }
  };

  return (
    <div className="flex flex-col items-center justify-center w-full max-w-3xl mx-auto h-full p-6">
        <div className="w-full bg-white rounded-[2rem] shadow-xl p-8 md:p-12 text-center border border-slate-200">
            <h3 className="text-slate-400 font-bold uppercase tracking-widest text-sm mb-6">Translation Quiz</h3>
            
            <div className="flex items-center justify-center gap-4 mb-12">
                <div className="text-3xl md:text-4xl font-bold text-slate-800 leading-snug">{getDefinitionText(card)}</div>
                <button 
                  onClick={() => playAudio(card.front)} 
                  disabled={isCooldown}
                  className={`p-3 rounded-full bg-indigo-100 text-indigo-600 transition-all ${isCooldown ? 'opacity-40 cursor-not-allowed scale-95' : 'hover:bg-indigo-200 active:scale-95'}`}
                  title="Play English pronunciation"
                >
                  <Volume2 size={24} />
                </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {options.map((opt, idx) => {
                    let btnClass = "bg-slate-50 border-slate-200 text-slate-600 hover:bg-indigo-50 hover:border-indigo-200 hover:text-indigo-700";
                    if (selected) {
                        if (opt === correctWord) btnClass = "bg-emerald-100 border-emerald-300 text-emerald-800";
                        else if (opt === selected) btnClass = "bg-red-100 border-red-300 text-red-800";
                        else btnClass = "opacity-40 bg-slate-50";
                    }
                    return (
                        <button key={idx} onClick={() => handleSelect(opt)} disabled={!!selected} className={`p-6 rounded-2xl border-2 text-xl font-bold transition-all shadow-sm ${btnClass}`}>
                            {opt}
                        </button>
                    )
                })}
            </div>
            <div className="h-8 mt-6">
                {selected && isCorrect && <div className="text-emerald-600 font-bold flex items-center justify-center gap-2 animate-bounce"><CheckCircle2 size={20}/> Correct!</div>}
                {selected && !isCorrect && <div className="text-red-500 font-bold flex items-center justify-center gap-2"><XCircle size={20}/> Incorrect. It's {correctWord}</div>}
            </div>
        </div>
    </div>
  );
};

const TypingView = ({ card, onNext, audioSpeed }: { card: ParsedCard, onNext: () => void, audioSpeed: AudioSpeed }) => {
    const [input, setInput] = useState('');
    const [status, setStatus] = useState<'idle' | 'correct' | 'wrong'>('idle');
    const inputRef = useRef<HTMLInputElement>(null);
    const { playAudio, isCooldown } = useAudioPlayer(audioSpeed);
    const correctWord = useMemo(() => card.front.replace(/\s*[\(\[（].*?[\)\]）]$/, '').trim(), [card]);

    useEffect(() => { setInput(''); setStatus('idle'); setTimeout(() => inputRef.current?.focus(), 100); }, [card]);

    const checkAnswer = (e?: React.FormEvent) => {
        e?.preventDefault();
        if (input.trim().toLowerCase() === correctWord.toLowerCase()) {
            setStatus('correct'); playAudio(correctWord); setTimeout(() => onNext(), 1500);
        } else { setStatus('wrong'); }
    };

    return (
        <div className="flex flex-col items-center justify-center w-full max-w-3xl mx-auto h-full p-6">
            <div className="w-full bg-white rounded-[2rem] shadow-xl p-8 md:p-12 text-center border border-slate-200">
                <h3 className="text-slate-400 font-bold uppercase tracking-widest text-sm mb-6">Spelling Challenge</h3>
                
                <div className="flex items-center justify-center gap-4 mb-10">
                    <div className="text-3xl md:text-4xl font-bold text-slate-800 leading-snug">{getDefinitionText(card)}</div>
                    <button 
                        onClick={() => playAudio(card.front)} 
                        disabled={isCooldown}
                        className={`p-3 rounded-full bg-indigo-100 text-indigo-600 transition-all ${isCooldown ? 'opacity-40 cursor-not-allowed scale-95' : 'hover:bg-indigo-200 active:scale-95'}`}
                        title="Play English pronunciation"
                    >
                        <Volume2 size={24} />
                    </button>
                </div>

                <form onSubmit={checkAnswer} className="relative max-w-md mx-auto">
                    <input 
                        ref={inputRef} type="text" value={input}
                        onChange={(e) => { setInput(e.target.value); setStatus('idle'); }}
                        className={`w-full bg-slate-50 border-2 rounded-2xl py-4 px-6 text-center text-2xl font-bold focus:outline-none transition-all ${
                            status === 'correct' ? 'border-emerald-400 bg-emerald-50 text-emerald-800' :
                            status === 'wrong' ? 'border-red-400 bg-red-50 text-red-800' : 'border-slate-200 focus:border-indigo-500'
                        }`}
                        placeholder="Type the word..." autoComplete="off"
                    />
                    <div className="flex gap-3 mt-6 justify-center">
                        <button type="button" onClick={() => setInput(correctWord)} className="px-6 py-3 text-slate-400 font-bold hover:text-slate-600">Give up</button>
                        <button type="submit" className="px-8 py-3 rounded-xl bg-indigo-600 text-white font-bold shadow-lg shadow-indigo-200 hover:bg-indigo-700">Check</button>
                    </div>
                </form>
                <div className="h-8 mt-4">
                    {status === 'correct' && <div className="text-emerald-600 font-bold animate-bounce flex justify-center gap-2"><CheckCircle2 size={20}/> Perfect!</div>}
                </div>
            </div>
        </div>
    );
};

const Flashcard = ({ card, active, onNext, onPrev, audioSpeed }: { card: ParsedCard, active: boolean, onNext: () => void, onPrev: () => void, audioSpeed: AudioSpeed }) => {
  const [isFlipped, setIsFlipped] = useState(false);
  const { playAudio, isCooldown } = useAudioPlayer(audioSpeed);
  useEffect(() => setIsFlipped(false), [card]);

  const { frontWord, frontPos } = useMemo(() => {
    const match = card.front.match(/^(.*?)(\s*[\(\[（].*?[\)\]）])$/);
    return match ? { frontWord: match[1].trim(), frontPos: match[2].trim() } : { frontWord: card.front, frontPos: null };
  }, [card.front]);

  const renderSection = (section: CardSection, idx: number) => {
    const speak = (e: React.MouseEvent, text: string) => { 
        e.stopPropagation(); 
        playAudio(text); 
    };
    
    if (section.type === 'definition') return (
        <div key={idx} className="mb-8 p-6 bg-white/5 rounded-2xl border border-white/10">
            <div className="text-2xl md:text-3xl font-medium text-white leading-relaxed">{section.content}</div>
        </div>
    );

    if (section.type === 'collocation' || section.type === 'word_family') {
        const items = section.content.split(/[\n,]+/).filter(s => s.trim());
        const color = section.type === 'collocation' ? 'indigo' : 'pink';
        const Icon = section.type === 'collocation' ? Layers : RotateCcw;
        return (
            <div key={idx} className="mb-6">
                <div className={`text-xs font-bold text-${color}-400 uppercase tracking-widest mb-3 flex items-center gap-2`}><Icon size={14}/> {section.title}</div>
                <div className="flex flex-wrap gap-3">
                    {items.map((item, i) => (
                        <span key={i} className={`px-5 py-3 rounded-xl bg-${color}-500/20 text-${color}-100 border border-${color}-500/30 text-2xl font-medium flex items-center gap-3`}>
                             <span>{item}</span>
                             {/[a-zA-Z]/.test(item) && <button disabled={isCooldown} onClick={(e) => speak(e, item)} className={`p-2 rounded-full transition-all ${isCooldown ? 'opacity-30' : `bg-${color}-400/20 text-${color}-300 hover:bg-${color}-400/40`}`}><Volume2 size={20}/></button>}
                        </span>
                    ))}
                </div>
            </div>
        );
    }

    if (section.type === 'example') {
        const items = section.content.split('\n').filter(s => s.trim());
        return (
            <div key={idx} className="mb-6">
                 <div className="text-xs font-bold text-amber-400 uppercase tracking-widest mb-3 flex items-center gap-2"><Quote size={14}/> Examples</div>
                 <div className="space-y-4">
                    {items.map((item, i) => (
                        <div key={i} className="pl-4 border-l-2 border-amber-500/50 py-1">
                            <div className="text-2xl md:text-3xl text-slate-100 font-medium leading-relaxed flex items-start justify-between gap-4">
                                <span>{item}</span>
                                {/[a-zA-Z]/.test(item) && <button disabled={isCooldown} onClick={(e) => speak(e, item)} className={`p-2 rounded-full transition-all ${isCooldown ? 'opacity-30' : 'bg-amber-500/10 text-amber-300 hover:bg-amber-500/20'}`}><Volume2 size={20}/></button>}
                            </div>
                        </div>
                    ))}
                 </div>
            </div>
        );
    }
    return <div key={idx} className="mb-4 text-slate-400">{section.content}</div>;
  };

  return (
    <div className="flex flex-col items-center justify-center w-full max-w-5xl mx-auto h-full p-6 relative">
      <div className="relative w-full aspect-[1.4/1] md:aspect-[1.6/1] cursor-pointer group perspective-1000" onClick={() => setIsFlipped(!isFlipped)}>
        <div className={`w-full h-full relative duration-500 transform-style-3d transition-all ${isFlipped ? 'rotate-y-180' : ''}`}>
          <div className="absolute inset-0 backface-hidden bg-slate-800 rounded-[2.5rem] shadow-2xl border border-slate-700 flex flex-col items-center justify-center p-8 text-white">
            <h2 className="text-7xl md:text-9xl font-bold tracking-tight mb-4">{frontWord}</h2>
            {frontPos && <span className="text-3xl md:text-4xl text-slate-400 font-medium">{frontPos}</span>}
            <button 
              disabled={isCooldown} 
              onClick={(e) => { e.stopPropagation(); playAudio(frontWord); }} 
              className={`mt-8 p-6 rounded-full transition-all ${isCooldown ? 'bg-white/5 text-slate-600 opacity-50 pointer-events-none' : 'bg-white/10 text-indigo-300 hover:bg-white/20 hover:scale-110 active:scale-95'}`}
            >
              <Volume2 size={42} />
            </button>
            <div className="absolute bottom-8 text-slate-500 text-xs uppercase tracking-widest font-medium">Click to Flip</div>
          </div>
          <div className="absolute inset-0 backface-hidden rotate-y-180 bg-slate-900 text-white rounded-[2.5rem] shadow-2xl flex flex-col overflow-hidden border border-slate-800">
            <div className="shrink-0 px-8 py-6 border-b border-slate-800 bg-slate-900/95 flex items-baseline gap-3">
                 <h3 className="text-3xl font-bold">{frontWord}</h3>
                 <span className="text-base text-slate-400">{frontPos}</span>
            </div>
            <div className="flex-1 overflow-y-auto p-8 no-scrollbar">
                {card.parsed.sections.map((s, i) => renderSection(s, i))}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

const App = () => {
  const [cards, setCards] = useState<ParsedCard[]>([]);
  const [activeCardId, setActiveCardId] = useState<string | null>(null);
  const [expandedCategories, setExpandedCategories] = useState<Set<string>>(new Set());
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [searchTerm, setSearchTerm] = useState('');
  const [studyMode, setStudyMode] = useState<StudyMode>('review');
  const [audioSpeed, setAudioSpeed] = useState<AudioSpeed>('normal');

  const categories = useMemo(() => {
    const groups: Record<string, ParsedCard[]> = {};
    cards.forEach(card => {
      const cat = card.category || 'Uncategorized';
      if (!groups[cat]) groups[cat] = [];
      groups[cat].push(card);
    });
    return Object.keys(groups).sort().map(name => ({ name, cards: groups[name] }));
  }, [cards]);

  const filteredCategories = useMemo(() => {
    if (!searchTerm) return categories;
    return categories.map(cat => ({
      ...cat,
      cards: cat.cards.filter(c => c.front.toLowerCase().includes(searchTerm.toLowerCase()) || c.backOriginal.toLowerCase().includes(searchTerm.toLowerCase()))
    })).filter(cat => cat.cards.length > 0);
  }, [categories, searchTerm]);

  useEffect(() => {
    if (searchTerm) setExpandedCategories(new Set(categories.map(c => c.name)));
    else if (categories.length > 0 && expandedCategories.size === 0) setExpandedCategories(new Set([categories[0].name]));
  }, [categories, searchTerm]);

  const handleNext = () => {
    const allFiltered = filteredCategories.flatMap(c => c.cards);
    const idx = allFiltered.findIndex(c => c.id === activeCardId);
    if (idx < allFiltered.length - 1) setActiveCardId(allFiltered[idx + 1].id);
  };
  const handlePrev = () => {
    const allFiltered = filteredCategories.flatMap(c => c.cards);
    const idx = allFiltered.findIndex(c => c.id === activeCardId);
    if (idx > 0) setActiveCardId(allFiltered[idx - 1].id);
  };

  const activeCard = cards.find(c => c.id === activeCardId);

  if (cards.length === 0) return (
    <div className="w-full h-full bg-slate-50 flex items-center justify-center p-4">
      <div className="w-full max-w-4xl h-[600px] bg-white rounded-[2.5rem] shadow-2xl overflow-hidden flex flex-col md:flex-row">
        <div className="w-full md:w-1/3 bg-slate-900 p-8 flex flex-col justify-between text-white relative">
          <div>
            <h1 className="text-4xl font-bold mb-6">Flashcard<br/>Master</h1>
            <p className="text-slate-400 mb-8 text-sm leading-relaxed">Organize your vocabulary with classification and study with native speech synthesis.</p>
            <div className="space-y-4 text-xs text-slate-400">
               <div className="flex gap-3"><Folder size={14} className="text-indigo-400 shrink-0"/> Categorized classification</div>
               <div className="flex gap-3"><Volume2 size={14} className="text-emerald-400 shrink-0"/> Native Google-like speech</div>
            </div>
          </div>
          <div className="flex gap-2"><div className="w-2 h-2 rounded-full bg-indigo-500"></div><div className="w-2 h-2 rounded-full bg-pink-500"></div></div>
        </div>
        <div className="flex-1 p-4"><FileUploader onUpload={(data) => { setCards(data); if (data.length) setActiveCardId(data[0].id); }} /></div>
      </div>
    </div>
  );

  return (
    <div className="flex h-screen w-full bg-slate-100 overflow-hidden relative">
      <button className="md:hidden absolute top-4 left-4 z-50 p-3 bg-white rounded-xl shadow-lg" onClick={() => setSidebarOpen(!sidebarOpen)}>{sidebarOpen ? <X size={20}/> : <Menu size={20} />}</button>
      <div className={`${sidebarOpen ? 'w-[420px]' : 'w-0'} transition-all duration-300 bg-white border-r border-slate-200 flex flex-col z-40 relative h-full`}>
        <div className="p-4 border-b space-y-3 shrink-0">
          <div className="flex justify-between items-center">
            <h2 className="font-bold text-lg flex items-center gap-2"><BookOpen size={18} className="text-indigo-600"/> Categories</h2>
            <div className="flex gap-1">
              <button onClick={() => setExpandedCategories(new Set())} className="p-1.5 text-slate-400 hover:text-indigo-600" title="Collapse All"><Minus size={16}/></button>
              <button onClick={() => setExpandedCategories(new Set(categories.map(c => c.name)))} className="p-1.5 text-slate-400 hover:text-indigo-600" title="Expand All"><Plus size={16}/></button>
              <button onClick={() => setCards([])} className="p-1.5 text-slate-400 hover:text-red-500 ml-2" title="Reset"><RotateCcw size={16}/></button>
            </div>
          </div>
          <div className="relative"><Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400"/><input type="text" placeholder="Search..." value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} className="w-full bg-slate-50 border border-slate-200 rounded-lg py-1.5 pl-9 pr-3 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/10"/></div>
        </div>
        <div className="flex-1 overflow-y-auto p-2 no-scrollbar">
          {filteredCategories.map(cat => (
            <div key={cat.name} className="mb-1">
              <button onClick={() => {
                const n = new Set(expandedCategories);
                if (n.has(cat.name)) n.delete(cat.name); else n.add(cat.name);
                setExpandedCategories(n);
              }} className={`w-full flex items-center gap-3 p-3 rounded-xl transition-all ${expandedCategories.has(cat.name) ? 'bg-indigo-50' : 'hover:bg-slate-50'}`}>
                <div className={`w-6 h-6 flex items-center justify-center rounded-md border-2 ${expandedCategories.has(cat.name) ? 'bg-indigo-600 border-indigo-600 text-white' : 'border-slate-200 text-slate-400'}`}>
                  {expandedCategories.has(cat.name) ? <Minus size={14} strokeWidth={3}/> : <Plus size={14} strokeWidth={3}/>}
                </div>
                <div className="flex-1 text-left">
                  <div className={`font-bold text-base truncate ${expandedCategories.has(cat.name) ? 'text-indigo-900' : 'text-slate-700'}`}>{cat.name}</div>
                  <div className="text-[10px] text-slate-400 uppercase tracking-tighter">{cat.cards.length} items</div>
                </div>
              </button>
              {expandedCategories.has(cat.name) && (
                <div className="ml-6 border-l-2 border-indigo-100 mt-1 pl-2 space-y-1">
                  {cat.cards.map(card => (
                    <button key={card.id} onClick={() => { setActiveCardId(card.id); if (window.innerWidth < 768) setSidebarOpen(false); }} 
                      className={`w-full text-left px-4 py-2.5 text-lg rounded-lg transition-all ${activeCardId === card.id ? 'bg-indigo-100 text-indigo-700 font-bold' : 'text-slate-600 hover:bg-slate-50'}`}>
                      {card.front}
                    </button>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
        
        {/* Audio Speed Control Footer */}
        <div className="p-4 border-t border-slate-200 bg-slate-50 shrink-0">
          <div className="flex items-center gap-2 mb-2">
            <Gauge size={14} className="text-slate-400"/>
            <div className="text-xs font-bold text-slate-400 uppercase tracking-widest">發音速度 (Voice Speed)</div>
          </div>
          <div className="flex bg-slate-200 p-1 rounded-lg">
            <button 
              onClick={() => setAudioSpeed('slow')} 
              className={`flex-1 py-2 text-xs font-bold rounded-md transition-all flex items-center justify-center gap-2 ${audioSpeed === 'slow' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
            >
              慢 (Slow)
            </button>
            <button 
              onClick={() => setAudioSpeed('normal')} 
              className={`flex-1 py-2 text-xs font-bold rounded-md transition-all flex items-center justify-center gap-2 ${audioSpeed === 'normal' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}
            >
              一般 (Normal)
            </button>
          </div>
        </div>
      </div>

      <div className="flex-1 flex flex-col relative bg-slate-100/50">
        <div className="absolute top-6 right-6 z-30 flex bg-white/80 backdrop-blur rounded-xl p-1 shadow-sm border border-slate-200">
          <button onClick={() => setStudyMode('review')} className={`px-4 py-2 rounded-lg text-sm font-bold flex gap-2 items-center ${studyMode === 'review' ? 'bg-indigo-600 text-white shadow-md' : 'text-slate-500'}`}><Layers size={14}/> Review</button>
          <button onClick={() => setStudyMode('quiz')} className={`px-4 py-2 rounded-lg text-sm font-bold flex gap-2 items-center ${studyMode === 'quiz' ? 'bg-emerald-500 text-white shadow-md' : 'text-slate-500'}`}><GraduationCap size={14}/> Quiz</button>
          <button onClick={() => setStudyMode('typing')} className={`px-4 py-2 rounded-lg text-sm font-bold flex gap-2 items-center ${studyMode === 'typing' ? 'bg-amber-500 text-white shadow-md' : 'text-slate-500'}`}><Keyboard size={14}/> Typing</button>
        </div>
        {activeCard ? (
          <div className="flex-1 h-full overflow-hidden flex flex-col">
            {studyMode === 'review' && <Flashcard card={activeCard} active={true} onNext={handleNext} onPrev={handlePrev} audioSpeed={audioSpeed} />}
            {studyMode === 'quiz' && <QuizView card={activeCard} allCards={cards} onNext={handleNext} audioSpeed={audioSpeed} />}
            {studyMode === 'typing' && <TypingView card={activeCard} onNext={handleNext} audioSpeed={audioSpeed} />}
            <div className="absolute bottom-10 right-10 flex gap-4">
              <button onClick={handlePrev} className="p-4 bg-white rounded-full shadow-lg text-slate-400 hover:text-indigo-600 transition-all active:scale-90"><ChevronLeft size={24}/></button>
              <button onClick={handleNext} className="p-4 bg-white rounded-full shadow-lg text-slate-400 hover:text-indigo-600 transition-all active:scale-90"><ChevronRight size={24}/></button>
            </div>
          </div>
        ) : (
          <div className="flex-1 flex flex-col items-center justify-center text-slate-400 gap-4">
            <div className="w-20 h-20 bg-white rounded-[2rem] shadow-sm flex items-center justify-center mb-2"><CornerDownRight size={40} className="text-indigo-100"/></div>
            <p className="font-bold text-slate-500">Choose a word from classification</p>
          </div>
        )}
      </div>
    </div>
  );
};

const root = createRoot(document.getElementById('root')!);
root.render(<App />);
