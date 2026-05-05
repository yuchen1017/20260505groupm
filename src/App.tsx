/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useCallback, useMemo, ChangeEvent, useEffect } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  Users, 
  UserPlus, 
  Copy, 
  RotateCcw, 
  Trash2, 
  Plus, 
  Minus,
  LayoutGrid,
  UserCircle2,
  CheckCircle2,
  ClipboardCheck,
  Share2,
  Sparkles,
  Zap,
  Fingerprint,
  Loader2,
  Upload,
  Download,
  Hash,
  Cloud,
  FileSpreadsheet,
  History,
  Clock,
  ArrowRight,
  Layers
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { cn } from './lib/utils';

declare global {
  interface Window {
    google: any;
  }
}

type Mode = 'num_groups' | 'per_group';

const GOOGLE_CLIENT_ID = import.meta.env.VITE_GOOGLE_CLIENT_ID;

export default function App() {
  const [inputText, setInputText] = useState(() => {
    return localStorage.getItem('group_input_text') || '';
  });
  const [mode, setMode] = useState<Mode>(() => {
    return (localStorage.getItem('group_mode') as Mode) || 'num_groups';
  });
  const [count, setCount] = useState(() => {
    return Number(localStorage.getItem('group_count')) || 2;
  });
  const [results, setResults] = useState<string[][]>(() => {
    const saved = localStorage.getItem('group_results');
    return saved ? JSON.parse(saved) : [];
  });
  const [isCopied, setIsCopied] = useState(false);
  const [isShuffling, setIsShuffling] = useState(false);
  const [prioritizeSurnames, setPrioritizeSurnames] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [showSyncHelp, setShowSyncHelp] = useState(false);
  const [userRole, setUserRole] = useState<'admin' | 'viewer' | null>(() => {
    return localStorage.getItem('group_role') as 'admin' | 'viewer' | null;
  });
  const [history, setHistory] = useState<{id: string, timestamp: Date, groups: string[][]}[]>(() => {
    const saved = localStorage.getItem('group_history');
    if (saved) {
      try {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed)) {
          return parsed.map((item: any) => ({
            ...item,
            timestamp: new Date(item.timestamp)
          }));
        }
      } catch (e) {
        console.error('Failed to parse history', e);
      }
    }
    return [];
  });

  // Persist data
  useEffect(() => {
    localStorage.setItem('group_history', JSON.stringify(history));
  }, [history]);

  useEffect(() => {
    localStorage.setItem('group_mode', mode);
  }, [mode]);

  useEffect(() => {
    localStorage.setItem('group_count', count.toString());
  }, [count]);

  useEffect(() => {
    localStorage.setItem('group_results', JSON.stringify(results));
  }, [results]);

  useEffect(() => {
    localStorage.setItem('group_input_text', inputText);
  }, [inputText]);

  useEffect(() => {
    if (userRole) {
      localStorage.setItem('group_role', userRole);
    } else {
      localStorage.removeItem('group_role');
    }
  }, [userRole]);

  // Parse names from input text
  const names = useMemo(() => {
    return inputText
      .split(/[\n,，、]/)
      .map(n => n.trim())
      .filter(n => n.length > 0);
  }, [inputText]);

  const importSample = () => {
    const sample = '張小明, 張小華, 李大強, 李莉莉, 王志明, 王春嬌, 林阿強, 林美玲, 陳志豪, 陳雅婷, 黃冠宇, 黃怡君';
    setInputText(sample);
  };

  const generateNumbers = () => {
    const max = prompt('💡 快速生成座號/編號清單\n\n請輸入最後一個號碼 (例如輸入 30，將生成 1-30 號)：', '30');
    if (!max) return;
    const n = parseInt(max);
    if (isNaN(n) || n <= 0) {
      alert('請輸入正確的數字（大於 0）');
      return;
    }
    if (n > 1000) {
      alert('為了效能考量，一次最多生成 1000 個編號。');
      return;
    }
    const list = Array.from({ length: n }, (_, i) => (i + 1).toString()).join(', ');
    setInputText(list);
  };

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = event.target?.result;
      if (file.name.endsWith('.xlsx')) {
        const workbook = XLSX.read(data, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as any[][];
        const flatList = json.flat().filter(cell => cell != null && cell !== '').map(String).join(', ');
        setInputText(prev => prev ? prev + ', ' + flatList : flatList);
      } else {
        const content = data as string;
        setInputText(content);
      }
    };

    if (file.name.endsWith('.xlsx')) {
      reader.readAsBinaryString(file);
    } else {
      reader.readAsText(file);
    }
    
    e.target.value = '';
  };

  const handleExport = () => {
    if (results.length === 0) return;

    // Prepare data for Excel
    const data: any[][] = [];
    const maxRows = Math.max(...results.map(g => g.length));
    
    // Header for columns
    const header = results.map((_, i) => `第 ${i + 1} 組`);
    data.push(header);

    // Fill rows
    for (let r = 0; r < maxRows; r++) {
      const row = results.map(group => group[r] || "");
      data.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "分組結果");
    
    XLSX.writeFile(wb, `GroupMaster_分組結果_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const handleSyncToSheets = async () => {
    if (results.length === 0) return;
    
    if (!GOOGLE_CLIENT_ID || GOOGLE_CLIENT_ID.includes('YOUR_GOOGLE_CLIENT_ID')) {
      setShowSyncHelp(true);
      return;
    }

    setIsSyncing(true);
    try {
      console.log('Starting Google Sheets Sync...');
      
      // 1. Load the Identity Services library if not already loaded with timeout
      if (!window.google || !window.google.accounts) {
        await new Promise((resolve, reject) => {
          const script = document.createElement('script');
          script.src = 'https://accounts.google.com/gsi/client';
          script.async = true;
          script.defer = true;
          script.onload = resolve;
          script.onerror = () => reject(new Error('無法載入 Google SDK，請檢查網路或是否被阻擋。'));
          document.body.appendChild(script);
          // 10s timeout
          setTimeout(() => reject(new Error('載入 Google SDK 超時')), 10000);
        });
      }

      if (!window.google?.accounts?.oauth2) {
        throw new Error('Google OAuth2 SDK 初始化失敗。');
      }

      // 2. Request access token
      const tokenResponse = await new Promise<any>((resolve, reject) => {
        try {
          const client = window.google.accounts.oauth2.initTokenClient({
            client_id: GOOGLE_CLIENT_ID,
            scope: 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.file',
            error_callback: (err: any) => {
              reject(new Error(`OAuth2 初始化錯誤: ${err.message || '未知錯誤'}`));
            },
            callback: (response: any) => {
              if (response.error) {
                reject(new Error(`授權失敗: ${response.error_description || response.error}`));
              } else {
                resolve(response);
              }
            },
          });
          
          // Show hint for popup
          console.log('Opening Google Authorization Popup...');
          client.requestAccessToken({ prompt: 'consent' });
        } catch (e) {
          reject(e);
        }
      });

      const accessToken = tokenResponse.access_token;
      if (!accessToken) throw new Error('未能取得存取令牌 (Access Token)。');

      // 3. Create Spreadsheet
      const createResponse = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
        method: 'POST',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          properties: { title: `GroupMaster_分組結果_${new Date().toLocaleString('zh-TW')}` },
        }),
      });

      if (!createResponse.ok) {
        const errData = await createResponse.json();
        throw new Error(`建立試算表失敗: ${errData.error?.message || createResponse.statusText}`);
      }

      const spreadsheet = await createResponse.json();
      const spreadsheetId = spreadsheet.spreadsheetId;

      // 4. Prepare data for export
      const data: any[][] = [];
      const maxRows = Math.max(...results.map(g => g.length));
      const header = results.map((_, i) => `第 ${i + 1} 組`);
      data.push(header);
      for (let r = 0; r < maxRows; r++) {
        data.push(results.map(group => group[r] || ""));
      }

      // 5. Append data
      const appendResponse = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Sheet1!A1:append?valueInputOption=RAW`, {
        method: 'POST',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ values: data }),
      });

      if (!appendResponse.ok) {
        const errData = await appendResponse.json();
        throw new Error(`寫入資料失敗: ${errData.error?.message || appendResponse.statusText}`);
      }

      const sheetUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}`;
      alert(`✅ 成功建立試算表！\n\n檔案名稱: GroupMaster_分組結果\n網址: ${sheetUrl}`);
      
      // Try to open, but warn user if blocked
      const newWin = window.open(sheetUrl, '_blank');
      if (!newWin || newWin.closed || typeof newWin.closed === 'undefined') {
        console.warn('Popup blocked, couldn\'t open spreadsheet automatically.');
      }
    } catch (err: any) {
      console.error('GroupMaster Sync Detailed Error:', err);
      alert(`❌ 同步失敗\n\n原因: ${err.message || '未知錯誤'}\n\n提示: 請確認廣告攔截器已關閉，且 Client ID 已授權目前網域。`);
    } finally {
      setIsSyncing(false);
    }
  };

  const handleGroup = useCallback(() => {
    if (names.length === 0) return;

    setIsShuffling(true);
    setResults([]);

    // Simulate shuffling animation
    setTimeout(() => {
      let finalOrder: string[] = [];
      
      if (prioritizeSurnames) {
        // Group by first character (surname)
        const groupsBySurname = names.reduce((acc, name) => {
          const surname = name[0];
          if (!acc[surname]) acc[surname] = [];
          acc[surname].push(name);
          return acc;
        }, {} as Record<string, string[]>);

        // Shuffle the clusters and flatten
        const surnameGroups = Object.values(groupsBySurname).sort(() => Math.random() - 0.5);
        finalOrder = surnameGroups.flat() as string[];
      } else {
        finalOrder = [...names].sort(() => Math.random() - 0.5);
      }

      let newGroups: string[][] = [];

      if (mode === 'num_groups') {
        const gCount = Math.max(1, count);
        newGroups = Array.from({ length: gCount }, () => []);
        
        if (prioritizeSurnames) {
          // Fill groups one by one to keep clusters together
          const perGroupApprox = Math.ceil(finalOrder.length / gCount);
          for (let i = 0; i < gCount; i++) {
            newGroups[i] = finalOrder.slice(i * perGroupApprox, (i + 1) * perGroupApprox);
          }
        } else {
          // Standard round-robin for normal shuffle
          finalOrder.forEach((name, index) => {
            newGroups[index % gCount].push(name);
          });
        }
      } else {
        const pCount = Math.max(1, count);
        for (let i = 0; i < finalOrder.length; i += pCount) {
          newGroups.push(finalOrder.slice(i, i + pCount));
        }
      }

      setResults(newGroups);
      setHistory(prev => [{
        id: (typeof crypto !== 'undefined' && crypto.randomUUID) ? crypto.randomUUID() : Date.now().toString(),
        timestamp: new Date(),
        groups: newGroups
      }, ...prev]);
      
      setIsShuffling(false);
      setIsCopied(false);

      // Auto-scroll to results
      setTimeout(() => {
        document.getElementById('results-section')?.scrollIntoView({ behavior: 'smooth' });
      }, 100);
    }, 1200);
  }, [names, mode, count, prioritizeSurnames]);

  const clearHistory = () => {
    if (confirm('確定要清空所有分組歷程嗎？')) {
      setHistory([]);
    }
  };

  const handleReset = () => {
    setInputText('');
    setResults([]);
    setIsCopied(false);
  };

  const copyToClipboard = async () => {
    if (results.length === 0) return;

    const text = results
      .map((group, i) => `第 ${i + 1} 組：${group.join(', ')}`)
      .join('\n');
    
    try {
      await navigator.clipboard.writeText(text);
      setIsCopied(true);
      setTimeout(() => setIsCopied(false), 2000);
    } catch (err) {
      console.error('Failed to copy!', err);
    }
  };

  return (
    <div className="min-h-screen text-slate-200 font-sans selection:bg-violet-500/30 p-4 md:p-8">
      <div className="max-w-5xl mx-auto space-y-12">
        
        {/* Header */}
        <header className="flex flex-col md:flex-row md:items-center justify-between gap-6 py-8 relative">
          <div className="flex items-center gap-5">
            <div className="relative group">
              <div className="absolute -inset-2 bg-gradient-to-r from-violet-600 to-cyan-500 rounded-3xl blur opacity-30 group-hover:opacity-70 transition duration-1000"></div>
              <div className="relative p-4 bg-slate-900 rounded-2xl border border-white/20 transform group-hover:rotate-6 transition-all">
                <Layers className="w-8 h-8 text-violet-400" />
              </div>
            </div>
            <div>
              <h1 className="text-4xl font-black italic tracking-tighter text-white uppercase sm:text-5xl">
                Group<span className="text-transparent bg-clip-text bg-gradient-to-r from-violet-400 to-cyan-400">M</span>
              </h1>
              <p className="text-[10px] font-black tracking-[0.3em] text-slate-500 uppercase mt-1">
                Precision Shuffling Ecosystem
              </p>
            </div>
          </div>
          
          <div className="flex items-center gap-4">
            {userRole && (
              <div className="flex flex-col items-end">
                <span className="text-[10px] font-black text-slate-500 uppercase tracking-widest leading-none mb-1">目前身份</span>
                <div className={cn(
                  "px-4 py-1.5 rounded-full text-xs font-black border uppercase italic",
                  userRole === 'admin' ? "bg-violet-500/10 text-violet-400 border-violet-500/30" : "bg-cyan-500/10 text-cyan-400 border-cyan-500/30"
                )}>
                  {userRole === 'admin' ? '管理者 / 老師' : '參與者 / 學生'}
                </div>
              </div>
            )}
            <button 
              onClick={() => {
                if (confirm('確定要切換身份嗎？這不會清除已儲存的歷程。')) {
                  setUserRole(null);
                  localStorage.removeItem('group_role');
                }
              }}
              className="p-3 rounded-2xl bg-slate-800/50 text-slate-500 hover:text-white hover:bg-slate-800 transition-all border border-white/5"
              title="切換身份"
            >
              <Users className="w-5 h-5" />
            </button>
          </div>
        </header>

        {!userRole ? (
          <motion.section 
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="max-w-4xl mx-auto py-12"
          >
            <div className="text-center mb-12">
              <h2 className="text-2xl font-black text-white italic uppercase tracking-tight mb-2">請選擇您的身份</h2>
              <p className="text-slate-500 text-sm font-bold tracking-widest uppercase">SELECT YOUR IDENTITY TO ACCESS FEATURES</p>
            </div>
            
            <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
              <button 
                onClick={() => setUserRole('admin')}
                className="group relative p-10 rounded-[3rem] bg-slate-900 border border-white/10 text-left hover:border-violet-500/50 transition-all overflow-hidden"
              >
                <div className="absolute top-0 right-0 p-8 opacity-5 group-hover:opacity-20 transition-all group-hover:scale-110">
                  <History className="w-32 h-32 text-violet-400" />
                </div>
                <div className="relative z-10 space-y-4">
                  <div className="w-14 h-14 rounded-2xl bg-violet-500/10 flex items-center justify-center text-violet-400 border border-violet-500/20">
                    <History className="w-7 h-7" />
                  </div>
                  <div>
                    <h3 className="text-xl font-black text-white italic uppercase">管理者 / 老師</h3>
                    <p className="text-slate-500 text-sm mt-2 leading-relaxed font-medium">擁有完整編輯權限，可以管理成員名單、進行隨機分組、調整組員、同步雲端與清除歷程。</p>
                  </div>
                  <div className="pt-4 flex items-center gap-2 text-xs font-black text-violet-400 uppercase tracking-widest">
                    進入管理模式 <ArrowRight className="w-4 h-4" />
                  </div>
                </div>
              </button>

              <button 
                onClick={() => setUserRole('viewer')}
                className="group relative p-10 rounded-[3rem] bg-slate-900 border border-white/10 text-left hover:border-cyan-500/50 transition-all overflow-hidden"
              >
                <div className="absolute top-0 right-0 p-8 opacity-5 group-hover:opacity-20 transition-all group-hover:scale-110">
                  <Users className="w-32 h-32 text-cyan-400" />
                </div>
                <div className="relative z-10 space-y-4">
                  <div className="w-14 h-14 rounded-2xl bg-cyan-500/10 flex items-center justify-center text-cyan-400 border border-cyan-500/20">
                    <Users className="w-7 h-7" />
                  </div>
                  <div>
                    <h3 className="text-xl font-black text-white italic uppercase">參與者 / 學生</h3>
                    <p className="text-slate-500 text-sm mt-2 leading-relaxed font-medium">查看當前的分組結果與過往的分組歷程。適合用於公布結果時供全體成員瀏覽。</p>
                  </div>
                  <div className="pt-4 flex items-center gap-2 text-xs font-black text-cyan-400 uppercase tracking-widest">
                    進入檢視模式 <ArrowRight className="w-4 h-4" />
                  </div>
                </div>
              </button>
            </div>
          </motion.section>
        ) : (
          <main className="grid grid-cols-1 lg:grid-cols-12 gap-10 items-start">
                
                {/* Input Panel - Only for Admin */}
                {userRole === 'admin' && (
                  <section className="lg:col-span-5 space-y-6">
            <div className="glass-panel rounded-[2rem] p-8 space-y-6 border border-white/10">
              <div className="flex items-center justify-between">
                <label className="text-xs font-bold uppercase tracking-[0.2em] text-slate-500 flex items-center gap-2">
                  <UserCircle2 className="w-4 h-4" />
                  名單輸入
                </label>
                <div className="flex items-center gap-2">
                  <button
                    onClick={generateNumbers}
                    className="text-[10px] font-black bg-cyan-500/10 text-cyan-400 px-3 py-1.5 rounded-full border border-cyan-500/20 hover:bg-cyan-500 hover:text-white transition-all flex items-center gap-1.5 active:scale-95"
                    title="生成座號/數字"
                  >
                    <Hash className="w-3 h-3" />
                    數字
                  </button>
                  <input
                    type="file"
                    id="file-import"
                    className="hidden"
                    accept=".txt,.csv,.xlsx"
                    onChange={handleFileUpload}
                  />
                  <label
                    htmlFor="file-import"
                    className="text-[10px] font-black bg-slate-800/80 text-slate-400 px-3 py-1.5 rounded-full border border-white/5 hover:bg-slate-700 hover:text-white transition-all flex items-center gap-1.5 cursor-pointer active:scale-95"
                    title="匯入檔案 (.txt, .csv, .xlsx)"
                  >
                    <Upload className="w-3 h-3" />
                    匯入
                  </label>
                  <button
                    onClick={importSample}
                    className="text-[10px] font-black bg-violet-500/10 text-violet-400 px-3 py-1.5 rounded-full border border-violet-500/20 hover:bg-violet-500 hover:text-white transition-all flex items-center gap-1.5 active:scale-95"
                    title="匯入範例"
                  >
                    <Sparkles className="w-3 h-3" />
                    範例
                  </button>
                  <motion.span 
                    key={names.length}
                    initial={{ scale: 1.2, color: '#8B5CF6' }}
                    animate={{ scale: 1, color: '#94A3B8' }}
                    className="text-xs font-bold bg-slate-700/50 px-3 py-1.5 rounded-full border border-white/5"
                  >
                    {names.length} 人
                  </motion.span>
                </div>
              </div>
              
              <textarea
                value={inputText}
                onChange={(e) => setInputText(e.target.value)}
                placeholder="輸入姓名，可用換行、逗號分隔..."
                className="w-full h-56 p-5 bg-slate-900/50 border border-slate-700/50 rounded-2xl focus:ring-2 focus:ring-violet-500/50 focus:border-violet-500/50 transition-all placeholder:text-slate-600 outline-none font-medium"
              />

              <div className="space-y-4 pt-2">
                <div className="flex gap-3 bg-slate-900/30 p-1.5 rounded-2xl border border-white/5">
                  <button
                    onClick={() => setMode('num_groups')}
                    className={cn(
                      "flex-1 flex items-center justify-center gap-2 py-3 rounded-xl font-bold text-sm transition-all",
                      mode === 'num_groups' 
                        ? "bg-slate-700 text-white shadow-xl" 
                        : "text-slate-500 hover:text-slate-300"
                    )}
                  >
                    <LayoutGrid className="w-4 h-4" />
                    按組數
                  </button>
                  <button
                    onClick={() => setMode('per_group')}
                    className={cn(
                      "flex-1 flex items-center justify-center gap-2 py-3 rounded-xl font-bold text-sm transition-all",
                      mode === 'per_group' 
                        ? "bg-slate-700 text-white shadow-xl" 
                        : "text-slate-500 hover:text-slate-300"
                    )}
                  >
                    <UserPlus className="w-4 h-4" />
                    按人數
                  </button>
                </div>

                <div className="flex items-center gap-4 bg-slate-900/50 p-4 rounded-2xl border border-white/5">
                  <span className="text-xs font-bold text-slate-500 uppercase tracking-wider ml-1">
                    {mode === 'num_groups' ? '總共分組' : '每組人數'}
                  </span>
                  <div className="flex items-center gap-3 flex-1 px-2">
                    <button 
                      onClick={() => setCount(prev => Math.max(1, prev - 1))}
                      className="p-2.5 bg-slate-800 rounded-xl border border-slate-700 hover:bg-slate-700 text-slate-300 transition-colors"
                    >
                      <Minus className="w-4 h-4" />
                    </button>
                    <input
                      type="number"
                      min="1"
                      value={count}
                      onChange={(e) => setCount(Number(e.target.value))}
                      className="w-full bg-transparent border-none text-center font-black text-xl text-white focus:ring-0"
                    />
                    <button 
                      onClick={() => setCount(prev => prev + 1)}
                      className="p-2.5 bg-slate-800 rounded-xl border border-slate-700 hover:bg-slate-700 text-slate-300 transition-colors"
                    >
                      <Plus className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                <button
                  onClick={() => setPrioritizeSurnames(!prioritizeSurnames)}
                  className={cn(
                    "w-full flex items-center justify-between p-4 rounded-2xl border transition-all text-sm font-bold",
                    prioritizeSurnames 
                      ? "bg-violet-500/10 border-violet-500/30 text-violet-400" 
                      : "bg-slate-900/50 border-white/5 text-slate-500"
                  )}
                >
                  <div className="flex items-center gap-2">
                    <Fingerprint className="w-4 h-4" />
                    <span>依姓氏優先分配 (Beta)</span>
                  </div>
                  <div className={cn(
                    "w-10 h-5 rounded-full relative transition-colors",
                    prioritizeSurnames ? "bg-violet-500" : "bg-slate-700"
                  )}>
                    <motion.div 
                      animate={{ x: prioritizeSurnames ? 22 : 2 }}
                      className="absolute top-1 left-0 w-3 h-3 bg-white rounded-full"
                    />
                  </div>
                </button>
              </div>

              <div className="flex gap-3 pt-2">
                <button
                  onClick={handleReset}
                  className="p-4 bg-red-500/10 text-red-400 rounded-2xl hover:bg-red-500 hover:text-white transition-all border border-red-500/20 active:scale-95"
                  title="清除全部"
                >
                  <Trash2 className="w-5 h-5" />
                </button>
                <button
                  onClick={handleGroup}
                  disabled={names.length === 0 || isShuffling}
                  className="neo-button flex-1 p-4 text-white rounded-2xl font-black text-lg shadow-[0_10px_20px_-5px_rgba(139,92,246,0.3)] disabled:opacity-30 disabled:shadow-none flex items-center justify-center gap-2"
                >
                  {isShuffling ? (
                    <>
                      <Loader2 className="w-5 h-5 animate-spin" />
                      洗牌中...
                    </>
                  ) : (
                    <>
                      <Zap className="w-5 h-5 fill-white" />
                      跑隨機分組
                    </>
                  )}
                </button>
              </div>
            </div>
          </section>
        )}

        {/* Result Panel */}
        <section id="results-section" className={cn("space-y-8", userRole === 'admin' ? "lg:col-span-7" : "lg:col-span-12")}>
          <div className="flex items-center justify-between px-2">
            <h2 className="text-xs font-black uppercase tracking-[0.2em] text-slate-500 flex items-center gap-2 italic">
              <CheckCircle2 className="w-4 h-4 text-cyan-400" />
              最後結果 <span className="opacity-30">/ RESULTS</span>
            </h2>
            {results.length > 0 && (
              <div className="flex items-center flex-wrap justify-end gap-2">
                <button
                  onClick={() => {
                    const el = document.getElementById('history-section');
                    if (el) el.scrollIntoView({ behavior: 'smooth' });
                  }}
                  className="flex items-center gap-2 px-4 py-2.5 rounded-2xl text-xs font-black transition-all bg-slate-800/40 text-slate-400 border border-white/5 hover:border-violet-500/30 hover:text-violet-400 uppercase italic"
                >
                  <History className="w-4 h-4" />
                  歷程
                </button>
                
                {userRole === 'admin' && (
                  <button
                    onClick={handleSyncToSheets}
                    disabled={isSyncing}
                    className={cn(
                      "flex items-center gap-2 px-5 py-2.5 rounded-2xl text-xs font-black transition-all group border italic uppercase",
                      "bg-emerald-500/10 text-emerald-400 border-emerald-500/30 hover:bg-emerald-500 hover:text-white disabled:opacity-50"
                    )}
                  >
                    {isSyncing ? (
                      <Loader2 className="w-4 h-4 animate-spin" />
                    ) : (
                      <FileSpreadsheet className="w-4 h-4" />
                    )}
                    {isSyncing ? '同步中...' : '同步至 Google'}
                  </button>
                )}
                
                <button
                  onClick={handleExport}
                  className="flex items-center gap-2 px-5 py-2.5 rounded-2xl text-xs font-black transition-all group border bg-slate-800/80 text-violet-400 border-violet-500/30 hover:bg-violet-500 hover:text-white italic uppercase"
                >
                  <Download className="w-4 h-4 group-hover:-translate-y-0.5 transition-transform" />
                  匯出 EXCEL
                </button>

                <button
                  onClick={copyToClipboard}
                  className={cn(
                    "flex items-center gap-2 px-5 py-2.5 rounded-2xl text-xs font-black transition-all group border",
                    isCopied 
                      ? "bg-emerald-500/20 text-emerald-400 border-emerald-500/30" 
                      : "bg-slate-800/80 text-slate-300 border-white/10 hover:border-violet-500/50 hover:bg-slate-800"
                  )}
                >
                  {isCopied ? (
                    <ClipboardCheck className="w-4 h-4" />
                  ) : (
                    <Copy className="w-4 h-4 group-hover:scale-110 transition-transform" />
                  )}
                  {isCopied ? 'COPIED!' : '複製結果'}
                </button>
              </div>
            )}
          </div>
          
          {/* Sync Help Dialog */}
          <AnimatePresence>
            {showSyncHelp && (
              <motion.div 
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-md"
              >
                <motion.div 
                  initial={{ scale: 0.9, y: 20 }}
                  animate={{ scale: 1, y: 0 }}
                  className="bg-slate-900 border border-white/10 rounded-[2rem] p-8 max-w-md w-full shadow-2xl space-y-6"
                >
                  <div className="flex items-center gap-3 text-violet-400">
                    <Cloud className="w-8 h-8" />
                    <h3 className="text-xl font-black italic uppercase tracking-tight">Google Sync Setup</h3>
                  </div>
                  
                  <div className="space-y-4 text-sm text-slate-300">
                    <div className="flex gap-3">
                      <div className="w-6 h-6 rounded-full bg-violet-500/20 text-violet-400 flex items-center justify-center font-bold text-xs shrink-0 mt-0.5">1</div>
                      <p>若點擊後沒反應，請檢查瀏覽器<strong>網頁網址列右側</strong>是否出現了「已攔截彈出視窗」的小圖示，並選擇「總是允許」。</p>
                    </div>
                    <div className="flex gap-3">
                      <div className="w-6 h-6 rounded-full bg-violet-500/20 text-violet-400 flex items-center justify-center font-bold text-xs shrink-0 mt-0.5">2</div>
                      <p>您也可以嘗試先登出 Google 帳號後再重新點擊，或使用無痕模式測試。</p>
                    </div>
                    <div className="p-4 bg-slate-800/50 rounded-2xl border border-white/5 text-[11px] font-mono break-all opacity-70">
                      授權網域: {window.location.origin}
                    </div>
                  </div>

                  <button 
                    onClick={() => setShowSyncHelp(false)}
                    className="w-full py-4 bg-slate-800 hover:bg-slate-700 text-white rounded-2xl font-bold transition-all"
                  >
                    我知道了
                  </button>
                </motion.div>
              </motion.div>
            )}
          </AnimatePresence>

          <div className="min-h-[500px] relative">
            <AnimatePresence mode="wait">
              {isShuffling ? (
                <motion.div 
                  key="shuffling"
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  exit={{ opacity: 0 }}
                  className="absolute inset-0 flex flex-col items-center justify-center gap-6"
                >
                  <div className="relative">
                    <motion.div 
                      animate={{ rotate: 360 }}
                      transition={{ repeat: Infinity, duration: 2, ease: "linear" }}
                      className="w-32 h-32 rounded-full border-4 border-dashed border-violet-500/30"
                    />
                    <div className="absolute inset-0 flex items-center justify-center">
                      <Users className="w-12 h-12 text-violet-500 animate-pulse" />
                    </div>
                  </div>
                  <div className="text-center space-y-1">
                    <p className="text-lg font-black tracking-widest text-white uppercase italic">Processing Data</p>
                    <p className="text-sm text-slate-500 font-medium tracking-tighter">系統正在進行公平分配...</p>
                  </div>
                </motion.div>
              ) : results.length > 0 ? (
                <motion.div 
                  key="results-grid"
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  exit={{ opacity: 0 }}
                  className="grid grid-cols-1 sm:grid-cols-2 gap-5"
                >
                  {results.map((group, idx) => (
                    <motion.div
                      key={idx}
                      initial={{ opacity: 0, scale: 0.95, y: 15 }}
                      animate={{ opacity: 1, scale: 1, y: 0 }}
                      transition={{ delay: idx * 0.04, ease: "easeOut" }}
                      className="glass-panel rounded-[1.5rem] p-6 group cursor-default hover:border-violet-500/30 transition-colors"
                    >
                      <div className="flex items-center justify-between mb-5">
                        <span className="text-[10px] font-black tracking-widest text-violet-400 bg-violet-500/10 px-2.5 py-1 rounded-lg border border-violet-500/20">
                          GROUP {idx + 1}
                        </span>
                        <span className="text-[10px] font-bold text-slate-500 italic">
                          {group.length} 人
                        </span>
                      </div>
                      <motion.ul layout className="space-y-3">
                        {group.map((person, pIdx) => (
                          <motion.li layout key={`${person}-${pIdx}`}>
                            <button 
                              onClick={() => {
                                if (userRole !== 'admin') return;
                                const targetGroup = prompt(`將「${person}」移動到哪一組？(1-${results.length})`, (idx + 1).toString());
                                if (!targetGroup) return;
                                const targetIdx = parseInt(targetGroup) - 1;
                                if (isNaN(targetIdx) || targetIdx < 0 || targetIdx >= results.length) {
                                  alert('請輸入正確的組號');
                                  return;
                                }
                                if (targetIdx === idx) return;

                                const newResults = [...results];
                                newResults[idx] = newResults[idx].filter((_, i) => i !== pIdx);
                                newResults[targetIdx] = [...newResults[targetIdx], person];
                                setResults(newResults);
                                
                                // Update history for the matching entry
                                setHistory(prev => {
                                  const updated = [...prev];
                                  // Find the entry that matches the current results
                                  // We use the first one because it's usually the one being edited
                                  if (updated.length > 0) {
                                    updated[0] = { ...updated[0], groups: newResults };
                                  }
                                  return updated;
                                });
                              }}
                              disabled={userRole !== 'admin'}
                              className={cn(
                                "w-full text-left text-slate-300 bg-slate-900/40 px-4 py-2.5 rounded-xl text-sm font-semibold border border-white/5 group-hover:bg-slate-900/60 transition-all",
                                userRole === 'admin' ? "hover:border-violet-500/50 hover:text-white active:scale-95 cursor-pointer" : "cursor-default"
                              )}
                              title={userRole === 'admin' ? "點擊調整組別" : ""}
                            >
                              {person}
                            </button>
                          </motion.li>
                        ))}
                      </motion.ul>
                    </motion.div>
                  ))}
                </motion.div>
              ) : (
                <motion.div 
                  key="empty-state"
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  className="flex flex-col items-center justify-center h-full text-slate-600 gap-6 mt-16"
                >
                  <div className="p-10 rounded-[2.5rem] bg-slate-800/20 border border-white/5 shadow-inner">
                    <Share2 className="w-16 h-16 opacity-20" />
                  </div>
                  <div className="text-center space-y-2">
                     <p className="text-sm font-bold tracking-widest uppercase opacity-40">Ready to Segment</p>
                     <p className="text-xs font-medium opacity-20">名單輸入後，結果將在此處生成</p>
                  </div>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </section>

          {/* History Sidebar/Section */}
          <section id="history-section" className="lg:col-span-12 space-y-6 pt-10">
            <div className="glass-panel rounded-[2rem] p-8 border border-white/10">
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center gap-3">
                  <div className="p-2.5 rounded-2xl bg-violet-500/10 text-violet-400 border border-violet-500/20">
                    <History className="w-5 h-5" />
                  </div>
                  <div>
                    <h2 className="text-xl font-black italic tracking-tight text-white uppercase sm:text-2xl">
                      分組歷程 <span className="opacity-30">/ HISTORY</span>
                      {history.length > 0 && <span className="ml-3 text-xs bg-violet-500/20 text-violet-400 px-2 py-1 rounded-lg not-italic tabular-nums border border-violet-500/20">{history.length}</span>}
                    </h2>
                    <p className="text-[10px] font-black text-slate-500 tracking-[0.3em] uppercase mt-1">Audit Trail Records</p>
                  </div>
                </div>
                {history.length > 0 && userRole === 'admin' && (
                  <button 
                    onClick={clearHistory}
                    className="flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold text-slate-500 hover:text-rose-400 hover:bg-rose-500/10 transition-all border border-transparent hover:border-rose-500/20 active:scale-95 italic uppercase"
                  >
                    <Trash2 className="w-4 h-4" />
                    清空歷程
                  </button>
                )}
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                <AnimatePresence initial={false}>
                  {history.length === 0 ? (
                    <motion.div 
                      key="no-history"
                      initial={{ opacity: 0 }}
                      animate={{ opacity: 1 }}
                      className="col-span-full flex flex-col items-center justify-center py-20 text-slate-600 gap-4"
                    >
                      <Clock className="w-12 h-12 opacity-10" />
                      <p className="text-sm font-bold tracking-widest uppercase opacity-40 italic">尚未有分組紀錄</p>
                    </motion.div>
                  ) : (
                    history.map((record) => (
                      <motion.div
                        key={record.id}
                        initial={{ opacity: 0, y: 10 }}
                        animate={{ opacity: 1, y: 0 }}
                        exit={{ opacity: 0, scale: 0.95 }}
                        className="p-5 rounded-2xl bg-slate-900/40 border border-white/5 hover:border-violet-500/30 transition-all group flex flex-col gap-4"
                      >
                        <div className="flex items-center justify-between">
                          <div className="flex flex-col">
                            <span className="text-[10px] font-black text-violet-400/60 uppercase tracking-widest">
                              {record.timestamp.toLocaleDateString()}
                            </span>
                            <span className="text-sm font-black text-white">
                              {record.timestamp.toLocaleTimeString()}
                            </span>
                          </div>
                          <div className="flex items-center gap-2">
                            <button 
                              onClick={() => {
                                setResults(record.groups);
                                document.getElementById('results-section')?.scrollIntoView({ behavior: 'smooth' });
                              }}
                              className="p-2.5 rounded-xl bg-violet-500/10 text-violet-400 hover:bg-violet-500 hover:text-white transition-all border border-violet-500/20"
                              title="載入至主畫面"
                            >
                              <RotateCcw className="w-4 h-4" />
                            </button>
                            <button 
                              onClick={async () => {
                                const text = record.groups.map((g, i) => `[第 ${i+1} 組]：${g.join(', ')}`).join('\n');
                                try {
                                  await navigator.clipboard.writeText(text);
                                  alert('已複製該次分組結果！');
                                } catch (err) {
                                  console.error('Failed to copy history!', err);
                                }
                              }}
                              className="p-2.5 rounded-xl bg-slate-800 text-slate-400 hover:text-violet-400 hover:bg-slate-700 transition-all border border-slate-700"
                              title="複製此結果"
                            >
                              <Copy className="w-4 h-4" />
                            </button>
                          </div>
                        </div>
                        <div className="flex flex-wrap gap-1.5 mt-auto">
                          {record.groups.map((group, idx) => (
                            <div key={idx} className="text-[10px] px-2.5 py-1 rounded-lg bg-violet-500/10 text-violet-300 font-bold border border-violet-500/10">
                              G{idx + 1}: {group.length}人
                            </div>
                          ))}
                        </div>
                      </motion.div>
                    ))
                  )}
                </AnimatePresence>
              </div>
            </div>
          </section>

        </main>
      )}

        <footer className="text-center pt-20 pb-10">
          <p className="text-[10px] text-slate-600 font-bold tracking-[0.3em] uppercase">
            Powered by GroupMaster AI Studio • 2026
          </p>
        </footer>
      </div>
    </div>
  );
}
