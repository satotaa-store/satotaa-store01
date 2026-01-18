
import React, { useState, useEffect, useMemo, useRef } from 'react';
import { 
  Search, 
  Download, 
  Printer, 
  ChevronRight, 
  Menu, 
  X,
  FileEdit,
  Sparkles,
  Loader2,
  FileText,
  Save,
  Trash2,
  CheckCircle2,
  AlertCircle,
  PlusCircle,
  FileSearch,
  ExternalLink,
  Home,
  History,
  Zap,
  Star,
  Clock
} from 'lucide-react';
import { CATEGORIES as DEFAULT_CATEGORIES, TEMPLATES } from './constants';
import { Category, ApplicationTemplate, SidebarItem } from './types';
import { GoogleGenAI } from '@google/genai';
import { Document, Packer, Paragraph, TextRun, AlignmentType } from 'docx';
import saveAs from 'file-saver';

const App: React.FC = () => {
  // Initialize state directly from localStorage to prevent "wipe-on-mount" bug
  const [userTemplates, setUserTemplates] = useState<ApplicationTemplate[]>(() => {
    const saved = localStorage.getItem('application_pro_user_templates');
    if (saved) {
      try { return JSON.parse(saved); } catch (e) { return []; }
    }
    return [];
  });

  const [recentIds, setRecentIds] = useState<string[]>(() => {
    const saved = localStorage.getItem('application_pro_recent_ids');
    if (saved) {
      try { return JSON.parse(saved); } catch (e) { return []; }
    }
    return [];
  });

  const [selectedCategory, setSelectedCategory] = useState<Category>('Home');
  const [filterQuery, setFilterQuery] = useState(''); 
  const [aiPrompt, setAiPrompt] = useState(''); 
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [selectedTemplate, setSelectedTemplate] = useState<ApplicationTemplate | null>(null);
  const [editedContent, setEditedContent] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [isSearchingAI, setIsSearchingAI] = useState(false);
  const [saveStatus, setSaveStatus] = useState<{ type: 'success' | 'info' | 'error', message: string } | null>(null);
  const [lastSavedTime, setLastSavedTime] = useState<string | null>(null);
  
  // Ref to track if we should skip the next auto-save (e.g., right after a manual save)
  const isAutoSaving = useRef(false);

  // Save data to localStorage whenever they change
  useEffect(() => {
    localStorage.setItem('application_pro_user_templates', JSON.stringify(userTemplates));
  }, [userTemplates]);

  useEffect(() => {
    localStorage.setItem('application_pro_recent_ids', JSON.stringify(recentIds));
  }, [recentIds]);

  // Combined templates
  const allTemplates = useMemo(() => {
    return [...TEMPLATES, ...userTemplates];
  }, [userTemplates]);

  // Calculate counts for sidebar badges
  const categoryCounts = useMemo(() => {
    const counts: Record<string, number> = {};
    allTemplates.forEach(template => {
      counts[template.category] = (counts[template.category] || 0) + 1;
    });
    return counts;
  }, [allTemplates]);

  // Filtered Templates for Category View
  const filteredTemplates = useMemo(() => {
    if (selectedCategory === 'Home') return [];
    return allTemplates.filter(template => {
      const matchesCategory = template.category === selectedCategory;
      const matchesSearch = template.title.toLowerCase().includes(filterQuery.toLowerCase());
      return matchesCategory && matchesSearch;
    });
  }, [selectedCategory, filterQuery, allTemplates]);

  // Recent Templates Objects
  const recentTemplates = useMemo(() => {
    return recentIds
      .map(id => allTemplates.find(t => t.id === id))
      .filter((t): t is ApplicationTemplate => !!t)
      .slice(0, 5);
  }, [recentIds, allTemplates]);

  // Auto-save logic
  useEffect(() => {
    if (!selectedTemplate || !editedContent) return;

    // Don't auto-save if content is identical to the current template version
    if (editedContent === selectedTemplate.content) return;

    const timer = setTimeout(() => {
      autoSaveTemplate();
    }, 2000); // Auto save after 2 seconds of inactivity

    return () => clearTimeout(timer);
  }, [editedContent]);

  const autoSaveTemplate = () => {
    if (!selectedTemplate || !editedContent) return;
    
    const isAlreadyUserTemplate = selectedTemplate.id.startsWith('user-') || selectedTemplate.id.startsWith('ai-');
    const now = new Date().toLocaleTimeString('bn-BD', { hour: '2-digit', minute: '2-digit' });

    if (isAlreadyUserTemplate) {
      setUserTemplates(prev => prev.map(t => 
        t.id === selectedTemplate.id ? { ...t, content: editedContent } : t
      ));
      setLastSavedTime(now);
    } else {
      // For static templates, the first auto-save creates a user draft
      const newId = 'user-' + Date.now();
      const templateToSave = { 
        ...selectedTemplate, 
        id: newId,
        content: editedContent, 
        isUserCreated: true 
      };
      setUserTemplates(prev => [templateToSave, ...prev]);
      setSelectedTemplate(templateToSave);
      setLastSavedTime(now);
    }
  };

  const handleSelectTemplate = (template: ApplicationTemplate) => {
    setSelectedTemplate(template);
    setEditedContent(template.content);
    setLastSavedTime(null);
    
    // Update Recents
    setRecentIds(prev => {
      const filtered = prev.filter(id => id !== template.id);
      return [template.id, ...filtered].slice(0, 10);
    });
    
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handlePrint = () => { window.print(); };

  const handleDownloadWord = async () => {
    if (!editedContent) return;
    const doc = new Document({
      sections: [{
        properties: { page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
        children: editedContent.split('\n').map(line => 
          new Paragraph({
            alignment: AlignmentType.LEFT,
            children: [new TextRun({ text: line, size: 24 })],
            spacing: { line: 360, after: 200 },
          })
        ),
      }],
    });
    try {
      const blob = await Packer.toBlob(doc);
      saveAs(blob, `${selectedTemplate?.title || 'আবেদন'}.docx`);
    } catch (e) { alert("Word ফাইল তৈরিতে সমস্যা হয়েছে।"); }
  };

  const handleSaveTemplate = () => {
    if (!selectedTemplate || !editedContent) return;
    
    const isAlreadyUserTemplate = selectedTemplate.id.startsWith('user-') || selectedTemplate.id.startsWith('ai-');
    const now = new Date().toLocaleTimeString('bn-BD', { hour: '2-digit', minute: '2-digit' });
    
    if (isAlreadyUserTemplate) {
      setUserTemplates(prev => prev.map(t => 
        t.id === selectedTemplate.id ? { ...t, content: editedContent } : t
      ));
      setSaveStatus({ type: 'success', message: 'আপডেট সফল হয়েছে' });
      setLastSavedTime(now);
    } else {
      const newId = 'user-' + Date.now();
      const templateToSave = { 
        ...selectedTemplate, 
        id: newId,
        content: editedContent, 
        isUserCreated: true 
      };
      setUserTemplates(prev => [templateToSave, ...prev]);
      setSelectedTemplate(templateToSave);
      setSaveStatus({ type: 'success', message: 'নতুন ড্রাফট হিসেবে সেভ করা হয়েছে' });
      setLastSavedTime(now);
    }
    
    setTimeout(() => setSaveStatus(null), 3000);
  };

  const handleDeleteTemplate = (e: React.MouseEvent, id: string) => {
    e.stopPropagation();
    if (confirm('এই ড্রাফটটি মুছে ফেলতে চান?')) {
      setUserTemplates(prev => prev.filter(t => t.id !== id));
      setRecentIds(prev => prev.filter(rid => rid !== id));
      if (selectedTemplate?.id === id) setSelectedTemplate(null);
    }
  };

  const generateWithAI = async () => {
    if (!selectedTemplate) return;
    setIsGenerating(true);
    try {
      const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
      const response = await ai.models.generateContent({
        model: 'gemini-3-flash-preview',
        contents: `নিম্নোক্ত আবেদনের খসড়াটিকে আরও মার্জিত এবং শুদ্ধ করে দিন। শুধুমাত্র খসড়াটি বাংলা ভাষায় দিন: \n\n ${editedContent}`,
      });
      if (response.text) setEditedContent(response.text.trim());
    } catch (e) { alert("AI এরর!"); }
    finally { setIsGenerating(false); }
  };

  const handleCreateAIDraft = async () => {
    const query = aiPrompt.trim();
    if (!query) return;
    setIsSearchingAI(true);
    try {
      const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
      const response = await ai.models.generateContent({
        model: 'gemini-3-flash-preview',
        contents: `আমি "${query}" বিষয়ে একটি আবেদন পত্র তৈরি করতে চাই। বাংলাদেশের দাপ্তরিক রীতি অনুযায়ী একটি আবেদন পত্রের খসড়া তৈরি করুন এবং এটি কোন ক্যাটাগরিতে হওয়া উচিত সেটিও দিন। 
        
        আউটপুট JSON ফরমেটে দিন:
        {
          "title": "আবেদনের শিরোনাম",
          "category": "School / College / Job / Police / Office / Others",
          "content": "আবেদনের খসড়া"
        }`,
        config: { responseMimeType: "application/json" }
      });
      const result = JSON.parse(response.text || '{}');
      if (result.content) {
        const newTemplate: ApplicationTemplate = {
          id: 'ai-' + Date.now(),
          title: result.title || query,
          category: result.category || 'Others',
          description: 'AI Generated Draft',
          content: result.content
        };
        setUserTemplates(prev => [newTemplate, ...prev]);
        setSelectedTemplate(newTemplate);
        setEditedContent(newTemplate.content);
        setSelectedCategory(newTemplate.category);
        setAiPrompt(''); 
      }
    } catch (e) { alert("AI এই মুহূর্তে কাজ করতে পারছে না।"); }
    finally { setIsSearchingAI(false); }
  };

  const renderDashboard = () => (
    <div className="space-y-10 animate-in fade-in duration-700">
      {/* Welcome Section */}
      <section className="bg-indigo-700 rounded-[2.5rem] p-8 md:p-12 text-white relative overflow-hidden shadow-2xl shadow-indigo-200">
        <div className="relative z-10 max-w-2xl">
          <h2 className="text-3xl md:text-5xl font-black mb-4 tracking-tighter">সব আবেদনের সমাধান এক জায়গায়!</h2>
          <p className="text-indigo-100 text-lg font-medium mb-8 leading-relaxed">
            প্রয়োজনীয় আবেদন পত্র খুঁজুন অথবা AI ব্যবহার করে মুহূর্তেই তৈরি করে নিন পেশাদার ড্রাফট।
          </p>
          <div className="flex flex-wrap gap-4">
             <div className="bg-white/10 backdrop-blur-md px-6 py-4 rounded-3xl border border-white/20">
                <p className="text-xs font-bold text-indigo-200 uppercase mb-1">মোট টেমপ্লেট</p>
                <p className="text-2xl font-black">{TEMPLATES.length}+</p>
             </div>
             <div className="bg-white/10 backdrop-blur-md px-6 py-4 rounded-3xl border border-white/20">
                <p className="text-xs font-bold text-indigo-200 uppercase mb-1">আপনার ড্রাফট</p>
                <p className="text-2xl font-black">{userTemplates.length}</p>
             </div>
             <div className="bg-white/10 backdrop-blur-md px-6 py-4 rounded-3xl border border-white/20">
                <p className="text-xs font-bold text-indigo-200 uppercase mb-1">AI পাওয়ার</p>
                <p className="text-2xl font-black">সক্রিয়</p>
             </div>
          </div>
        </div>
        <div className="absolute top-0 right-0 p-12 opacity-10 hidden lg:block">
           <FileEdit size={300} strokeWidth={1} />
        </div>
        <div className="absolute -bottom-24 -right-24 w-64 h-64 bg-white/10 rounded-full blur-3xl"></div>
      </section>

      {/* Magic AI Search */}
      <section className="bg-white rounded-[2rem] p-8 border border-slate-100 shadow-sm flex flex-col md:flex-row items-center gap-8">
        <div className="flex-1 space-y-4 w-full">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-indigo-50 text-indigo-600 rounded-xl flex items-center justify-center">
              <Zap size={20} />
            </div>
            <h3 className="text-xl font-black text-slate-900">ম্যাজিক সার্চ (AI জেনারেটর)</h3>
          </div>
          <p className="text-slate-500 text-sm font-medium leading-relaxed">
            আপনি যা চান তা সংক্ষেপে লিখুন। আমাদের AI আপনার জন্য একটি পূর্ণাঙ্গ খসড়া লিখে দিবে।
          </p>
          <div className="relative group w-full">
            <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-indigo-600 transition-colors" size={20} />
            <input 
              type="text" 
              placeholder="কি বিষয়ে আবেদন লিখতে চান? (যেমন: ছুটির আবেদন)"
              className="w-full pl-14 pr-32 py-5 bg-slate-50 border-2 border-transparent rounded-[1.5rem] text-lg font-bold focus:bg-white focus:border-indigo-600 outline-none transition-all shadow-sm"
              value={aiPrompt}
              onChange={(e) => setAiPrompt(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && handleCreateAIDraft()}
            />
            <button 
              onClick={handleCreateAIDraft}
              disabled={!aiPrompt.trim() || isSearchingAI}
              className="absolute right-3 top-1/2 -translate-y-1/2 bg-indigo-600 text-white px-6 py-3 rounded-xl font-bold hover:bg-indigo-700 transition-all disabled:opacity-50 flex items-center gap-2"
            >
              {isSearchingAI ? <Loader2 className="animate-spin" size={18} /> : <Sparkles size={18} />}
              <span>{isSearchingAI ? 'তৈরি হচ্ছে...' : 'তৈরি করুন'}</span>
            </button>
          </div>
        </div>
      </section>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-10">
        {/* Recent Section */}
        <section className="lg:col-span-2 space-y-6">
           <div className="flex items-center justify-between">
              <h3 className="text-xl font-black text-slate-800 flex items-center gap-2">
                <History size={20} className="text-indigo-600" /> সাম্প্রতিক ড্রাফট
              </h3>
           </div>
           
           <div className="space-y-3">
              {recentTemplates.length > 0 ? (
                recentTemplates.map(t => (
                  <div 
                    key={t.id} 
                    onClick={() => handleSelectTemplate(t)}
                    className="group bg-white p-5 rounded-2xl border border-slate-100 hover:border-indigo-600 hover:shadow-xl hover:shadow-indigo-50 transition-all cursor-pointer flex items-center gap-4"
                  >
                    <div className="w-12 h-12 bg-slate-50 rounded-xl flex items-center justify-center text-slate-400 group-hover:bg-indigo-600 group-hover:text-white transition-all">
                       <FileText size={20} />
                    </div>
                    <div className="flex-1 min-w-0">
                       <p className="font-bold text-slate-800 truncate">{t.title}</p>
                       <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">{t.category}</p>
                    </div>
                    <ChevronRight size={16} className="text-slate-200 group-hover:text-indigo-600" />
                  </div>
                ))
              ) : (
                <div className="p-12 text-center bg-slate-50 rounded-3xl border border-dashed border-slate-200">
                   <p className="text-slate-400 font-medium">এখনো কোনো আবেদন দেখা হয়নি</p>
                </div>
              )}
           </div>
        </section>

        {/* Quick Actions / Categories */}
        <section className="space-y-6">
           <h3 className="text-xl font-black text-slate-800 flex items-center gap-2">
             <Star size={20} className="text-amber-500" /> জনপ্রিয় বিভাগ
           </h3>
           <div className="grid grid-cols-2 gap-3">
              {DEFAULT_CATEGORIES.slice(0, 4).map(cat => (
                <button 
                  key={cat.id}
                  onClick={() => { setSelectedCategory(cat.id); setFilterQuery(''); }}
                  className="p-5 bg-white rounded-2xl border border-slate-100 hover:border-indigo-600 hover:shadow-lg transition-all text-center flex flex-col items-center gap-2"
                >
                  <div className="text-indigo-600 bg-indigo-50 p-3 rounded-xl">{cat.icon}</div>
                  <p className="font-bold text-slate-700 text-sm">{cat.name}</p>
                </button>
              ))}
           </div>
           <div className="bg-indigo-50 p-6 rounded-3xl space-y-3">
              <p className="text-sm font-black text-indigo-900">প্রফেশনাল টিপস</p>
              <p className="text-xs text-indigo-700 font-medium leading-relaxed">
                ডাউনলোড করার আগে "AI রিফাইন" বাটনটি ব্যবহার করুন, এটি আপনার ভাষাকে আরও দাপ্তরিক ও শুদ্ধ করবে।
              </p>
           </div>
        </section>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen flex flex-col md:flex-row bg-[#F8FAFC]">
      {/* Mobile Nav */}
      <div className="md:hidden bg-indigo-700 text-white p-4 flex justify-between items-center sticky top-0 z-50 no-print shadow-xl">
        <h1 className="text-xl font-bold flex items-center gap-2">
          <FileEdit size={24} /> আবেদন প্রো
        </h1>
        <button onClick={() => setIsSidebarOpen(!isSidebarOpen)} className="p-2">
          {isSidebarOpen ? <X size={24} /> : <Menu size={24} />}
        </button>
      </div>

      {/* Sidebar */}
      <aside className={`
        fixed inset-0 z-40 bg-white shadow-2xl transition-transform transform md:relative md:translate-x-0 md:shadow-none w-72 flex-shrink-0 flex flex-col no-print
        ${isSidebarOpen ? 'translate-x-0' : '-translate-x-full'}
      `}>
        <div className="p-6 hidden md:block border-b border-slate-50">
          <h1 className="text-2xl font-black text-indigo-700 flex items-center gap-2 tracking-tighter">
            <FileEdit size={28} /> আবেদন প্রো
          </h1>
          <p className="text-[10px] text-slate-400 mt-1 font-bold tracking-widest uppercase">Smart Document Suite</p>
        </div>

        <nav className="flex-1 overflow-y-auto px-4 py-6 space-y-1">
          {/* Dashboard Link */}
          <button
            onClick={() => { setSelectedCategory('Home'); setSelectedTemplate(null); setIsSidebarOpen(false); setFilterQuery(''); }}
            className={`
              w-full flex items-center gap-3 px-4 py-3.5 rounded-xl text-sm font-bold transition-all mb-6
              ${selectedCategory === 'Home' 
                ? 'bg-indigo-600 text-white shadow-xl shadow-indigo-200' 
                : 'text-slate-600 hover:bg-slate-50'}
            `}
          >
            <Home size={20} />
            <span>ড্যাশবোর্ড</span>
          </button>

          <p className="px-4 text-[10px] font-black text-slate-400 uppercase tracking-widest mb-4">ক্যাটাগরি সমূহ</p>
          
          {DEFAULT_CATEGORIES.map((cat) => (
            <button
              key={cat.id}
              onClick={() => { setSelectedCategory(cat.id); setSelectedTemplate(null); setIsSidebarOpen(false); setFilterQuery(''); }}
              className={`
                w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-semibold transition-all group
                ${selectedCategory === cat.id 
                  ? 'bg-indigo-50 text-indigo-700' 
                  : 'text-slate-600 hover:bg-slate-50'}
              `}
            >
              <div className={selectedCategory === cat.id ? 'text-indigo-600' : 'text-slate-400 group-hover:text-indigo-600'}>{cat.icon}</div>
              <span className="truncate flex-1 text-left">{cat.name}</span>
              <span className={`text-[10px] font-bold px-2 py-0.5 rounded-lg ${selectedCategory === cat.id ? 'bg-indigo-200 text-indigo-800' : 'bg-slate-100 text-slate-400'}`}>
                {categoryCounts[cat.id] || 0}
              </span>
            </button>
          ))}
        </nav>

        <div className="p-6 bg-slate-50 border-t border-slate-100 mx-4 mb-4 rounded-3xl">
          <p className="text-[10px] text-slate-500 leading-relaxed font-bold italic">
            "আপনার ডাটা আপনার ব্রাউজারেই সংরক্ষিত।"
          </p>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 min-w-0 flex flex-col h-screen overflow-y-auto">
        {/* Top Header */}
        <header className="hidden md:flex bg-white/80 backdrop-blur-md border-b border-slate-100 p-4 px-8 items-center justify-between sticky top-0 z-30 no-print">
          <h2 className="text-xl font-black text-slate-800 tracking-tight">
            {selectedCategory === 'Home' ? 'ড্যাশবোর্ড' : selectedCategory}
          </h2>
          
          <div className="flex items-center gap-4 flex-1 justify-center max-w-lg mx-auto">
            {selectedCategory !== 'Home' && !selectedTemplate && (
              <div className="relative w-full">
                <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-300" size={16} />
                <input 
                  type="text" 
                  placeholder={`${selectedCategory}-এ সার্চ করুন...`}
                  className="w-full pl-10 pr-4 py-2.5 bg-slate-50 border-none rounded-xl text-sm outline-none focus:ring-2 focus:ring-indigo-500/10 focus:bg-white transition-all font-medium"
                  value={filterQuery}
                  onChange={(e) => setFilterQuery(e.target.value)}
                />
              </div>
            )}
          </div>

          <div className="flex items-center gap-4">
            <p className="text-[10px] font-bold text-slate-400 uppercase">বর্তমানে {TEMPLATES.length}+ আবেদন যুক্ত আছে</p>
          </div>
        </header>

        <div className="p-4 md:p-10 max-w-6xl mx-auto w-full flex-1">
          {selectedTemplate ? (
            /* EDITOR VIEW */
            <div className="animate-in fade-in slide-in-from-bottom-6 duration-500">
               <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8 no-print">
                <div className="flex flex-col gap-1">
                  <button 
                    onClick={() => setSelectedTemplate(null)}
                    className="bg-white text-slate-600 px-5 py-2.5 rounded-2xl text-sm font-bold flex items-center gap-2 hover:bg-slate-100 transition-all border border-slate-200 self-start"
                  >
                    ← তালিকা ফিরে যান
                  </button>
                  {lastSavedTime && (
                    <p className="text-[10px] font-bold text-slate-400 flex items-center gap-1 ml-1 mt-1">
                      <Clock size={10} /> সর্বশেষ সেভ: {lastSavedTime}
                    </p>
                  )}
                </div>
                
                {saveStatus && (
                  <div className={`px-6 py-2.5 rounded-full text-xs font-bold flex items-center gap-2 animate-in zoom-in shadow-xl border ${
                    saveStatus.type === 'success' ? 'bg-green-50 border-green-100 text-green-700' : 'bg-indigo-50 border-indigo-100 text-indigo-700'
                  }`}>
                    {saveStatus.type === 'success' ? <CheckCircle2 size={16} /> : <AlertCircle size={16} />}
                    {saveStatus.message}
                  </div>
                )}
                
                <div className="flex flex-wrap gap-2 w-full md:w-auto">
                   <button 
                    onClick={handleSaveTemplate}
                    className="flex-1 md:flex-none bg-indigo-600 text-white px-6 py-3 rounded-2xl text-sm font-bold flex items-center justify-center gap-2 hover:bg-indigo-700 shadow-xl shadow-indigo-100 transition-all active:scale-95"
                  >
                    <Save size={18} /> সেভ ড্রাফট
                  </button>
                  <button 
                    onClick={generateWithAI}
                    disabled={isGenerating}
                    className="flex-1 md:flex-none bg-purple-600 text-white px-6 py-3 rounded-2xl text-sm font-bold flex items-center justify-center gap-2 hover:bg-purple-700 transition-all disabled:opacity-50"
                  >
                    <Sparkles size={18} /> {isGenerating ? 'অপেক্ষা করুন...' : 'AI রিফাইন'}
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-[2rem] shadow-2xl shadow-slate-200/50 overflow-hidden border border-slate-100 print:shadow-none print:border-none">
                <div className="bg-slate-50/50 border-b border-slate-100 px-8 py-6 no-print flex justify-between items-center">
                  <h2 className="text-xl font-black text-slate-800 tracking-tight">{selectedTemplate.title}</h2>
                  <div className="flex gap-2">
                    <button onClick={handlePrint} className="p-2 hover:bg-white rounded-xl text-slate-400 hover:text-indigo-600 transition-all" title="প্রিন্ট করুন">
                      <Printer size={20} />
                    </button>
                    <button onClick={handleDownloadWord} className="p-2 hover:bg-white rounded-xl text-slate-400 hover:text-blue-600 transition-all" title="ডাউনলোড ওয়ার্ড ফাইল">
                      <Download size={20} />
                    </button>
                  </div>
                </div>

                <div className="p-8 md:p-14">
                   <textarea 
                    className="w-full h-[700px] p-0 text-xl text-slate-700 leading-relaxed bg-transparent border-none focus:ring-0 outline-none print:h-auto font-sans"
                    value={editedContent}
                    onChange={(e) => setEditedContent(e.target.value)}
                    spellCheck={false}
                    placeholder="এখানে আবেদন লিখুন..."
                   />
                </div>
              </div>
            </div>
          ) : (
            selectedCategory === 'Home' ? renderDashboard() : (
              /* CATEGORY LIST VIEW */
              <div className="space-y-6">
                <div className="flex flex-col md:flex-row md:items-end justify-between gap-6 no-print">
                  <div>
                    <h2 className="text-4xl font-black text-slate-900 tracking-tighter mb-1">{selectedCategory}</h2>
                    <p className="text-slate-500 font-medium">এই ক্যাটাগরিতে মোট {filteredTemplates.length} টি আবেদন রয়েছে।</p>
                  </div>
                </div>

                {filteredTemplates.length > 0 ? (
                  <div className="bg-white rounded-[1.5rem] shadow-sm border border-slate-100 overflow-hidden no-print">
                    <div className="divide-y divide-slate-50">
                      {filteredTemplates.map((template, index) => {
                        const isUserTemplate = template.id.startsWith('user-') || template.id.startsWith('ai-');
                        const snippet = template.content.split('\n').filter(l => l.trim()).slice(0, 1).join(' ');
                        
                        return (
                          <div 
                            key={template.id}
                            onClick={() => handleSelectTemplate(template)}
                            className="group flex flex-col md:flex-row md:items-center gap-4 p-5 hover:bg-indigo-50/30 transition-all cursor-pointer border-l-4 border-transparent hover:border-indigo-600"
                          >
                            <div className="hidden md:flex flex-shrink-0 w-12 h-12 rounded-xl bg-slate-50 text-slate-400 items-center justify-center font-bold text-sm group-hover:bg-indigo-600 group-hover:text-white transition-all">
                               {index + 1}
                            </div>
                            <div className="flex-1 min-w-0">
                               <div className="flex items-center gap-2 mb-0.5">
                                 <h3 className="text-lg font-bold text-slate-800 group-hover:text-indigo-700 transition-colors truncate">
                                   {template.title}
                                 </h3>
                                 {isUserTemplate && (
                                   <span className="flex-shrink-0 text-[8px] font-black text-white bg-green-500 px-1.5 py-0.5 rounded uppercase flex items-center gap-1">
                                     <CheckCircle2 size={8} /> সংরক্ষিত
                                   </span>
                                 )}
                               </div>
                               <p className="text-xs text-slate-400 truncate font-medium italic">
                                 খসড়া প্রিভিউ: {snippet}...
                               </p>
                            </div>
                            <div className="flex items-center gap-3 ml-auto">
                               <div className="flex gap-1">
                                  {isUserTemplate && (
                                    <button 
                                     onClick={(e) => handleDeleteTemplate(e, template.id)}
                                     className="p-2 text-slate-300 hover:text-red-500 hover:bg-red-100 rounded-lg transition-all"
                                    >
                                      <Trash2 size={18} />
                                    </button>
                                  )}
                                  <div className="p-2 text-slate-300 group-hover:text-indigo-600 group-hover:bg-white rounded-lg transition-all">
                                     <ExternalLink size={18} />
                                  </div>
                               </div>
                               <ChevronRight size={18} className="text-slate-200 group-hover:text-indigo-600 group-hover:translate-x-1 transition-all" />
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                ) : (
                  <div className="bg-white p-20 rounded-[2.5rem] text-center border border-slate-100 no-print shadow-sm">
                     <FileSearch size={48} className="text-slate-200 mx-auto mb-6" />
                     <h3 className="text-xl font-bold text-slate-800">কোনো ফলাফল পাওয়া যায়নি</h3>
                     <p className="text-slate-400 mt-2">অন্য কিছু লিখে চেষ্টা করুন অথবা এআই এর সাহায্য নিন।</p>
                  </div>
                )}
              </div>
            )
          )}
        </div>
      </main>
    </div>
  );
};

export default App;
