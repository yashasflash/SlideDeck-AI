import React, { useState, useEffect } from 'react';
import pptxgen from "pptxgenjs";
import { 
  Sparkles, Play, Plus, Trash2, Layout, Wand2, Clock, BookOpen, 
  ArrowRight, Download, Cpu, Code, FileText, Maximize, Briefcase, 
  GraduationCap, Presentation, LineChart, BookOpenCheck, ArrowLeft, Home, Check, Key
} from 'lucide-react';

const THEMES = [
  { id: 'midnight', name: 'Midnight Dark', bg: 'bg-gradient-to-br from-slate-900 via-slate-950 to-neutral-950', text: 'text-slate-100', muted: 'text-slate-400', border: 'border-slate-800', font: 'font-sans' },
  { id: 'nordic', name: 'Nordic Light', bg: 'bg-gradient-to-br from-zinc-50 via-neutral-100 to-zinc-200', text: 'text-zinc-800', muted: 'text-zinc-500', border: 'border-zinc-200', font: 'font-sans' }
];

const FONTS = [
  { id: 'font-sans', name: 'Inter Sans' },
  { id: 'font-serif', name: 'Lora Serif' },
  { id: 'font-mono', name: 'JetBrains Mono' }
];

const COLOR_MAP = {
  default: { hex: '#4f46e5', name: 'indigo', text: 'text-indigo-400', bg: 'bg-indigo-600', hover: 'hover:bg-indigo-500', border: 'border-indigo-500' },
  student: { hex: '#6366f1', name: 'indigo', text: 'text-indigo-400', bg: 'bg-indigo-600', hover: 'hover:bg-indigo-500', border: 'border-indigo-500' },
  businessman: { hex: '#3b82f6', name: 'blue', text: 'text-blue-400', bg: 'bg-blue-600', hover: 'hover:bg-blue-500', border: 'border-blue-500' },
  professor: { hex: '#f59e0b', name: 'amber', text: 'text-amber-400', bg: 'bg-amber-600', hover: 'hover:bg-amber-500', border: 'border-amber-500' }
};

const AuroraBackground = ({ colorHex }) => {
  return (
    <div className="absolute inset-0 z-0 overflow-hidden pointer-events-none transition-colors duration-1000 bg-black">
      <style>{`
        @keyframes float1 { 0% { transform: translate(0, 0) scale(1); } 33% { transform: translate(5%, -5%) scale(1.1); } 66% { transform: translate(-5%, 5%) scale(0.9); } 100% { transform: translate(0, 0) scale(1); } }
        @keyframes float2 { 0% { transform: translate(0, 0) scale(1); } 33% { transform: translate(-5%, 5%) scale(1.2); } 66% { transform: translate(5%, -5%) scale(0.8); } 100% { transform: translate(0, 0) scale(1); } }
        .aurora-orb { position: absolute; border-radius: 50%; filter: blur(100px); opacity: 0.4; transition: background-color 1s ease; }
      `}</style>
      <div className="aurora-orb w-[60vw] h-[60vw] md:w-[40vw] md:h-[40vw]" style={{ top: '-10%', right: '-10%', backgroundColor: colorHex, animation: 'float1 15s infinite ease-in-out' }} />
      <div className="aurora-orb w-[70vw] h-[70vw] md:w-[50vw] md:h-[50vw]" style={{ bottom: '-20%', left: '-10%', backgroundColor: colorHex, animation: 'float2 20s infinite ease-in-out', opacity: 0.3 }} />
      <div className="absolute inset-0 bg-[url('data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHdpZHRoPSI0MCIgaGVpZ2h0PSI0MCI+CjxwYXRoIGQ9Ik0wIDBoNDB2NDBIMHoiIGZpbGw9Im5vbmUiLz4KPHBhdGggZD0iTTAgMTBoNDBNMTAgMHY0ME0wIDIwaDQwTTIwIDB2NDBNMCAzMGg0ME0zMCAwdjQwIiBzdHJva2U9InJnYmEoMjU1LDI1NSwyNTUsMC4wMykiIHN0cm9rZS13aWR0aD0iMSIvPgo8L3N2Zz4=')] opacity-50 mix-blend-overlay"></div>
    </div>
  );
};

export default function App() {
  const [appStep, setAppStep] = useState(1); 
  const [persona, setPersona] = useState(""); 
  const [activeColor, setActiveColor] = useState(COLOR_MAP.default);

  // --- LOCAL STORAGE UPGRADE: Automatically loads key if saved previously ---
  const savedApiKey = localStorage.getItem('gemini_api_key') || "";

  const [inputs, setInputs] = useState({
    title: "", apiKey: savedApiKey, image: "",
    studentProjectType: "both", hardware: "", software: "",
    graphType: "revenue", businessGoal: "",
    courseLevel: "Undergraduate", lectureFocus: ""
  });

  const [isGenerating, setIsGenerating] = useState(false);
  const [presentation, setPresentation] = useState({ title: "Workspace Template", theme: "midnight", slides: [] });
  const [activeSlideId, setActiveSlideId] = useState(null);
  const [selectedThemeId, setSelectedThemeId] = useState("midnight");
  const [selectedFont, setSelectedFont] = useState("font-sans");
  const [isPreviewMode, setIsPreviewMode] = useState(false);
  const [previewSlideIdx, setPreviewSlideIdx] = useState(0);
  const [notification, setNotification] = useState(null);
  
  const [presenterTime, setPresenterTime] = useState(0);
  const [isTimerRunning, setIsTimerRunning] = useState(false);

  const currentTheme = THEMES.find(t => t.id === selectedThemeId) || THEMES[0];

  useEffect(() => {
    let interval = null;
    if (isTimerRunning) interval = setInterval(() => setPresenterTime(t => t + 1), 1000);
    else clearInterval(interval);
    return () => clearInterval(interval);
  }, [isTimerRunning]);

  useEffect(() => {
    const handleKeyDown = (e) => {
      if (!isPreviewMode) return;
      if (e.key === 'ArrowRight' || e.key === ' ') setPreviewSlideIdx(p => Math.min(presentation.slides.length - 1, p + 1));
      else if (e.key === 'ArrowLeft') setPreviewSlideIdx(p => Math.max(0, p - 1));
      else if (e.key === 'Escape') exitPresentation();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isPreviewMode, presentation.slides.length]);

  const showToast = (message, type = 'success') => {
    setNotification({ message, type });
    setTimeout(() => setNotification(null), 4000);
  };

  const updateActiveSlide = (updater) => {
    const updatedSlides = presentation.slides.map(slide => slide.id === activeSlideId ? updater(slide) : slide);
    setPresentation({ ...presentation, slides: updatedSlides });
  };

  const getActiveSlide = () => presentation.slides.find(s => s.id === activeSlideId) || presentation.slides[0];

  // ==========================================
  // 🧠 THE REAL AI GENERATION ENGINE 🧠
  // ==========================================
  const handleGeneratePresentation = async (e) => {
    e.preventDefault();
    if (!inputs.title.trim()) { showToast("Please enter a Presentation Title", "error"); return; }
    
    setIsGenerating(true);

    // --- REAL AI GENERATION (If API Key is provided) ---
    if (inputs.apiKey.trim() !== "") {
      showToast("AI is researching and writing your slides...", "info");
      
      const prompt = `
        You are an expert presentation builder. Generate a highly detailed, accurate 7-slide presentation about "${inputs.title}".
        Persona: ${persona}. 
        ${persona === 'student' ? `Project Type: ${inputs.studentProjectType}. Hardware: ${inputs.hardware}. Software: ${inputs.software}.` : ''}
        ${persona === 'businessman' ? `Business Goal: ${inputs.businessGoal}. Graph focus: ${inputs.graphType}.` : ''}
        ${persona === 'professor' ? `Academic Level: ${inputs.courseLevel}. Focus: ${inputs.lectureFocus}.` : ''}
        
        Write real, factual, detailed paragraphs and bullet points about this specific topic. Do not use generic placeholder text. Include real terminology.
        
        You MUST return ONLY a valid JSON array. Do not include markdown formatting like \`\`\`json.
        Schema for each object in the array:
        {
          "id": "unique-string",
          "layout": "Must be exactly one of: title, standard, twocolumn, flowchart, highlight, quote",
          "title": "Detailed Slide Title",
          "caption": "Short category",
          "highlightText": "Use for quotes, big metrics, or subtitles",
          "bullets": ["Detailed point 1", "Detailed point 2", "Detailed point 3"],
          "col1": "Text for left column (use \\n for line breaks)",
          "col2": "Text for right column (use \\n for line breaks)",
          "steps": ["Step 1", "Step 2", "Step 3", "Step 4"] (Only use if layout is flowchart),
          "notes": "Detailed speaker notes"
        }
      `;

      try {
        const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${inputs.apiKey}`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: { response_mime_type: "application/json" }
          })
        });

        const data = await response.json();
        
        if (data.error) throw new Error(data.error.message);
        
        const generatedSlides = JSON.parse(data.candidates[0].content.parts[0].text);
        
        setPresentation({ title: inputs.title, theme: selectedThemeId, slides: generatedSlides });
        setActiveSlideId(generatedSlides[0].id);
        setIsGenerating(false);
        setAppStep(3); 
        showToast("AI Deck Generated Successfully!", "success");
        return;
      } catch (error) {
        console.error(error);
        showToast("AI Error: Check API Key. Falling back to local engine.", "error");
      }
    }

    // --- FALLBACK LOCAL TEMPLATE ENGINE (If no key or API fails) ---
    setTimeout(() => {
      let generatedSlides = [];
      const topic = inputs.title || "The Subject";

      if (persona === "student") {
        const isTheory = inputs.studentProjectType === "theory";
        generatedSlides.push({ id: `s1`, layout: "title", title: topic, caption: "Project Presentation", highlightText: `Analysis and implementation strategy for ${topic}.`, bullets: [], notes: "" });
        generatedSlides.push({ id: `s2`, layout: "twocolumn", title: "Architecture Stack", caption: "Components", col1: `HARDWARE:\n\n${inputs.hardware || 'Standard I/O components'}`, col2: `SOFTWARE:\n\n${inputs.software || 'Core Logic Framework'}`, highlightText: "", bullets: [], steps: [] });
        generatedSlides.push({ id: `s3`, layout: "flowchart", title: "Methodology Flow", caption: "Execution Logic", col1: "", col2: "", highlightText: "", bullets: [], steps: ["Data Acquisition", "Edge Processing", "System Actuation", "Status Output"] });
        generatedSlides.push({ id: `s4`, layout: "standard", title: "Expected Outcomes", caption: "Results", bullets: [`Initial testing indicates that ${topic} yields highly stable execution cycles.`, "Performance metrics track within the 95% threshold."], col1: "", col2: "", highlightText: "", steps: [] });
      } 
      else if (persona === "businessman") {
        generatedSlides.push({ id: `b1`, layout: "title", title: topic, caption: "Pitch Deck", highlightText: `Strategic business overview for ${topic}.`, bullets: [] });
        generatedSlides.push({ id: `b2`, layout: "twocolumn", title: "Market Opportunity", caption: "Solution", col1: `PROBLEM:\n\n• Current solutions are costly.\n• Fragmented data silos.`, col2: `SOLUTION:\n\n• Centralized platform.\n• Proprietary optimization logic.`, highlightText: "" });
        generatedSlides.push({ id: `b3`, layout: "highlight", title: 'Financial Projections', caption: `Data indicates a strong upward trend.`, highlightText: "+68%", bullets: [], col1: "", col2: "" });
        generatedSlides.push({ id: `b4`, layout: "flowchart", title: "Go-to-Market", caption: "Timeline", col1: "", col2: "", highlightText: "", steps: ["Seed Funding", "Beta Launch", `Scale ${topic}`, "Market Dominance"] });
      }
      else if (persona === "professor") {
        generatedSlides.push({ id: `p1`, layout: "title", title: topic, caption: `${inputs.courseLevel} Lecture`, highlightText: `An academic deep dive into ${topic}.`, bullets: [] });
        generatedSlides.push({ id: `p2`, layout: "standard", title: "Learning Objectives", caption: "Goals", bullets: [`Understand principles of ${topic}.`, `Evaluate ${inputs.lectureFocus} critically.`], col1: "", col2: "", highlightText: "" });
        generatedSlides.push({ id: `p3`, layout: "twocolumn", title: "Framework", caption: "Definitions", col1: `CONCEPT:\n\nStandardized, predictable models.`, col2: `METHODOLOGY:\n\nApplying empirical evidence.`, highlightText: "" });
        generatedSlides.push({ id: `p4`, layout: "quote", title: "Perspective", caption: `— Essential reading`, highlightText: `The true measure of understanding lies in unpredictable scenarios.`, bullets: [], col1: "", col2: "" });
      }

      setPresentation({ title: inputs.title, theme: selectedThemeId, slides: generatedSlides });
      setActiveSlideId(generatedSlides[0].id);
      setIsGenerating(false);
      setAppStep(3); 
      showToast(`Template deck generated!`, "success");
    }, 1200);
  };

  const handleExportPPTX = () => {
    showToast("Compiling PowerPoint...", "info");
    let pres = new pptxgen();
    pres.author = "SlideDeck AI";
    pres.title = presentation.title;

    presentation.slides.forEach((slideData, index) => {
      let slide = pres.addSlide();
      let bgColor = selectedThemeId === 'nordic' ? "F4F4F5" : "0F172A";
      let textColor = selectedThemeId === 'nordic' ? "18181B" : "F8FAFC";
      let accentColor = activeColor.hex.replace('#', ''); 
      
      slide.background = { color: bgColor };
      slide.addText(`Slide ${index + 1}`, { x: "90%", y: "92%", fontSize: 10, color: "888888" });

      if (slideData.caption) slide.addText(slideData.caption.toUpperCase(), { x: 0.5, y: 0.4, w: "90%", h: 0.3, fontSize: 12, color: accentColor, bold: true });
      slide.addText(slideData.title, { x: 0.5, y: 0.7, w: "90%", h: 1.0, fontSize: 32, bold: true, color: textColor, wrap: true, valign: "top" });

      if (slideData.layout === 'title') slide.addText(slideData.highlightText || "", { x: 0.5, y: 2.0, w: "90%", h: 1.5, fontSize: 24, italic: true, color: textColor, wrap: true, valign: "top" });
      else if (slideData.layout === 'twocolumn') {
         slide.addText(slideData.col1 || "", { x: 0.5, y: 2.0, w: "45%", h: "60%", fontSize: 16, color: textColor, valign: "top", wrap: true });
         slide.addText(slideData.col2 || "", { x: 5.0, y: 2.0, w: "45%", h: "60%", fontSize: 16, color: textColor, valign: "top", wrap: true });
      } 
      else if (slideData.layout === 'highlight') {
         slide.addText(slideData.highlightText || "", { x: 0.5, y: 2.5, w: "30%", fontSize: 64, bold: true, color: accentColor });
         slide.addText(slideData.caption || "", { x: 3.5, y: 2.5, w: "60%", fontSize: 18, color: textColor, wrap: true });
      }
      else if (slideData.layout === 'quote') {
         slide.addText(`"${slideData.highlightText}"` || "", { x: 0.5, y: 2.5, w:"90%", fontSize: 24, italic: true, align: "center", color: textColor, wrap: true });
      }
      else if (slideData.layout === 'flowchart') {
         let steps = slideData.steps || [];
         steps.forEach((step, i) => {
            slide.addShape(pres.ShapeType.roundRect, { x: 1.0 + (i * 2.2), y: 2.5, w: 2.0, h: 1.2, fill: "1E293B", line: { color: accentColor, width: 2 }});
            slide.addText(step, { x: 1.0 + (i * 2.2), y: 2.5, w: 2.0, h: 1.2, color: "FFFFFF", fontSize: 12, align: "center", valign: "middle", wrap: true });
            if (i < steps.length - 1) slide.addShape(pres.ShapeType.rightArrow, { x: 3.1 + (i * 2.2), y: 2.9, w: 0.5, h: 0.3, fill: accentColor });
         });
      }
      else if (slideData.layout === 'image') {
         try { slide.addImage({ path: slideData.highlightText || "https://images.unsplash.com/photo-1518770660439-4636190af475?auto=format&fit=crop&w=800&q=80", x: 2.5, y: 1.8, w: 5.0, h: 3.0, sizing: { type: "contain" } }); } catch(e) {}
      }
      else {
         if (slideData.bullets && slideData.bullets.length > 0) {
           let bulletItems = slideData.bullets.map(b => ({ text: b, options: { bullet: true, color: textColor, fontSize: 18 } }));
           slide.addText(bulletItems, { x: 0.5, y: 1.8, w: "90%", h: "65%", valign: "top" });
         }
      }
      if (slideData.notes) slide.addNotes(slideData.notes);
    });

    pres.writeFile({ fileName: `${presentation.title.replace(/\s+/g, '_')}_Deck.pptx` })
      .then(() => showToast("PowerPoint downloaded!", "success"))
      .catch(() => showToast("Error generating PowerPoint", "error"));
  };

  const handleAddSlide = () => {
    const newId = `slide-${Date.now()}`;
    const newSlide = { id: newId, layout: "standard", title: "New Slide", caption: "Details", bullets: ["Enter data here"], col1: "", col2: "", highlightText: "", steps: [], notes: "" };
    if (presentation.slides.length === 0) setPresentation({ ...presentation, slides: [newSlide] });
    else setPresentation({ ...presentation, slides: [...presentation.slides, newSlide] });
    setActiveSlideId(newId);
  };

  const handleDeleteSlide = (id) => {
    if (presentation.slides.length <= 1) return;
    const idx = presentation.slides.findIndex(s => s.id === id);
    const filtered = presentation.slides.filter(s => s.id !== id);
    setPresentation({ ...presentation, slides: filtered });
    if (activeSlideId === id) setActiveSlideId(filtered[Math.max(0, idx - 1)].id);
  };

  const startPresentation = () => {
    const currentIdx = presentation.slides.findIndex(s => s.id === activeSlideId);
    setPreviewSlideIdx(currentIdx !== -1 ? currentIdx : 0);
    setPresenterTime(0);
    setIsTimerRunning(true);
    setIsPreviewMode(true);
    const elem = document.documentElement;
    if (elem.requestFullscreen) elem.requestFullscreen().catch(() => {});
  };

  const exitPresentation = () => {
    setIsPreviewMode(false);
    setIsTimerRunning(false);
    if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen();
  };

  const selectPersona = (role) => {
    setPersona(role);
    setActiveColor(COLOR_MAP[role]);
    setAppStep(2);
  };

  const restartSetup = () => {
    setAppStep(1);
    setPersona("");
    setActiveColor(COLOR_MAP.default);
    setInputs({ title: "", apiKey: inputs.apiKey, image: "", studentProjectType: "both", hardware: "", software: "", graphType: "revenue", businessGoal: "", courseLevel: "Undergraduate", lectureFocus: "" });
  };

  const editableInputStyle = `bg-transparent border border-transparent hover:bg-slate-500/10 hover:border-slate-500/30 hover:shadow-inner focus:outline-none focus:${activeColor.border} focus:bg-slate-900/50 rounded px-1 transition-all`;

  // ==========================================
  // PAGE 1: PERSONA SELECTION
  // ==========================================
  if (appStep === 1) {
    return (
      <div className="min-h-screen text-slate-100 flex flex-col items-center justify-center p-6 font-sans relative overflow-hidden bg-black transition-colors duration-1000">
        <AuroraBackground colorHex={activeColor.hex} />
        
        <div className="text-center mb-12 relative z-50 mt-10">
          <h2 className="text-4xl md:text-6xl font-black text-white mb-4 drop-shadow-lg tracking-tight">Select your Workspace Persona</h2>
          <p className="text-xl text-gray-300 drop-shadow-md">Trusted by professionals. We tailor logic and layouts exactly to your needs.</p>
        </div>
        
        <div className="grid md:grid-cols-3 max-w-6xl gap-6 w-full relative z-10 mb-10">
          
          <div onMouseEnter={() => setActiveColor(COLOR_MAP.student)} onMouseLeave={() => setActiveColor(COLOR_MAP.default)} 
               className="relative text-white border border-neutral-800/80 backdrop-blur-md rounded-2xl bg-neutral-900/60 flex flex-col justify-between overflow-hidden group hover:border-indigo-500/50 hover:shadow-[0px_0px_30px_0px_rgba(99,102,241,0.2)] transition-all duration-300 cursor-pointer" onClick={() => selectPersona('student')}>
            <div className="absolute inset-0 bg-gradient-to-b from-indigo-500/10 to-transparent opacity-0 group-hover:opacity-100 transition-opacity duration-500"></div>
            <div className="p-8 relative z-10">
              <h3 className="text-3xl mb-2 font-bold text-indigo-300">Student</h3>
              <p className="text-sm text-gray-300 mb-8 h-10">Great for engineering projects, logic flows, and academic research.</p>
              <button className="w-full mb-8 p-4 text-xl rounded-xl bg-indigo-600 hover:bg-indigo-500 text-white font-bold hover:scale-[1.02] transition-transform shadow-lg shadow-indigo-500/20">Select Persona</button>
              <div className="space-y-3 pt-6 border-t border-neutral-700/50">
                <h4 className="font-medium text-base mb-4 text-gray-200">AI Tailored for:</h4>
                <ul className="space-y-3">
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-indigo-400" /><span className="text-sm text-gray-300">Hardware & Software integration flows</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-indigo-400" /><span className="text-sm text-gray-300">Automatic Methodology Flowcharts</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-indigo-400" /><span className="text-sm text-gray-300">Literature review & hypothesis testing</span></li>
                </ul>
              </div>
            </div>
          </div>

          <div onMouseEnter={() => setActiveColor(COLOR_MAP.businessman)} onMouseLeave={() => setActiveColor(COLOR_MAP.default)} 
               className="relative text-white border-2 border-neutral-800/80 backdrop-blur-md rounded-2xl bg-neutral-900/60 flex flex-col justify-between overflow-hidden group hover:border-blue-500 hover:shadow-[0px_0px_40px_0px_rgba(59,130,246,0.3)] transition-all duration-300 cursor-pointer transform md:-translate-y-4" onClick={() => selectPersona('businessman')}>
             <div className="absolute inset-0 bg-gradient-to-b from-blue-500/10 to-transparent opacity-0 group-hover:opacity-100 transition-opacity duration-500"></div>
            <div className="absolute top-0 left-1/2 -translate-x-1/2 -translate-y-0 bg-blue-500 text-white px-4 py-1 rounded-b-lg text-xs font-black uppercase tracking-widest shadow-md">Most Popular</div>
            <div className="p-8 relative z-10 pt-10">
              <h3 className="text-3xl mb-2 font-bold text-blue-300">Businessman</h3>
              <p className="text-sm text-gray-300 mb-8 h-10">Best value for founders, pitching investors, and defining strategic goals.</p>
              <button className="w-full mb-8 p-4 text-xl rounded-xl bg-blue-600 hover:bg-blue-500 text-white font-bold hover:scale-[1.02] transition-transform shadow-lg shadow-blue-500/30">Select Persona</button>
              <div className="space-y-3 pt-6 border-t border-neutral-700/50">
                <h4 className="font-medium text-base mb-4 text-gray-200">AI Tailored for:</h4>
                <ul className="space-y-3">
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-blue-400" /><span className="text-sm text-gray-300">Revenue & User Growth metrics</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-blue-400" /><span className="text-sm text-gray-300">Go-to-market execution strategies</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-blue-400" /><span className="text-sm text-gray-300">Executive Investment summaries</span></li>
                </ul>
              </div>
            </div>
          </div>

          <div onMouseEnter={() => setActiveColor(COLOR_MAP.professor)} onMouseLeave={() => setActiveColor(COLOR_MAP.default)} 
               className="relative text-white border border-neutral-800/80 backdrop-blur-md rounded-2xl bg-neutral-900/60 flex flex-col justify-between overflow-hidden group hover:border-amber-500/50 hover:shadow-[0px_0px_30px_0px_rgba(245,158,11,0.2)] transition-all duration-300 cursor-pointer" onClick={() => selectPersona('professor')}>
            <div className="absolute inset-0 bg-gradient-to-b from-amber-500/10 to-transparent opacity-0 group-hover:opacity-100 transition-opacity duration-500"></div>
            <div className="p-8 relative z-10">
              <h3 className="text-3xl mb-2 font-bold text-amber-300">Professor</h3>
              <p className="text-sm text-gray-300 mb-8 h-10">Advanced logic for structuring academic lectures and case studies.</p>
              <button className="w-full mb-8 p-4 text-xl rounded-xl bg-amber-600 hover:bg-amber-500 text-white font-bold hover:scale-[1.02] transition-transform shadow-lg shadow-amber-500/20">Select Persona</button>
              <div className="space-y-3 pt-6 border-t border-neutral-700/50">
                <h4 className="font-medium text-base mb-4 text-gray-200">AI Tailored for:</h4>
                <ul className="space-y-3">
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-amber-400" /><span className="text-sm text-gray-300">Academic Learning Objective lists</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-amber-400" /><span className="text-sm text-gray-300">Complex Theoretical frameworks</span></li>
                  <li className="flex items-center gap-3"><Check className="w-4 h-4 text-amber-400" /><span className="text-sm text-gray-300">Reading assignment and Q&A formats</span></li>
                </ul>
              </div>
            </div>
          </div>

        </div>
      </div>
    )
  }

  // ==========================================
  // PAGE 2: DYNAMIC INPUT FORM 
  // ==========================================
  if (appStep === 2) {
    return (
      <div className="min-h-screen bg-slate-950 text-slate-100 flex flex-col items-center justify-center p-6 font-sans relative overflow-hidden transition-colors duration-1000">
        <div className="absolute top-0 left-[10%] right-[10%] w-[80%] h-full z-0 opacity-20 mix-blend-screen pointer-events-none" style={{ backgroundImage: `radial-gradient(circle at center, ${activeColor.hex} 0%, transparent 60%)` }} />

        <div className="w-full max-w-2xl bg-slate-900/90 backdrop-blur-md border border-slate-800 rounded-3xl p-8 shadow-2xl relative z-10">
          <button onClick={() => setAppStep(1)} className="absolute top-8 left-8 text-slate-400 hover:text-white flex items-center gap-2 text-sm font-semibold transition-colors"><ArrowLeft className="w-4 h-4" /> Back</button>
          
          <div className="text-center mb-8 mt-2">
            <h2 className="text-3xl font-extrabold capitalize text-white">{persona} Configuration</h2>
            <p className="text-sm text-slate-400 mt-2">Provide a few details. The AI will weave these into your slides.</p>
          </div>

          <form onSubmit={handleGeneratePresentation} className="space-y-6">
            
            {/* UPDATED: API KEY INPUT WITH LOCAL STORAGE SAVE */}
            <div className="p-4 bg-indigo-950/30 border border-indigo-500/30 rounded-xl mb-6">
              <label className={`text-xs font-bold text-indigo-300 uppercase tracking-wider mb-2 flex items-center gap-2`}><Key className="w-4 h-4"/> Gemini API Key (Optional)</label>
              <input 
                type="password" 
                value={inputs.apiKey} 
                onChange={e => {
                  setInputs({...inputs, apiKey: e.target.value});
                  localStorage.setItem('gemini_api_key', e.target.value); // <--- SAVES TO BROWSER MEMORY
                }} 
                placeholder="Paste your free Google Gemini API Key for real AI generation..." 
                className="w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:border-indigo-500 transition-colors" 
              />
              <p className="text-[10px] text-slate-400 mt-2">Your key is saved locally. Leave blank to use the standard structural template engine.</p>
            </div>

            <div>
              <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><FileText className="w-4 h-4"/> Core Subject / Title</label>
              <input type="text" spellCheck={true} value={inputs.title} onChange={e => setInputs({...inputs, title: e.target.value})} placeholder="e.g., Smart Solar Integration, Q4 Financial Review..." className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-base text-slate-200 focus:outline-none focus:${activeColor.border} shadow-inner transition-colors`} autoFocus />
            </div>

            {persona === "student" && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6 p-6 bg-slate-800/30 rounded-2xl border border-slate-700/50">
                <div className="md:col-span-2">
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><Layers className="w-4 h-4"/> Project Type</label>
                  <select value={inputs.studentProjectType} onChange={e => {
                    const val = e.target.value;
                    setInputs({...inputs, studentProjectType: val, hardware: (val === 'software' || val === 'theory') ? '' : inputs.hardware, software: (val === 'hardware' || val === 'theory') ? '' : inputs.software})
                  }} className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} transition-colors`}>
                    <option value="both">Integrated (Hardware & Software)</option>
                    <option value="hardware">Hardware / Electronics Only</option>
                    <option value="software">Software / App Only</option>
                    <option value="theory">Theory / Research Only</option>
                  </select>
                </div>
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2 ${inputs.studentProjectType === 'software' || inputs.studentProjectType === 'theory' ? 'opacity-40' : ''}`}><Cpu className="w-4 h-4"/> Hardware Stack</label>
                  <input type="text" spellCheck={true} disabled={inputs.studentProjectType === 'software' || inputs.studentProjectType === 'theory'} value={inputs.hardware} onChange={e => setInputs({...inputs, hardware: e.target.value})} placeholder={inputs.studentProjectType === 'software' || inputs.studentProjectType === 'theory' ? "N/A" : "e.g., ESP32, LDR Sensors"} className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} disabled:opacity-30 disabled:cursor-not-allowed transition-colors`} />
                </div>
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2 ${inputs.studentProjectType === 'hardware' || inputs.studentProjectType === 'theory' ? 'opacity-40' : ''}`}><Code className="w-4 h-4"/> Software Stack</label>
                  <input type="text" spellCheck={true} disabled={inputs.studentProjectType === 'hardware' || inputs.studentProjectType === 'theory'} value={inputs.software} onChange={e => setInputs({...inputs, software: e.target.value})} placeholder={inputs.studentProjectType === 'hardware' || inputs.studentProjectType === 'theory' ? "N/A" : "e.g., React, Python, C++"} className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} disabled:opacity-30 disabled:cursor-not-allowed transition-colors`} />
                </div>
              </div>
            )}

            {persona === "businessman" && (
              <div className="grid grid-cols-1 gap-6 p-6 bg-slate-800/30 rounded-2xl border border-slate-700/50">
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><Briefcase className="w-4 h-4"/> Primary Business Goal</label>
                  <input type="text" spellCheck={true} value={inputs.businessGoal} onChange={e => setInputs({...inputs, businessGoal: e.target.value})} placeholder="e.g., Secure Series A funding, Expand to EU..." className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} transition-colors`} />
                </div>
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><LineChart className="w-4 h-4"/> Focus Metric Graph</label>
                  <select value={inputs.graphType} onChange={e => setInputs({...inputs, graphType: e.target.value})} className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} transition-colors`}>
                    <option value="revenue">Revenue & Sales Target</option>
                    <option value="growth">User / Company Growth Target</option>
                    <option value="market">Market Share Distribution</option>
                  </select>
                </div>
              </div>
            )}

            {persona === "professor" && (
              <div className="grid grid-cols-1 gap-6 p-6 bg-slate-800/30 rounded-2xl border border-slate-700/50">
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><GraduationCap className="w-4 h-4"/> Academic Level</label>
                  <select value={inputs.courseLevel} onChange={e => setInputs({...inputs, courseLevel: e.target.value})} className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} transition-colors`}>
                    <option value="Undergraduate">Undergraduate Level</option>
                    <option value="Master's / Graduate">Master's / Graduate Level</option>
                    <option value="High School">High School Level</option>
                  </select>
                </div>
                <div>
                  <label className={`text-xs font-bold ${activeColor.text} uppercase tracking-wider mb-2 flex items-center gap-2`}><BookOpenCheck className="w-4 h-4"/> Core Lecture Focus</label>
                  <input type="text" spellCheck={true} value={inputs.lectureFocus} onChange={e => setInputs({...inputs, lectureFocus: e.target.value})} placeholder="e.g., Applied Thermodynamics, Market Behavior..." className={`w-full px-4 py-3 bg-slate-950/80 border border-slate-700 rounded-xl text-sm text-slate-200 focus:outline-none focus:${activeColor.border} transition-colors`} />
                </div>
              </div>
            )}

            <button type="submit" disabled={isGenerating} className={`w-full py-4 rounded-xl font-extrabold text-lg transition-all shadow-lg flex justify-center items-center gap-3 ${activeColor.bg} ${activeColor.hover} text-white`}>
              {isGenerating ? <Sparkles className="w-5 h-5 animate-pulse" /> : <Wand2 className="w-5 h-5" />}
              {isGenerating ? "AI is Architecting Slides..." : "Generate Workspace"}
            </button>
          </form>
        </div>
      </div>
    )
  }

  // ==========================================
  // PAGE 3: MAIN WORKSPACE DASHBOARD 
  // ==========================================
  return (
    <div className="min-h-screen bg-slate-950 text-slate-100 flex flex-col font-sans antialiased selection:bg-indigo-500/30 overflow-hidden relative transition-colors duration-1000">
      
      {notification && (
        <div className="fixed top-6 right-6 z-50 px-5 py-4 rounded-xl border flex items-center gap-3 shadow-2xl bg-slate-900 border-indigo-500/40 text-slate-100">
          <Sparkles className="w-5 h-5 text-indigo-400" />
          <span className="text-sm font-semibold">{notification.message}</span>
        </div>
      )}

      <div className="flex-1 flex flex-col h-screen relative z-10">
        <header className="border-b border-slate-800 bg-slate-900/70 backdrop-blur-md px-6 py-4 flex items-center justify-between z-40 shrink-0">
          <div className="flex items-center gap-3">
            <div className={`w-10 h-10 rounded-xl ${activeColor.bg} flex items-center justify-center shadow-lg transition-colors`}><Wand2 className="w-5 h-5 text-white" /></div>
            <div><h1 className="text-base font-bold tracking-tight text-white">SlideDeck AI Pro</h1><p className="text-[11px] text-slate-400 capitalize">{persona} Mode</p></div>
          </div>
          <div className="flex items-center gap-3">
            <button onClick={restartSetup} className="px-4 py-2 rounded-lg border border-slate-800 hover:bg-slate-800 text-slate-300 transition-all flex items-center gap-2 text-xs font-bold"><Home className="w-4 h-4" /> Start Over</button>
            <div className="w-px h-6 bg-slate-800"></div>
            <button onClick={handleExportPPTX} className="px-4 py-2 rounded-lg border border-slate-800 bg-slate-900 hover:bg-slate-800 text-slate-300 transition-all flex items-center gap-2 text-xs font-bold shadow-md"><Download className="w-4 h-4 text-orange-400" /><span>Download .PPTX</span></button>
            <button onClick={startPresentation} className={`px-5 py-2 rounded-lg ${activeColor.bg} ${activeColor.hover} text-white transition-all flex items-center gap-2 text-xs font-bold shadow-md`}><Maximize className="w-4 h-4" /><span>Present Fullscreen</span></button>
          </div>
        </header>

        <div className="flex-1 flex flex-col lg:flex-row overflow-hidden relative">
          
          <div className="absolute top-0 left-0 w-full h-full z-0 opacity-10 pointer-events-none transition-all duration-1000" style={{ backgroundImage: `radial-gradient(circle at center, ${activeColor.hex} 0%, transparent 80%)` }} />

          <aside className="w-full lg:w-64 border-r border-slate-800 bg-slate-950 p-4 overflow-y-auto shrink-0 relative z-10">
            <div className="flex items-center justify-between mb-4">
              <span className="text-xs font-bold tracking-wider text-slate-400 uppercase">Outline ({presentation.slides.length})</span>
              <button onClick={handleAddSlide} className={`p-1 rounded bg-slate-800 ${activeColor.text} ${activeColor.border} hover:bg-slate-700 transition-colors`}><Plus className="w-4 h-4" /></button>
            </div>
            <div className="space-y-2">
              {presentation.slides.map((slide, idx) => (
                <div key={slide.id} onClick={() => setActiveSlideId(slide.id)} className={`group relative p-3 rounded-xl border cursor-pointer transition-all ${slide.id === activeSlideId ? `bg-slate-900 border ${activeColor.border} shadow-md` : 'bg-slate-900/40 border-slate-800 hover:bg-slate-800/80'}`}>
                  <span className="text-[9px] font-bold text-slate-500 uppercase">SLIDE {idx + 1} • {slide.layout}</span>
                  <h4 className="text-xs font-bold text-slate-200 truncate mt-1 pr-6">{slide.title || "Untitled Slide"}</h4>
                  <button onClick={(e) => { e.stopPropagation(); handleDeleteSlide(slide.id); }} className="absolute right-2 top-3 opacity-0 group-hover:opacity-100 p-1 text-red-400 hover:bg-slate-800 rounded"><Trash2 className="w-3 h-3" /></button>
                </div>
              ))}
            </div>
          </aside>

          <section className="flex-1 bg-transparent p-4 md:p-8 flex flex-col items-center border-r border-slate-800 overflow-y-auto relative z-10">
            <div className="w-full max-w-4xl mb-3 flex items-center justify-between text-xs text-slate-400"><span className="font-semibold flex items-center gap-2"><Layout className="w-3.5 h-3.5" /> Inline Editor Active — Speller Checker Enabled</span></div>

            {activeSlideId && getActiveSlide() && (
              <div className={`w-full max-w-4xl aspect-[16/9] rounded-2xl shadow-2xl relative flex flex-col p-8 md:p-12 border ${currentTheme.bg} ${currentTheme.border} ${selectedFont} shrink-0`}>
                <div className="mb-4">
                  <input type="text" spellCheck={true} value={getActiveSlide().caption || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, caption: e.target.value }))} className={`w-full text-xs font-bold uppercase ${activeColor.text} tracking-widest ${editableInputStyle}`} placeholder="ADD SECTION CATEGORY..." />
                  <textarea spellCheck={true} value={getActiveSlide().title || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, title: e.target.value }))} className={`w-full text-3xl font-extrabold mt-1 text-white leading-tight resize-none ${editableInputStyle}`} rows={2} placeholder="Main Title Here..." />
                </div>

                <div className="flex-1 flex flex-col justify-center mt-2">
                  {getActiveSlide().layout === "standard" && (
                    <div className="space-y-3">
                      {(getActiveSlide().bullets || []).map((bullet, idx) => (
                        <div key={idx} className="flex items-start gap-3 relative group">
                          <span className={`${activeColor.text} font-bold mt-1`}>▪</span>
                          <textarea spellCheck={true} value={bullet} onChange={(e) => updateActiveSlide(s => { const upd = [...s.bullets]; upd[idx] = e.target.value; return { ...s, bullets: upd }; })} className={`w-full text-base text-slate-200 resize-none ${editableInputStyle}`} rows={2} placeholder="Enter bullet point text..." />
                        </div>
                      ))}
                      <button onClick={() => updateActiveSlide(s => ({ ...s, bullets: [...(s.bullets || []), "New point"] }))} className={`text-xs ${activeColor.text} font-semibold opacity-60 hover:opacity-100 ml-5`}>+ Add Bullet</button>
                    </div>
                  )}
                  {getActiveSlide().layout === "twocolumn" && (
                    <div className="grid grid-cols-2 gap-8 h-full">
                      <textarea spellCheck={true} value={getActiveSlide().col1 || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, col1: e.target.value }))} className={`h-full text-sm text-slate-300 resize-none pr-4 border-r border-slate-700/30 ${editableInputStyle}`} placeholder="Left Column content..." />
                      <textarea spellCheck={true} value={getActiveSlide().col2 || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, col2: e.target.value }))} className={`h-full text-sm text-slate-300 resize-none pl-4 ${editableInputStyle}`} placeholder="Right Column content..." />
                    </div>
                  )}
                  {getActiveSlide().layout === "flowchart" && (
                    <div className="flex items-center justify-between h-full gap-2 mt-4">
                      {(getActiveSlide().steps || ["Step 1", "Step 2", "Step 3"]).map((step, idx, arr) => (
                        <React.Fragment key={idx}>
                          <div className={`flex-1 bg-slate-900/80 border-2 border-transparent hover:${activeColor.border} p-4 rounded-xl shadow-lg flex items-center justify-center text-center transition-colors`}>
                            <textarea spellCheck={true} value={step} onChange={(e) => updateActiveSlide(s => { const upd = [...(s.steps||[])]; upd[idx] = e.target.value; return { ...s, steps: upd }; })} className={`w-full h-20 text-xs md:text-sm font-semibold text-slate-200 resize-none text-center ${editableInputStyle}`} placeholder={`Step ${idx + 1}`} />
                          </div>
                          {idx < arr.length - 1 && <ArrowRight className={`w-6 h-6 ${activeColor.text} shrink-0`} />}
                        </React.Fragment>
                      ))}
                    </div>
                  )}
                  {getActiveSlide().layout === "image" && (
                    <div className={`flex-1 flex flex-col items-center justify-center border-2 border-dashed border-slate-700 hover:${activeColor.border} rounded-xl overflow-hidden bg-slate-900/50 p-2 transition-colors`}>
                      <img src={getActiveSlide().highlightText || ""} alt="Visual" className="max-h-full object-contain" onError={(e) => { e.target.style.display = 'none'; e.target.nextSibling.style.display = 'block'; }} />
                      <div style={{display: getActiveSlide().highlightText ? 'none' : 'block'}} className="text-slate-500 text-sm italic">Enter image URL below</div>
                      <input type="text" spellCheck={false} value={getActiveSlide().highlightText || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, highlightText: e.target.value }))} className={`w-full mt-2 text-xs text-center ${activeColor.text} ${editableInputStyle}`} placeholder="Paste Image URL here to render..." />
                    </div>
                  )}
                  {getActiveSlide().layout === "title" && (
                     <textarea spellCheck={true} value={getActiveSlide().highlightText || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, highlightText: e.target.value }))} className={`w-full text-xl italic text-slate-300 resize-none ${editableInputStyle}`} rows={3} placeholder="Project summary or tagline..." />
                  )}
                  {getActiveSlide().layout === "highlight" && (
                    <div className="flex items-center justify-around h-full">
                      <input type="text" spellCheck={false} value={getActiveSlide().highlightText || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, highlightText: e.target.value }))} className={`bg-transparent text-6xl font-black text-center w-52 ${activeColor.text} ${editableInputStyle}`} placeholder="e.g. 50%" />
                      <textarea spellCheck={true} value={getActiveSlide().caption || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, caption: e.target.value }))} className={`border border-dashed border-slate-700/40 rounded p-4 text-sm w-64 text-slate-300 resize-none ${editableInputStyle}`} rows={4} placeholder="Detail context..." />
                    </div>
                  )}
                  {getActiveSlide().layout === "quote" && (
                    <div className="text-center h-full flex items-center justify-center">
                      <textarea spellCheck={true} value={getActiveSlide().highlightText || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, highlightText: e.target.value }))} className={`w-full text-2xl italic text-center resize-none text-slate-200 ${editableInputStyle}`} rows={4} placeholder='"Quote..."' />
                    </div>
                  )}
                </div>
              </div>
            )}
          </section>

          <aside className="w-full lg:w-64 bg-slate-950/80 backdrop-blur-md p-5 space-y-6 shrink-0 relative z-10 border-l border-slate-800">
            <div>
              <h3 className={`text-xs font-bold tracking-wider ${activeColor.text} uppercase mb-3 flex items-center gap-2`}><Layout className="w-4 h-4" /> Layout Design</h3>
              <div className="grid grid-cols-2 gap-2">
                {[{ id: 'title', label: 'Cover' }, { id: 'standard', label: 'List' }, { id: 'twocolumn', label: 'Columns' }, { id: 'flowchart', label: 'Flowchart' }, { id: 'highlight', label: 'Metric' }, { id: 'quote', label: 'Quote' }, { id: 'image', label: 'Image' }].map(lay => (
                  <button key={lay.id} onClick={() => updateActiveSlide(slide => ({ ...slide, layout: lay.id }))} className={`py-2 px-2 rounded text-[11px] font-semibold border transition-colors ${getActiveSlide()?.layout === lay.id ? `${activeColor.bg} border-transparent text-white` : 'bg-slate-900 border-slate-800 text-slate-300 hover:bg-slate-800'}`}>{lay.label}</button>
                ))}
              </div>
            </div>
            <div className="pt-4 border-t border-slate-800">
              <span className="text-xs font-bold text-slate-400 uppercase mb-3 flex items-center gap-2"><BookOpen className="w-4 h-4 text-emerald-400" /> Speaker Notes</span>
              <textarea spellCheck={true} value={getActiveSlide()?.notes || ""} onChange={(e) => updateActiveSlide(s => ({ ...s, notes: e.target.value }))} className={`w-full text-xs text-slate-300 resize-none h-32 ${editableInputStyle}`} placeholder="Type your presenter notes here..." />
            </div>
          </aside>
        </div>
      </div>

      {/* FULLSCREEN PRESENTATION MODE */}
      {isPreviewMode && (
        <div className="fixed inset-0 bg-slate-950 z-50 flex flex-col p-8 overflow-hidden select-none">
          <div className="absolute top-0 left-0 w-full h-full z-0 opacity-10 pointer-events-none transition-all duration-1000" style={{ backgroundImage: `radial-gradient(circle at center, ${activeColor.hex} 0%, transparent 80%)` }} />
          
          <div className="flex items-center justify-between border-b border-slate-900 pb-4 mb-4 relative z-10">
            <div className="flex items-center gap-3">
              <span className={`font-extrabold ${activeColor.text} uppercase text-xs`}>LIVE PRESENTATION</span>
              <div className="flex items-center gap-1.5 text-xs text-slate-400">
                <Clock className="w-4 h-4 text-emerald-400" />
                <span className="font-mono font-bold text-slate-300">{Math.floor(presenterTime / 60)}m {presenterTime % 60}s</span>
              </div>
            </div>
            <button onClick={exitPresentation} className="px-4 py-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-xs font-bold text-slate-200 border border-slate-700 transition-colors">Exit Fullscreen (Esc)</button>
          </div>

          <div className="flex-1 flex flex-col lg:flex-row items-center justify-center gap-8 overflow-hidden max-h-[80vh] relative z-10">
            <div className="flex-1 flex items-center justify-center h-full max-w-5xl w-full">
              <div className={`w-full aspect-[16/9] rounded-2xl p-12 border ${currentTheme.bg} ${currentTheme.border} ${selectedFont}`}>
                <div className="mb-6">
                  <span className={`text-sm font-bold tracking-widest uppercase ${activeColor.text}`}>{presentation.slides[previewSlideIdx]?.caption}</span>
                  <h2 className="text-5xl font-extrabold tracking-tight text-white mt-2">{presentation.slides[previewSlideIdx]?.title}</h2>
                </div>
                
                <div className="flex-1 flex flex-col justify-center mt-4 text-slate-200 text-xl">
                  {presentation.slides[previewSlideIdx]?.layout === "title" && <p className="italic">{presentation.slides[previewSlideIdx]?.highlightText}</p>}
                  {presentation.slides[previewSlideIdx]?.layout === "standard" && presentation.slides[previewSlideIdx]?.bullets?.map((b, i) => <p key={i} className="mb-4 flex items-start gap-3"><span className={`${activeColor.text} font-bold`}>▪</span>{b}</p>)}
                  {presentation.slides[previewSlideIdx]?.layout === "twocolumn" && (
                    <div className="grid grid-cols-2 gap-8 h-full"><div className="border-r border-slate-700/30 pr-4 whitespace-pre-wrap">{presentation.slides[previewSlideIdx]?.col1}</div><div className="pl-4 whitespace-pre-wrap">{presentation.slides[previewSlideIdx]?.col2}</div></div>
                  )}
                  {presentation.slides[previewSlideIdx]?.layout === "flowchart" && (
                    <div className="flex items-center justify-between h-full gap-4 mt-8">
                      {presentation.slides[previewSlideIdx]?.steps?.map((step, idx, arr) => (
                        <React.Fragment key={idx}>
                          <div className={`flex-1 bg-slate-900/80 border-2 ${activeColor.border} opacity-50 p-6 rounded-xl shadow-lg text-center font-semibold text-lg`}>{step}</div>
                          {idx < arr.length - 1 && <ArrowRight className={`w-8 h-8 ${activeColor.text} shrink-0`} />}
                        </React.Fragment>
                      ))}
                    </div>
                  )}
                  {presentation.slides[previewSlideIdx]?.layout === "image" && (
                    <div className="flex-1 flex items-center justify-center"><img src={presentation.slides[previewSlideIdx]?.highlightText} className="max-h-[300px] rounded-lg shadow-xl" alt="" /></div>
                  )}
                  {presentation.slides[previewSlideIdx]?.layout === "highlight" && (
                    <div className="flex items-center justify-around h-full">
                      <span className={`text-8xl font-black ${activeColor.text}`}>{presentation.slides[previewSlideIdx]?.highlightText}</span>
                      <p className="max-w-xs">{presentation.slides[previewSlideIdx]?.caption}</p>
                    </div>
                  )}
                  {presentation.slides[previewSlideIdx]?.layout === "quote" && (
                    <div className="text-center h-full flex items-center justify-center">
                      <p className="text-3xl italic">"{presentation.slides[previewSlideIdx]?.highlightText}"</p>
                    </div>
                  )}
                </div>
              </div>
            </div>

            <div className="w-full lg:w-80 h-full bg-slate-900/80 backdrop-blur-md border border-slate-800 rounded-2xl p-6 flex flex-col">
              <span className={`text-xs font-bold ${activeColor.text} uppercase pb-2 border-b border-slate-800 mb-3`}>Speaker Notes</span>
              <p className="text-sm text-slate-300 leading-relaxed overflow-y-auto">{presentation.slides[previewSlideIdx]?.notes || "No notes for this slide."}</p>
            </div>
          </div>

          <div className="flex items-center justify-between bg-slate-900/90 backdrop-blur-md p-4 rounded-xl max-w-md mx-auto w-full text-xs mt-6 border border-slate-800 shadow-xl relative z-10">
            <button onClick={() => setPreviewSlideIdx(p => Math.max(0, p - 1))} disabled={previewSlideIdx === 0} className="px-4 py-2 bg-slate-800 hover:bg-slate-700 rounded-lg text-slate-300 font-bold transition-colors">← Prev</button>
            <span className="font-bold text-slate-300 text-sm">Slide {previewSlideIdx + 1} of {presentation.slides.length}</span>
            <button onClick={() => setPreviewSlideIdx(p => Math.min(presentation.slides.length - 1, p + 1))} disabled={previewSlideIdx === presentation.slides.length - 1} className="px-4 py-2 bg-slate-800 hover:bg-slate-700 rounded-lg text-slate-300 font-bold transition-colors">Next →</button>
          </div>
        </div>
      )}
    </div>
  );
}

function ArrowRight({ className }) {
  return (
    <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth={3} stroke="currentColor" className={className}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M13.5 4.5 21 12m0 0-7.5 7.5M21 12H3" />
    </svg>
  );
}
