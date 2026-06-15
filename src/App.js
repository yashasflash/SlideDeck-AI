import React, { useState, useEffect } from 'react';
import pptxgen from "pptxgenjs";
import { 
  Sparkles, Play, Plus, Trash2, Layout, Wand2, Clock, BookOpen, 
  ArrowRight, Download, Cpu, Code, FileText, Maximize, Briefcase, 
  GraduationCap, Presentation, LineChart, BookOpenCheck, ArrowLeft, Home, Check, Key, Layers 
} from 'lucide-react';

export default function App() {
  const [appStep, setAppStep] = useState(1);
  const [persona, setPersona] = useState("");
  const [inputs, setInputs] = useState({ title: "", apiKey: "" });

  return (
    <div className="min-h-screen bg-black text-white p-10">
      <h1 className="text-2xl font-bold mb-4">Debug: React is {React ? 'Working' : 'Broken'}</h1>
      
      {appStep === 1 && (
        <button 
          onClick={() => setAppStep(2)} 
          className="bg-blue-600 px-6 py-3 rounded-lg font-bold"
        >
          Go to Step 2
        </button>
      )}
      
      {appStep === 2 && (
        <div>
          <h2 className="text-xl">Step 2: Persona is {persona}</h2>
          <input 
            type="text" 
            placeholder="Type here..." 
            value={inputs.title}
            onChange={(e) => setInputs({...inputs, title: e.target.value})}
            className="text-black p-2 mt-2"
          />
        </div>
      )}
    </div>
  );
}