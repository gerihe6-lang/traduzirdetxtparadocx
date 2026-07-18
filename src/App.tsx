import { useState, useRef, DragEvent, ChangeEvent } from "react";
import { 
  FileText, 
  Upload, 
  Languages, 
  Download, 
  CheckCircle, 
  AlertCircle, 
  Trash2, 
  Settings, 
  FileCode, 
  Terminal, 
  Copy, 
  Check,
  ChevronRight,
  Eye,
  BookOpen
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";

// List of target languages
const LANGUAGES = [
  { name: "Português", code: "Portuguese" },
  { name: "Inglês", code: "English" },
  { name: "Espanhol", code: "Spanish" },
  { name: "Italiano", code: "Italian" },
  { name: "Francês", code: "French" }
];

export default function App() {
  // Application State
  const [file, setFile] = useState<File | null>(null);
  const [fileName, setFileName] = useState<string>("");
  const [fileSizeStr, setFileSizeStr] = useState<string>("");
  const [rawText, setRawText] = useState<string>("");
  
  const [sourceLang, setSourceLang] = useState<string>("auto");
  const [targetLang, setTargetLang] = useState<string>("Portuguese");
  const [fontFamily, setFontFamily] = useState<"Arial" | "Calibri">("Calibri");
  
  const [loading, setLoading] = useState<boolean>(false);
  const [loadingStage, setLoadingStage] = useState<string>("");
  const [error, setError] = useState<string | null>(null);
  
  // Results State
  const [translatedText, setTranslatedText] = useState<string>("");
  const [docxBase64, setDocxBase64] = useState<string>("");
  const [previewTab, setPreviewTab] = useState<"translated" | "original">("translated");
  
  // UI Tabs State
  const [activePanel, setActivePanel] = useState<"webapp" | "python">("webapp");
  const [copied, setCopied] = useState<boolean>(false);
  const [dragActive, setDragActive] = useState<boolean>(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Local Python Streamlit Script content for display and download
  const pythonScriptCode = `import streamlit as st
from deep_translator import GoogleTranslator
from docx import Document
from docx.shared import Pt, Inches
import io
import os

# Configuração da Página
st.set_page_config(
    page_title="Tradutor e Formatador de Documentos",
    page_icon="📄",
    layout="centered"
)

# Estilização visual limpa e elegante
st.markdown("""
<style>
    .main {
        background-color: #fcfcfc;
    }
    .stButton>button {
        width: 100%;
        border-radius: 8px;
        background-color: #2563eb;
        color: white;
        font-weight: 600;
        border: none;
        padding: 10px 16px;
        transition: all 0.2s ease;
    }
    .stButton>button:hover {
        background-color: #1d4ed8;
        border: none;
    }
</style>
""", unsafe_allow_html=True)

# Título Principal
st.title("📄 Tradutor e Formatador de Documentos")
st.write("Faça upload de um arquivo de texto (.txt) para traduzir e gerar um arquivo Word (.docx) elegantemente formatado.")

# Mapeamento de Idiomas
LANGUAGES = {
    "Português": "pt",
    "Inglês": "en",
    "Espanhol": "es",
    "Italiano": "it",
    "Francês": "fr"
}

st.markdown("### ⚙️ Configurações de Tradução")
col1, col2 = st.columns(2)

with col1:
    source_lang_name = st.selectbox("Idioma de Origem:", ["auto"] + list(LANGUAGES.keys()))
with col2:
    target_lang_name = st.selectbox("Idioma de Destino:", list(LANGUAGES.keys()), index=0)

st.markdown("### 🎨 Configurações de Formatação Word (.docx)")
col3, col4 = st.columns(2)
with col3:
    font_choice = st.selectbox("Fonte do Documento:", ["Arial", "Calibri"])
with col4:
    st.info("Formatação Padrão: Fonte tamanho 12, Espaçamento de Linhas 1.5, Margens Padrão de 1 polegada (2.54 cm).")

st.markdown("---")
st.markdown("### 📂 Upload do Arquivo")

uploaded_file = st.file_uploader("Escolha um arquivo de texto (.txt)", type=["txt"])

if uploaded_file is not None:
    # Verificação de Tamanho (Limite de 10MB)
    file_bytes = uploaded_file.getvalue()
    file_size_mb = len(file_bytes) / (1024 * 1024)
    
    if file_size_mb > 10.0:
        st.error(f"Erro: O arquivo excede o limite de 10MB (Tamanho atual: {file_size_mb:.2f}MB).")
    else:
        st.success(f"Arquivo '{uploaded_file.name}' carregado com sucesso ({file_size_mb:.2f} MB)")
        
        # Leitura segura do texto
        try:
            raw_text = file_bytes.decode("utf-8", errors="ignore")
        except Exception as e:
            st.error(f"Erro ao ler o arquivo: {str(e)}")
            raw_text = ""
            
        if raw_text:
            # Reconstrução de parágrafos:
            # Divide blocos de textos separados por linhas em branco duplas
            raw_blocks = [p.strip() for p in raw_text.split("\\n\\n") if p.strip()]
            processed_paragraphs = []
            
            for block in raw_blocks:
                # Junta linhas quebradas do mesmo parágrafo substituindo quebras simples por espaços
                joined_p = " ".join([line.strip() for line in block.split("\\n") if line.strip()])
                if joined_p:
                    processed_paragraphs.append(joined_p)
            
            st.write(f"Detectados **{len(processed_paragraphs)}** parágrafos reconstruídos.")
            
            if st.button("🚀 Iniciar Tradução e Formatação"):
                with st.spinner("Processando e Traduzindo... Por favor, aguarde."):
                    src_code = "auto" if source_lang_name == "auto" else LANGUAGES[source_lang_name]
                    dest_code = LANGUAGES[target_lang_name]
                    
                    # Tradutor
                    translator = GoogleTranslator(source=src_code, target=dest_code)
                    
                    translated_paragraphs = []
                    progress_bar = st.progress(0.0)
                    
                    for i, para in enumerate(processed_paragraphs):
                        try:
                            # Divide blocos gigantescos caso ultrapassem o limite da API (4500 caracteres)
                            if len(para) > 4500:
                                sentences = para.replace(". ", ".\\n").split("\\n")
                                current_chunk = ""
                                translated_chunks = []
                                for sentence in sentences:
                                    if len(current_chunk) + len(sentence) < 4000:
                                        current_chunk += sentence + " "
                                    else:
                                        translated_chunks.append(translator.translate(current_chunk.strip()))
                                        current_chunk = sentence + " "
                                if current_chunk:
                                    translated_chunks.append(translator.translate(current_chunk.strip()))
                                translated_text = " ".join(translated_chunks)
                            else:
                                translated_text = translator.translate(para)
                            
                            translated_paragraphs.append(translated_text)
                        except Exception as e:
                            st.warning(f"Erro ao traduzir parágrafo {i+1}. Mantendo o original.")
                            translated_paragraphs.append(para)
                        
                        progress_bar.progress((i + 1) / len(processed_paragraphs))
                    
                    # Criação do documento Word formatado usando python-docx
                    doc = Document()
                    
                    # Configuração de Margens de 1 polegada (2.54 cm)
                    for section in doc.sections:
                        section.top_margin = Inches(1.0)
                        section.bottom_margin = Inches(1.0)
                        section.left_margin = Inches(1.0)
                        section.right_margin = Inches(1.0)
                    
                    # Adiciona parágrafos e aplica formatação profissional
                    for para_text in translated_paragraphs:
                        if para_text:
                            p = doc.add_paragraph()
                            p.paragraph_format.line_spacing = 1.5
                            p.paragraph_format.space_after = Pt(12)
                            
                            run = p.add_run(para_text)
                            run.font.name = font_choice
                            run.font.size = Pt(12)
                    
                    # Salva documento em buffer de memória
                    docx_buffer = io.BytesIO()
                    doc.save(docx_buffer)
                    docx_buffer.seek(0)
                    
                    # Nome do arquivo de saída
                    orig_base = os.path.splitext(uploaded_file.name)[0]
                    new_filename = f"traduzido_{orig_base}.docx"
                    
                    st.success("✨ Tradução e formatação concluídas com sucesso!")
                    
                    st.download_button(
                        label="📥 Baixar Documento Traduzido (.docx)",
                        data=docx_buffer,
                        file_name=new_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
`;

  // Format bytes into human readable format
  const formatBytes = (bytes: number): string => {
    if (bytes === 0) return "0 Bytes";
    const k = 1024;
    const sizes = ["Bytes", "KB", "MB"];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + " " + sizes[i];
  };

  // Safe file reader
  const handleFileProcess = (selectedFile: File) => {
    setError(null);
    if (!selectedFile.name.endsWith(".txt")) {
      setError("Tipo de arquivo inválido. Por favor, envie apenas arquivos no formato .txt");
      return;
    }

    const limitInBytes = 10 * 1024 * 1024; // 10MB
    if (selectedFile.size > limitInBytes) {
      setError("O arquivo excede o limite máximo de tamanho de 10MB.");
      return;
    }

    setFile(selectedFile);
    setFileName(selectedFile.name);
    setFileSizeStr(formatBytes(selectedFile.size));

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target?.result as string;
      setRawText(text || "");
      // Reset output on new upload
      setTranslatedText("");
      setDocxBase64("");
    };
    reader.onerror = () => {
      setError("Erro ao ler o conteúdo do arquivo.");
    };
    reader.readAsText(selectedFile);
  };

  // Drag and Drop handlers
  const handleDrag = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);

    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileProcess(e.dataTransfer.files[0]);
    }
  };

  const handleFileInput = (e: ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      handleFileProcess(e.target.files[0]);
    }
  };

  const removeFile = () => {
    setFile(null);
    setFileName("");
    setFileSizeStr("");
    setRawText("");
    setTranslatedText("");
    setDocxBase64("");
    setError(null);
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  // Submit translation and formatting to the server
  const handleTranslateAndFormat = async () => {
    if (!rawText) return;
    
    setLoading(true);
    setError(null);
    setLoadingStage("Reconstruindo parágrafos e juntando linhas...");

    try {
      // Small artificial delay to show state transitions smoothly
      await new Promise(resolve => setTimeout(resolve, 800));
      setLoadingStage("Traduzindo com IA de alta precisão (Gemini)...");

      const response = await fetch("/api/translate-and-format", {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          text: rawText,
          sourceLang,
          targetLang,
          fontFamily
        })
      });

      if (!response.ok) {
        const errData = await response.json();
        throw new Error(errData.error || "Ocorreu um erro desconhecido durante o processamento.");
      }

      setLoadingStage("Formatando documento Word com espaçamento 1.5 e margens padrão...");
      await new Promise(resolve => setTimeout(resolve, 600));

      const data = await response.json();
      setTranslatedText(data.translatedText);
      setDocxBase64(data.docxBase64);
      setPreviewTab("translated");
      setLoadingStage("Conclúido!");
    } catch (err: any) {
      console.error(err);
      setError(err.message || "Erro na comunicação com o servidor de tradução.");
    } finally {
      setLoading(false);
    }
  };

  // Trigger download of translated word document
  const downloadDocx = () => {
    if (!docxBase64) return;
    try {
      const binaryString = window.atob(docxBase64);
      const bytes = new Uint8Array(binaryString.length);
      for (let i = 0; i < binaryString.length; i++) {
        bytes[i] = binaryString.charCodeAt(i);
      }
      const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      
      const originalBase = fileName.replace(/\.[^/.]+$/, "");
      a.download = `traduzido_${originalBase}.docx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error("Download fail:", err);
      setError("Não foi possível gerar o download do arquivo .docx.");
    }
  };

  // Download Python Streamlit file directly
  const downloadPythonScript = () => {
    const blob = new Blob([pythonScriptCode], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "app.py";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(pythonScriptCode);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans selection:bg-blue-500/20 selection:text-blue-800">
      
      {/* Visual Header */}
      <header className="sticky top-0 z-50 bg-white/80 backdrop-blur-md border-b border-slate-100 px-6 py-4">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 text-white p-2.5 rounded-xl shadow-md shadow-blue-500/10 flex items-center justify-center">
              <FileText className="w-6 h-6" id="app-logo" />
            </div>
            <div>
              <h1 className="text-xl font-bold tracking-tight text-slate-900 flex items-center gap-2">
                Tradutor & Formatador de Documentos
              </h1>
              <p className="text-xs text-slate-500 font-medium">
                Gere arquivos Word (.docx) profissionais com espaçamento 1.5 e margens padrão
              </p>
            </div>
          </div>

          {/* Navigation Mode */}
          <div className="flex bg-slate-100 p-1 rounded-xl">
            <button
              onClick={() => setActivePanel("webapp")}
              className={`px-4 py-2 text-xs font-semibold rounded-lg transition-all duration-200 flex items-center gap-2 ${
                activePanel === "webapp" 
                  ? "bg-white text-blue-600 shadow-sm" 
                  : "text-slate-600 hover:text-slate-950"
              }`}
              id="tab-webapp"
            >
              <Eye className="w-3.5 h-3.5" />
              Aplicativo Web
            </button>
            <button
              onClick={() => setActivePanel("python")}
              className={`px-4 py-2 text-xs font-semibold rounded-lg transition-all duration-200 flex items-center gap-2 ${
                activePanel === "python" 
                  ? "bg-white text-blue-600 shadow-sm" 
                  : "text-slate-600 hover:text-slate-950"
              }`}
              id="tab-python"
            >
              <FileCode className="w-3.5 h-3.5" />
              Script Local (Python Streamlit)
            </button>
          </div>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="max-w-7xl mx-auto px-4 md:px-6 py-8">
        
        <AnimatePresence mode="wait">
          {activePanel === "webapp" ? (
            <motion.div
              key="webapp"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              transition={{ duration: 0.25 }}
              className="grid grid-cols-1 lg:grid-cols-12 gap-8"
            >
              {/* LEFT COLUMN: UPLOAD & CONFIG */}
              <div className="lg:col-span-5 flex flex-col gap-6">
                
                {/* Drag & Drop Upload Block */}
                <div className="bg-white rounded-2xl p-6 border border-slate-100 shadow-sm">
                  <h2 className="text-sm font-semibold text-slate-900 mb-4 flex items-center gap-2">
                    <span className="w-1.5 h-4 bg-blue-600 rounded-full"></span>
                    1. Upload de Arquivo .txt
                  </h2>

                  {!file ? (
                    <div
                      onDragEnter={handleDrag}
                      onDragLeave={handleDrag}
                      onDragOver={handleDrag}
                      onDrop={handleDrop}
                      onClick={() => fileInputRef.current?.click()}
                      className={`border-2 border-dashed rounded-xl p-8 text-center cursor-pointer transition-all duration-200 flex flex-col items-center justify-center gap-3 group ${
                        dragActive 
                          ? "border-blue-500 bg-blue-50/50" 
                          : "border-slate-200 hover:border-blue-400 hover:bg-slate-50/50"
                      }`}
                      id="dropzone"
                    >
                      <input
                        type="file"
                        ref={fileInputRef}
                        onChange={handleFileInput}
                        accept=".txt"
                        className="hidden"
                      />
                      <div className="w-12 h-12 rounded-xl bg-slate-50 text-slate-400 group-hover:bg-blue-50 group-hover:text-blue-500 flex items-center justify-center transition-all duration-200">
                        <Upload className="w-6 h-6" />
                      </div>
                      <div>
                        <p className="text-sm font-semibold text-slate-700">
                          Arraste seu arquivo .txt aqui
                        </p>
                        <p className="text-xs text-slate-400 mt-1">
                          ou clique para selecionar do seu dispositivo
                        </p>
                      </div>
                      <div className="border border-slate-100 bg-slate-50 px-3 py-1 rounded-full text-[10px] text-slate-500 font-medium mt-1">
                        Limite de 10 MB
                      </div>
                    </div>
                  ) : (
                    <div className="bg-slate-50 rounded-xl p-4 border border-slate-100 flex items-center justify-between" id="file-card">
                      <div className="flex items-center gap-3 min-w-0">
                        <div className="bg-blue-100 text-blue-600 p-2.5 rounded-lg flex items-center justify-center flex-shrink-0">
                          <FileText className="w-5 h-5" />
                        </div>
                        <div className="min-w-0">
                          <p className="text-sm font-semibold text-slate-800 truncate" title={fileName}>
                            {fileName}
                          </p>
                          <p className="text-xs text-slate-400 mt-0.5">
                            {fileSizeStr}
                          </p>
                        </div>
                      </div>
                      <button
                        onClick={removeFile}
                        className="p-1.5 rounded-lg hover:bg-red-50 text-slate-400 hover:text-red-500 transition-colors"
                        title="Remover arquivo"
                        id="btn-remove-file"
                      >
                        <Trash2 className="w-4.5 h-4.5" />
                      </button>
                    </div>
                  )}

                  {error && (
                    <div className="mt-4 p-3 bg-red-50 text-red-600 border border-red-100 rounded-lg text-xs font-medium flex items-start gap-2.5">
                      <AlertCircle className="w-4 h-4 flex-shrink-0 mt-0.5" />
                      <span>{error}</span>
                    </div>
                  )}
                </div>

                {/* Configurations Card */}
                <div className="bg-white rounded-2xl p-6 border border-slate-100 shadow-sm flex flex-col gap-5">
                  <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                    <span className="w-1.5 h-4 bg-blue-600 rounded-full"></span>
                    2. Parâmetros de Tradução & Formatação
                  </h2>

                  {/* Dropdown Languages */}
                  <div className="grid grid-cols-2 gap-4">
                    <div className="flex flex-col gap-1.5">
                      <label className="text-[11px] font-bold uppercase tracking-wider text-slate-400 flex items-center gap-1">
                        <Languages className="w-3 h-3 text-slate-500" /> Origem
                      </label>
                      <select
                        value={sourceLang}
                        onChange={(e) => setSourceLang(e.target.value)}
                        className="bg-slate-50 border border-slate-200 text-sm rounded-lg px-3 py-2.5 text-slate-700 outline-none focus:border-blue-500 focus:bg-white transition-all duration-200 cursor-pointer"
                        id="select-src-lang"
                      >
                        <option value="auto">Auto-detectar</option>
                        {LANGUAGES.map((lang) => (
                          <option key={lang.code} value={lang.code}>{lang.name}</option>
                        ))}
                      </select>
                    </div>

                    <div className="flex flex-col gap-1.5">
                      <label className="text-[11px] font-bold uppercase tracking-wider text-slate-400 flex items-center gap-1">
                        <Languages className="w-3 h-3 text-slate-500" /> Destino
                      </label>
                      <select
                        value={targetLang}
                        onChange={(e) => setTargetLang(e.target.value)}
                        className="bg-slate-50 border border-slate-200 text-sm rounded-lg px-3 py-2.5 text-slate-700 outline-none focus:border-blue-500 focus:bg-white transition-all duration-200 cursor-pointer font-medium"
                        id="select-target-lang"
                      >
                        {LANGUAGES.map((lang) => (
                          <option key={lang.code} value={lang.code}>{lang.name}</option>
                        ))}
                      </select>
                    </div>
                  </div>

                  {/* Font Selector */}
                  <div className="flex flex-col gap-1.5">
                    <label className="text-[11px] font-bold uppercase tracking-wider text-slate-400 flex items-center gap-1">
                      <Settings className="w-3 h-3 text-slate-500" /> Tipografia Word (.docx)
                    </label>
                    <div className="grid grid-cols-2 gap-3 bg-slate-50 p-1 rounded-xl border border-slate-100">
                      <button
                        type="button"
                        onClick={() => setFontFamily("Calibri")}
                        className={`py-2 text-xs font-semibold rounded-lg transition-all duration-200 ${
                          fontFamily === "Calibri"
                            ? "bg-white text-slate-800 shadow-sm"
                            : "text-slate-400 hover:text-slate-600"
                        }`}
                        id="btn-font-calibri"
                      >
                        Calibri
                      </button>
                      <button
                        type="button"
                        onClick={() => setFontFamily("Arial")}
                        className={`py-2 text-xs font-semibold rounded-lg transition-all duration-200 ${
                          fontFamily === "Arial"
                            ? "bg-white text-slate-800 shadow-sm"
                            : "text-slate-400 hover:text-slate-600"
                        }`}
                        id="btn-font-arial"
                      >
                        Arial
                      </button>
                    </div>
                  </div>

                  <div className="bg-blue-50/50 rounded-xl p-3 border border-blue-100 text-[11px] text-blue-700 leading-relaxed font-medium">
                    ⚡ <strong>Formatação Automática Inclusa:</strong> O aplicativo ajustará o espaçamento das linhas para <strong>1.5</strong>, definirá margens de <strong>1 polegada (2.54 cm)</strong> e manterá o corpo de texto limpo em tamanho <strong>12</strong>.
                  </div>
                </div>

                {/* Primary Action Trigger */}
                <button
                  onClick={handleTranslateAndFormat}
                  disabled={!file || loading}
                  className={`w-full py-4 px-6 rounded-2xl font-bold text-sm tracking-wide transition-all duration-200 flex items-center justify-center gap-2 shadow-lg shadow-blue-500/10 ${
                    !file 
                      ? "bg-slate-200 text-slate-400 cursor-not-allowed shadow-none" 
                      : loading
                        ? "bg-blue-600 text-white cursor-wait"
                        : "bg-blue-600 hover:bg-blue-700 text-white hover:-translate-y-0.5 cursor-pointer active:translate-y-0"
                  }`}
                  id="btn-action-translate"
                >
                  {loading ? (
                    <div className="flex items-center gap-2">
                      <svg className="animate-spin h-5 w-5 text-white" fill="none" viewBox="0 0 24 24">
                        <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                        <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
                      </svg>
                      <span>Processando...</span>
                    </div>
                  ) : (
                    <>
                      <span>Traduzir e Formatar Documento</span>
                      <ChevronRight className="w-4.5 h-4.5" />
                    </>
                  )}
                </button>

                {/* Loading Status Window */}
                {loading && (
                  <motion.div
                    initial={{ opacity: 0, scale: 0.95 }}
                    animate={{ opacity: 1, scale: 1 }}
                    className="bg-white rounded-2xl p-5 border border-slate-100 shadow-sm flex flex-col gap-3"
                  >
                    <div className="flex justify-between items-center text-xs">
                      <span className="font-semibold text-slate-800">Status do Backend</span>
                      <span className="text-blue-600 animate-pulse font-bold">Processando</span>
                    </div>
                    
                    <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                      <div className="bg-blue-600 h-full rounded-full animate-progress" style={{ width: "70%" }}></div>
                    </div>
                    
                    <p className="text-xs text-slate-500 font-medium">
                      {loadingStage}
                    </p>
                  </motion.div>
                )}

              </div>

              {/* RIGHT COLUMN: INTERACTIVE DOC PREVIEW & DOWNLOAD */}
              <div className="lg:col-span-7 flex flex-col gap-4">
                
                {/* Visual Document Area */}
                <div className="bg-slate-200/50 rounded-2xl p-4 border border-slate-300/40 shadow-inner flex flex-col flex-1 min-h-[580px]">
                  
                  {/* Selector Bar */}
                  <div className="flex items-center justify-between gap-4 mb-4">
                    <div className="flex bg-slate-200 p-1 rounded-xl">
                      <button
                        onClick={() => setPreviewTab("translated")}
                        className={`px-4 py-1.5 text-xs font-semibold rounded-lg transition-all duration-200 flex items-center gap-1.5 ${
                          previewTab === "translated" 
                            ? "bg-white text-slate-900 shadow-sm" 
                            : "text-slate-500 hover:text-slate-800"
                        }`}
                        id="tab-preview-translated"
                      >
                        <CheckCircle className="w-3.5 h-3.5 text-emerald-500" />
                        Texto Traduzido
                      </button>
                      <button
                        onClick={() => setPreviewTab("original")}
                        className={`px-4 py-1.5 text-xs font-semibold rounded-lg transition-all duration-200 flex items-center gap-1.5 ${
                          previewTab === "original" 
                            ? "bg-white text-slate-900 shadow-sm" 
                            : "text-slate-500 hover:text-slate-800"
                        }`}
                        id="tab-preview-original"
                      >
                        <FileText className="w-3.5 h-3.5 text-slate-500" />
                        Original
                      </button>
                    </div>

                    {/* Download Button on Top right if docx is ready */}
                    {docxBase64 && (
                      <button
                        onClick={downloadDocx}
                        className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold transition-all duration-200 hover:-translate-y-0.5 active:translate-y-0 flex items-center gap-1.5 shadow-md shadow-emerald-500/10 cursor-pointer"
                        id="btn-download-top"
                      >
                        <Download className="w-4 h-4" />
                        Baixar Word (.docx)
                      </button>
                    )}
                  </div>

                  {/* virtual printed A4 sheet page on high-contrast container */}
                  <div className="bg-white rounded-xl border border-slate-200 flex-1 p-8 md:p-12 overflow-y-auto shadow-md relative max-h-[560px]">
                    
                    {!translatedText && !rawText ? (
                      <div className="absolute inset-0 flex flex-col items-center justify-center p-8 text-center text-slate-400 gap-3">
                        <div className="w-16 h-16 rounded-full bg-slate-50 border border-slate-100 flex items-center justify-center text-slate-300">
                          <Eye className="w-8 h-8" />
                        </div>
                        <div>
                          <p className="text-sm font-semibold text-slate-700">Pré-visualização do Documento</p>
                          <p className="text-xs text-slate-400 mt-1 max-w-[280px] mx-auto leading-relaxed">
                            Carregue um arquivo .txt e clique em Traduzir para ver a formatação virtual em tempo real
                          </p>
                        </div>
                      </div>
                    ) : (
                      <div 
                        style={{ 
                          fontFamily: fontFamily === "Arial" ? "Arial, sans-serif" : "'Calibri', 'Segoe UI', sans-serif",
                          lineHeight: "1.5"
                        }}
                        className="text-slate-900 text-sm h-full"
                      >
                        {/* Word Margins Visual Guide Lines */}
                        <div className="absolute top-0 left-0 right-0 h-4 border-b border-dashed border-slate-100 pointer-events-none flex items-center justify-center">
                          <span className="text-[9px] text-slate-300 uppercase tracking-widest font-mono">Margem Superior (2.54cm)</span>
                        </div>
                        <div className="absolute bottom-0 left-0 right-0 h-4 border-t border-dashed border-slate-100 pointer-events-none flex items-center justify-center">
                          <span className="text-[9px] text-slate-300 uppercase tracking-widest font-mono">Margem Inferior (2.54cm)</span>
                        </div>

                        {previewTab === "translated" ? (
                          translatedText ? (
                            <div className="space-y-4 animate-fade-in" id="preview-text-translated">
                              {translatedText.split(/\n\s*\n/).map((para, idx) => (
                                <p key={idx} className="text-justify indent-8 select-text">
                                  {para}
                                </p>
                              ))}
                            </div>
                          ) : (
                            <div className="flex flex-col items-center justify-center h-full text-slate-400 gap-2">
                              <p className="text-xs font-semibold">Documento pronto para tradução.</p>
                              <p className="text-[11px]">Clique em "Traduzir e Formatar Documento" na lateral esquerda.</p>
                            </div>
                          )
                        ) : (
                          <div className="space-y-4 animate-fade-in" id="preview-text-original">
                            {rawText.split(/\n\s*\n/).map((para, idx) => (
                              <p key={idx} className="text-justify indent-8 select-text text-slate-600">
                                {para}
                              </p>
                            ))}
                          </div>
                        )}
                      </div>
                    )}
                  </div>

                  {/* Document Summary stats if completed */}
                  {docxBase64 && (
                    <div className="mt-4 p-4 bg-emerald-50 border border-emerald-200/50 rounded-xl flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
                      <div className="flex items-center gap-2.5">
                        <div className="w-8 h-8 rounded-full bg-emerald-100 text-emerald-600 flex items-center justify-center flex-shrink-0">
                          <CheckCircle className="w-5 h-5" />
                        </div>
                        <div>
                          <p className="text-xs font-bold text-emerald-800">Tradução e Formatação Concluídas!</p>
                          <p className="text-[10px] text-emerald-600 font-medium">Reconstruído com Calibri/Arial 12pt, espaçamento 1.5 e margens de 1 polegada.</p>
                        </div>
                      </div>
                      <button
                        onClick={downloadDocx}
                        className="px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold transition-all duration-200 hover:-translate-y-0.5 flex items-center justify-center gap-1.5 shadow-lg shadow-emerald-500/15 cursor-pointer"
                        id="btn-download-bottom"
                      >
                        <Download className="w-4 h-4" />
                        Baixar Word (.docx)
                      </button>
                    </div>
                  )}

                </div>

              </div>
            </motion.div>
          ) : (
            /* PYTHON STREAMLIT INFO & DOWNLOAD */
            <motion.div
              key="python"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              transition={{ duration: 0.25 }}
              className="grid grid-cols-1 lg:grid-cols-12 gap-8"
            >
              {/* LEFT COLUMN: GUIDELINES & STEPS */}
              <div className="lg:col-span-4 flex flex-col gap-6">
                <div className="bg-white rounded-2xl p-6 border border-slate-100 shadow-sm flex flex-col gap-5">
                  <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                    <Terminal className="w-4 h-4 text-blue-600" />
                    Como Executar Localmente
                  </h2>

                  <div className="flex flex-col gap-4">
                    
                    <div className="flex gap-3">
                      <div className="w-6 h-6 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center text-xs font-bold flex-shrink-0 mt-0.5">
                        1
                      </div>
                      <div>
                        <p className="text-xs font-bold text-slate-800">Baixar o Código</p>
                        <p className="text-[11px] text-slate-500 mt-0.5 leading-relaxed">
                          Clique no botão "Baixar app.py" para obter o arquivo Python pronto.
                        </p>
                      </div>
                    </div>

                    <div className="flex gap-3">
                      <div className="w-6 h-6 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center text-xs font-bold flex-shrink-0 mt-0.5">
                        2
                      </div>
                      <div>
                        <p className="text-xs font-bold text-slate-800">Instalar Dependências</p>
                        <p className="text-[11px] text-slate-500 mt-0.5 leading-relaxed">
                          No seu terminal local, execute as instalações do pip:
                        </p>
                        <div className="bg-slate-50 border border-slate-100 rounded-lg p-2.5 mt-2 flex items-center justify-between">
                          <code className="text-[10px] text-slate-600 font-mono">
                            pip install streamlit deep-translator python-docx
                          </code>
                        </div>
                      </div>
                    </div>

                    <div className="flex gap-3">
                      <div className="w-6 h-6 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center text-xs font-bold flex-shrink-0 mt-0.5">
                        3
                      </div>
                      <div>
                        <p className="text-xs font-bold text-slate-800">Executar a Aplicação</p>
                        <p className="text-[11px] text-slate-500 mt-0.5 leading-relaxed">
                          Inicie o servidor Streamlit em sua máquina de trabalho:
                        </p>
                        <div className="bg-slate-50 border border-slate-100 rounded-lg p-2.5 mt-2">
                          <code className="text-[10px] text-slate-600 font-mono">
                            streamlit run app.py
                          </code>
                        </div>
                      </div>
                    </div>

                  </div>

                  <div className="border-t border-slate-100 pt-4 flex flex-col gap-2">
                    <button
                      onClick={downloadPythonScript}
                      className="w-full py-3 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs font-bold transition-all duration-200 flex items-center justify-center gap-1.5 shadow-md shadow-blue-500/10 cursor-pointer hover:-translate-y-0.5 active:translate-y-0"
                      id="btn-download-py-file"
                    >
                      <Download className="w-4 h-4" />
                      Baixar Código (app.py)
                    </button>
                    <button
                      onClick={copyToClipboard}
                      className="w-full py-2.5 bg-slate-50 hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl text-xs font-semibold transition-all duration-200 flex items-center justify-center gap-1.5 cursor-pointer"
                      id="btn-copy-py-code"
                    >
                      {copied ? (
                        <>
                          <Check className="w-4 h-4 text-emerald-600" />
                          <span className="text-emerald-600">Copiado para Área de Transferência</span>
                        </>
                      ) : (
                        <>
                          <Copy className="w-4 h-4 text-slate-500" />
                          <span>Copiar Código</span>
                        </>
                      )}
                    </button>
                  </div>
                </div>

                <div className="bg-slate-900 text-slate-300 rounded-2xl p-5 border border-slate-800 flex flex-col gap-2.5">
                  <div className="flex items-center gap-2">
                    <BookOpen className="w-4.5 h-4.5 text-blue-400" />
                    <span className="text-xs font-bold text-white uppercase tracking-wider">Notas Técnicas</span>
                  </div>
                  <p className="text-[11px] leading-relaxed text-slate-400">
                    O script local utiliza a biblioteca <strong className="text-white">deep-translator</strong> (Google Translator integrado) que é 100% gratuita e livre de limites de token, enquanto o app web usa o <strong className="text-white">Gemini 3.5 Flash</strong> para traduções altamente contextuais. Ambos possuem a mesma lógica de reconstrução de parágrafos.
                  </p>
                </div>
              </div>

              {/* RIGHT COLUMN: INTERACTIVE CODE VIEWER */}
              <div className="lg:col-span-8 flex flex-col">
                <div className="bg-slate-900 rounded-2xl border border-slate-800 shadow-lg flex flex-col flex-1 min-h-[580px] overflow-hidden">
                  
                  {/* Code Viewer Title bar */}
                  <div className="bg-slate-950/80 px-5 py-3 border-b border-slate-800/80 flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      <div className="flex gap-1.5">
                        <span className="w-3 h-3 rounded-full bg-red-500/80"></span>
                        <span className="w-3 h-3 rounded-full bg-yellow-500/80"></span>
                        <span className="w-3 h-3 rounded-full bg-green-500/80"></span>
                      </div>
                      <span className="text-[11px] font-mono text-slate-500 ml-2">app.py</span>
                    </div>
                    <button
                      onClick={copyToClipboard}
                      className="px-3 py-1.5 bg-slate-800 hover:bg-slate-700 text-slate-300 rounded-lg text-[10px] font-semibold tracking-wide transition-all duration-200 flex items-center gap-1 cursor-pointer"
                    >
                      {copied ? (
                        <>
                          <Check className="w-3 h-3 text-emerald-400" />
                          <span className="text-emerald-400">Copiado</span>
                        </>
                      ) : (
                        <>
                          <Copy className="w-3 h-3" />
                          <span>Copiar</span>
                        </>
                      )}
                    </button>
                  </div>

                  {/* Code Editor Body */}
                  <div className="flex-1 p-5 overflow-auto max-h-[520px] font-mono text-xs leading-relaxed text-slate-300 bg-slate-900/95">
                    <pre className="select-text">
                      <code>{pythonScriptCode}</code>
                    </pre>
                  </div>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

      </main>

      {/* Visual Footer */}
      <footer className="mt-16 bg-white border-t border-slate-100 py-8 px-6 text-center text-slate-400 text-xs">
        <div className="max-w-7xl mx-auto flex flex-col sm:flex-row items-center justify-between gap-4">
          <p className="font-medium">
            © 2026 Tradutor & Formatador de Documentos. Todos os direitos reservados.
          </p>
          <div className="flex items-center gap-4">
            <span className="bg-slate-100 text-slate-600 px-2.5 py-1 rounded-md font-semibold text-[10px]">
              Vite + React 19
            </span>
            <span className="bg-blue-50 text-blue-600 px-2.5 py-1 rounded-md font-semibold text-[10px]">
              Express & Gemini 3.5 Flash
            </span>
          </div>
        </div>
      </footer>

    </div>
  );
}
