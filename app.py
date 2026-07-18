import streamlit as st
from deep_translator import GoogleTranslator
from docx import Document
from docx.shared import Pt, Inches
import io
import os

# Page Configuration
st.set_page_config(
    page_title="Tradutor e Formatador de Documentos",
    page_icon="📄",
    layout="centered"
)

# Custom Style for clean look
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

# Title
st.title("📄 Tradutor e Formatador de Documentos")
st.write("Faça upload de um arquivo de texto (.txt) para traduzir e gerar um arquivo Word (.docx) elegantemente formatado.")

# Language mappings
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
    st.info("Formatação Padrão: Fonte tamanho 12, Espaçamento 1.5, Margens de 1 polegada (padrão).")

st.markdown("---")
st.markdown("### 📂 Upload do Arquivo")

uploaded_file = st.file_uploader("Escolha um arquivo de texto bruto (.txt)", type=["txt"])

if uploaded_file is not None:
    # Size check (10MB limit)
    file_bytes = uploaded_file.getvalue()
    file_size_mb = len(file_bytes) / (1024 * 1024)
    
    if file_size_mb > 10.0:
        st.error(f"Erro: O arquivo excede o limite de 10MB (Tamanho atual: {file_size_mb:.2f}MB).")
    else:
        st.success(f"Arquivo '{uploaded_file.name}' carregado ({file_size_mb:.2f} MB)")
        
        # Read text content safely
        try:
            raw_text = file_bytes.decode("utf-8", errors="ignore")
        except Exception as e:
            st.error(f"Erro ao ler o arquivo: {str(e)}")
            raw_text = ""
            
        if raw_text:
            # Paragraph reconstruction logic:
            # Split raw text by consecutive blank lines to locate separate paragraphs
            raw_blocks = [p.strip() for p in raw_text.split("\n\n") if p.strip()]
            processed_paragraphs = []
            
            for block in raw_blocks:
                # Inside each paragraph block, replace single newlines with spaces to join wrapped lines
                joined_p = " ".join([line.strip() for line in block.split("\n") if line.strip()])
                if joined_p:
                    processed_paragraphs.append(joined_p)
            
            st.write(f"Detectados **{len(processed_paragraphs)}** parágrafos reconstruídos.")
            
            # Start translation action
            if st.button("🚀 Iniciar Tradução e Formatação"):
                with st.spinner("Processando e Traduzindo... Por favor, aguarde."):
                    src_code = "auto" if source_lang_name == "auto" else LANGUAGES[source_lang_name]
                    dest_code = LANGUAGES[target_lang_name]
                    
                    # Initialize deep-translator
                    translator = GoogleTranslator(source=src_code, target=dest_code)
                    
                    translated_paragraphs = []
                    progress_bar = st.progress(0.0)
                    
                    for i, para in enumerate(processed_paragraphs):
                        try:
                            # deep-translator works best with strings < 5000 characters
                            if len(para) > 4500:
                                # Split long paragraph into smaller chunks of sentences
                                sentences = para.replace(". ", ".\n").split("\n")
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
                            st.warning(f"Aviso no parágrafo {i+1}: {str(e)}. Mantendo original.")
                            translated_paragraphs.append(para)
                        
                        # Update translation progress
                        progress_bar.progress((i + 1) / len(processed_paragraphs))
                    
                    # Create beautifully styled Word Document
                    doc = Document()
                    
                    # Configure standard 1-inch margins
                    for section in doc.sections:
                        section.top_margin = Inches(1.0)
                        section.bottom_margin = Inches(1.0)
                        section.left_margin = Inches(1.0)
                        section.right_margin = Inches(1.0)
                    
                    # Add paragraphs and apply the specified elegant format
                    for para_text in translated_paragraphs:
                        if para_text:
                            p = doc.add_paragraph()
                            # 1.5 line spacing
                            p.paragraph_format.line_spacing = 1.5
                            # 12pt space after paragraph
                            p.paragraph_format.space_after = Pt(12)
                            
                            run = p.add_run(para_text)
                            run.font.name = font_choice
                            run.font.size = Pt(12)
                    
                    # Save to an in-memory stream for safe downloading
                    docx_buffer = io.BytesIO()
                    doc.save(docx_buffer)
                    docx_buffer.seek(0)
                    
                    # Setup output name
                    orig_base = os.path.splitext(uploaded_file.name)[0]
                    new_filename = f"traduzido_{orig_base}.docx"
                    
                    st.success("✨ Processamento completo!")
                    
                    st.download_button(
                        label="📥 Baixar Documento Traduzido (.docx)",
                        data=docx_buffer,
                        file_name=new_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
