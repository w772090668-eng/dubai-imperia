#!/usr/bin/env bash
set -e

ROOT="dubai-imperia"
if [ -d "$ROOT" ]; then
  echo "المجلد $ROOT موجود بالفعل. احذفه أو اختر مسارًا آخر."
  exit 1
fi

mkdir "$ROOT"
cd "$ROOT"

# app.py
cat > app.py <<'PYAPP'
# Streamlit app entrypoint (app.py)
import os
import tempfile
import shutil
import streamlit as st
from pathlib import Path
from analyzer import ImperialDocumentAnalyzer, ImperialConfig

st.set_page_config(page_title="DubAI Imperial v6.0", page_icon="👑", layout="wide")

st.markdown("""
<style>
.imperial-header {
    font-size: 3.0rem;
    background: linear-gradient(45deg, #FFD700, #FFA500);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    text-align: center;
    font-weight: 900;
}
</style>
""", unsafe_allow_html=True)

st.markdown('<h1 class="imperial-header">👑 DubAI Imperial v6.0</h1>', unsafe_allow_html=True)
st.markdown("<div style='text-align:center;color:#666;'>Open-source doc/video dubbing & extraction pipeline</div>", unsafe_allow_html=True)

# Sidebar - configuration (do not save keys to repo)
with st.sidebar:
    st.markdown("### 🔐 مفاتيح API (اختياري)")
    azure_endpoint = st.text_input("Azure Endpoint (optional)", value="", type="password")
    azure_key = st.text_input("Azure Key (optional)", value="", type="password")
    openai_key = st.text_input("OpenAI Key (optional)", value="", type="password")
    use_layoutlm = st.checkbox("Use LayoutLMv3", value=True)
    use_unstructured = st.checkbox("Use Unstructured.io", value=True)

config = ImperialConfig(
    AZURE_ENDPOINT=azure_endpoint.strip(),
    AZURE_KEY=azure_key.strip(),
    OPENAI_KEY=openai_key.strip(),
    USE_LAYOUTLM=use_layoutlm,
    USE_NOUGAT=False,
    USE_UNSTRUCTURED=use_unstructured
)

analyzer = ImperialDocumentAnalyzer(config)

tab1, tab2 = st.tabs(["📄 Extract → Word", "⚙️ Settings / Logs"])

with tab1:
    st.header("استخراج المستندات الذكي")
    uploaded = st.file_uploader("Upload image or PDF", type=["png", "jpg", "jpeg", "pdf"])

    if uploaded:
        st.info(f"File: {uploaded.name} — {uploaded.type}")
        col1, col2 = st.columns([1, 1])
        with col1:
            if uploaded.type.startswith("image"):
                st.image(uploaded, use_column_width=True)

        with col2:
            if st.button("⚡ Imperial Analyze"):
                # Use a secure temp file
                suffix = Path(uploaded.name).suffix
                with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                    tmp.write(uploaded.getbuffer())
                    temp_path = tmp.name

                try:
                    file_type = "pdf" if uploaded.name.lower().endswith(".pdf") else "image"
                    with st.spinner("Running ensemble analysis (Azure / Unstructured / LayoutLM)..."):
                        result = analyzer.analyze_document(temp_path, file_type)

                    methods = result.get("method_used", [])
                    st.success(f"Analysis done. Methods used: {', '.join(methods) if methods else 'local'}")

                    # Create Word
                    out_fname = f"imperial_output_{Path(uploaded.name).stem}.docx"
                    out_path = analyzer.create_perfect_word(result, out_fname)

                    with open(out_path, "rb") as f:
                        st.download_button("⬇️ Download Word (.docx)", f, file_name=out_fname)

                    # Show preview of merged text
                    st.markdown("**Extracted (merged) text preview**")
                    st.text_area("", result.get("merged_text", "")[:4000], height=300)

                except Exception as e:
                    st.error(f"Processing error: {e}")
                finally:
                    # cleanup temp input
                    try:
                        os.remove(temp_path)
                    except Exception:
                        pass
                    # optionally remove output to avoid clutter
                    try:
                        if out_path and os.path.exists(out_path):
                            os.remove(out_path)
                    except Exception:
                        pass

with tab2:
    st.header("Diagnostics & Runtime")
    st.markdown("**Config**")
    st.json({
        "azure_present": bool(config.AZURE_KEY and config.AZURE_ENDPOINT),
        "openai_present": bool(config.OPENAI_KEY),
        "use_layoutlm": config.USE_LAYOUTLM,
        "use_unstructured": config.USE_UNSTRUCTURED,
    })
    st.markdown("**Logs**")
    st.text_area("", analyzer.get_last_logs(), height=300)

PYAPP

# analyzer.py
cat > analyzer.py <<'PYAN'
# analyzer.py
import os
import json
import base64
import logging
import tempfile
import requests
from typing import Dict, Optional
from pathlib import Path

from dataclasses import dataclass

# Optional heavy imports guarded (lazy loaded)
try:
    from transformers import AutoModelForVision2Seq, AutoProcessor
except Exception:
    AutoModelForVision2Seq = None
    AutoProcessor = None

# Unstructured (optional)
try:
    from unstructured.partition.pdf import partition_pdf
    from unstructured.partition.image import partition_image
except Exception:
    partition_pdf = None
    partition_image = None

# Azure (optional)
try:
    from azure.core.credentials import AzureKeyCredential
    from azure.ai.formrecognizer import DocumentAnalysisClient
except Exception:
    AzureKeyCredential = None
    DocumentAnalysisClient = None

# DOCX + Arabic handling
from docx import Document
from docx.shared import Inches
try:
    import arabic_reshaper
    from bidi.algorithm import get_display
except Exception:
    arabic_reshaper = None
    get_display = None

logger = logging.getLogger("imperial")
logger.setLevel(logging.INFO)
if not logger.handlers:
    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
    ch.setFormatter(formatter)
    logger.addHandler(ch)

@dataclass
class ImperialConfig:
    AZURE_ENDPOINT: str = ""
    AZURE_KEY: str = ""
    OPENAI_KEY: str = ""
    USE_LAYOUTLM: bool = True
    USE_NOUGAT: bool = False
    USE_UNSTRUCTURED: bool = True

class ImperialDocumentAnalyzer:
    def __init__(self, config: ImperialConfig):
        self.config = config
        self.azure_client = None
        self.layoutlm_processor = None
        self.layoutlm_model = None
        self._last_logs = []
        self._init_azure_client_lazy()

    def get_last_logs(self):
        return "\n".join(self._last_logs[-200:])

    def _log(self, msg: str):
        logger.info(msg)
        self._last_logs.append(msg)

    def _init_azure_client_lazy(self):
        if self.config.AZURE_KEY and self.config.AZURE_ENDPOINT and DocumentAnalysisClient:
            try:
                self.azure_client = DocumentAnalysisClient(
                    endpoint=self.config.AZURE_ENDPOINT,
                    credential=AzureKeyCredential(self.config.AZURE_KEY)
                )
                self._log("Azure DocumentAnalysisClient initialized.")
            except Exception as e:
                self._log(f"Azure init error: {e}")

    def _load_layoutlm_lazy(self):
        if self.layoutlm_model is None and self.config.USE_LAYOUTLM and AutoProcessor and AutoModelForVision2Seq:
            try:
                self._log("Loading LayoutLMv3 (lazy)...")
                self.layoutlm_processor = AutoProcessor.from_pretrained("microsoft/layoutlmv3-base")
                self.layoutlm_model = AutoModelForVision2Seq.from_pretrained("microsoft/layoutlmv3-base")
                self._log("LayoutLMv3 loaded.")
            except Exception as e:
                self._log(f"LayoutLM load error: {e}")

    def analyze_document(self, file_path: str, file_type: str = "image") -> Dict:
        results: Dict = {"text": "", "structure": [], "tables": [], "method_used": [], "merged_text": ""}
        # 1) Azure DI (if available)
        if self.azure_client and file_type in ("pdf", "image"):
            try:
                with open(file_path, "rb") as f:
                    poller = self.azure_client.begin_analyze_document("prebuilt-layout", document=f)
                    azure_result = poller.result()
                # store azure_result for merging
                results["azure_result"] = azure_result
                results["method_used"].append("Azure DI")
                # extract simple text
                az_text = []
                for page in azure_result.pages:
                    for line in page.lines:
                        az_text.append(line.content)
                results["text_from_azure"] = "\n".join(az_text)
                # tables
                for table in getattr(azure_result, "tables", []):
                    rows = []
                    for cell in table.cells:
                        rows.append({
                            "row": cell.row_index,
                            "col": cell.column_index,
                            "text": cell.content,
                            "is_header": getattr(cell, "kind", "") == "columnHeader"
                        })
                    results["tables"].append(rows)
                self._log("Azure analysis complete.")
            except Exception as e:
                self._log(f"Azure analysis failed: {e}")

        # 2) Unstructured
        if self.config.USE_UNSTRUCTURED and (file_type == "pdf" and partition_pdf or file_type == "image" and partition_image):
            try:
                if file_type == "pdf":
                    elements = partition_pdf(filename=file_path, strategy="hi_res", extract_images_in_pdf=True, infer_table_structure=True)
                else:
                    elements = partition_image(filename=file_path, strategy="hi_res")
                unstructured_items = []
                for el in elements:
                    text = getattr(el, "text", None) or str(el)
                    meta = getattr(el, "metadata", None)
                    meta_dict = meta.to_dict() if meta else {}
                    unstructured_items.append({"type": type(el).__name__, "text": text, "metadata": meta_dict})
                results["unstructured_data"] = unstructured_items
                results["method_used"].append("Unstructured")
                self._log("Unstructured analysis complete.")
            except Exception as e:
                self._log(f"Unstructured analysis failed: {e}")

        # 3) LayoutLM (lazy)
        if self.config.USE_LAYOUTLM and file_type == "image":
            try:
                self._load_layoutlm_lazy()
                if self.layoutlm_model and self.layoutlm_processor:
                    from PIL import Image
                    image = Image.open(file_path).convert("RGB")
                    encoding = self.layoutlm_processor(images=image, return_tensors="pt", truncation=True)
                    outputs = self.layoutlm_model(**encoding)
                    results["layout_analysis"] = "LayoutLM applied (raw outputs present)"
                    results["method_used"].append("LayoutLMv3")
                    self._log("LayoutLM analysis complete.")
            except Exception as e:
                self._log(f"LayoutLM analysis failed: {e}")

        # 4) GPT-4V (OpenAI) - optional
        if self.config.OPENAI_KEY and file_type == "image":
            try:
                gpt_data = self._gpt4v_analyze(file_path)
                results["gpt_analysis"] = gpt_data
                results["method_used"].append("GPT-4V")
                self._log("GPT-4V analysis complete.")
            except Exception as e:
                self._log(f"GPT-4V analysis failed: {e}")

        # Merge results
        results["merged_text"] = self._smart_merge(results)
        return results

    def _gpt4v_analyze(self, image_path: str) -> Dict:
        # Use requests; ensure API key valid and respond status handled
        url = "https://api.openai.com/v1/chat/completions"
        headers = {"Authorization": f"Bearer {self.config.OPENAI_KEY}", "Content-Type": "application/json"}
        # Send smaller prompt; avoid very large payloads - attach as base64 if required
        with open(image_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("utf-8")
        payload = {
            "model": "gpt-4-vision-preview",
            "messages": [
                {"role": "user", "content": "Extract all text preserving layout and return JSON with fields: text, tables, logos, signatures."},
                {"role": "user", "content": f"IMAGE_BASE64:{b64[:2000]}"}
            ],
            "max_tokens": 1500
        }
        resp = requests.post(url, headers=headers, json=payload, timeout=60)
        if resp.status_code != 200:
            self._log(f"OpenAI error {resp.status_code}: {resp.text}")
            return {"error": resp.text, "status_code": resp.status_code}
        try:
            return resp.json()
        except Exception as e:
            self._log(f"OpenAI JSON decode error: {e}")
            return {"error": "invalid_response"}

    def _smart_merge(self, results: Dict) -> str:
        parts = []
        if results.get("text_from_azure"):
            parts.append(results["text_from_azure"])
        if results.get("gpt_analysis"):
            try:
                ga = results["gpt_analysis"]
                if isinstance(ga, dict):
                    if ga.get("choices"):
                        parts.append(json.dumps(ga, ensure_ascii=False))
                    else:
                        parts.append(str(ga))
                else:
                    parts.append(str(ga))
            except Exception:
                parts.append(str(results["gpt_analysis"]))
        if results.get("unstructured_data"):
            for item in results["unstructured_data"]:
                t = item.get("text", "")
                parts.append(t)
        if not parts:
            parts.append(results.get("text", ""))
        merged = "\n\n".join([p for p in parts if p])
        return merged

    def create_perfect_word(self, analysis: Dict, output_path: str) -> str:
        """
        Create a .docx file preserving tables and attempting RTL handling for Arabic.
        """
        doc = Document()
        # Insert tables extracted
        for table_data in analysis.get("tables", []):
            if not table_data:
                continue
            max_row = max([c["row"] for c in table_data]) + 1
            max_col = max([c["col"] for c in table_data]) + 1
            table = doc.add_table(rows=max_row, cols=max_col)
            table.style = "Table Grid"
            for c in table_data:
                try:
                    cell = table.cell(c["row"], c["col"])
                    text = c.get("text", "")
                    cell.text = self._maybe_reshape(text)
                except Exception:
                    continue

        # Insert unstructured text
        for el in analysis.get("unstructured_data", []):
            t = el.get("text", "")
            typ = el.get("type", "")
            if typ.lower().startswith("title"):
                doc.add_heading(self._maybe_reshape(t), level=1)
            else:
                p = doc.add_paragraph(self._maybe_reshape(t))

        # Fallback: merged_text
        if not analysis.get("unstructured_data") and analysis.get("merged_text"):
            doc.add_paragraph(self._maybe_reshape(analysis["merged_text"]))

        doc.save(output_path)
        self._log(f"Saved Word to {output_path}")
        return output_path

    def _maybe_reshape(self, text: str) -> str:
        # Reshape Arabic text if libs are present
        if not text:
            return ""
        if arabic_reshaper and get_display:
            try:
                reshaped = arabic_reshaper.reshape(text)
                bidi_text = get_display(reshaped)
                return bidi_text
            except Exception:
                return text
        return text
PYAN

# requirements.txt
cat > requirements.txt <<'REQ'
streamlit>=1.20
transformers>=4.30
torch>=1.13; platform_system != "Windows"
Pillow>=9.0
requests>=2.28
python-docx>=0.8.11
unstructured>=0.6.0
azure-ai-formrecognizer>=4.3.0
azure-core>=1.26.0
arabic-reshaper>=2.1.0
python-bidi>=0.4.2
pymupdf>=1.22.0
REQ

# Dockerfile (CPU)
cat > Dockerfile <<'DOCK'
FROM python:3.10-slim

ENV DEBIAN_FRONTEND=noninteractive

RUN apt-get update && apt-get install -y --no-install-recommends \
    build-essential git ffmpeg libglib2.0-0 libsm6 libxrender1 libxext6 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt /app/requirements.txt
RUN pip install --upgrade pip
RUN pip install --no-cache-dir -r /app/requirements.txt

COPY . /app

EXPOSE 8501

CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]
DOCK

# docker-compose.yml
cat > docker-compose.yml <<'YML'
version: "3.8"
services:
  imperial:
    build: .
    ports:
      - "8501:8501"
    volumes:
      - ./:/app
YML

# README
cat > README.md <<'RMD'
# DubAI Imperial (refactored) — Local Open-Source Edition

This repo contains a refactored version of DubAI Imperial application:
- Streamlit frontend (app.py)
- Document analyzer (analyzer.py) — ensemble of Azure DI (optional), Unstructured, LayoutLM (optional), and OpenAI Vision (optional)
- Export to Word with Arabic reshaping support

Important notes
- This is an offline-first, open-source stack. Azure / OpenAI optional; if not provided app falls back to local extractors.
- Do NOT commit any API keys to git.

Quick start (local, CPU)
1. python3 -m venv .venv
2. source .venv/bin/activate
3. pip install -r requirements.txt
4. streamlit run app.py

Docker
1. docker build -t dubai-imperial:local .
2. docker run -p 8501:8501 --rm -v $(pwd):/app dubai-imperial:local

GPU notes
- For GPU, you'll need a CUDA-enabled base image and torch with CUDA. See gpu.Dockerfile for guidance.
RMD

# .env.example
cat > .env.example <<'ENV'
AZURE_ENDPOINT=
AZURE_KEY=
OPENAI_KEY=
ENV

# optional: audio_pipeline skeleton
mkdir -p features
cat > features/audio_pipeline.py <<'APY'
"""
audio_pipeline.py
سكلتِن لدمج Whisper/WhisperX + TTS (Coqui/RVC) + Wav2Lip
هذا ملف توضيحي — يحتاج تثبيت نماذج إضافية وبيئة GPU للعمل بكفاءة.
"""
def transcribe_audio(path, model="openai/whisper-large"):
    # placeholder: استخدم faster-whisper أو whisper.cpp للعمل على CPU
    return {"text": "transcription placeholder", "timestamps": []}

def synthesize_tts(text, voice="default"):
    # placeholder: ربط مع Coqui TTS أو Bark أو RVC
    return "/tmp/tts_output.wav"

def lip_sync(video_path, audio_path):
    # placeholder: استدعاء Wav2Lip لتحسين مزامنة الشفاه
    return "/tmp/lipsync_output.mp4"
APY

# Optional GPU Dockerfile hint
cat > gpu.Dockerfile <<'GDOCK'
FROM nvidia/cuda:11.8.0-cudnn8-runtime-ubuntu22.04
# This is a template. Requires adjustments (python install, apt packages, pip, torch-cuXX).
# Follow README to adapt for your GPU setup.
GDOCK

# initialize git
git init
git add .
git commit -m "Initial import: DubAI Imperial refactor (Streamlit + analyzer)"
echo "Project created in $(pwd)"
echo "Next steps:"
echo "1) cd ${ROOT}"
echo "2) (optional) create virtualenv and install: python3 -m venv .venv && source .venv/bin/activate && pip install -r requirements.txt"
echo "3) streamlit run app.py"
EOF

chmod +x create_project.sh
echo "Done. Run ./create_project.sh to create the project."
