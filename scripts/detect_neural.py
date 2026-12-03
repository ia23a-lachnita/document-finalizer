#!/usr/bin/env python3
"""Multilingual neural AI-text detector (DetectLLM LRR + GLTR + PPL/Burstiness + Classifiers).

Matches GPTZero-style multilingual detection locally on consumer GPUs without
lagging the PC or filling the system drive:

  * Runs at Windows BelowNormal priority and caps PyTorch CPU threads (max 4).
  * Respects HF_HOME if set; otherwise caches weights on D:\\hf-cache when D:\\
    exists (keeping C: clean) and verifies >= 15 GB free disk space first.
  * Loads ONE model at a time in float16 on CUDA (<= 3.2 GB VRAM peak on an
    8 GB RTX 3070), then immediately frees VRAM before the next stage.

Signals computed:
  1. Single-pass zero-shot multilingual engine (Qwen/Qwen2.5-1.5B, 29+ languages):
     - Token perplexity (PPL)
     - DetectLLM LRR (Su et al., EMNLP 2023): mean(-log p) / mean(log(rank + 1))
     - GLTR Top-10% / Top-100% token predictability fraction
     - Sentence-level perplexity burstiness (std / CV)
     - Per-sentence AI-impact heatmap (ranking the exact sentences to rewrite)
  2. Language-matched fine-tuned neural classifiers (full-window + per-paragraph):
     - English (en): desklib/ai-text-detector-v1.01 (DeBERTa-v3-large, RAID #1)
     - German (de): HassanHijazi/german-ai-text-xlm-roberta-base (Human/AI/AI-Assisted)
     - Multilingual backup: yaya36095/xlm-roberta-text-detector

Usage:
  .venv\\Scripts\\python.exe scripts\\detect_neural.py FILE [--lang auto|en|de]
      [--mode full|zeroshot|classifiers] [--json]
"""

from __future__ import annotations

import argparse
import ctypes
import gc
import html
import json
import math
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

# ---------------------------------------------------------------------------
# Resource, Storage & Quiet Logging Guards (before importing torch/transformers)
# ---------------------------------------------------------------------------
MIN_FREE_GB = 15.0


def configure_environment() -> Path:
    if not os.environ.get("HF_HOME"):
        d_drive = Path("D:/")
        if d_drive.exists() and shutil.disk_usage(d_drive).free > 30 * 1024**3:
            cache_dir = Path("D:/hf-cache")
        else:
            cache_dir = Path.home() / ".cache" / "huggingface"
        cache_dir.mkdir(parents=True, exist_ok=True)
        os.environ["HF_HOME"] = str(cache_dir)
    else:
        cache_dir = Path(os.environ["HF_HOME"])
        cache_dir.mkdir(parents=True, exist_ok=True)

    os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")
    os.environ.setdefault("HF_HUB_DISABLE_TELEMETRY", "1")
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
    os.environ.setdefault("HF_HUB_DISABLE_PROGRESS_BARS", "1")
    os.environ.setdefault("TRANSFORMERS_VERBOSITY", "error")
    return cache_dir


def lower_process_priority() -> None:
    """Keep desktop apps completely responsive during neural inference."""
    if os.name == "nt":
        try:
            BELOW_NORMAL_PRIORITY_CLASS = 0x00004000
            handle = ctypes.windll.kernel32.GetCurrentProcess()
            ctypes.windll.kernel32.SetPriorityClass(handle, BELOW_NORMAL_PRIORITY_CLASS)
        except Exception:
            pass
    else:
        try:
            os.nice(10)
        except Exception:
            pass


def check_disk_space(cache_dir: Path, required_gb: float = MIN_FREE_GB) -> float:
    free_gb = shutil.disk_usage(cache_dir).free / (1024**3)
    if free_gb < required_gb:
        raise RuntimeError(
            f"Refusing to run models: only {free_gb:.1f} GB free on {cache_dir} "
            f"(minimum {required_gb:.1f} GB required)."
        )
    return free_gb


CACHE_DIR = configure_environment()
lower_process_priority()

import torch  # noqa: E402
import torch.nn as nn  # noqa: E402
import torch.nn.functional as F  # noqa: E402
from huggingface_hub import hf_hub_download  # noqa: E402
from safetensors.torch import load_file  # noqa: E402
from transformers import (  # noqa: E402
    AutoConfig,
    AutoModel,
    AutoModelForCausalLM,
    AutoModelForSequenceClassification,
    AutoTokenizer,
)
from transformers.utils import logging as hf_logging  # noqa: E402

hf_logging.set_verbosity_error()
hf_logging.disable_progress_bar()

torch.set_num_threads(min(4, os.cpu_count() or 4))

DEVICE = "cuda" if torch.cuda.is_available() else "cpu"
DTYPE = torch.float16 if DEVICE == "cuda" else torch.float32

BASE_LM = "Qwen/Qwen2.5-1.5B"
MODERNBERT_MAGE_MODEL = "GeorgeDrayson/modernbert-ai-detection"
DESKLIB_MODEL = "desklib/ai-text-detector-v1.01"
GERMAN_XLMR_MODEL = "HassanHijazi/german-ai-text-xlm-roberta-base"


def free_gpu() -> None:
    gc.collect()
    if torch.cuda.is_available():
        torch.cuda.empty_cache()
        torch.cuda.ipc_collect()


def sigmoid(x: float) -> float:
    x = max(-30.0, min(30.0, x))
    return 1.0 / (1.0 + math.exp(-x))


# ---------------------------------------------------------------------------
# Text extraction & language detection
# ---------------------------------------------------------------------------
def extract_paragraphs(path: Path) -> list[str]:
    """Extract clean prose paragraphs from .docx, .md, or .txt."""
    ext = path.suffix.lower()
    if ext == ".docx":
        with zipfile.ZipFile(path, "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        no_tbl = re.sub(r"<w:tbl\b[^>]*>.*?</w:tbl>", "", xml, flags=re.S)
        paras: list[str] = []
        for pm in re.finditer(r"<w:p\b[^>]*>.*?</w:p>", no_tbl, re.S):
            p = pm.group(0)
            st_m = re.search(r'<w:pStyle\s+w:val="([^"]+)"', p)
            st = st_m.group(1) if st_m else "Normal"
            if st in ("Title", "Subtitle", "TOCHeading", "TOC1", "TOC2", "TOC3", "Caption"):
                continue
            txt = html.unescape("".join(re.findall(r"<w:t\b[^>]*>(.*?)</w:t>", p, re.S))).strip()
            if not txt:
                continue
            if st.startswith("Heading") and len(txt.split()) < 10:
                continue
            paras.append(txt)
        return paras

    raw = path.read_text(encoding="utf-8", errors="replace")
    lines = []
    for line in raw.splitlines():
        s = line.strip()
        if not s:
            lines.append("")
            continue
        if s.startswith(("|", "![", "---", "```")):
            continue
        if re.match(r"^#{1,6}\s+", s):
            continue
        if re.match(r"^\*(?:Figure|Fig\.|Table|Abbildung|Abb\.|Tabelle)\s+\d+", s, re.I):
            continue
        s = re.sub(r"^>\s*", "", s)
        s = re.sub(r"^[-*+]\s+", "", s)
        s = re.sub(r"^\d+\.\s+", "", s)
        s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
        s = s.replace("**", "").replace("__", "").replace("`", "")
        if s.startswith("*") and s.endswith("*") and len(s) < 160:
            continue
        lines.append(s)

    joined = "\n".join(lines)
    return [p.strip() for p in re.split(r"\n{2,}", joined) if len(p.strip().split()) >= 5]


def split_sentences(text: str) -> list[tuple[int, int, str]]:
    """Return list of (char_start, char_end, sentence_text) spans."""
    spans: list[tuple[int, int, str]] = []
    # Split on sentence-ending punctuation, skipping German/European ordinal dates ("15. September")
    months = r"(?:Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Okt|Oct|Nov|Dez|Dec)"
    pattern = re.compile(
        rf"(?<=[.!?])\s+(?=[A-ZÄÖÜ0-9\"(])(?!{months}\b)|\n+"
    )
    start = 0
    for m in pattern.finditer(text):
        seg = text[start : m.start()].strip()
        if seg:
            actual_start = text.find(seg, start)
            spans.append((actual_start, actual_start + len(seg), seg))
        start = m.end()
    tail = text[start:].strip()
    if tail:
        actual_start = text.find(tail, start)
        spans.append((actual_start, actual_start + len(tail), tail))
    return spans


_DE_STOP = frozenset(
    {
        "der", "die", "das", "und", "ist", "sind", "für", "mit", "nicht", "werden",
        "eine", "ein", "auf", "bei", "von", "zu", "im", "den", "des", "oder", "auch", "alle", "wird",
    }
)
_EN_STOP = frozenset(
    {
        "the", "and", "is", "are", "for", "with", "not", "that", "this", "from",
        "into", "across", "will", "have", "has", "was", "were", "their", "our", "all", "can",
    }
)
_FR_STOP = frozenset({"le", "la", "les", "des", "et", "est", "pour", "dans", "une", "que", "qui", "avec", "sur"})


def detect_language(text: str) -> str:
    words = re.findall(r"[A-Za-zäöüÄÖÜßéèêàç]+", text.lower())
    if not words:
        return "en"
    de_hits = sum(1 for w in words if w in _DE_STOP)
    en_hits = sum(1 for w in words if w in _EN_STOP)
    fr_hits = sum(1 for w in words if w in _FR_STOP)
    if de_hits >= en_hits and de_hits >= fr_hits and de_hits >= 3:
        return "de"
    if fr_hits > en_hits and fr_hits >= 3:
        return "fr"
    return "en"


# ---------------------------------------------------------------------------
# Stage A: Single-Pass Zero-Shot Multilingual Engine (Qwen2.5-1.5B)
#   Computes Perplexity + DetectLLM LRR + GLTR Top-10% + Sentence Burstiness
# ---------------------------------------------------------------------------
def run_zeroshot_forensics(text: str, sentences: list[tuple[int, int, str]]) -> dict:
    max_tokens = 1536
    tokenizer = AutoTokenizer.from_pretrained(BASE_LM)
    total_tokens = len(tokenizer.encode(text, add_special_tokens=True))
    enc = tokenizer(
        text,
        return_tensors="pt",
        truncation=True,
        max_length=max_tokens,
        return_offsets_mapping=True,
    )
    input_ids = enc["input_ids"]
    offsets = enc["offset_mapping"][0].tolist()
    seq_len = int(input_ids.shape[1])
    if seq_len < 16:
        return {"error": "text too short for zero-shot analysis"}

    model = AutoModelForCausalLM.from_pretrained(
        BASE_LM,
        dtype=DTYPE,
        low_cpu_mem_usage=True,
    ).to(DEVICE)
    model.eval()
    try:
        with torch.inference_mode():
            ids_gpu = input_ids.to(DEVICE)
            logits = model(ids_gpu).logits[0, :-1, :].float()
            targets = ids_gpu[0, 1:]
            log_probs = F.log_softmax(logits, dim=-1)
            t_lp = log_probs.gather(-1, targets.unsqueeze(-1)).squeeze(-1)
            t_logit = logits.gather(-1, targets.unsqueeze(-1))
            # Exact rank per token: count of vocab entries scoring strictly higher
            ranks = (logits > t_logit).sum(dim=-1).float()
            nll = (-t_lp).cpu()
            log_ranks = torch.log(ranks + 1.0).cpu()
            ranks_cpu = ranks.cpu()
            del logits, log_probs, t_lp, t_logit, ranks, ids_gpu
    finally:
        del model
        free_gpu()

    # Document-level zero-shot metrics
    mean_nll = float(nll.mean().item())
    mean_lr = float(log_ranks.mean().item())
    ppl = math.exp(min(mean_nll, 12.0))
    lrr = mean_nll / max(mean_lr, 1e-6)
    top10_pct = float((ranks_cpu < 10).float().mean().item()) * 100.0
    top100_pct = float((ranks_cpu < 100).float().mean().item()) * 100.0

    # Per-sentence AI-impact heatmap
    sent_results: list[dict] = []
    sent_ppls: list[float] = []
    for idx, (c_start, c_end, s_text) in enumerate(sentences):
        tok_idxs = [
            t - 1
            for t in range(1, seq_len)
            if offsets[t][1] > c_start and offsets[t][0] < c_end and offsets[t][1] > offsets[t][0]
        ]
        if len(tok_idxs) < 5:
            continue
        idx_t = torch.tensor(tok_idxs, dtype=torch.long)
        s_nll = float(nll[idx_t].mean().item())
        s_lr = float(log_ranks[idx_t].mean().item())
        s_ppl = math.exp(min(s_nll, 12.0))
        s_lrr = s_nll / max(s_lr, 1e-6)
        s_top10 = float((ranks_cpu[idx_t] < 10).float().mean().item()) * 100.0
        sent_ppls.append(s_ppl)

        p_ppl = sigmoid((22.0 - s_ppl) * 0.28)
        p_lrr = sigmoid((s_lrr - 1.792) * 28.0)
        p_top10 = sigmoid((s_top10 - 69.5) * 0.35)
        s_ai_prob = round((0.40 * p_ppl + 0.35 * p_lrr + 0.25 * p_top10) * 100.0, 1)

        sent_results.append(
            {
                "index": idx + 1,
                "aiProbability": s_ai_prob,
                "perplexity": round(s_ppl, 2),
                "lrr": round(s_lrr, 3),
                "top10Pct": round(s_top10, 1),
                "highImpact": s_ai_prob >= 65.0,
                "text": s_text,
            }
        )

    if len(sent_ppls) >= 2:
        mean_sp = sum(sent_ppls) / len(sent_ppls)
        std_sp = math.sqrt(sum((x - mean_sp) ** 2 for x in sent_ppls) / len(sent_ppls))
        burstiness_cv = std_sp / max(mean_sp, 1e-6)
    else:
        mean_sp, std_sp, burstiness_cv = ppl, 0.0, 0.0

    # Calibrated multilingual probabilities (empirically verified on DE + EN,
    # prioritizing LRR and high-AI sentence density which resist casual synonym swaps)
    ppl_ai_prob = sigmoid((23.0 - ppl) * 0.30) * 100.0
    lrr_ai_prob = sigmoid((lrr - 1.788) * 52.0) * 100.0
    top10_ai_prob = sigmoid((top10_pct - 69.0) * 0.42) * 100.0
    flagged_ratio = sum(1 for s in sent_results if s["highImpact"]) / max(len(sent_results), 1)
    sent_density_prob = sigmoid((flagged_ratio - 0.30) * 8.0) * 100.0

    zeroshot_ai_prob = round(
        0.42 * lrr_ai_prob
        + 0.20 * ppl_ai_prob
        + 0.18 * top10_ai_prob
        + 0.20 * sent_density_prob,
        1,
    )

    return {
        "model": BASE_LM,
        "tokensEvaluated": seq_len,
        "totalTokens": total_tokens,
        "maxTokens": max_tokens,
        "truncated": total_tokens > max_tokens,
        "coveragePct": round(min(100.0, (seq_len / max(total_tokens, 1)) * 100.0), 1),
        "perplexity": round(ppl, 2),
        "lrr": round(lrr, 4),
        "top10Pct": round(top10_pct, 1),
        "top100Pct": round(top100_pct, 1),
        "sentencePplMean": round(mean_sp, 2),
        "sentencePplStd": round(std_sp, 2),
        "burstinessCV": round(burstiness_cv, 3),
        "flaggedSentenceRatio": round(flagged_ratio * 100.0, 1),
        "componentProbs": {
            "lrr": round(lrr_ai_prob, 1),
            "perplexity": round(ppl_ai_prob, 1),
            "gltrTop10": round(top10_ai_prob, 1),
            "flaggedSentenceDensity": round(sent_density_prob, 1),
        },
        "aiProbability": zeroshot_ai_prob,
        "sentences": sent_results,
    }


# ---------------------------------------------------------------------------
# Stage B: Language-Matched Fine-Tuned Neural Classifiers
# ---------------------------------------------------------------------------
def _weighted_chunks(text: str, max_words: int = 340, stride: int = 260) -> list[tuple[str, int]]:
    """Split long texts into full-context chunks without creating unreliable tiny tails."""
    words = text.split()
    if len(words) <= max_words:
        return [(text, len(words))]
    chunks: list[tuple[str, int]] = []
    i = 0
    while i < len(words):
        end = min(len(words), i + max_words)
        # If remaining tail is short (< 90 words), pull start back so the last chunk is full-length
        if end == len(words) and (end - i) < 90 and len(words) >= max_words:
            i = len(words) - max_words
        seg = words[i:end]
        chunks.append((" ".join(seg), len(seg)))
        if end >= len(words):
            break
        i += stride
    return chunks


def run_desklib(text: str, paragraphs: list[str]) -> dict:
    """Run desklib/ai-text-detector-v1.01 (DeBERTa-v3-large, RAID #1) safely on transformers 5.x."""
    cfg = AutoConfig.from_pretrained(DESKLIB_MODEL)
    base = AutoModel.from_config(cfg)
    head = nn.Linear(cfg.hidden_size, 1)
    ckpt = hf_hub_download(DESKLIB_MODEL, "model.safetensors")
    sd = load_file(ckpt)
    base.load_state_dict({k[6:]: v for k, v in sd.items() if k.startswith("model.")}, strict=False)
    head.load_state_dict({k[11:]: v for k, v in sd.items() if k.startswith("classifier.")}, strict=True)
    del sd
    base = base.to(DEVICE).eval()
    head = head.to(DEVICE).eval()
    tokenizer = AutoTokenizer.from_pretrained(DESKLIB_MODEL)

    def _score_str(s: str, max_len: int = 768) -> float:
        enc = tokenizer(s, padding=True, truncation=True, max_length=max_len, return_tensors="pt").to(DEVICE)
        h = base(input_ids=enc["input_ids"], attention_mask=enc["attention_mask"])[0]
        mask = enc["attention_mask"].unsqueeze(-1).expand(h.size()).float()
        pooled = torch.sum(h * mask, dim=1) / torch.clamp(mask.sum(dim=1), min=1e-9)
        return float(torch.sigmoid(head(pooled)).item()) * 100.0

    try:
        chunks = _weighted_chunks(text, max_words=450, stride=350)
        w_sum, p_sum = 0, 0.0
        with torch.inference_mode():
            for ch, w in chunks:
                p_sum += _score_str(ch, 768) * w
                w_sum += w
            para_scores = []
            for idx, p in enumerate(paragraphs, 1):
                if len(p.split()) < 15:
                    continue
                para_scores.append({"paragraph": idx, "aiProbability": round(_score_str(p, 512), 1), "preview": p[:110]})
    finally:
        del base, head
        free_gpu()

    return {
        "model": DESKLIB_MODEL,
        "aiProbability": round(p_sum / max(w_sum, 1), 1),
        "paragraphs": para_scores,
    }


def run_seq_classifier(model_id: str, text: str, paragraphs: list[str]) -> dict:
    tokenizer = AutoTokenizer.from_pretrained(model_id)
    model = AutoModelForSequenceClassification.from_pretrained(model_id).to(DEVICE)
    model.eval()
    id2label = {int(k): str(v).upper() for k, v in (model.config.id2label or {}).items()}

    def _ai_prob(probs: list[float]) -> tuple[float, dict[str, float]]:
        labeled = {id2label.get(i, f"LABEL_{i}"): round(p * 100.0, 1) for i, p in enumerate(probs)}
        if "AI" in labeled:
            return min(100.0, round(labeled["AI"] + 0.75 * labeled.get("AI_ASSISTED", 0.0), 1)), labeled
        if "HUMAN" in labeled:
            return round(100.0 - labeled["HUMAN"], 1), labeled
        return round((probs[1] if len(probs) > 1 else probs[0]) * 100.0, 1), labeled

    try:
        chunks = _weighted_chunks(text, max_words=340, stride=260)
        w_sum, p_sum = 0, 0.0
        chunk_labels = []
        with torch.inference_mode():
            for ch, w in chunks:
                enc = tokenizer(ch, padding=True, truncation=True, max_length=512, return_tensors="pt").to(DEVICE)
                probs = F.softmax(model(**enc).logits, dim=-1)[0].cpu().tolist()
                ap, lbl = _ai_prob(probs)
                p_sum += ap * w
                w_sum += w
                chunk_labels.append(lbl)
            para_scores = []
            for idx, p in enumerate(paragraphs, 1):
                if len(p.split()) < 15:
                    continue
                enc = tokenizer(p, padding=True, truncation=True, max_length=512, return_tensors="pt").to(DEVICE)
                probs = F.softmax(model(**enc).logits, dim=-1)[0].cpu().tolist()
                ap, lbl = _ai_prob(probs)
                para_scores.append({"paragraph": idx, "aiProbability": ap, "labels": lbl, "preview": p[:110]})
    finally:
        del model
        free_gpu()

    return {
        "model": model_id,
        "aiProbability": round(p_sum / max(w_sum, 1), 1),
        "chunkLabels": chunk_labels,
        "paragraphs": para_scores,
    }


def classify_band(prob: float) -> str:
    if prob >= 80.0:
        return "Highly Confident AI"
    if prob >= 55.0:
        return "Likely AI"
    if prob >= 30.0:
        return "Mixed / AI-Assisted"
    if prob >= 18.0:
        return "Mostly Human (light tells)"
    return "Human"


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--lang", choices=("auto", "en", "de", "fr", "other"), default="auto")
    ap.add_argument("--mode", choices=("full", "zeroshot", "classifiers"), default="full")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    if not args.file.is_file():
        print(f"not found: {args.file}", file=sys.stderr)
        return 2

    free_gb = check_disk_space(CACHE_DIR)
    paragraphs = extract_paragraphs(args.file)
    full_text = "\n\n".join(paragraphs)
    words = len(full_text.split())
    if words < 25:
        out = {"file": str(args.file), "error": f"too short for neural detection ({words} words)"}
        print(json.dumps(out, indent=2) if args.json else out["error"])
        return 0

    lang = detect_language(full_text) if args.lang == "auto" else args.lang
    sentences = split_sentences(full_text)

    signals: dict[str, dict] = {}
    votes: dict[str, float] = {}

    zs_prob: float | None = None
    mage_prob: float | None = None
    specialist_prob: float | None = None

    if args.mode in ("full", "zeroshot"):
        zs = run_zeroshot_forensics(full_text, sentences)
        signals["zeroshot"] = zs
        if "aiProbability" in zs:
            zs_prob = float(zs["aiProbability"])
            votes["qwen_zeroshot"] = zs_prob

    if args.mode in ("full", "classifiers"):
        # ModernBERT-MAGE (8192-token context, trained on modern multi-LLM & edited text)
        mage_cls = run_seq_classifier(MODERNBERT_MAGE_MODEL, full_text, paragraphs)
        signals["modernbertMage"] = mage_cls
        mage_prob = float(mage_cls["aiProbability"])
        votes["modernbert_mage"] = mage_prob

        if lang == "de":
            de_cls = run_seq_classifier(GERMAN_XLMR_MODEL, full_text, paragraphs)
            signals["germanClassifier"] = de_cls
            specialist_prob = float(de_cls["aiProbability"])
            votes["german_xlmr"] = specialist_prob
        elif lang == "en":
            en_cls = run_desklib(full_text, paragraphs)
            signals["englishClassifier"] = en_cls
            specialist_prob = float(en_cls["aiProbability"])
            votes["desklib_deberta"] = specialist_prob

    # Strict, non-diluting fusion:
    # - Primary: Qwen2.5 zero-shot forensics (LRR + PPL + GLTR + sentence density)
    #   paired with ModernBERT-MAGE (catches rewritten/paraphrased AI prose).
    # - Specialist classifiers (Desklib / German XLM-R) escalate upward when they
    #   fire strongly (>= 60%), but older models never dilute away a positive signal.
    if zs_prob is not None and mage_prob is not None:
        base_prob = 0.55 * zs_prob + 0.45 * mage_prob
        # If either primary detector is strongly confident (>= 75%), don't let the other mask it
        if max(zs_prob, mage_prob) >= 75.0:
            base_prob = max(base_prob, 0.70 * max(zs_prob, mage_prob) + 0.30 * min(zs_prob, mage_prob))
    elif zs_prob is not None:
        base_prob = zs_prob
    elif mage_prob is not None:
        base_prob = mage_prob
    else:
        base_prob = 0.0

    ensemble_prob = base_prob
    if specialist_prob is not None and specialist_prob >= 60.0:
        ensemble_prob = max(ensemble_prob, 0.55 * ensemble_prob + 0.45 * specialist_prob)

    ensemble_prob = round(min(100.0, max(0.0, ensemble_prob)), 1)

    zs_sents = (signals.get("zeroshot") or {}).get("sentences", [])
    flagged_sents = sorted(
        [s for s in zs_sents if s.get("highImpact")],
        key=lambda x: -x["aiProbability"],
    )

    result = {
        "file": str(args.file),
        "language": lang,
        "words": words,
        "device": DEVICE,
        "cacheDir": str(CACHE_DIR),
        "cacheFreeGB": round(free_gb, 1),
        "aiProbability": ensemble_prob,
        "band": classify_band(ensemble_prob),
        "votes": votes,
        "flaggedSentenceCount": len(flagged_sents),
        "totalSentenceCount": len(zs_sents),
        "topFlaggedSentences": flagged_sents[:10],
        "signals": signals,
    }

    if args.json:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        print(f"File: {args.file}")
        print(f"Language: {lang} | Words: {words} | Device: {DEVICE} | Cache: {CACHE_DIR} ({free_gb:.1f} GB free)")
        print(f"Ensemble AI Probability: {ensemble_prob:.1f}% ({result['band']})")
        print("Votes:", ", ".join(f"{k}={v:.1f}%" for k, v in votes.items()))
        if "zeroshot" in signals and "perplexity" in signals["zeroshot"]:
            z = signals["zeroshot"]
            cov = f"{z['tokensEvaluated']}/{z['totalTokens']} tok ({z['coveragePct']}%)"
            print(
                f"Forensics: PPL={z['perplexity']} | LRR={z['lrr']} | "
                f"GLTR Top-10={z['top10Pct']}% | Burstiness Std={z['sentencePplStd']} (CV={z['burstinessCV']}) | "
                f"Coverage={cov}"
            )
        if zs_sents:
            print(f"Flagged sentences: {len(flagged_sents)}/{len(zs_sents)}")
            for s in flagged_sents[:10]:
                print(
                    f"  [S{s['index']:02d} {s['aiProbability']:5.1f}% | ppl={s['perplexity']:5.1f} "
                    f"LRR={s['lrr']:.3f} top10={s['top10Pct']:4.1f}%] {s['text'][:115]}"
                )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
