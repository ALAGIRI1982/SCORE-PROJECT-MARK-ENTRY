"""Deterministic project-title casing shared by preview and database writes.

This deliberately changes capitalization and whitespace only; no translation,
grammar rewriting, word splitting, or new punctuation is introduced. A
maintainable dictionary protects familiar technical abbreviations and names.
Unknown mixed-case identifiers are left intact rather than guessed.
"""
from __future__ import annotations

import re

_MINOR_WORDS = frozenset(
    "a an the and as at but by for from in into nor of on or per so to via with yet".split()
)

# Do not include ambiguous common words (e.g. IT, US, AS) as acronyms.
# Both correctly cased and lowercase/uppercase variants normalize identically.
_TERMS = (
    "AI", "ML", "DL", "IoT", "IIoT", "CNN", "RNN", "LSTM", "GRU", "NLP",
    "LLM", "LLMs", "SLM", "CV", "OCR", "ASR", "TTS", "SVM", "KNN", "K-Means",
    "GAN", "GANs", "DCGAN", "VAE", "GNN", "GCN", "RAG", "BERT", "RoBERTa",
    "DistilBERT", "ALBERT", "GPT", "ChatGPT", "ViT", "YOLO", "YOLOv3",
    "YOLOv4", "YOLOv5", "YOLOv6", "YOLOv7", "YOLOv8", "YOLOv9",
    "YOLOv10", "YOLOv11", "YOLOv12", "YOLOv13", "R-CNN",
    "TF-IDF", "SIFT", "HOG", "PCA", "LDA", "XGBoost", "LightGBM",
    "CatBoost", "AdaBoost", "ResNet", "MobileNet", "EfficientNet", "DenseNet",
    "OpenCV", "PyTorch", "TensorFlow", "Keras", "NumPy", "SciPy", "Pandas",
    "Matplotlib", "scikit-learn", "Python", "Java", "JavaScript", "TypeScript",
    "Node.js", "React.js", "Next.js", ".NET", "SQL", "NoSQL", "MySQL",
    "PostgreSQL", "MongoDB", "SQLite", "HTML", "HTML5", "CSS", "CSS3",
    "JSON", "XML", "CSV", "API", "APIs", "REST", "HTTP", "HTTPS", "URL",
    "URLs", "UI", "UX", "GUI", "CLI", "SDK", "CPU", "GPU", "TPU", "RAM",
    "ROM", "FPGA", "ASIC", "VLSI", "CUDA", "AWS", "GCP", "Azure", "SaaS",
    "PaaS", "IaaS", "DevOps", "MLOps", "AIOps", "GitHub", "GitLab",
    "Docker", "Kubernetes", "Wi-Fi", "Bluetooth", "RFID", "NFC", "GPS",
    "GIS", "GSM", "LTE", "5G", "6G", "2D", "3D", "4D", "AR", "VR", "XR",
    "UAV", "ADAS", "EV", "ECG", "EEG", "EMG", "MRI", "CT", "DNA", "RNA",
    "mRNA", "COVID-19", "HIV", "SARS-CoV-2", "IDS", "IPS", "DDoS", "VPN",
    "TLS", "SSL", "AES", "RSA", "SHA", "OTP", "QR", "QR-Code", "PDF",
    "IEEE", "ACM", "ERP", "VIT", "SCORE", "e-Governance", "e-Commerce",
    "iOS", "macOS", "Android", "MATLAB", "LaTeX", "Git",
)
_EXACT = frozenset(_TERMS)
_CANONICAL = {word.casefold(): word for word in _TERMS}
# Versioned model names are normalized without hard-coding every new release.
_VERSIONED = (
    (re.compile(r"yolov(\d+[a-z]?)", re.I), "YOLOv"),
    (re.compile(r"resnet(\d+)", re.I), "ResNet"),
    (re.compile(r"mobilenetv(\d+)", re.I), "MobileNetV"),
    (re.compile(r"densenet(\d+)", re.I), "DenseNet"),
    (re.compile(r"efficientnetb(\d+)", re.I), "EfficientNetB"),
)
_WORD = re.compile(r"(?<!\w)\.NET\b|[^\W_]+(?:[.'’_-][^\W_]+)*", re.I)


def _single_word(word: str, boundary: bool) -> str:
    if word in _EXACT:
        return word
    canonical = _CANONICAL.get(word.casefold())
    if canonical is not None:
        return canonical
    for pattern, prefix in _VERSIONED:
        match = pattern.fullmatch(word)
        if match:
            return prefix + match.group(1).lower()
    if not boundary and word.casefold() in _MINOR_WORDS:
        return word.lower()
    # Preserve unknown case-sensitive identifiers and compound file names.
    # A conventional Titlecase word is not classified as mixed case.
    if "_" in word or (any(c.islower() for c in word) and any(c.isupper() for c in word[1:])):
        return word
    # Preserve digits and punctuation. This also leaves uncased scripts intact.
    return word[:1].upper() + word[1:].lower()


def _word(word: str, boundary: bool) -> str:
    if word in _EXACT:
        return word
    canonical = _CANONICAL.get(word.casefold())
    if canonical is not None:
        return canonical
    if "-" in word:
        return "-".join(_single_word(part, boundary and i == 0)
                        for i, part in enumerate(word.split("-")))
    return _single_word(word, boundary)


def standardize_project_title(value: str) -> str:
    """Return a repeatable title-case representation of input text."""
    if value is None:
        return ""
    cleaned = " ".join(str(value).split())
    matches = list(_WORD.finditer(cleaned))
    if not matches:
        return cleaned
    pieces = []
    cursor = 0
    for i, match in enumerate(matches):
        gap = cleaned[cursor:match.start()]
        boundary = i == 0 or i == len(matches) - 1 or bool(re.search(r"[:;.!?]", gap))
        pieces.append(gap)
        pieces.append(_word(match.group(), boundary))
        cursor = match.end()
    pieces.append(cleaned[cursor:])
    return "".join(pieces)
