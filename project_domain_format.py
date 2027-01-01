"""Conservative free-text project-domain normalization.

Recognize standard domain names, established abbreviations and specifically
listed common spelling mistakes. No API, fuzzy guess, classification from the
title, or mandatory domain list. Preserve unfamiliar terminology and the
student's combination of domains, apart from capitalization/whitespace.
"""
from __future__ import annotations

import re

from project_title_format import standardize_project_title

# Each key is the preferred domain spelling. Values are known synonyms,
# abbreviations, alternate spellings or explicit common typographical errors.
# Avoid ambiguous words such as "IT", "CV" (curriculum vitae/computer vision),
# and "net"; they should not be silently expanded to a different field.
_DOMAIN_ALIASES = {
    "Artificial Intelligence": (
        "AI", "artificial inteligence", "artificial intellgence",
        "artifical intelligence", "artificial intellegence", "artificial intelijence",
        "artificial intelligence (AI)", "AI (artificial intelligence)",
    ),
    "Machine Learning": (
        "ML", "machine-learning", "machine learing", "machine laerning",
        "machine learnig", "machine lerning", "machin learning", "machien learning",
        "machine learnning", "mechine learning", "machine leanning",
        "machine learning (ML)", "ML (machine learning)",
    ),
    "Deep Learning": (
        "DL", "deep-learning", "deep learing", "deep laerning", "deep lerning",
        "deep learnig", "depp learning", "depp laerning", "depp learing",
        "deap learning", "deep learnning", "deep learning (DL)", "DL (deep learning)",
    ),
    "Computer Vision": (
        "computer vison", "computer vission", "computer visoin", "computer viosion",
        "computar vision", "computer visioin", "computer-vision", "computer vision (CV)",
        "CV (computer vision)",
    ),
    "Natural Language Processing": (
        "NLP", "natural-language processing", "natural language procesing",
        "natural language proccessing", "natrual language processing",
        "natural langauge processing", "natural langage processing",
        "natural language processing (NLP)", "NLP (natural language processing)",
    ),
    "Data Science": (
        "data scince", "data sceince", "data scienc", "data scientce",
        "data sciene", "data-science",
    ),
    "Data Analytics": (
        "data analitics", "data analyitcs", "data anaytics", "data analtyics",
        "data-analytics",
    ),
    "Data Mining": ("data minning", "data minig", "data-mining"),
    "Big Data": ("big-data",),
    "Big Data Analytics": ("big data analitics", "big-data analytics"),
    "Cyber Security": (
        "cybersecurity", "cyber-security", "cyber securty", "cyber securiy",
        "cyber secuirty", "cyber secuity", "cyber securtiy",
        "cybersecurty", "cybersecuirty", "cyber secuirity",
    ),
    "Network Security": (
        "network securty", "network secuirty", "network-security",
    ),
    "Information Security": ("information securty", "information-security"),
    "Cloud Computing": (
        "cloud computng", "cloud computting", "cloud compuitng",
        "cloud computig", "cloud-computing",
    ),
    "Edge Computing": ("edge computng", "edge-computing"),
    "Fog Computing": ("fog computng", "fog-computing"),
    "Internet of Things (IoT)": (
        "IoT", "internet of things", "internet-of-things", "internet of thigs",
        "internet of thing", "internet of thigns", "internet of things (IoT)",
        "IoT (internet of things)",
    ),
    "Industrial Internet of Things (IIoT)": (
        "IIoT", "industrial internet of things", "industrial internet of things (IIoT)",
        "IIoT (industrial internet of things)",
    ),
    "Web Development": (
        "web developement", "web develpment", "web devlopment", "web developmet",
        "web-development",
    ),
    "Web Application Development": (
        "web application developement", "web application devlopment",
        "web app development", "web app developement",
    ),
    "Mobile Application Development": (
        "mobile application developement", "mobile application devlopment",
        "mobile app development", "mobile app developement", "mobile app devlopment",
    ),
    "Mobile Development": ("mobile developement", "mobile devlopment"),
    "Computer Networks": (
        "computer networking", "computer netwroks", "computer netwoks",
        "computer netwroking",
    ),
    "Blockchain": ("block chain", "block-chain", "blockchian", "blokchain", "blockchan"),
    "Software Engineering": (
        "software enginering", "software engneering", "software engineeing",
        "software-engineering",
    ),
    "Software Development": ("software developement", "software devlopment"),
    "Database Management Systems": (
        "DBMS", "database management system", "data base management system",
        "database mangement systems", "database managment system",
        "database management systems (DBMS)", "database management system (DBMS)",
        "DBMS (database management systems)", "DBMS (database management system)",
    ),
    "Database Systems": ("data base systems",),
    "Human-Computer Interaction": (
        "HCI", "human computer interaction", "human computer interation",
        "human-computer interaction (HCI)", "HCI (human-computer interaction)",
        "human computer interaction (HCI)", "HCI (human computer interaction)",
    ),
    "Augmented Reality (AR)": (
        "AR", "augmented reality", "augumented reality", "augmented realty",
        "augmented reality (AR)", "AR (augmented reality)",
    ),
    "Virtual Reality (VR)": (
        "VR", "virtual reality", "virtual realty", "virtal reality",
        "virtual reality (VR)", "VR (virtual reality)",
    ),
    "Mixed Reality (MR)": ("mixed reality", "mixed reality (MR)", "MR (mixed reality)"),
    "Robotics": ("robitics", "robottics"),
    "Robotic Process Automation": ("RPA", "robotic process automattion"),
    "Automation": ("automattion",),
    "Image Processing": (
        "image procesing", "image proccessing", "image processsing", "image-processing",
    ),
    "Digital Image Processing": ("digital image procesing",),
    "Speech Processing": ("speech procesing",),
    "Signal Processing": ("signal procesing",),
    "Bioinformatics": ("bio informatics", "bio-informatics", "bioinformatic"),
    "Health Informatics": ("health informatic", "health-informatics"),
    "Reinforcement Learning": ("reinforcment learning", "reinforcement laerning"),
    "Generative AI": ("GenAI", "Gen AI", "generative artificial intelligence", "generatve ai"),
    "Explainable AI": ("XAI", "explainable artificial intelligence", "explainable ai (XAI)"),
    "Federated Learning": ("federated learing", "federated laerning"),
    "Large Language Models": (
        "LLM", "LLMs", "large language model", "large langauge models",
        "large language models (LLMs)", "large language model (LLM)",
        "LLM (large language model)", "LLMs (large language models)",
    ),
    "High-Performance Computing": ("HPC", "high performance computing"),
    "Quantum Computing": ("quantum computng", "quantam computing"),
    "Embedded Systems": ("embeded systems", "embedded system"),
    "Distributed Systems": ("distibuted systems", "distributed system"),
    "Parallel Computing": ("paralel computing", "parallel computng"),
    "Operating Systems": ("operating system", "operatng systems"),
    "Digital Forensics": ("digital forensic", "digital forenscis"),
    "Game Development": ("game developement", "game devlopment"),
    "UI/UX": ("UI UX", "UI / UX", "UX/UI", "UX / UI"),
}

_alias_map = {}
for canonical, variants in _DOMAIN_ALIASES.items():
    for spelling in (canonical, *variants):
        key = spelling.casefold()
        prev = _alias_map.setdefault(key, canonical)
        if prev != canonical:
            raise ValueError(f"Ambiguous domain alias: {spelling}")

# Longest-first matching prevents expanding the AI portion of Generative AI,
# or doubling a parenthetical abbreviation in an already-standardized name.
_alias_pattern = re.compile(
    r"(?<![\w])(?:" + "|".join(re.escape(alias) for alias in
        sorted(_alias_map, key=lambda alias: (-len(alias), alias))) + r")(?![\w])",
    re.IGNORECASE,
)


def standardize_project_domain(value: str) -> str:
    """Return a consistent free-text domain without guessing unknown terms."""
    if value is None:
        return ""
    cleaned = " ".join(str(value).split())
    cased = standardize_project_title(cleaned)
    return _alias_pattern.sub(lambda match: _alias_map[match.group().casefold()], cased)
