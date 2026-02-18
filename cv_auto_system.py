import ctypes
import re
import stat
import threading
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import keyboard
from ctypes import wintypes
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from docx2pdf import convert
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


CV_CONFIG = {
    "security": {
        "hotkey": "ctrl+alt+s",
        "label": "Security CV",
        "path": Path(r"E:\Resume\3 - Security Professional\S-Auto\S-CV-Shubodaya.docx"),
        "cover_letter_path": Path(r"E:\Resume\3 - Security Professional\S-Auto\S-CoverLetter-Shubodaya.docx"),
        "max_lines": 5,
    },
    "network": {
        "hotkey": "ctrl+alt+n",
        "label": "Network CV",
        "path": Path(r"E:\Resume\2 - Network Professional\N-Auto\N-CV-Shubodaya.docx"),
        "cover_letter_path": Path(r"E:\Resume\2 - Network Professional\N-Auto\N-CoverLetter-Shubodaya.docx"),
        "max_lines": 4,
    },
    "it_support": {
        "hotkey": "ctrl+alt+t",
        "label": "IT Support CV",
        "path": Path(r"E:\Resume\1 - IT Support Professional\T-Auto\T-CV-Shubodaya.docx"),
        "cover_letter_path": Path(r"E:\Resume\1 - IT Support Professional\T-Auto\T-CoverLetter-Shubodaya.docx"),
        "max_lines": 6,
    },
}

BULLET_CHAR = "\u2022"
BULLET_SEPARATOR = f" {BULLET_CHAR} "
PDF_OUTPUT_NAME = "CV-Shubodaya.pdf"
COVER_LETTER_PDF_OUTPUT_NAME = "CoverLetter-Shubodaya.pdf"
# Approximate wrap width for the AREA OF EXPERTISE paragraph in your template.
# This is tuned for Times New Roman 11 with justified alignment in your CV layout.
EXPERTISE_LINE_CHAR_LIMIT = 75
URL_CAPTURE_SHORTCUTS = ("ctrl+l", "alt+d")
URL_CAPTURE_RETRIES = 7
URL_CAPTURE_INITIAL_DELAY = 0.12
ABOUT_JOB_MIN_CHARS = 80
WINDOW_CLASS_CHROMIUM = "chrome_widgetwin_1"
ERROR_ALREADY_EXISTS = 183
SINGLE_INSTANCE_MUTEX_NAME = "Global\\CVAutoSystemShubodaya"
SINGLE_INSTANCE_MUTEX_HANDLE = None

ABOUT_JOB_START_HEADINGS = {
    "about the job",
    "about this job",
}

ABOUT_JOB_STOP_HEADINGS = {
    "seniority level",
    "employment type",
    "job function",
    "industries",
    "benefits",
    "pay range",
    "base pay range",
    "workplace type",
    "experience level",
    "skills",
    "locations",
    "company size",
}

ABOUT_JOB_STOP_PATTERNS = [
    re.compile(r"^people also viewed", re.IGNORECASE),
    re.compile(r"^meet the hiring", re.IGNORECASE),
    re.compile(r"^get notified", re.IGNORECASE),
    re.compile(r"^show more$", re.IGNORECASE),
    re.compile(r"^show less$", re.IGNORECASE),
    re.compile(r"^similar jobs?$", re.IGNORECASE),
    re.compile(r"^recommended jobs?$", re.IGNORECASE),
    re.compile(r"^promoted by", re.IGNORECASE),
]

PROFILE_KEYWORDS = {
    "security": [
        "Identity and Access Management",
        "Microsoft Entra ID",
        "Role-Based Access Control",
        "Multi-Factor Authentication",
        "Privileged Access Management",
        "Conditional Access",
        "Zero Trust Security",
        "Security Information and Event Management",
        "Security Operations Center",
        "Threat Detection and Response",
        "Incident Response",
        "Vulnerability Management",
        "Endpoint Detection and Response",
        "Firewall Administration",
        "Intrusion Detection and Prevention",
        "Network Segmentation",
        "Data Loss Prevention",
        "Encryption and PKI",
        "Cloud Security",
        "AWS Security",
        "Azure Security",
        "Security Compliance",
        "ISO 27001",
        "NIST Framework",
        "Risk Assessment",
    ],
    "network": [
        "Network Architecture",
        "LAN/WAN Management",
        "TCP/IP",
        "Routing and Switching",
        "BGP",
        "OSPF",
        "VLAN",
        "VPN",
        "SD-WAN",
        "Cisco IOS",
        "Fortinet",
        "Palo Alto Networks",
        "Firewall Administration",
        "Network Security",
        "Wireless Networking",
        "Wi-Fi Troubleshooting",
        "DNS and DHCP",
        "Load Balancing",
        "Network Monitoring",
        "Packet Analysis",
        "Capacity Planning",
        "High Availability",
        "Disaster Recovery",
        "Infrastructure Optimization",
    ],
    "it_support": [
        "IT Service Desk",
        "Desktop Support",
        "Technical Troubleshooting",
        "Windows Administration",
        "Microsoft 365",
        "Active Directory",
        "Entra ID",
        "User Provisioning",
        "Password and Access Management",
        "Endpoint Management",
        "Intune",
        "Ticketing Systems",
        "Remote Support",
        "Hardware and Software Installation",
        "Patch Management",
        "Incident Management",
        "Root Cause Analysis",
        "Knowledge Base Documentation",
        "Customer Support",
        "SLA Management",
        "Device Imaging and Deployment",
        "Antivirus and Endpoint Security",
        "Printer and Peripheral Support",
        "Network Connectivity Troubleshooting",
    ],
}

COMMON_KEYWORDS = [
    "AWS",
    "Azure",
    "Microsoft 365",
    "Linux",
    "Windows Server",
    "PowerShell",
    "Python",
    "Splunk",
    "SIEM",
    "SOAR",
    "EDR",
    "SOC",
    "IAM",
    "MFA",
    "RBAC",
    "PKI",
    "IDS/IPS",
    "VPN",
    "Cisco",
    "Fortinet",
    "Palo Alto",
    "ServiceNow",
    "Jira",
]

ACRONYM_EXCLUSIONS = {
    "THE",
    "AND",
    "FOR",
    "WITH",
    "THIS",
    "THAT",
    "ROLE",
    "TEAM",
    "YOUR",
    "OUR",
    "JOB",
    "FULL",
    "TIME",
    "ID",
    "IT",
}

GENERIC_KEYWORD_EXCLUSIONS = {
    "problem solving",
    "problem-solving",
    "communication skills",
    "good communication",
    "strong communication",
    "attention to detail",
    "team collaboration",
    "customer service",
    "time management",
    "documentation",
}

GENERIC_SINGLE_WORD_EXCLUSIONS = {
    "experience",
    "knowledge",
    "skills",
    "skill",
    "ability",
    "role",
    "team",
    "environment",
    "tools",
    "system",
    "systems",
    "responsibilities",
    "requirements",
    "communication",
    "job",
    "jobs",
}

ACTION_VERB_STARTS = {
    "manage",
    "provide",
    "support",
    "troubleshoot",
    "maintain",
    "perform",
    "assist",
    "monitor",
    "install",
    "configure",
    "ensure",
    "develop",
    "implement",
    "collaborate",
    "work",
    "handle",
    "resolve",
}

PHRASE_EDGE_STOPWORDS = {
    "and",
    "or",
    "of",
    "in",
    "on",
    "with",
    "for",
    "to",
    "the",
    "a",
    "an",
    "role",
    "roles",
    "position",
}

PHRASE_NOISE_WORDS = {
    "role",
    "roles",
    "position",
    "focusing",
    "focus",
    "responsible",
    "responsibilities",
    "required",
    "preferred",
    "must",
    "should",
    "ability",
}

PHRASE_CONNECTOR_WORDS = {
    "and",
    "or",
    "with",
    "for",
    "to",
    "on",
    "in",
}

ROLE_SINGLE_WORD_EXCLUSIONS = {
    "engineer",
    "administrator",
    "manager",
    "analyst",
    "specialist",
    "technician",
    "consultant",
    "officer",
}

JOB_BOARD_NOISE_WORDS = {
    "job",
    "jobs",
    "vacancy",
    "vacancies",
}

JOB_BOARD_NOISE_PATTERNS = [
    re.compile(r"\bsimilar jobs?\b", re.IGNORECASE),
    re.compile(r"\brecommended jobs?\b", re.IGNORECASE),
    re.compile(r"\bmore jobs?\b", re.IGNORECASE),
    re.compile(r"\bjobs? you may like\b", re.IGNORECASE),
]

SECTION_HEADINGS = {
    "AREA OF EXPERTISE",
    "SUMMARY",
    "PROFILE",
    "PROFESSIONAL SUMMARY",
    "WORK EXPERIENCE",
    "PROFESSIONAL EXPERIENCE",
    "EXPERIENCE",
    "EMPLOYMENT HISTORY",
    "SKILLS",
    "EDUCATION",
    "CERTIFICATIONS",
    "PROJECTS",
    "ACHIEVEMENTS",
    "TECHNICAL SKILLS",
}

RUN_LOCK = threading.Lock()

PROFILE_TITLE_HINTS = {
    "security": {
        "security",
        "cyber",
        "soc",
        "siem",
        "iam",
        "threat",
        "incident response",
        "vulnerability",
        "grc",
        "iso 27001",
        "nist",
    },
    "network": {
        "network",
        "routing",
        "switching",
        "wan",
        "lan",
        "tcp/ip",
        "bgp",
        "ospf",
        "firewall",
    },
    "it_support": {
        "it support",
        "service desk",
        "help desk",
        "desktop support",
        "technical support",
        "troubleshooting",
        "ticket",
        "incident",
    },
}

PROFILE_TITLE_PATTERNS = {
    "security": [
        re.compile(
            r"\b(?:Cyber|Information|IT)?\s*Security\s+"
            r"(?:Engineer|Analyst|Specialist|Administrator|Consultant|Officer|Manager)\b",
            re.IGNORECASE,
        ),
        re.compile(r"\bSOC\s+Analyst\b", re.IGNORECASE),
        re.compile(r"\bIncident\s+Response\s+Analyst\b", re.IGNORECASE),
    ],
    "network": [
        re.compile(
            r"\bNetwork\s+(?:Engineer|Administrator|Analyst|Specialist|Technician|Consultant)\b",
            re.IGNORECASE,
        ),
        re.compile(r"\bNOC\s+Engineer\b", re.IGNORECASE),
    ],
    "it_support": [
        re.compile(
            r"\b(?:IT|Technical|Desktop|Service Desk|Help Desk)\s+"
            r"(?:Support|Engineer|Specialist|Technician|Analyst|Administrator)\b",
            re.IGNORECASE,
        ),
        re.compile(r"\bIT\s+Systems\s+Administrator\b", re.IGNORECASE),
    ],
}


def now_stamp() -> str:
    return time.strftime("%Y-%m-%d %H:%M:%S")


def log(message: str) -> None:
    print(f"[{now_stamp()}] {message}", flush=True)


def normalize_space(value: str) -> str:
    return re.sub(r"\s+", " ", (value or "")).strip()


def normalize_page_text(value: str) -> str:
    if not value:
        return ""
    text = (value or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [normalize_space(line) for line in text.split("\n")]
    lines = [line for line in lines if line]
    return "\n".join(lines)


def extract_about_the_job_text(raw_text: str) -> str:
    page_text = normalize_page_text(raw_text)
    if not page_text:
        return ""

    lines = page_text.split("\n")
    start_index = None
    for idx, line in enumerate(lines):
        marker = line.lower().strip(" :")
        if marker in ABOUT_JOB_START_HEADINGS or marker.startswith("about the job "):
            start_index = idx + 1
            break

    if start_index is None:
        return ""

    section_lines = []
    for line in lines[start_index:]:
        marker = line.lower().strip(" :")
        if marker in ABOUT_JOB_STOP_HEADINGS:
            break
        if any(pattern.search(marker) for pattern in ABOUT_JOB_STOP_PATTERNS):
            break
        section_lines.append(line)

    section = "\n".join(section_lines).strip()
    if len(normalize_space(section)) < ABOUT_JOB_MIN_CHARS:
        return ""
    return section


def normalize_for_match(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", normalize_space(value).lower()).strip()


def clean_candidate_phrase(raw_value: str) -> str:
    value = normalize_space(raw_value)
    if not value:
        return ""
    tokens = [token for token in re.findall(r"[A-Za-z0-9+/#.-]+", value) if token]
    if not tokens:
        return ""
    while tokens and normalize_for_match(tokens[0]) in PHRASE_EDGE_STOPWORDS:
        tokens.pop(0)
    while tokens and normalize_for_match(tokens[-1]) in PHRASE_EDGE_STOPWORDS:
        tokens.pop()
    return normalize_space(" ".join(tokens))


def dedupe_preserve_order(items):
    seen = set()
    output = []
    for item in items:
        if not item:
            continue
        key = item.lower()
        if key in seen:
            continue
        seen.add(key)
        output.append(item)
    return output


def sanitize_keyword(keyword: str) -> str:
    text = normalize_space(keyword)
    text = text.replace(BULLET_SEPARATOR, " ")
    text = text.replace(BULLET_CHAR, " ")
    text = text.replace("â€¢", " ")
    text = normalize_space(text.strip(".,;:- "))
    if not text:
        return ""
    if len(text.split()) > 6:
        return ""
    return format_keyword_case(text)


def format_keyword_case(value: str) -> str:
    words = normalize_space(value).split()
    output = []
    for word in words:
        normalized = normalize_for_match(word)
        if not normalized:
            continue
        if normalized in ALLOWED_UPPER_ACRONYMS:
            output.append(word.upper())
            continue
        if word.upper() == word and any(char.isalpha() for char in word):
            output.append(word.upper())
            continue
        output.append(word[:1].upper() + word[1:].lower())
    return normalize_space(" ".join(output))


def keyword_dedupe_key(keyword: str) -> str:
    # Normalize punctuation/spacing so near-identical terms are treated as duplicates.
    return normalize_for_match(keyword)


def phrase_in_normalized_text(phrase: str, normalized_text: str) -> bool:
    normalized_phrase = normalize_for_match(phrase)
    if not normalized_phrase:
        return False
    haystack = f" {normalized_text} "
    needle = f" {normalized_phrase} "
    return needle in haystack


def extract_acronyms(text: str):
    acronyms = []
    for token in re.findall(r"\b[A-Z][A-Z0-9/+-]{1,14}\b", text or ""):
        clean = token.strip(".,;:()[]{}")
        if clean in ACRONYM_EXCLUSIONS:
            continue
        if clean.isdigit():
            continue
        acronyms.append(clean)
    return dedupe_preserve_order(acronyms)


def strip_requirement_prefix(text: str) -> str:
    value = normalize_space(text)
    if not value:
        return ""
    value = re.sub(
        r"^(?:requirements?|responsibilities|skills?|qualifications?)\s*[:\-]\s*",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = re.sub(
        r"^(?:experience|knowledge|proficiency|expertise|familiarity|ability|understanding|"
        r"hands[- ]on(?: experience)?|working knowledge|strong(?: understanding)?|good understanding)\s+"
        r"(?:in|with|of|to)?\s*",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = re.sub(r"^(?:must have|should have|required)\s*[:\-]?\s*", "", value, flags=re.IGNORECASE)
    value = re.sub(r"^(?:and|or)\s+", "", value, flags=re.IGNORECASE)
    return normalize_space(value.strip(":-,; "))


def split_candidate_parts(text: str):
    value = normalize_space(text)
    if not value:
        return []

    parts = [value]
    split_patterns = [r",", r";", r"\|", r"\u2022", r"•", r":", r"\.", r"\s/\s", r"\s+or\s+"]
    for pattern in split_patterns:
        next_parts = []
        for part in parts:
            next_parts.extend([normalize_space(piece) for piece in re.split(pattern, part, flags=re.IGNORECASE)])
        parts = [piece for piece in next_parts if piece]

    output = []
    for part in parts:
        cleaned = strip_requirement_prefix(part)
        if not cleaned:
            continue
        if len(cleaned.split()) > 6 and re.search(r"\band\b", cleaned, flags=re.IGNORECASE):
            and_parts = [normalize_space(piece) for piece in re.split(r"\band\b", cleaned, flags=re.IGNORECASE)]
            and_parts = [piece for piece in and_parts if piece]
            if len(and_parts) > 1:
                output.extend(and_parts)
                continue
        output.append(cleaned)
    return output


def build_allowed_single_word_keywords():
    allowed = set()
    for phrase in (
        PROFILE_KEYWORDS["security"]
        + PROFILE_KEYWORDS["network"]
        + PROFILE_KEYWORDS["it_support"]
        + COMMON_KEYWORDS
    ):
        normalized = normalize_for_match(phrase)
        if len(normalized.split()) == 1 and normalized:
            allowed.add(normalized)

    allowed.update(
        {
            "windows",
            "linux",
            "azure",
            "aws",
            "python",
            "powershell",
            "splunk",
            "servicenow",
            "jira",
            "fortinet",
            "cisco",
            "intune",
            "lan",
            "wan",
            "vpn",
            "dns",
            "dhcp",
            "tcp",
            "ip",
            "vlan",
            "bgp",
            "ospf",
            "siem",
            "soar",
            "edr",
            "soc",
            "iam",
            "mfa",
            "rbac",
            "pki",
            "firewall",
            "routers",
            "switches",
            "security",
            "cyber",
            "network",
        }
    )

    for hint_values in PROFILE_TITLE_HINTS.values():
        for hint in hint_values:
            for token in normalize_for_match(hint).split():
                if len(token) >= 3 and token not in GENERIC_SINGLE_WORD_EXCLUSIONS:
                    allowed.add(token)
    return allowed


ALLOWED_SINGLE_WORD_KEYWORDS = build_allowed_single_word_keywords()


def build_allowed_upper_acronyms():
    allowed = set()
    for phrase in PROFILE_KEYWORDS["security"] + PROFILE_KEYWORDS["network"] + PROFILE_KEYWORDS["it_support"] + COMMON_KEYWORDS:
        for token in re.findall(r"\b[A-Z][A-Z0-9/+.-]{1,10}\b", phrase):
            normalized = normalize_for_match(token)
            if not normalized:
                continue
            if len(normalized) < 3 and normalized not in {"ad", "ip"}:
                continue
            if normalized in {"it", "id"}:
                continue
            allowed.add(normalized)

    allowed.update(
        {
            "ad",
            "siem",
            "soar",
            "edr",
            "soc",
            "iam",
            "mfa",
            "rbac",
            "pki",
            "vpn",
            "dns",
            "dhcp",
            "bgp",
            "ospf",
            "vlan",
            "tcp",
            "ip",
            "ids",
            "ips",
            "aws",
            "azure",
        }
    )
    return allowed


ALLOWED_UPPER_ACRONYMS = build_allowed_upper_acronyms()

ALWAYS_KEEP_SINGLE_WORDS = {
    "siem",
    "soar",
    "edr",
    "soc",
    "iam",
    "mfa",
    "rbac",
    "pki",
    "vpn",
    "dns",
    "dhcp",
    "bgp",
    "ospf",
    "vlan",
    "tcp",
    "ip",
    "aws",
    "azure",
    "linux",
    "windows",
    "splunk",
    "intune",
    "servicenow",
    "jira",
}


def is_redundant_single_word(single_key: str, existing_keywords) -> bool:
    if single_key in ALWAYS_KEEP_SINGLE_WORDS:
        return False
    for existing in existing_keywords:
        existing_key = keyword_dedupe_key(existing)
        parts = existing_key.split()
        if len(parts) > 1 and single_key in parts:
            return True
    return False


def build_jd_anchor_words():
    anchors = set(ALLOWED_SINGLE_WORD_KEYWORDS)
    for phrase in (
        PROFILE_KEYWORDS["security"]
        + PROFILE_KEYWORDS["network"]
        + PROFILE_KEYWORDS["it_support"]
        + COMMON_KEYWORDS
    ):
        normalized = normalize_for_match(phrase)
        for word in normalized.split():
            if len(word) >= 3 and word not in GENERIC_SINGLE_WORD_EXCLUSIONS:
                anchors.add(word)
    return anchors


JD_ANCHOR_WORDS = build_jd_anchor_words()

JD_REQUIREMENT_PATTERNS = [
    re.compile(
        r"(?:experience|knowledge|proficiency|expertise|familiarity|skills?|understanding)\s+"
        r"(?:in|with|of)\s+([^.:\n;]+)",
        re.IGNORECASE,
    ),
    re.compile(r"(?:hands[- ]on(?: experience)?|working knowledge)\s+(?:in|with|of)\s+([^.:\n;]+)", re.IGNORECASE),
    re.compile(r"(?:must have|should have|required)\s*[:\-]?\s*([^.:\n;]+)", re.IGNORECASE),
]


def extract_additional_jd_tokens(job_description: str):
    tokens = []
    for match in re.finditer(r"\b[A-Za-z][A-Za-z0-9+/#.-]{1,24}\b", job_description or ""):
        token = match.group(0).strip(".,;:()[]{}")
        if not token:
            continue
        normalized = normalize_for_match(token)
        if not normalized or " " in normalized:
            continue
        if normalized in GENERIC_SINGLE_WORD_EXCLUSIONS:
            continue
        if normalized in JOB_BOARD_NOISE_WORDS:
            continue
        if normalized in ROLE_SINGLE_WORD_EXCLUSIONS:
            continue
        if len(normalized) < 3 and token.upper() != token:
            continue
        if token.isupper():
            if normalized not in ALLOWED_UPPER_ACRONYMS:
                continue
            tokens.append(token)
            continue
        if normalized in ALLOWED_SINGLE_WORD_KEYWORDS:
            tokens.append(token)
    return dedupe_preserve_order(tokens)


def extract_job_description_keywords(job_description: str, profile_key: str):
    normalized_jd = normalize_for_match(job_description)
    if not normalized_jd:
        return []

    keywords = []
    seen = set()

    def add_candidate(raw_keyword: str):
        keyword = sanitize_keyword(clean_candidate_phrase(raw_keyword))
        if not keyword:
            return
        key = keyword_dedupe_key(keyword)
        if not key or key in seen:
            return
        if key in GENERIC_KEYWORD_EXCLUSIONS:
            return
        key_parts = key.split()
        if key_parts and key_parts[0] in ACTION_VERB_STARTS:
            return
        if any(part in JOB_BOARD_NOISE_WORDS for part in key_parts):
            return
        if len(key_parts) > 1:
            if any(part in PHRASE_NOISE_WORDS for part in key_parts):
                return
            if any(part in PHRASE_CONNECTOR_WORDS for part in key_parts):
                return
            has_anchor = any(
                part in JD_ANCHOR_WORDS or part.isdigit() or re.search(r"[0-9]", part)
                for part in key_parts
            )
            if not has_anchor:
                return
        if len(key_parts) == 1:
            if key in GENERIC_SINGLE_WORD_EXCLUSIONS:
                return
            if key in ROLE_SINGLE_WORD_EXCLUSIONS:
                return
            if is_redundant_single_word(key, keywords):
                return
            raw_lower = normalize_for_match(keyword)
            if keyword.upper() == keyword and raw_lower not in ALLOWED_UPPER_ACRONYMS:
                return
            if (
                raw_lower not in ALLOWED_SINGLE_WORD_KEYWORDS
                and keyword.upper() != keyword
                and not re.search(r"[0-9/+.#-]", keyword)
            ):
                return
            for existing in keywords:
                existing_key = keyword_dedupe_key(existing)
                if len(key) <= 3 and existing_key != key and f" {key} " in f" {existing_key} ":
                    return
        if not phrase_in_normalized_text(keyword, normalized_jd):
            return
        seen.add(key)
        keywords.append(keyword)

    for phrase in PROFILE_KEYWORDS.get(profile_key, []):
        add_candidate(phrase)
    for phrase in COMMON_KEYWORDS:
        add_candidate(phrase)

    raw_description = (job_description or "").replace(BULLET_CHAR, "\n").replace("•", "\n")
    for raw_line in re.split(r"[\r\n]+", raw_description):
        line = normalize_space(re.sub(r"^[\-\*\u2022]+\s*", "", raw_line))
        if not line:
            continue
        if any(pattern.search(line) for pattern in JOB_BOARD_NOISE_PATTERNS):
            continue
        if re.search(r"\bjobs?\b", line, flags=re.IGNORECASE):
            continue
        stripped_line = strip_requirement_prefix(line)
        if not stripped_line:
            continue

        for pattern in JD_REQUIREMENT_PATTERNS:
            for match in pattern.finditer(stripped_line):
                clause = normalize_space(match.group(1))
                for part in split_candidate_parts(clause):
                    add_candidate(part)

        for part in split_candidate_parts(stripped_line):
            add_candidate(part)

    for acronym in extract_acronyms(job_description):
        add_candidate(acronym)
    for token in extract_additional_jd_tokens(job_description):
        add_candidate(token)

    return keywords


def collect_expertise_terms(keywords, max_terms: int = 80):
    selected = []
    seen = set()
    for raw_keyword in keywords:
        keyword = sanitize_keyword(raw_keyword)
        if not keyword:
            continue
        if len(keyword) > 52:
            continue
        key = keyword_dedupe_key(keyword)
        if key in seen:
            continue
        seen.add(key)
        selected.append(keyword)
        if len(selected) >= max_terms:
            return selected
    return selected


def build_expertise_text(
    keywords,
    exact_lines: int,
    job_title: str = "",
    job_description: str = "",
    profile_key: str = "",
):
    terms = collect_expertise_terms(keywords, max_terms=240)
    if len(terms) < exact_lines:
        raise RuntimeError(
            f"Unable to generate exact expertise line count ({exact_lines}). "
            f"Only generated {len(terms)} unique terms."
        )

    max_chars = exact_lines * EXPERTISE_LINE_CHAR_LIMIT
    min_chars = ((exact_lines - 1) * EXPERTISE_LINE_CHAR_LIMIT) + 1
    def projected_length(candidate_terms):
        if not candidate_terms:
            return 0
        return len(f"{BULLET_CHAR} " + BULLET_SEPARATOR.join(candidate_terms))

    def select_terms(candidate_terms):
        remaining_terms = list(candidate_terms)
        selected_terms = []

        while True:
            current_length = projected_length(selected_terms)
            if current_length >= min_chars:
                break

            chosen_index = None
            for index, term in enumerate(remaining_terms):
                candidate_sequence = selected_terms + [term]
                if projected_length(candidate_sequence) <= max_chars:
                    chosen_index = index
                    break

            if chosen_index is None:
                break
            selected_terms.append(remaining_terms.pop(chosen_index))

        while remaining_terms:
            room = max_chars - projected_length(selected_terms)
            if room <= 0:
                break

            best_index = None
            best_gain = 0
            for index, term in enumerate(remaining_terms):
                candidate_sequence = selected_terms + [term]
                gain = projected_length(candidate_sequence) - projected_length(selected_terms)
                if gain <= room and gain > best_gain:
                    best_gain = gain
                    best_index = index

            if best_index is None:
                break
            selected_terms.append(remaining_terms.pop(best_index))

        return selected_terms, projected_length(selected_terms)

    selected_terms, current_length = select_terms(terms)
    if current_length < min_chars:
        seen_keys = {keyword_dedupe_key(term) for term in terms}
        additional_terms = []

        def add_additional(raw_keyword: str):
            cleaned = sanitize_keyword(clean_candidate_phrase(raw_keyword))
            if not cleaned:
                return
            key = keyword_dedupe_key(cleaned)
            if not key or key in seen_keys:
                return
            seen_keys.add(key)
            additional_terms.append(cleaned)

        combined_source = normalize_space(f"{job_description}\n{job_title}")
        if combined_source:
            expanded = expand_keywords_from_jd(
                combined_source,
                terms,
                target_count=max(len(terms) + 120, exact_lines * 40),
            )
            for term in collect_expertise_terms(expanded, max_terms=320):
                add_additional(term)

        if job_description and profile_key:
            for term in collect_expertise_terms(
                extract_job_description_keywords(job_description, profile_key),
                max_terms=240,
            ):
                add_additional(term)

        for term in title_only_fallback_keywords(job_title):
            add_additional(term)
        for term in title_force_fill_keywords(job_title):
            add_additional(term)

        if additional_terms:
            selected_terms, current_length = select_terms(terms + additional_terms)

    if current_length < min_chars:
        raise RuntimeError(
            f"Unable to generate expertise text to fill {exact_lines} visual lines "
            f"without manual line breaks. Generated length {current_length}, required at least {min_chars}."
        )

    expertise_text = f"{BULLET_CHAR} " + BULLET_SEPARATOR.join(selected_terms)
    estimated_lines = (len(expertise_text) + EXPERTISE_LINE_CHAR_LIMIT - 1) // EXPERTISE_LINE_CHAR_LIMIT
    if estimated_lines != exact_lines:
        raise RuntimeError(
            f"Unable to keep expertise in one paragraph at exact line target {exact_lines}. "
            f"Estimated wrapped lines: {estimated_lines}."
        )
    return expertise_text, estimated_lines

def expand_keywords_from_jd(job_description: str, base_keywords, target_count: int):
    normalized_jd = normalize_for_match(job_description)
    expanded = []
    seen = set()

    def try_add(raw_keyword: str, allow_single_word: bool = False):
        keyword = sanitize_keyword(clean_candidate_phrase(raw_keyword))
        if not keyword:
            return
        key = keyword_dedupe_key(keyword)
        if not key or key in seen:
            return
        key_parts = key.split()
        if not key_parts:
            return
        if key_parts[0] in ACTION_VERB_STARTS:
            return
        if key in GENERIC_KEYWORD_EXCLUSIONS:
            return
        if any(part in JOB_BOARD_NOISE_WORDS for part in key_parts):
            return
        if len(key_parts) > 1:
            if any(part in PHRASE_NOISE_WORDS for part in key_parts):
                return
            if any(part in PHRASE_CONNECTOR_WORDS for part in key_parts):
                return
            has_anchor = any(
                part in JD_ANCHOR_WORDS or part.isdigit() or re.search(r"[0-9]", part)
                for part in key_parts
            )
            if not has_anchor:
                return
        if len(key_parts) == 1:
            if key in GENERIC_SINGLE_WORD_EXCLUSIONS:
                return
            if key in ROLE_SINGLE_WORD_EXCLUSIONS:
                return
            if is_redundant_single_word(key, expanded):
                return
            if keyword.upper() == keyword and key not in ALLOWED_UPPER_ACRONYMS:
                return
            if (
                key not in ALLOWED_SINGLE_WORD_KEYWORDS
                and keyword.upper() != keyword
                and not re.search(r"[0-9/+.#-]", keyword)
            ):
                return
            for existing in expanded:
                existing_key = keyword_dedupe_key(existing)
                if len(key) <= 3 and existing_key != key and f" {key} " in f" {existing_key} ":
                    return
        if not phrase_in_normalized_text(keyword, normalized_jd):
            return
        seen.add(key)
        expanded.append(keyword)

    for keyword in base_keywords:
        try_add(keyword, allow_single_word=True)
        if len(expanded) >= target_count:
            return expanded

    for keyword in list(expanded):
        tokens = [normalize_space(part) for part in re.findall(r"[A-Za-z0-9+/#.-]+", keyword)]
        tokens = [token for token in tokens if token]
        for ngram_size in (3, 2):
            if len(tokens) >= ngram_size:
                for start in range(0, len(tokens) - ngram_size + 1):
                    try_add(" ".join(tokens[start : start + ngram_size]))
                    if len(expanded) >= target_count:
                        return expanded
        for token in tokens:
            try_add(token, allow_single_word=True)
            if len(expanded) >= target_count:
                return expanded

    raw_description = (job_description or "").replace(BULLET_CHAR, "\n").replace("•", "\n")
    for raw_line in re.split(r"[\r\n]+", raw_description):
        line = normalize_space(re.sub(r"^[\-\*\u2022]+\s*", "", raw_line))
        if not line:
            continue
        if any(pattern.search(line) for pattern in JOB_BOARD_NOISE_PATTERNS):
            continue
        if re.search(r"\bjobs?\b", line, flags=re.IGNORECASE):
            continue
        stripped_line = strip_requirement_prefix(line)
        if not stripped_line:
            continue
        parts = split_candidate_parts(stripped_line)
        for part in parts:
            try_add(part)
            if len(expanded) >= target_count:
                return expanded

            tokens = [normalize_space(token) for token in re.findall(r"[A-Za-z0-9+/#.-]+", part)]
            tokens = [token for token in tokens if token]
            for ngram_size in (3, 2):
                if len(tokens) >= ngram_size:
                    for start in range(0, len(tokens) - ngram_size + 1):
                        try_add(" ".join(tokens[start : start + ngram_size]))
                        if len(expanded) >= target_count:
                            return expanded
            for token in tokens:
                try_add(token, allow_single_word=True)
                if len(expanded) >= target_count:
                    return expanded

    for token in extract_additional_jd_tokens(job_description):
        try_add(token, allow_single_word=True)
        if len(expanded) >= target_count:
            return expanded

    return expanded


def title_only_fallback_keywords(job_title: str):
    fallback = []
    seen = set()

    def add(raw_value: str):
        cleaned = sanitize_keyword(clean_candidate_phrase(raw_value))
        if not cleaned:
            return
        key = keyword_dedupe_key(cleaned)
        if not key or key in seen:
            return
        key_parts = key.split()
        if any(part in JOB_BOARD_NOISE_WORDS for part in key_parts):
            return
        if len(key_parts) == 1 and key in ROLE_SINGLE_WORD_EXCLUSIONS:
            return
        if len(key_parts) == 1:
            if key in GENERIC_SINGLE_WORD_EXCLUSIONS:
                return
            if cleaned.upper() == cleaned:
                if key not in ALLOWED_UPPER_ACRONYMS:
                    return
            elif key not in ALLOWED_SINGLE_WORD_KEYWORDS:
                return
        seen.add(key)
        fallback.append(cleaned)

    for part in split_candidate_parts(job_title):
        add(part)
        tokens = [normalize_space(t) for t in re.findall(r"[A-Za-z0-9+/#.-]+", part)]
        tokens = [t for t in tokens if t]
        for ngram_size in (3, 2):
            if len(tokens) >= ngram_size:
                for start in range(0, len(tokens) - ngram_size + 1):
                    add(" ".join(tokens[start : start + ngram_size]))
        for token in tokens:
            # Title-only fallback can keep meaningful single technical words.
            if keyword_dedupe_key(token) in ALLOWED_SINGLE_WORD_KEYWORDS:
                add(token)

    return fallback


def title_force_fill_keywords(job_title: str):
    tokens = [normalize_space(t) for t in re.findall(r"[A-Za-z0-9+/#.-]+", normalize_space(job_title))]
    tokens = [t for t in tokens if t]
    if not tokens:
        return []

    candidates = []
    seen = set()

    def add(raw_value: str):
        cleaned = sanitize_keyword(clean_candidate_phrase(raw_value))
        if not cleaned:
            return
        key = keyword_dedupe_key(cleaned)
        if not key or key in seen:
            return
        seen.add(key)
        candidates.append(cleaned)

    add(" ".join(tokens))

    for ngram_size in (3, 2):
        if len(tokens) >= ngram_size:
            for start in range(0, len(tokens) - ngram_size + 1):
                add(" ".join(tokens[start : start + ngram_size]))

    for token in tokens:
        add(token)

    variants = {
        "engineer": "engineering",
        "administrator": "administration",
        "manager": "management",
        "analyst": "analysis",
        "specialist": "specialization",
    }
    for token in tokens:
        normalized = keyword_dedupe_key(token)
        if normalized in variants:
            variant = variants[normalized]
            add(f"{tokens[0]} {variant}")

    return candidates


def generate_expertise_keywords(
    job_title: str,
    job_description: str,
    resume_text: str,
    profile_key: str,
    minimum_keywords: int,
):
    jd_keywords = extract_job_description_keywords(job_description, profile_key)
    if not jd_keywords:
        log(
            "Strict JD keyword extraction found no matches; "
            "applying fallback extraction from job title and JD raw tokens."
        )
        fallback_keywords = []
        fallback_seen = set()

        for item in title_only_fallback_keywords(job_title):
            key = keyword_dedupe_key(item)
            if key and key not in fallback_seen:
                fallback_seen.add(key)
                fallback_keywords.append(item)

        for token in extract_additional_jd_tokens(job_description):
            cleaned = sanitize_keyword(clean_candidate_phrase(token))
            key = keyword_dedupe_key(cleaned)
            if cleaned and key and key not in fallback_seen:
                fallback_seen.add(key)
                fallback_keywords.append(cleaned)

        jd_keywords = fallback_keywords

    if not jd_keywords:
        raise RuntimeError("Could not extract ATS keywords from the job page content.")

    resume_normalized = normalize_for_match(resume_text)
    matched_to_resume = []
    unmatched = []
    for keyword in jd_keywords:
        if phrase_in_normalized_text(keyword, resume_normalized):
            matched_to_resume.append(keyword)
        else:
            unmatched.append(keyword)

    # Keep all keywords JD-derived; just prioritize resume-aligned items first for ATS relevance.
    ordered_keywords = matched_to_resume + unmatched
    known_keys = {keyword_dedupe_key(item) for item in ordered_keywords}
    for title_part in split_candidate_parts(job_title):
        cleaned = sanitize_keyword(clean_candidate_phrase(title_part))
        if not cleaned:
            continue
        key = keyword_dedupe_key(cleaned)
        if key and key not in known_keys:
            known_keys.add(key)
            ordered_keywords.append(cleaned)

    target_keywords = max(minimum_keywords * 3, minimum_keywords)
    combined_source = f"{job_description}\n{job_title}"
    expanded_keywords = expand_keywords_from_jd(combined_source, ordered_keywords, target_keywords)
    if len(expanded_keywords) < minimum_keywords:
        expanded_keywords = expand_keywords_from_jd(combined_source, ordered_keywords, minimum_keywords)
    if len(expanded_keywords) < minimum_keywords:
        expanded_keys = {keyword_dedupe_key(item) for item in expanded_keywords}
        for title_keyword in title_only_fallback_keywords(job_title):
            key = keyword_dedupe_key(title_keyword)
            if key not in expanded_keys:
                expanded_keywords.append(title_keyword)
                expanded_keys.add(key)
            if len(expanded_keywords) >= minimum_keywords:
                break
    if len(expanded_keywords) < minimum_keywords:
        expanded_keys = {keyword_dedupe_key(item) for item in expanded_keywords}
        for title_keyword in title_force_fill_keywords(job_title):
            key = keyword_dedupe_key(title_keyword)
            if key not in expanded_keys:
                expanded_keywords.append(title_keyword)
                expanded_keys.add(key)
            if len(expanded_keywords) >= minimum_keywords:
                break
    if len(expanded_keywords) < minimum_keywords:
        raise RuntimeError(
            f"Unable to derive enough ATS keywords from the job description. "
            f"Needed {minimum_keywords}, found {len(expanded_keywords)}."
        )
    return expanded_keywords


def is_section_heading(paragraph) -> bool:
    value = normalize_space(paragraph.text)
    if not value:
        return False
    style_name = normalize_space(getattr(paragraph.style, "name", "")).upper()
    if "HEADING" in style_name:
        return True
    if value.upper() in SECTION_HEADINGS:
        return True
    if BULLET_CHAR in value or "â€¢" in value:
        return False
    letters = re.sub(r"[^A-Za-z]", "", value)
    if len(letters) < 4:
        return False
    return value == value.upper() and len(value.split()) <= 8


def delete_paragraph(paragraph):
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def insert_paragraph_after(paragraph, text: str = "", style=None):
    new_paragraph_element = OxmlElement("w:p")
    paragraph._element.addnext(new_paragraph_element)
    new_paragraph = Paragraph(new_paragraph_element, paragraph._parent)
    if style is not None:
        new_paragraph.style = style
    if text:
        new_paragraph.add_run(text)
    return new_paragraph


def set_run_font(run, size_pt: int, bold: bool = False):
    run.font.name = "Times New Roman"
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "Times New Roman")
    r_fonts.set(qn("w:cs"), "Times New Roman")
    run.font.size = Pt(size_pt)
    run.bold = bold


def format_expertise_paragraph(paragraph):
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = None
    paragraph.paragraph_format.left_indent = None
    paragraph.paragraph_format.right_indent = None


def update_job_title_line(document: Document, job_title: str):
    paragraphs = document.paragraphs
    name_index = None

    for index, paragraph in enumerate(paragraphs):
        if "SHUBODAYA KUMAR" in normalize_space(paragraph.text).upper():
            name_index = index
            break

    if name_index is None:
        raise RuntimeError("Could not locate 'SHUBODAYA KUMAR' in the CV.")

    title_paragraph = None
    for index in range(name_index + 1, len(paragraphs)):
        if normalize_space(paragraphs[index].text):
            title_paragraph = paragraphs[index]
            break

    if title_paragraph is None:
        name_paragraph = paragraphs[name_index]
        title_paragraph = insert_paragraph_after(name_paragraph, style=name_paragraph.style)

    title_paragraph.text = ""
    run = title_paragraph.add_run(normalize_space(job_title))
    set_run_font(run, size_pt=14, bold=True)


def update_area_of_expertise(document: Document, expertise_text: str):
    paragraphs = document.paragraphs
    section_index = None
    for index, paragraph in enumerate(paragraphs):
        if "AREA OF EXPERTISE" in normalize_space(paragraph.text).upper():
            section_index = index
            break

    if section_index is None:
        raise RuntimeError("Could not locate the 'AREA OF EXPERTISE' section.")

    next_section_index = len(paragraphs)
    for index in range(section_index + 1, len(paragraphs)):
        if is_section_heading(paragraphs[index]):
            next_section_index = index
            break

    existing_content = paragraphs[section_index + 1 : next_section_index]
    style = document.styles["Normal"]

    for paragraph in list(existing_content):
        delete_paragraph(paragraph)

    anchor = document.paragraphs[section_index]
    expertise_paragraph = insert_paragraph_after(anchor, "", style=style)
    expertise_paragraph.text = ""
    expertise_run = expertise_paragraph.add_run(expertise_text)
    set_run_font(expertise_run, size_pt=11, bold=False)
    format_expertise_paragraph(expertise_paragraph)


def ordinal_suffix(day_value: int) -> str:
    if 10 <= (day_value % 100) <= 20:
        return "th"
    return {1: "st", 2: "nd", 3: "rd"}.get(day_value % 10, "th")


def format_today_cover_letter_date(now_value=None) -> str:
    today = now_value or datetime.now()
    day_text = f"{today.day}{ordinal_suffix(today.day)}"
    return f"{day_text} {today.strftime('%B %Y')}"


def join_human_list(items):
    values = [normalize_space(item) for item in items if normalize_space(item)]
    if not values:
        return ""
    if len(values) == 1:
        return values[0]
    if len(values) == 2:
        return f"{values[0]} and {values[1]}"
    return f"{', '.join(values[:-1])}, and {values[-1]}"


def select_cover_letter_focus_terms(job_title: str, job_description: str, profile_key: str, max_terms: int = 8):
    seen = set()
    output = []

    def add_term(raw_term: str):
        cleaned = sanitize_keyword(clean_candidate_phrase(raw_term))
        if not cleaned:
            return
        key = keyword_dedupe_key(cleaned)
        if not key or key in seen:
            return
        seen.add(key)
        output.append(cleaned)

    for term in collect_expertise_terms(extract_job_description_keywords(job_description, profile_key), max_terms=120):
        add_term(term)
        if len(output) >= max_terms:
            return output

    for term in title_only_fallback_keywords(job_title):
        add_term(term)
        if len(output) >= max_terms:
            return output

    return output


def resolve_company_address_line(job_location: str, job_description: str) -> str:
    def clean_candidate(value: str) -> str:
        candidate = normalize_space(value)
        if not candidate:
            return ""
        lowered = candidate.lower()
        noise_patterns = [
            r"\bhybrid\b",
            r"\bremote\b",
            r"\bon[- ]?site\b",
            r"\bworking\b",
            r"\bday[s]?\b",
            r"\bweek\b",
            r"\bmonth\b",
            r"\bhour[s]?\b",
            r"\bapplicants?\b",
            r"\bviews?\b",
            r"\bfollowers?\b",
            r"\bsensitive projects?\b",
            r"\bimmediate\b",
            r"\bstart\b",
        ]
        if any(re.search(pattern, lowered) for pattern in noise_patterns):
            return ""
        if any(char in candidate for char in ("*", "/", "|")):
            return ""
        if re.search(r"\d", candidate):
            return ""
        if len(candidate) > 70:
            return ""

        words = candidate.split()
        has_country_hint = bool(
            re.search(
                r"\b(united kingdom|uk|england|scotland|wales|northern ireland)\b",
                lowered,
                re.IGNORECASE,
            )
        )
        if len(words) < 2 and not has_country_hint and "," not in candidate:
            return ""
        return candidate

    location = clean_candidate(job_location)
    if location:
        return location

    description = normalize_page_text(job_description)
    if description:
        location_patterns = [
            re.compile(r"\blocation\s*[:\-]\s*(.+)$", re.IGNORECASE),
            re.compile(r"\bbased in\s+(.+)$", re.IGNORECASE),
            re.compile(r"\bworkplace type\s*[:\-]\s*(.+)$", re.IGNORECASE),
        ]
        for raw_line in description.split("\n"):
            line = normalize_space(raw_line)
            if not line:
                continue
            for pattern in location_patterns:
                match = pattern.search(line)
                if match:
                    candidate = clean_candidate(match.group(1))
                    if candidate:
                        return candidate
            if re.search(r"\b(united kingdom|uk|england|scotland|wales)\b", line, re.IGNORECASE):
                candidate = clean_candidate(line)
                if candidate and len(candidate.split()) <= 8:
                    return candidate

    return ""


def build_cover_letter_body(profile_key: str, job_title: str, company_name: str, job_description: str):
    role_name = normalize_space(job_title) or "this role"
    company = normalize_space(company_name) or "your company"
    focus_terms = select_cover_letter_focus_terms(role_name, job_description, profile_key, max_terms=12)
    core_focus = join_human_list(focus_terms[:4]) or "the priorities in your job description"
    practical_focus = join_human_list(focus_terms[4:8]) or core_focus
    growth_focus = join_human_list(focus_terms[8:12]) or practical_focus

    intro_text = (
        f"When I read the {role_name} opportunity at {company}, it immediately caught my attention. "
        f"The role speaks directly to work I enjoy: {core_focus}, ownership, and practical delivery. "
        "I value roles where expectations are clear, teamwork is respected, and high-quality outcomes are important."
    )
    section_1 = (
        f"This role makes sense for me because it aligns with where I want to grow long term. "
        f"I am motivated by hands-on work in {core_focus}, and that direction matches this opportunity very well. "
        f"I can see that {company} is focused on meaningful delivery, and that is the kind of environment where I do my best work."
    )
    section_2 = (
        "Beyond technical execution, I bring a calm and reliable way of working. "
        "I communicate clearly, collaborate well across teams, and stay focused on outcomes that help the business and users. "
        "I also bring ownership, consistency, and the discipline to follow through until work is completed to a high standard."
    )
    section_3 = (
        "In day-to-day practice, I would first understand your current priorities, constraints, and success metrics. "
        f"Then I would deliver quick wins and steady improvements around {practical_focus}, while keeping documentation and handovers clear. "
        "I would maintain regular communication with stakeholders so progress, risks, and next steps are always visible."
    )
    section_4 = (
        "My learning approach is simple: identify gaps early, learn fast, and apply knowledge in real tasks. "
        f"Learning gaps do not discourage me; they push me to improve, especially in areas such as {growth_focus}. "
        "I believe continuous learning is one of the most practical ways to increase value for the team."
    )
    section_5 = (
        f"I believe I would be a strong addition because I combine ownership, consistency, and a team-first mindset. "
        f"I care about dependable delivery in {core_focus} and building trust over time. "
        "I adapt quickly, support team goals, and stay accountable for both quality and deadlines."
    )
    section_6 = (
        f"Thank you for considering my application for the {role_name} role. "
        f"I would value the chance to discuss how I can support {company} and contribute from day one. "
        "I am available for an interview at your convenience and would welcome the opportunity to speak further."
    )

    return {
        "intro": intro_text,
        "section_1": section_1,
        "section_2": section_2,
        "section_3": section_3,
        "section_4": section_4,
        "section_5": section_5,
        "section_6": section_6,
    }


def find_cover_letter_start_index(document: Document):
    date_regex = re.compile(r"^\d{1,2}(st|nd|rd|th)\s+[A-Za-z]+\s+\d{4}$", re.IGNORECASE)
    hiring_manager_index = None

    for index, paragraph in enumerate(document.paragraphs):
        value = normalize_space(paragraph.text)
        if not value:
            continue
        lower_value = value.lower()
        if date_regex.match(value):
            return index
        if "tell todays date here" in lower_value or "tell today's date here" in lower_value:
            return index
        if lower_value == "hiring manager":
            hiring_manager_index = index

    if hiring_manager_index is not None:
        return hiring_manager_index
    return None


def update_cover_letter_file(
    profile_key: str,
    job_title: str,
    company_name: str,
    job_description: str,
    job_location: str,
    generated_on=None,
):
    config = CV_CONFIG[profile_key]
    cover_path = config["cover_letter_path"]
    if not cover_path.exists():
        raise FileNotFoundError(f"Cover letter file not found: {cover_path}")

    document = Document(str(cover_path))
    start_index = find_cover_letter_start_index(document)
    if start_index is None:
        raise RuntimeError(
            f"Could not locate the date/Hiring Manager section in cover letter template: {cover_path}"
        )

    anchor = document.paragraphs[start_index - 1] if start_index > 0 else None
    content_style = (
        document.paragraphs[start_index].style
        if start_index < len(document.paragraphs)
        else document.styles["Normal"]
    )

    for paragraph in list(document.paragraphs[start_index:]):
        delete_paragraph(paragraph)

    company_line = normalize_space(company_name) or "Company Name"
    address_line = resolve_company_address_line(job_location, job_description)
    body = build_cover_letter_body(
        profile_key=profile_key,
        job_title=job_title,
        company_name=company_line,
        job_description=job_description,
    )

    lines = [
        format_today_cover_letter_date(generated_on),
        "",
        "Hiring Manager",
        company_line,
        "United Kingdom",
        "",
        "Dear Hiring Manager,",
        body["intro"],
        "",
        "1. Why This Company and Role Make Sense for Me",
        body["section_1"],
        "",
        "2. The Value I Bring Beyond Technical Skills",
        body["section_2"],
        "",
        "3. How I Would Approach the Role in Practice",
        body["section_3"],
        "",
        "4. My Approach to Learning and Growth",
        body["section_4"],
        "",
        "5. Why I Would Be a Strong Addition to Your Team",
        body["section_5"],
        "",
        "6. Closing and Next Steps",
        body["section_6"],
        "",
        "Warm regards,",
        "Shubodaya Kumar",
    ]
    if address_line:
        lines.insert(4, address_line)

    heading_set = {
        "1. Why This Company and Role Make Sense for Me",
        "2. The Value I Bring Beyond Technical Skills",
        "3. How I Would Approach the Role in Practice",
        "4. My Approach to Learning and Growth",
        "5. Why I Would Be a Strong Addition to Your Team",
        "6. Closing and Next Steps",
    }
    body_text_set = {
        body["intro"],
        body["section_1"],
        body["section_2"],
        body["section_3"],
        body["section_4"],
        body["section_5"],
        body["section_6"],
    }

    if anchor is None:
        current = document.add_paragraph("", style=content_style)
    else:
        current = anchor

    for line in lines:
        if anchor is None and current.text == "":
            paragraph = current
            anchor = paragraph
        else:
            paragraph = insert_paragraph_after(current, "", style=content_style)
        paragraph.text = ""
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        paragraph.paragraph_format.line_spacing = 1
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if line in body_text_set else WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.add_run(line)
        set_run_font(run, size_pt=11, bold=(line in heading_set))
        current = paragraph

    save_document_with_retry(document, cover_path)
    pdf_path = cover_path.with_name(COVER_LETTER_PDF_OUTPUT_NAME)
    if pdf_path.exists():
        pdf_path.unlink()
    export_pdf(cover_path, pdf_path)
    return cover_path, pdf_path


def prompt_cover_letter_generation(profile_label: str) -> bool:
    prompt = (
        f"[{now_stamp()}] Create cover letter for {profile_label}? "
        "Press 's' to create and export, or 'n' to skip: "
    )
    while True:
        try:
            choice = normalize_space(input(prompt)).lower()
        except EOFError:
            log("No terminal input available. Skipping cover letter generation.")
            return False

        if choice == "s":
            return True
        if choice == "n":
            return False
        log("Invalid input. Press 's' to create cover letter or 'n' to skip.")


def setup_clipboard_api():
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = wintypes.BOOL
    user32.EmptyClipboard.argtypes = []
    user32.EmptyClipboard.restype = wintypes.BOOL
    user32.GetClipboardData.argtypes = [wintypes.UINT]
    user32.GetClipboardData.restype = wintypes.HANDLE
    user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    user32.SetClipboardData.restype = wintypes.HANDLE
    user32.GetForegroundWindow.argtypes = []
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetWindowTextW.restype = ctypes.c_int
    user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetClassNameW.restype = ctypes.c_int

    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalFree.restype = wintypes.HGLOBAL
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalLock.restype = wintypes.LPVOID
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.restype = wintypes.BOOL

    return user32, kernel32


USER32, KERNEL32 = setup_clipboard_api()
CF_UNICODETEXT = 13
GMEM_MOVEABLE = 0x0002


def read_clipboard_text(retries: int = 10, delay_seconds: float = 0.05) -> str:
    for _ in range(retries):
        if not USER32.OpenClipboard(None):
            time.sleep(delay_seconds)
            continue

        try:
            handle = USER32.GetClipboardData(CF_UNICODETEXT)
            if not handle:
                return ""

            pointer = KERNEL32.GlobalLock(handle)
            if not pointer:
                return ""
            try:
                return ctypes.wstring_at(pointer)
            finally:
                KERNEL32.GlobalUnlock(handle)
        finally:
            USER32.CloseClipboard()
    return ""


def write_clipboard_text(value: str, retries: int = 10, delay_seconds: float = 0.05) -> bool:
    text = (value or "") + "\x00"
    text_buffer = ctypes.create_unicode_buffer(text)
    byte_size = ctypes.sizeof(text_buffer)

    for _ in range(retries):
        if not USER32.OpenClipboard(None):
            time.sleep(delay_seconds)
            continue

        memory_handle = None
        try:
            if not USER32.EmptyClipboard():
                continue

            memory_handle = KERNEL32.GlobalAlloc(GMEM_MOVEABLE, byte_size)
            if not memory_handle:
                continue

            pointer = KERNEL32.GlobalLock(memory_handle)
            if not pointer:
                KERNEL32.GlobalFree(memory_handle)
                memory_handle = None
                continue

            try:
                ctypes.memmove(pointer, ctypes.addressof(text_buffer), byte_size)
            finally:
                KERNEL32.GlobalUnlock(memory_handle)

            if not USER32.SetClipboardData(CF_UNICODETEXT, memory_handle):
                KERNEL32.GlobalFree(memory_handle)
                memory_handle = None
                continue

            memory_handle = None
            return True
        finally:
            USER32.CloseClipboard()
            if memory_handle:
                KERNEL32.GlobalFree(memory_handle)
        time.sleep(delay_seconds)

    return False


def wait_for_modifier_release(timeout_seconds: float = 0.8):
    deadline = time.time() + timeout_seconds
    modifier_keys = ("ctrl", "alt", "shift", "windows")

    while time.time() < deadline:
        any_pressed = False
        for key_name in modifier_keys:
            try:
                if keyboard.is_pressed(key_name):
                    any_pressed = True
                    break
            except Exception:
                continue
        if not any_pressed:
            return
        time.sleep(0.02)


def get_active_window_details():
    hwnd = USER32.GetForegroundWindow()
    if not hwnd:
        return "", ""

    title_buffer = ctypes.create_unicode_buffer(512)
    class_buffer = ctypes.create_unicode_buffer(256)
    USER32.GetWindowTextW(hwnd, title_buffer, len(title_buffer))
    USER32.GetClassNameW(hwnd, class_buffer, len(class_buffer))
    return normalize_space(title_buffer.value), normalize_space(class_buffer.value)


def is_supported_browser_window(window_title: str, window_class: str) -> bool:
    normalized_class = normalize_space(window_class).lower()
    if normalized_class == WINDOW_CLASS_CHROMIUM:
        return True
    normalized_title = normalize_space(window_title).lower()
    return ("chrome" in normalized_title) or ("edge" in normalized_title)


def is_valid_http_url(value: str) -> bool:
    parsed = urlparse(normalize_space(value))
    return parsed.scheme in {"http", "https"} and bool(parsed.netloc)


def normalize_job_page_url(url: str) -> str:
    value = normalize_space(url)
    if not is_valid_http_url(value):
        return value

    parsed = urlparse(value)
    host = normalize_space(parsed.netloc).lower()
    path = normalize_space(parsed.path)
    query = parse_qs(parsed.query)

    if "linkedin.com" not in host:
        return value

    direct_match = re.search(r"/jobs/view/(\d+)", path, flags=re.IGNORECASE)
    if direct_match:
        return f"https://www.linkedin.com/jobs/view/{direct_match.group(1)}/"

    current_job_values = query.get("currentJobId", []) + query.get("currentjobid", [])
    for raw_value in current_job_values:
        job_id = re.sub(r"\D+", "", raw_value or "")
        if job_id:
            return f"https://www.linkedin.com/jobs/view/{job_id}/"

    return value


def copy_active_tab_url() -> str:
    window_title, window_class = get_active_window_details()
    if not is_supported_browser_window(window_title, window_class):
        raise RuntimeError(
            "Active window is not Chrome/Edge. "
            f"Window class='{window_class or 'unknown'}', "
            f"window title='{window_title or 'unknown'}'. "
            "Click inside the job tab first, then press the hotkey."
        )

    wait_for_modifier_release()
    previous_clipboard = read_clipboard_text()
    capture_marker = f"__CVAUTO_URL_CAPTURE_{int(time.time() * 1000)}__"
    marker_set = write_clipboard_text(capture_marker)
    last_clipboard = ""

    try:
        for shortcut in URL_CAPTURE_SHORTCUTS:
            for attempt in range(URL_CAPTURE_RETRIES):
                keyboard.press_and_release(shortcut)
                time.sleep(0.05)
                keyboard.press_and_release("ctrl+c")
                time.sleep(URL_CAPTURE_INITIAL_DELAY + (attempt * 0.05))

                candidate = normalize_space(read_clipboard_text())
                if candidate and candidate != capture_marker:
                    last_clipboard = candidate
                if candidate != capture_marker and is_valid_http_url(candidate):
                    return candidate
    finally:
        if marker_set:
            write_clipboard_text(previous_clipboard)

    clip_preview = normalize_space(last_clipboard)
    if len(clip_preview) > 160:
        clip_preview = clip_preview[:157] + "..."

    raise RuntimeError(
        "Unable to read a valid URL from active tab. "
        f"Window class='{window_class or 'unknown'}', "
        f"window title='{window_title or 'unknown'}', "
        f"clipboard sample='{clip_preview or 'empty'}'. "
        "Keep a Chrome/Edge job tab focused and press the hotkey while that tab is active."
    )


def acquire_single_instance() -> bool:
    global SINGLE_INSTANCE_MUTEX_HANDLE
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.CreateMutexW(None, False, SINGLE_INSTANCE_MUTEX_NAME)
    if not handle:
        return False
    if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
        kernel32.CloseHandle(handle)
        return False
    SINGLE_INSTANCE_MUTEX_HANDLE = handle
    return True


def release_single_instance():
    global SINGLE_INSTANCE_MUTEX_HANDLE
    if not SINGLE_INSTANCE_MUTEX_HANDLE:
        return
    ctypes.windll.kernel32.CloseHandle(SINGLE_INSTANCE_MUTEX_HANDLE)
    SINGLE_INSTANCE_MUTEX_HANDLE = None


def safe_clear_hotkeys():
    try:
        keyboard.clear_all_hotkeys()
        return
    except Exception:
        pass
    try:
        keyboard.unhook_all_hotkeys()
        return
    except Exception:
        pass
    try:
        keyboard.unhook_all()
    except Exception:
        pass


def clean_job_title(primary: str, fallback: str):
    for raw in [primary, fallback]:
        text = normalize_space(raw)
        if not text:
            continue
        if "|" in text:
            text = normalize_space(text.split("|", 1)[0])
        if " - " in text:
            left = normalize_space(text.split(" - ", 1)[0])
            if 2 <= len(left.split()) <= 12:
                text = left
        if text:
            return text
    return "IT Professional"


def title_case_keep_acronyms(value: str) -> str:
    words = normalize_space(value).split()
    out = []
    for word in words:
        if word.isupper() and len(word) <= 5:
            out.append(word)
        else:
            out.append(word[:1].upper() + word[1:].lower() if word else word)
    return " ".join(out)


def contains_profile_hints(text: str, profile_key: str) -> bool:
    lowered = normalize_space(text).lower()
    if not lowered:
        return False
    normalized_text = f" {re.sub(r'[^a-z0-9]+', ' ', lowered).strip()} "
    for hint in PROFILE_TITLE_HINTS.get(profile_key, set()):
        normalized_hint = re.sub(r"[^a-z0-9]+", " ", hint.lower()).strip()
        if not normalized_hint:
            continue
        if f" {normalized_hint} " in normalized_text:
            return True
    return False


def infer_title_from_description(profile_key: str, job_description: str):
    description = normalize_space(job_description)
    for pattern in PROFILE_TITLE_PATTERNS.get(profile_key, []):
        match = pattern.search(description)
        if match:
            return title_case_keep_acronyms(match.group(0))
    return None


def resolve_profile_job_title(profile_key: str, extracted_title: str, job_description: str):
    title = normalize_space(extracted_title)
    if not title:
        return "IT Professional"

    if contains_profile_hints(title, profile_key):
        return title

    if contains_profile_hints(job_description, profile_key):
        inferred = infer_title_from_description(profile_key, job_description)
        if inferred:
            return inferred

    return title


TITLE_SCRIPT = r"""
const normalize = (value) => (value || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
const selectors = [
  ".jobs-unified-top-card__job-title h1",
  ".jobs-unified-top-card__job-title",
  "[data-test-id*='job-title'] h1",
  "[data-test-id*='job-title']",
  "[data-testid*='job-title'] h1",
  "[data-testid*='job-title']",
  "h1"
];
for (const selector of selectors) {
  const el = document.querySelector(selector);
  const text = normalize(el?.innerText || el?.textContent || "");
  if (text.length >= 3) return text;
}
return "";
"""

COMPANY_SCRIPT = r"""
const normalize = (value) => (value || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
const selectors = [
  ".job-details-jobs-unified-top-card__company-name a",
  ".job-details-jobs-unified-top-card__company-name",
  ".jobs-unified-top-card__company-name a",
  ".jobs-unified-top-card__company-name",
  ".jobs-unified-top-card__subtitle-primary-grouping a",
  ".jobs-unified-top-card__subtitle-primary-grouping span a",
  "[data-test-id*='company-name'] a",
  "[data-test-id*='company-name']",
  "[data-testid*='company-name'] a",
  "[data-testid*='company-name']",
  ".topcard__org-name-link",
  ".topcard__flavor-row a",
  "a[href*='/company/']"
];
for (const selector of selectors) {
  const el = document.querySelector(selector);
  const text = normalize(el?.innerText || el?.textContent || "");
  if (text.length >= 2) return text;
}

const ldScripts = Array.from(document.querySelectorAll("script[type='application/ld+json']"));
for (const script of ldScripts) {
  let parsed = null;
  try {
    parsed = JSON.parse(script.textContent || "");
  } catch (_) {
    continue;
  }
  const queue = Array.isArray(parsed) ? [...parsed] : [parsed];
  while (queue.length > 0) {
    const item = queue.shift();
    if (!item || typeof item !== "object") continue;
    if (Array.isArray(item)) {
      queue.push(...item);
      continue;
    }
    if (item["@graph"] && Array.isArray(item["@graph"])) queue.push(...item["@graph"]);
    for (const value of Object.values(item)) {
      if (value && typeof value === "object") queue.push(value);
    }
    const rawType = item["@type"];
    const types = Array.isArray(rawType) ? rawType : [rawType];
    const isJobPosting = types.some((typeValue) =>
      normalize(String(typeValue || "")).toLowerCase() === "jobposting"
    );
    if (!isJobPosting) continue;

    const org = item.hiringOrganization || {};
    const orgName = normalize(
      typeof org === "string" ? org : (org.name || org.legalName || "")
    );
    if (orgName.length >= 2) return orgName;
  }
}

return "";
"""

LOCATION_SCRIPT = r"""
const normalize = (value) => (value || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
const skipPattern = /(applicants?|views?|followers?|connections?|ago|hour|day|week|month|year|hybrid|remote|on[- ]?site|working|sensitive projects?)/i;
const strongPattern = /(united kingdom|uk\b|england|scotland|wales|northern ireland)/i;
const selectors = [
  ".jobs-unified-top-card__bullet",
  ".job-details-jobs-unified-top-card__bullet",
  ".jobs-unified-top-card__primary-description-container span",
  ".job-details-jobs-unified-top-card__primary-description-container span",
  ".jobs-unified-top-card__subtitle-primary-grouping span",
  ".job-details-jobs-unified-top-card__subtitle-primary-grouping span"
];

let fallback = "";
for (const selector of selectors) {
  const elements = Array.from(document.querySelectorAll(selector));
  for (const element of elements) {
    const text = normalize(element?.innerText || element?.textContent || "");
    if (text.length < 2) continue;
    if (skipPattern.test(text)) continue;
    if (/[*/|]/.test(text)) continue;
    if (/\d/.test(text)) continue;
    if (!fallback) fallback = text;
    if (strongPattern.test(text) || text.includes(",")) return text;
  }
}

const ldScripts = Array.from(document.querySelectorAll("script[type='application/ld+json']"));
for (const script of ldScripts) {
  let parsed = null;
  try {
    parsed = JSON.parse(script.textContent || "");
  } catch (_) {
    continue;
  }
  const queue = Array.isArray(parsed) ? [...parsed] : [parsed];
  while (queue.length > 0) {
    const item = queue.shift();
    if (!item || typeof item !== "object") continue;
    if (Array.isArray(item)) {
      queue.push(...item);
      continue;
    }
    if (item["@graph"] && Array.isArray(item["@graph"])) queue.push(...item["@graph"]);
    for (const value of Object.values(item)) {
      if (value && typeof value === "object") queue.push(value);
    }
    const rawType = item["@type"];
    const types = Array.isArray(rawType) ? rawType : [rawType];
    const isJobPosting = types.some((typeValue) =>
      normalize(String(typeValue || "")).toLowerCase() === "jobposting"
    );
    if (!isJobPosting) continue;
    const location = item.jobLocation || item.location || null;
    if (Array.isArray(location) && location.length > 0) {
      const loc = location[0];
      const addr = loc?.address || {};
      const line = normalize(
        [addr.addressLocality, addr.addressRegion, addr.addressCountry].filter(Boolean).join(", ")
      );
      if (line) return line;
    } else if (location && typeof location === "object") {
      const addr = location.address || {};
      const line = normalize(
        [addr.addressLocality, addr.addressRegion, addr.addressCountry].filter(Boolean).join(", ")
      );
      if (line) return line;
    }
  }
}

if (fallback && fallback.split(/\s+/).length >= 2) return fallback;
return "";
"""

ABOUT_JOB_SCRIPT = r"""
const normalize = (value) => (value || "")
  .replace(/\u00a0/g, " ")
  .replace(/\r\n/g, "\n")
  .replace(/\r/g, "\n")
  .replace(/[ \t]+/g, " ")
  .replace(/\n[ \t]+/g, "\n")
  .replace(/[ \t]+\n/g, "\n")
  .trim();
const linesOf = (value) => normalize(value).split(/\n+/).map((line) => normalize(line)).filter(Boolean);
const startMatches = ["about the job", "about this job"];
const stopSet = new Set([
  "seniority level",
  "employment type",
  "job function",
  "industries",
  "benefits",
  "pay range",
  "base pay range",
  "workplace type",
  "experience level",
  "skills",
  "locations",
  "company size"
]);
const stopRegex = [
  /^people also viewed/i,
  /^meet the hiring/i,
  /^get notified/i,
  /^show more$/i,
  /^show less$/i,
  /^similar jobs?$/i,
  /^recommended jobs?$/i,
  /^promoted by/i
];

function htmlToText(html) {
  const container = document.createElement("div");
  container.innerHTML = html || "";
  return normalize(container.innerText || container.textContent || "");
}

function isStart(line) {
  const marker = line.toLowerCase().replace(/[:\s]+$/g, "");
  return startMatches.some((start) => marker === start || marker.startsWith(start + " "));
}

function isStop(line) {
  const marker = line.toLowerCase().replace(/[:\s]+$/g, "");
  if (stopSet.has(marker)) return true;
  return stopRegex.some((rx) => rx.test(marker));
}

function extractFromLines(lines) {
  let startIndex = -1;
  for (let i = 0; i < lines.length; i++) {
    if (isStart(lines[i])) {
      startIndex = i + 1;
      break;
    }
  }
  if (startIndex < 0) return "";

  const collected = [];
  for (let i = startIndex; i < lines.length; i++) {
    if (isStop(lines[i])) break;
    if (isStart(lines[i])) break;
    collected.push(lines[i]);
  }
  return normalize(collected.join("\n"));
}

function clickAboutExpandButtons() {
  const selectors = [
    "button.show-more-less-html__button--more",
    "button[aria-label*='see more']",
    "button[aria-label*='show more']",
    "button[aria-label*='description']"
  ];
  for (const selector of selectors) {
    const buttons = Array.from(document.querySelectorAll(selector));
    for (const button of buttons) {
      const text = normalize(button.innerText || button.textContent || "").toLowerCase();
      const aria = normalize(button.getAttribute("aria-label") || "").toLowerCase();
      if (
        text === "show more" ||
        text === "see more" ||
        aria.includes("show more") ||
        aria.includes("see more") ||
        aria.includes("description")
      ) {
        try {
          button.click();
        } catch (_) {}
      }
    }
  }
}

function extractFromJsonLd() {
  const scripts = Array.from(document.querySelectorAll("script[type='application/ld+json']"));
  let best = "";
  for (const script of scripts) {
    let parsed = null;
    try {
      parsed = JSON.parse(script.textContent || "");
    } catch (_) {
      continue;
    }
    const queue = Array.isArray(parsed) ? [...parsed] : [parsed];
    while (queue.length > 0) {
      const item = queue.shift();
      if (!item || typeof item !== "object") continue;
      if (Array.isArray(item)) {
        queue.push(...item);
        continue;
      }
      if (item["@graph"] && Array.isArray(item["@graph"])) queue.push(...item["@graph"]);
      for (const value of Object.values(item)) {
        if (value && typeof value === "object") queue.push(value);
      }
      const rawType = item["@type"];
      const types = Array.isArray(rawType) ? rawType : [rawType];
      const isJobPosting = types.some((typeValue) =>
        normalize(String(typeValue || "")).toLowerCase() === "jobposting"
      );
      if (!isJobPosting) continue;
      const desc = htmlToText(item.description || item.jobDescription || "");
      if (desc.length > best.length) best = desc;
    }
  }
  return best;
}

clickAboutExpandButtons();

const candidates = [];
const headingCandidates = Array.from(document.querySelectorAll("h1,h2,h3,h4,span,div,p,strong"));
for (const heading of headingCandidates) {
  const headingText = normalize(heading.innerText || heading.textContent || "");
  if (!isStart(headingText)) continue;

  const containers = [
    heading.closest("section"),
    heading.closest("article"),
    heading.closest("div[class*='job']"),
    heading.parentElement
  ].filter(Boolean);

  for (const container of containers) {
    const extracted = extractFromLines(linesOf(container.innerText || ""));
    if (extracted) candidates.push(extracted);
  }

  const siblingLines = [];
  let current = heading.nextElementSibling;
  while (current) {
    const text = normalize(current.innerText || current.textContent || "");
    if (!text) {
      current = current.nextElementSibling;
      continue;
    }
    if (isStop(text) || isStart(text)) break;
    siblingLines.push(text);
    current = current.nextElementSibling;
  }
  const siblingText = normalize(siblingLines.join("\n"));
  if (siblingText) candidates.push(siblingText);
}

if (candidates.length > 0) {
  candidates.sort((a, b) => b.length - a.length);
  return candidates[0];
}

const strictAboutSelectors = [
  "[aria-label*='About the job']",
  "[aria-labelledby*='about']",
  "[data-test-id*='about']",
  "[data-testid*='about']"
];
for (const selector of strictAboutSelectors) {
  const el = document.querySelector(selector);
  if (!el) continue;
  const extracted = extractFromLines(linesOf(el.innerText || ""));
  if (extracted) candidates.push(extracted);
}

const aboutScopedSelectors = [
  "section.jobs-description",
  "section#job-details",
  ".jobs-description",
  ".jobs-box__html-content",
  ".jobs-description-content__text",
  ".show-more-less-html__markup",
  "[data-test-id='job-details']",
  "[data-testid='job-details']"
];
for (const selector of aboutScopedSelectors) {
  const elements = Array.from(document.querySelectorAll(selector));
  for (const el of elements) {
    const lines = linesOf(el.innerText || el.textContent || "");
    const extracted = extractFromLines(lines);
    if (extracted) {
      candidates.push(extracted);
      continue;
    }
    const raw = normalize(el.innerText || el.textContent || "");
    if (raw.length >= 80) candidates.push(raw);
  }
}

const ldAbout = extractFromJsonLd();
if (ldAbout) candidates.push(ldAbout);

if (candidates.length > 0) {
  candidates.sort((a, b) => b.length - a.length);
  return candidates[0];
}

return "";
"""

def build_chrome_driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--log-level=3")
    return webdriver.Chrome(options=options)


def build_edge_driver():
    options = webdriver.EdgeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    return webdriver.Edge(options=options)


def is_driver_unavailable_error(exc: Exception) -> bool:
    message = normalize_space(str(exc)).lower()
    markers = [
        "unable to obtain driver",
        "driver location",
        "this version of chromedriver",
        "this version of msedgedriver",
        "cannot find msedgedriver",
        "cannot find chromedriver",
    ]
    return any(marker in message for marker in markers)


def extract_job_from_url(url: str):
    errors_by_browser = {}
    for browser_name, builder in [("Chrome", build_chrome_driver), ("Edge", build_edge_driver)]:
        driver = None
        try:
            driver = builder()
            driver.get(url)
            WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            time.sleep(1.2)

            raw_title = driver.execute_script(TITLE_SCRIPT)
            raw_company = driver.execute_script(COMPANY_SCRIPT)
            raw_location = driver.execute_script(LOCATION_SCRIPT)
            raw_about = driver.execute_script(ABOUT_JOB_SCRIPT)

            title = clean_job_title(raw_title, "")
            company = normalize_space(raw_company)
            location = normalize_space(raw_location)
            description = normalize_page_text(raw_about)

            if not title:
                raise RuntimeError("Could not read the job title tile from the page.")
            if not company:
                raise RuntimeError("Could not read the company tile from the page.")
            if len(normalize_space(description)) < ABOUT_JOB_MIN_CHARS:
                raise RuntimeError("Could not read enough content from the 'About the job' tile.")

            log(
                f"Extracted targeted tiles using Selenium {browser_name} driver "
                f"(company: {company or 'N/A'})."
            )
            return title, company, description, location
        except Exception as exc:
            error_message = normalize_space(str(exc))
            errors_by_browser[browser_name] = error_message
            if is_driver_unavailable_error(exc):
                log(f"{browser_name} driver unavailable: {error_message}")
            else:
                log(f"{browser_name} extraction failed: {error_message}")
        finally:
            if driver is not None:
                driver.quit()

    chrome_error = errors_by_browser.get("Chrome")
    edge_error = errors_by_browser.get("Edge")
    if chrome_error and edge_error:
        raise RuntimeError(
            "Selenium extraction failed. "
            f"Chrome error: {chrome_error} | Edge error: {edge_error}"
        )
    if chrome_error:
        raise RuntimeError(f"Selenium extraction failed with Chrome. Error: {chrome_error}")
    if edge_error:
        raise RuntimeError(f"Selenium extraction failed with Edge. Error: {edge_error}")
    raise RuntimeError("Selenium extraction failed before any browser could return details.")


def export_pdf_with_isolated_word(docx_path: Path, pdf_path: Path):
    import win32com.client

    wd_format_pdf = 17
    word = None
    doc = None
    try:
        # DispatchEx creates a separate Word instance, so unrelated open documents are untouched.
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path), ReadOnly=True)
        doc.SaveAs(str(pdf_path), FileFormat=wd_format_pdf)
    finally:
        if doc is not None:
            doc.Close(False)
        if word is not None:
            word.Quit()


def export_pdf(docx_path: Path, pdf_path: Path):
    try:
        export_pdf_with_isolated_word(docx_path, pdf_path)
    except Exception:
        # Fallback path if COM isolation fails on a specific machine.
        convert(str(docx_path), str(pdf_path), keep_active=True)


def path_compare_key(path_value) -> str:
    try:
        path_obj = Path(str(path_value).strip('"'))
        if path_obj.exists():
            return str(path_obj.resolve()).lower()
        return str(path_obj).replace("/", "\\").lower()
    except Exception:
        return str(path_value).replace("/", "\\").lower()


def close_target_word_doc_if_open(docx_path: Path) -> bool:
    import win32com.client

    target_key = path_compare_key(docx_path)
    try:
        word = win32com.client.GetActiveObject("Word.Application")
    except Exception:
        return False

    closed = False
    try:
        for index in range(word.Documents.Count, 0, -1):
            doc = word.Documents.Item(index)
            try:
                if path_compare_key(doc.FullName) == target_key:
                    doc.Close(SaveChanges=0)
                    closed = True
            except Exception:
                continue
    except Exception:
        return closed
    return closed


def make_file_writable(path: Path):
    try:
        path.chmod(path.stat().st_mode | stat.S_IWRITE)
    except Exception:
        pass


def save_document_with_retry(document: Document, cv_path: Path, max_attempts: int = 3):
    last_error = None
    for attempt in range(1, max_attempts + 1):
        try:
            document.save(str(cv_path))
            return
        except PermissionError as exc:
            last_error = exc
            make_file_writable(cv_path)
            closed = close_target_word_doc_if_open(cv_path)
            if closed:
                log(f"Closed locked target document in Word: {cv_path}")
            time.sleep(0.25 * attempt)
        except OSError as exc:
            if getattr(exc, "errno", None) != 13:
                raise
            last_error = exc
            make_file_writable(cv_path)
            closed = close_target_word_doc_if_open(cv_path)
            if closed:
                log(f"Closed locked target document in Word: {cv_path}")
            time.sleep(0.25 * attempt)

    raise RuntimeError(
        f"Permission denied while saving target CV file: {cv_path}. "
        "The file is locked by another process."
    ) from last_error


def update_cv_file(profile_key: str, job_title: str, job_description: str):
    config = CV_CONFIG[profile_key]
    cv_path = config["path"]
    if not cv_path.exists():
        raise FileNotFoundError(f"CV file not found: {cv_path}")

    document = Document(str(cv_path))
    resume_text = "\n".join(
        normalize_space(paragraph.text)
        for paragraph in document.paragraphs
        if normalize_space(paragraph.text)
    )

    final_job_title = resolve_profile_job_title(profile_key, job_title, job_description)
    keywords = generate_expertise_keywords(
        final_job_title,
        job_description,
        resume_text,
        profile_key,
        minimum_keywords=config["max_lines"],
    )
    expertise_text, expertise_line_count = build_expertise_text(
        keywords=keywords,
        exact_lines=config["max_lines"],
        job_title=final_job_title,
        job_description=job_description,
        profile_key=profile_key,
    )

    update_job_title_line(document, final_job_title)
    update_area_of_expertise(document, expertise_text)

    # Overwrite and replace the same DOCX file.
    save_document_with_retry(document, cv_path)

    # Overwrite and replace the same PDF file.
    pdf_path = cv_path.with_name(PDF_OUTPUT_NAME)
    if pdf_path.exists():
        pdf_path.unlink()
    export_pdf(cv_path, pdf_path)

    return cv_path, pdf_path, expertise_line_count, final_job_title


def process_profile(profile_key: str):
    try:
        config = CV_CONFIG[profile_key]
        log(
            f"Triggered {config['label']} workflow. "
            f"Target file: {config['path']} (line limit {config['max_lines']})."
        )
        captured_url = copy_active_tab_url()
        log(f"Captured active tab URL: {captured_url}")
        normalized_url = normalize_job_page_url(captured_url)
        if normalized_url != captured_url:
            log(f"Normalized job URL for extraction: {normalized_url}")

        job_title, company_name, job_description, job_location = extract_job_from_url(normalized_url)
        log(f"Job title extracted: {job_title}")
        if company_name:
            log(f"Company extracted: {company_name}")
        if job_location:
            log(f"Location extracted: {job_location}")

        cv_path, pdf_path, expertise_line_count, final_job_title = update_cv_file(profile_key, job_title, job_description)
        if final_job_title != job_title:
            log(f"Adjusted job title for {config['label']}: {final_job_title}")
        log(f"Updated CV in place: {cv_path}")
        log(f"Exported PDF in place: {pdf_path}")
        log(
            f"Expertise content updated as one paragraph with no manual line breaks, "
            f"estimated wrapped lines: {expertise_line_count} (limit {config['max_lines']})."
        )

        if prompt_cover_letter_generation(config["label"]):
            cover_generated_on = datetime.now()
            cover_doc_path, cover_pdf_path = update_cover_letter_file(
                profile_key=profile_key,
                job_title=final_job_title,
                company_name=company_name,
                job_description=job_description,
                job_location=job_location,
                generated_on=cover_generated_on,
            )
            log(f"Updated cover letter in place: {cover_doc_path}")
            log(f"Exported cover letter PDF in place: {cover_pdf_path}")
        else:
            log("Cover letter generation skipped by user choice.")
    except Exception as exc:
        log(f"ERROR: {exc}")
    finally:
        RUN_LOCK.release()


def trigger_profile(profile_key: str):
    if not RUN_LOCK.acquire(blocking=False):
        log("A CV update is already running. Wait for completion and trigger again.")
        return
    worker = threading.Thread(target=process_profile, args=(profile_key,), daemon=True)
    worker.start()


def register_hotkeys():
    safe_clear_hotkeys()
    keyboard.add_hotkey(CV_CONFIG["security"]["hotkey"], trigger_profile, args=("security",))
    keyboard.add_hotkey(CV_CONFIG["network"]["hotkey"], trigger_profile, args=("network",))
    keyboard.add_hotkey(CV_CONFIG["it_support"]["hotkey"], trigger_profile, args=("it_support",))


def main():
    if not acquire_single_instance():
        log("Another CV automation instance is already running. Stop old instance(s) and start again.")
        return

    register_hotkeys()
    log("CV automation is running.")
    log("Hotkeys: CTRL+ALT+S (Security), CTRL+ALT+N (Network), CTRL+ALT+T (IT Support).")
    log("Keep the job page open in the active Chrome or Edge tab before pressing a hotkey.")
    log(f"Security target: {CV_CONFIG['security']['path']}")
    log(f"Security cover letter target: {CV_CONFIG['security']['cover_letter_path']}")
    log(f"Network target: {CV_CONFIG['network']['path']}")
    log(f"Network cover letter target: {CV_CONFIG['network']['cover_letter_path']}")
    log(f"IT Support target: {CV_CONFIG['it_support']['path']}")
    log(f"IT Support cover letter target: {CV_CONFIG['it_support']['cover_letter_path']}")
    log("Press CTRL+C in this terminal to stop.")

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        log("Stopping CV automation.")
    finally:
        safe_clear_hotkeys()
        release_single_instance()


if __name__ == "__main__":
    main()
