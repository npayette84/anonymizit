"""Job titles in English and French, built from a role word and what surrounds it."""

from __future__ import annotations

import re

from . import occupations as jobs
from .base import Span

_FIELD_EN = (
    r"accounts payable|accounts receivable|accounts|account|accounting|administrative|application|asset|branch|brand|business|cash|civil|claims|cloud|commercial|communications|compliance|construction|contract|contracts|controls"
    r"|corporate|credit|customer|cyber|cybersecurity|data|delivery|design|development|digital|distribution|electrical|engineering|environmental|executive|facilities|facility|field|finance|financial"
    r"|fleet|general|hr|human resources|information|innovation|internal|investment|it|investor relations|labour|legal|logistics|maintenance|managing|manufacturing|marketing|mechanical|medical|network|nursing"
    r"|office|operating|operations|payroll|people|plant|portfolio|process|procurement|product|production|program|programme|project|property|purchasing|quality|rail|real estate|regional|relations|research|resources|restaurant|retail"
    r"|revenue|risk|safety|sales|security|service|site|software|staff|strategy|supply chain|support|sustainability|systems|talent|tax|technical|technology|terminal|test|track|training|transport|transportation|treasury|ux|warehouse|web|yard"
)
_ROLE_EN = (
    r"accountant|administrator|adviser|advisor|agent|analyst|architect|assistant|associate|attorney|auditor|broker|buyer|clerk|consultant|controller|coordinator|counsel|designer|developer|director|dispatcher"
    r"|engineer|estimator|executive|foreman|head|inspector|instructor|lawyer|lead|manager|mechanic|nurse|officer|operator|paralegal|partner|planner|president|principal|programmer|recruiter|representative|scientist"
    r"|secretary|specialist|superintendent|supervisor|surveyor|teacher|technician|technologist|treasurer|underwriter"
)
# Roles that say enough alone, in any case.
_ALONE = (
    r"ceo|cfo|coo|cto|cio|ciso|chro|cmo|cro|evp|svp|vice[- ]president|co-?founder|founder|chairman|chairwoman|chairperson|chief of staff|general counsel|comptroller|treasurer|paralegal|bookkeeper|receptionist"
    r"|pdg|dpo|vice-présidente?|présidente?|cofondateur|cofondatrice|fondateur|fondatrice|comptable|trésori(?:er|ère)|avocate?|réceptionniste"
)
_LEVEL = r"senior|sr\.?|junior|jr\.?|lead|principal|chief|deputy|assistant|associate|interim|acting|executive|group|global|national|regional|head|first|second"
_OF = r"(?:\s*,\s*|\s+(?:of|for)\s+(?:the\s+)?)"

EN = re.compile(
    rf"\bchief\s+(?:[a-z]+\s+){{0,3}}officer\b"
    rf"|\b(?:(?:{_LEVEL})\s+)*(?:vice[- ]president|vp|head|director|manager)(?:{_OF}|\s+)(?:(?:{_FIELD_EN})(?:\s*(?:,|and|&)\s*|\s+)?){{1,4}}\b"
    rf"|\b(?:(?:{_LEVEL})\s+)*(?:(?:{_FIELD_EN})(?:\s+(?:and|&)\s+|\s+)){{1,4}}(?:{_ROLE_EN})s?\b"
    rf"|\b(?:(?:{_LEVEL})\s+)+(?:{_ROLE_EN})s?\b",
    re.I,
)
_BODY = r"(?:[a-z][a-z'’-]+\s+){0,3}(?:committee|board|council|commission|union|association|foundation|society|club)"
SEAT_EN = re.compile(rf"\b(?:(?:vice|deputy|honorary|co)[- ])?(?:chair|member|secretary|president|head|treasurer|delegate|trustee)s?\s+(?:of|to|on)\s+(?:the\s+|our\s+)?{_BODY}(?:\s+of\s+directors)?\b|\bboard (?:member|chair|observer|secretary)\b", re.I)
SEAT_FR = re.compile(r"\b(?:vice-)?(?:présidente?|membre|secrétaire|trésori(?:er|ère)|déléguée?|administrat(?:eur|rice))\s+(?:du|de la|de l['’]|d['’]un)\s*(?:comité|conseil|commission|syndicat|association|fondation|club)(?:\s+(?:d['’]|de |des |du |de la |de l['’])[a-zà-ÿ]{4,}){0,2}", re.I)
ALONE = re.compile(rf"\b(?:{_ALONE})\b", re.I)
# "Director" on its own line, or after a comma behind a name.
ROLE_LINE = re.compile(rf"^\s*(?P<v>(?:{_ROLE_EN}|directeur|directrice|gestionnaire|ingénieure?|conseill(?:er|ère)|associée?|adjointe?)s?)\s*$", re.I)

_ROLE_FR = (
    r"direct(?:eur|rice)|gestionnaire|chef(?:fe)?|responsable|ingénieure?|analyste|architecte|conseill(?:er|ère)|coordonnat(?:eur|rice)|contrôleure?|superviseure?|surintendante?|technicien(?:ne)?"
    r"|adjointe?|agente?|administrat(?:eur|rice)|développeu(?:r|se)|spécialiste|représentante?|vérificat(?:eur|rice)|secrétaire|commis|courtier|courtière|greffi(?:er|ère)|préposée?|associée?|cadre|infirmi(?:er|ère)|inspect(?:eur|rice)|mécanicien(?:ne)?|opérat(?:eur|rice)|contremaître(?:sse)?|vice-présidente?|présidente?|planificat(?:eur|rice)|acheteu(?:r|se)|répartit(?:eur|rice)"
)
_FIELD_FR = (
    r"projets?|finances?|ventes|marketing|opérations?|ressources humaines|production|qualité|approvisionnements?|achats?|logistique|comptes?|comptabilité|technologies(?: de l['’]information)?|informatique|service(?: à la clientèle)?|clientèle"
    r"|communications?|développement(?: des affaires)?|maintenance|entretien|usine|chantier|équipe|sécurité|conformité|trésorerie|paie|formation|programmes?|produits?|recherche|exploitation|transport|gare(?: de triage)?|entrepôt|succursale|données|systèmes|affaires(?: juridiques)?|stratégie|santé(?: et sécurité)?|risques?|contrats?|immobilier|réseau"
)
_ADJ_FR = r"général|générale|principal|principale|adjoint|adjointe|supérieur|supérieure|hypothécaire|immobilier|immobilière|clinique|régional|régionale|exécutif|exécutive|financier|financière|commercial|commerciale|technique|juridique|administratif|administrative|national|nationale|senior|sénior|délégué|déléguée|électrique|mécanique|civil|civile|logiciel"
FR = re.compile(
    rf"\bprésident(?:e)?(?:-| et )direct(?:eur|rice) général(?:e)?\b"
    rf"|\b(?:{_ROLE_FR})(?:\s+(?:{_ADJ_FR}))*(?:\s+(?:de la|de l['’]|des|du|de|d['’]|à la|aux|en)\s*|\s*,\s*)(?:{_FIELD_FR})(?:(?:\s+et\s+(?:de la |des |du |de )?|\s*,\s*)(?:{_FIELD_FR}))*(?:\s+(?:{_ADJ_FR}))?"
    rf"|\b(?:{_ROLE_FR})(?:\s+(?:{_ADJ_FR}))+\b",
    re.I,
)
# Any field at all, for roles that are hardly ever anything but a job: "bakery manager", "ingénieure en logiciel".
ANY_EN = re.compile(
    r"\b(?!(?:the|this|that|your|our|their|new|former|same|each|every|current|previous|other|another|with|from|direct|line)\b)[a-z][a-z-]{3,}\s+"
    r"(?:manager|director|supervisor|engineer|coordinator|superintendent|technician|analyst|foreman|accountant|architect|planner|dispatcher|officer|nurse|registrar|broker|clerk|inspector|instructor|mechanic|operator|specialist|surveyor|master)\b"
)
# Whatever stands between a person and their employer: "Paul Roy, deputy registrar at ...", "à titre de ...".
_PHRASE = r"(?P<v>[^\W\d_][\w'’-]*(?:\s+(?:of|the|and|&|de|du|des|la|le|en|aux?|et|à|l['’]|[^\W\d_][\w'’-]*)){0,6})"
_NOT_IN_TITLE = re.compile(
    r"\b(?:please|thank|thanks|who|which|that|is|are|was|were|will|has|have|had|can|may|must|shall|should|would|be|been|you|we|they|he|she|it|i|not|per|if|when|merci|qui|que|est|sont|était|sera|a|ont|avait|peut|doit|vous|nous|ils?|elles?|je|ne|pas|si|quand|regrets|absence|both|all|also|cc)\b",
    re.I,
)
AS_ROLE = re.compile(rf"(?:\b(?:(?:joined|hired|appointed|named|promoted|employed|elected)\b[^.;]{{0,60}}?|(?:serves?|served|works?|worked|acts?|acting))\s+as\s+(?!of\b|part\b|if\b|whole\b|such\b|well\b|soon\b|long\b|set\b|an?\s+(?:whole|result|condition|reminder|guide|part|rule|precaution|group)\b|described|defined|required|evidence|security|consideration|addend)(?:an?\s+|the\s+)?|\b(?:nommée?|promue?|élue?|engagée? comme|travaille comme|agit comme|poste d[e'’]|fonctions? d[e'’])\s*|\bà titre d[e'’]\s*|\ben tant que\s+|\bposition of\s+|\brole of\s+|\bposte de\s+){_PHRASE}?(?=\s+(?:at|on|for|with|in|from|since|effective|starting|chez|le|dès|depuis|pour|au sein|est|sera|is|will)\b|\s*[,.;(\n]|\s*$)", re.I)
# With looser verbs, only when an employer follows: "starts as X at", "devient X chez".
AS_ROLE_AT = re.compile(rf"\b(?:(?:starts?|started|begins?|began|returns?|returned|retired|left)\s+as\s+(?:an?\s+|the\s+|our\s+)?|(?:devient|devenue?|embauchée?(?:\s+comme)?|commence\s+comme)\s+){_PHRASE}?(?=\s+(?:at|with|chez|au sein)\b)", re.I)
_AFTER_PERSON = re.compile(rf"\s*(?:,|–|—|-|\(|\|)\s*{_PHRASE}(?=\s+(?:at|for|with|from|chez|pour)\b|\s*[,.;)\n|]|\s*$)")


ANY_FR = re.compile(
    r"\b(?:direct(?:eur|rice)|gestionnaire|chef(?:fe)?|ingénieure?|analyste|coordonnat(?:eur|rice)|contrôleure?|superviseure?|surintendante?|technicien(?:ne)?|spécialiste|contremaître(?:sse)?|répartit(?:eur|rice)|conseill(?:er|ère)|préposée?|agente?|chargée? de|commis|courti(?:er|ère)|cheffe)"
    r"\s+(?:de la |de l['’]|des |du |de |d['’]|en |aux |à la )(?!société|compagnie|entreprise|client|présent|notre|votre|cette?\b)[a-zà-ÿ-]{4,}",
    re.I,
)


def titles_near(text: str, people: list[Span]) -> list[Span]:
    out = []
    for person in people:
        m = _AFTER_PERSON.match(text, person.end)
        if m and not _NOT_IN_TITLE.search(m.group("v")) and 4 <= len(m.group("v")) and not m.group("v").istitle():
            out.append(Span(m.start("v"), m.end("v"), "JOB_TITLE", 45, m.group("v")))
    return out


def titles(text: str) -> list[Span]:
    out = []
    for pattern, priority in ((SEAT_EN, 67), (SEAT_FR, 67), (EN, 66), (FR, 66), (ANY_EN, 61), (ANY_FR, 61), (jobs.PAIRS_EN, 65), (jobs.PAIRS_FR, 62), (ALONE, 64), (jobs.ALONE_EN, 63), (jobs.ALONE_FR, 63), (jobs.ACTS_EN, 62), (jobs.ACTS_FR, 62), (ROLE_LINE, 64), (AS_ROLE, 46), (AS_ROLE_AT, 46)):
        for m in pattern.finditer(text):
            group = "v" if "v" in pattern.groupindex else 0
            if m.start(group) < 0:
                continue  # "Elle est nommée." names no role
            value = m.group(group).rstrip(" ,&")
            value = re.sub(r"\s+(?:and|et)$", "", value)
            if value:
                out.append(Span(m.start(group), m.start(group) + len(value), "JOB_TITLE", priority, value))
    return out
