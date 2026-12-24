"""Job titles, people, companies and cities, through GLiNER, a model that is asked for them by name.

It runs beside the rules and spaCy, never in their place. It needs `python -m anonymizit.download` once.
"""

from __future__ import annotations

import os
import re
from dataclasses import replace
from functools import lru_cache

from ..errors import AnonymizitError
from ..labels import NAME_KINDS
from . import names
from .base import Span

# What the model is asked for, and the kind and priority of the answer. A little under the rules that find the same thing.
ASKED = {"person": ("PERSON", 57), "company": ("COMPANY", 55), "job title": ("JOB_TITLE", 54), "city": ("PLACE", 49)}
ALL = {priority for _, priority in ASKED.values()}
NAMES = {priority for kind, priority in ASKED.values() if kind != "JOB_TITLE"}
SURE = 0.7  # below this, too many everyday words go
WIDEST = 12  # words in one answer, fixed by the model
# Words are cut into pieces for the model, and its memory grows with the square of them. So longer texts are read in
# parts, and long parts go in smaller groups. A picture written as text, a line without a space, is left to the rules.
PIECES, WORDS, OVERLAP, LETTERS = 380, 300, 30, 40
ENDLESS = 200
AT_ONCE, ROOM = 16, 400_000
_WORD = re.compile(rf"\S{{{ENDLESS},}}|\w+(?:[-_]\w+)*|\S")
_ARTICLES = {"the", "a", "an", "our", "your", "their", "this", "le", "la", "les", "l", "un", "une", "des", "notre", "votre", "leur", "ce", "cette"}

_COMMA = re.compile(r",\s+(?!(?:inc|ltd|llc|llp|lp|corp|co|plc|gmbh|s\.?a|ltée|limitée|s\.?e\.?n\.?c)\b)", re.I)
_PRONOUNS = set("i we you he she they it one someone everyone je nous vous tu il elle on ils elles ceux celui celle quelqu'un chacun".split())
# Parts of a company and sides of a contract are nobody's job title: "Sales", "Quality control", "Licensor".
_NO_TITLES = set(
    """sales marketing finance financial accounting legal engineering production operations operation purchasing procurement shipping receiving dispatch logistics maintenance consulting training planning
    research development design quality control assurance customer client service services support technical human resources hr it office head team department board administration public affairs relations health safety and of the
    ventes vente finances comptabilité juridique ingénierie opérations achats approvisionnement expédition réception logistique entretien formation planification recherche développement conception qualité contrôle assurance
    clientèle client clients soutien technique ressources humaines rh bureau siège social équipe service conseil affaires publiques relations santé sécurité et de la le les l d du des à
    party parties customer supplier vendor buyer seller purchaser client tenant landlord lessor lessee licensor licensee contributor borrower lender guarantor insurer insured user users visitor visitors
    partie parties fournisseur fournisseuse vendeur acheteur acheteuse client cliente locataire locateur bailleur licencié licenciée concédant emprunteur prêteur caution assureur assuré assurée utilisateur utilisateurs visiteur visiteurs""".split()
)

_LEADS = re.compile(r"(?:head of|chef(?:fe)? (?:de|du|des)\b|chef(?:fe)? d['’])\s*\w")


def available() -> bool:
    try:
        import onnxruntime  # noqa: F401
        import tokenizers  # noqa: F401
    except ImportError:
        return False
    from .. import download

    return download.ready()


@lru_cache(maxsize=1)
def _model():
    import onnxruntime
    from tokenizers import Tokenizer

    from .. import download

    options = onnxruntime.SessionOptions()
    options.log_severity_level = 3
    threads = os.environ.get("ANONYMIZIT_THREADS") or "0"
    if not threads.isdecimal():
        raise AnonymizitError(f"ANONYMIZIT_THREADS has to be a whole number, not {threads}")
    options.intra_op_num_threads = int(threads)
    folder = download.folder()
    try:
        session = onnxruntime.InferenceSession(str(folder / "model.onnx"), options, providers=["CPUExecutionProvider"])
        return session, Tokenizer.from_file(str(folder / "tokenizer.json"))
    except Exception as error:
        raise AnonymizitError(f"the GLiNER model in {folder} cannot be opened. Run python -m anonymizit.download to repair it") from error


_QUESTION = [piece for label in ASKED for piece in ("<<ENT>>", label)] + ["<<SEP>>"]


def _encode(text: str, words: list[tuple[int, int]]):
    return _model()[1].encode(_QUESTION + [text[a : min(b, a + LETTERS)] for a, b in words], is_pretokenized=True)


def _parts(text: str) -> list[tuple[list[tuple[int, int]], int]]:
    """The places of the words, in parts the model can read at once, each with its number of pieces."""
    words = [m.span() for m in _WORD.finditer(text) if m.end() - m.start() < ENDLESS]
    if not words:
        return []
    size = [0] * len(words)
    for word in _encode(text, words).word_ids:
        if word is not None and word >= len(_QUESTION):
            size[word - len(_QUESTION)] += 1
    out, at = [], 0
    while True:
        end, pieces = at, 0
        while end < len(words) and end - at < WORDS and (end == at or pieces + size[end] <= PIECES):
            pieces += size[end]
            end += 1
        out.append((words[at:end], pieces))
        if end == len(words):
            return out
        at = end - min(OVERLAP, (end - at) // 4)  # a part of a few long codes is short, and may not repeat most of itself


def _groups(parts: list[tuple[str, list, int]]):
    """Texts of about the same length go together: the short ones would wait for the long ones."""
    group: list = []
    for part in sorted(parts, key=lambda part: part[2]):
        if group and (len(group) == AT_ONCE or (len(group) + 1) * part[2] ** 2 > ROOM):
            yield group
            group = []
        group.append(part)
    if group:
        yield group


def _answers(batch: list[tuple[str, list[tuple[int, int]]]]) -> list[list[tuple[int, int, str]]]:
    """For each text and its words: start, end and label of what the model is sure about."""
    import numpy as np

    session, _ = _model()
    rows = [_encode(text, words) for text, words in batch]
    longest, most = max(len(row.ids) for row in rows), max(len(words) for _, words in batch)
    ids, there, first = (np.zeros((len(rows), longest), np.int64) for _ in range(3))
    for i, row in enumerate(rows):
        ids[i, : len(row.ids)] = row.ids
        there[i, : len(row.ids)] = 1
        last = None
        for j, word in enumerate(row.word_ids):
            # The model looks at the first piece of each word.
            if word is not None and word != last and word >= len(_QUESTION):
                first[i, j] = word - len(_QUESTION) + 1
            last = word
    starts, widths = np.meshgrid(np.arange(most), np.arange(WIDEST), indexing="ij")
    spans = np.stack([starts.ravel(), (starts + widths).ravel()], -1)
    lengths = np.array([[len(words)] for _, words in batch])
    fits = spans[None, :, 1] < lengths
    asked = {
        "input_ids": ids, "attention_mask": there, "words_mask": first, "text_lengths": lengths.astype(np.int64),
        "span_idx": (spans[None] * fits[..., None]).astype(np.int64), "span_mask": fits,
    }
    logits = session.run(["logits"], asked)[0]
    out = []
    for i, (_, words) in enumerate(batch):
        scores = logits[i].reshape(most, WIDEST, len(ASKED))
        found = [(float(scores[s, w, k]), int(s), int(s + w), k) for s, w, k in np.argwhere(scores > np.log(SURE / (1 - SURE))) if s + w < len(words)]
        kept: list[tuple] = []
        for hit in sorted(found, key=lambda h: (-h[0], h[1:])):
            if all(hit[2] < other[1] or hit[1] > other[2] for other in kept):
                kept.append(hit)
        out.append([(words[s][0], words[e][1], list(ASKED)[k]) for _, s, e, k in sorted(kept, key=lambda h: h[1])])
    return out


def _name(text: str, start: int, end: int, kind: str) -> tuple[int, int] | None:
    """Without the little words around it. "Supplier" and other names of roles are no names, and neither are everyday words in small letters."""
    words = [(m.start() + start, m.end() + start) for m in re.finditer(r"[^\s'’]+(?:['’][^\s'’]+)*", text[start:end])]

    def little(word: str) -> bool:
        return word.casefold() in _ARTICLES or not (any(c.isupper() for c in word) or word[:1].isdigit())

    def strange(word: str) -> bool:
        return names.available() and word.isalpha() and not names.ordinary(word)

    # "paul roy" and "eBay" are names. "the new driver" is not.
    if not any(strange(text[a:b]) for a, b in words if text[a:b].islower()):
        while words and little(text[words[0][0] : words[0][1]]):
            words.pop(0)
        while words and little(text[words[-1][0] : words[-1][1]]):
            words.pop()
    bare = [re.sub(r"^[LlDd]['’]", "", text[a:b]).strip(".,") for a, b in words]
    if all(word.casefold() in names._NOT_NAMES or word.casefold() in _ARTICLES or word.isdigit() for word in bare):
        return None
    if len(bare) == 1 and (bare[0].casefold() in _PRONOUNS or kind == "PERSON" and _everyday(bare[0])):
        return None
    return words[0][0], words[-1][1]


def _everyday(word: str) -> bool:
    """One word that a dictionary has, like "Visitors", is nobody's name on its own."""
    if names.available():
        return names.ordinary(word)
    return word.casefold() in names._LITTLE_WORDS or word.casefold() in names._NOT_NAMES


def _pieces(text: str, start: int, end: int) -> list[tuple[int, int]]:
    """Two names with a comma between them get a label each. "Inc." after a comma belongs to the name."""
    cuts = [m.span() for m in _COMMA.finditer(text, start, end)]
    return list(zip([start] + [b for _, b in cuts], [a for a, _ in cuts] + [end]))


_BETWEEN = re.compile(r"\s+(?:/|&|and|et)\s+", re.I)


def apart(answers: list[Span], others: list[Span]) -> list[Span]:
    """The model can take "Brindleway et Traiteur Mille-Feuilles" for one name. Where the rules or spaCy know the whole of each side, it is two."""
    known = [s for s in others if s.kind in NAME_KINDS]
    out: list[Span] = []
    for span in answers:
        at = 0
        for m in _BETWEEN.finditer(span.value) if span.kind != "JOB_TITLE" else ():
            sides = [(span.start + at, span.start + m.start()), (span.start + m.end(), span.end)]
            if all(any(s.start <= start and s.end >= end and not (s.start <= sides[0][0] and s.end >= sides[1][1]) for s in known) for start, end in sides):
                out.append(replace(span, start=sides[0][0], end=sides[0][1], value=span.value[at : m.start()]))
                at = m.end()
        out.append(replace(span, start=span.start + at, value=span.value[at:]))
    return out


def _title(text: str, start: int, end: int) -> tuple[int, int] | None:
    answer = text[start:end].casefold()
    if _LEADS.match(answer) or not all(word in _NO_TITLES for word in re.findall(r"[^\W\d_]+", answer)):
        return start, end
    return None


def read(texts: list[str], details: bool = True) -> dict[str, list[Span]]:
    """What the model finds in each text."""
    out: dict[str, list[Span]] = {text: [] for text in texts}
    parts = [(text, words, pieces) for text in out for words, pieces in _parts(text)]
    for group in _groups(parts):
        for (text, _, _), found in zip(group, _answers([(text, words) for text, words, _ in group])):
            for start, end, label in found:
                kind, priority = ASKED[label]
                if kind == "JOB_TITLE":
                    places = [_title(text, start, end)] if details else []
                else:
                    places = [_name(text, *piece, kind) for piece in _pieces(text, start, end)]
                out[text] += [Span(*place, kind, priority, text[slice(*place)]) for place in places if place]
    return out
