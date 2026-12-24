"""People, companies and places nobody listed, through Presidio and spaCy."""

from __future__ import annotations

import re
import unicodedata
from functools import lru_cache

from .base import Span

MODELS = {"en": ("en_core_web_lg", "en_core_web_md", "en_core_web_sm"), "fr": ("fr_core_news_lg", "fr_core_news_md", "fr_core_news_sm")}
KINDS = {"PERSON": ("PERSON", 58), "ORGANIZATION": ("COMPANY", 56), "LOCATION": ("PLACE", 50)}

_FR = set("le la les des du un une et est dans pour par sur avec que qui au aux ce cette sera sont été nous vous notre votre selon entre son sa ses plus être aux d l".split())
_EN = set("the of and to in is for on with that by this be are will shall from at as it was our your or an not has have which their its".split())

# Words that models like to call a company or a person in contracts, decks and invoices.
_NOT_NAMES = set(
    """agreement contract client customer supplier vendor party parties company employer employee contractor consultant buyer seller lessor lessee
    invoice schedule appendix annex section article clause exhibit table figure page services service work statement scope term terms total subtotal amount date
    project team board directors management department committee office title name address phone email fax note notes summary agenda overview introduction conclusion
    background objectives next steps risks budget timeline milestones deliverables confidential draft final version signature signed witness effective payment
    salary bonus benefits position role location start end quarter year month week day monday tuesday wednesday thursday friday saturday sunday
    january february march april may june july august september october november december hr it pdf ceo cfo coo cto kpi roi q1 q2 q3 q4 vat gst hst qst tps tvq
    contrat entente fournisseur partie parties société employeur employé employée consultant acheteur vendeur facture annexe tableau services travaux montant
    projet équipe conseil administration direction département comité bureau titre nom adresse téléphone courriel sommaire objet objectifs budget échéancier livrables
    confidentiel signature paiement salaire prime poste lieu début fin trimestre année mois semaine jour lundi mardi mercredi jeudi vendredi samedi dimanche
    p.s p.-s ps monsieur madame mme mr mrs ms dr bonjour hello hi dear cher chère regards cordialement merci thanks description quantity qty unit price prix quantité unité
    item items base travel training equipment software hardware meals lodging supplies insurance rent utilities fee fees cost costs expense expenses revenue revenues sales profit
    margin growth forecast actual variance status owner priority high medium low yes no new old open closed plan photo picture image source ref reference reviewed approved
    article articles formation équipement logiciel matériel repas hébergement assurance loyer frais coût coûts dépense dépenses revenus ventes bénéfice bénéfices marge croissance
    prévision réel écart statut responsable priorité élevé moyen faible oui non nouveau plan photo employment employments offer letter proposal statement report policy rapport lettre offre emploi proposition
    iso iec csa ansi astm gaap ifrs covid erp crm api sql html http https url usb wifi word excel powerpoint outlook windows linux android iphone internet ai ia ocr kpis okr okrs sla slas nda msa sow rfp rfq rfi faq q&a
    please customers clients rain following both under with your our their each either neither lunch dinner breakfast head net per
    veuillez merci prière voir selon depuis suite pour avec sans dans chaque chacune chacun toute tout toutes tous aucun aucune joignez joindre contactez appelez envoyez écrivez lisez notez signez remplissez cochez consultez
    remettez retournez postez textez livrez payez ajoutez vérifiez assurez rappel attention important pluie dîner souper déjeuner siège social toutefois cependant ainsi donc lorsque si quand comme votre notre nos vos leur leurs ce cette ces
    manuel manual guide sécurité safety handbook procédure procedure règlement politique
    intellectual property closing completion purchase selling fixed force majeure change order orders quarterly annual monthly weekly business review first aid marketing tenant landlord licensor licensee borrower lender guarantor
    locataire locateur bailleur emprunteur prêteur propriété intellectuelle clôture premiers soins loi règle règles act law code rgpd gdpr pipeda hipaa
    subject objective purpose results result recommendation recommendations findings executive legal human resources finance operations sales it plan strategy report data privacy phase option level stage tier iso/iec covid-19
    master services sir madam severability counterparts notwithstanding governing entire consolidated balance sheet statement income cash flow equity shareholders assets liabilities receivable payable ebitda wi-fi workshop
    kickoff meeting minutes attendees action items checklist plan market bilan consolidé actif passif capitaux propres trésorerie immobilisations écarts hypothèses analyse ordre compte rendu réunion livrable livrables échéancier
    licence license licensed work works contribution contributor recipient entity territory premises property building goods warranty indemnity liability insurance acceptance defect defects specifications deliverable
    licencié licenciée concédant concessionnaire entrepreneur entrepreneure mandant mandataire promoteur soumissionnaire
    locaux bâtiment biens garantie indemnité responsabilité acceptation défaut défauts devis spécifications""".split()
)
_PARTICLES = {"de", "du", "des", "la", "le", "les", "van", "von", "der", "den", "di", "da", "do", "dos", "el", "al", "bin", "ibn", "of", "and", "et", "y", "ter", "ten", "zu", "af"}
# First names that are also everyday words. Alone, they are more often the word: "Bill to".
_WORDS_AS_NAMES = {"bill", "bill to", "mark", "will", "may", "grant", "art", "frank", "hope", "grace", "rose", "chase", "drew", "pat", "sue", "rich", "don", "ship to"}
_COUNTRIES = {"canada", "united states", "usa", "us", "u.s.", "états-unis", "etats-unis", "france", "mexico", "mexique", "north america", "amérique du nord", "europe"}
_ALL_FORBIDDEN = re.compile(r"[\d$€£%@#|_=<>{}\[\]]")


def language(text: str, default: str = "en") -> str:
    words = re.findall(r"[a-zà-ÿ]+", text.casefold())
    fr = sum(w in _FR for w in words) + 0.5 * sum(any(c in "éèêàçùôî" for c in w) for w in words)
    en = sum(w in _EN for w in words)
    if fr == en:
        return default
    return "fr" if fr > en else "en"


def available() -> bool:
    try:
        import presidio_analyzer  # noqa: F401
        import spacy.util
    except ImportError:
        return False
    return any(spacy.util.is_package(m) for m in MODELS["en"])


@lru_cache(maxsize=1)
def _analyzer():
    import logging

    import spacy.util
    from presidio_analyzer import AnalyzerEngine, RecognizerRegistry
    from presidio_analyzer.nlp_engine import NlpEngineProvider
    from presidio_analyzer.predefined_recognizers import SpacyRecognizer

    logging.getLogger("presidio-analyzer").setLevel(logging.ERROR)
    models = []
    for lang, names in MODELS.items():
        name = next((n for n in names if spacy.util.is_package(n)), None)
        if name:
            models.append({"lang_code": lang, "model_name": name})
    languages = [m["lang_code"] for m in models]
    config = {
        "nlp_engine_name": "spacy",
        "models": models,
        "ner_model_configuration": {
            # Presidio leaves company names out unless they are asked for.
            "model_to_presidio_entity_mapping": {
                "PER": "PERSON", "PERSON": "PERSON", "LOC": "LOCATION", "GPE": "LOCATION", "FAC": "LOCATION", "ORG": "ORGANIZATION",
            },
            "labels_to_ignore": [],
            "low_score_entity_names": [],
        },
    }
    engine = NlpEngineProvider(nlp_configuration=config).create_engine()
    registry = RecognizerRegistry(supported_languages=languages)
    for lang in languages:
        registry.add_recognizer(SpacyRecognizer(supported_language=lang, supported_entities=list(KINDS)))
    return AnalyzerEngine(nlp_engine=engine, registry=registry, supported_languages=languages), languages


FIRST_NAMES = (
    "Adam Adrian Aisha Alain Alan Alex Alexandra Alexandre Alice Alicia Amanda Amélie Amy Ana André Andrea Andrew Angela Anik Anna Anne Annie Anthony Antoine Ariane Arthur Audrey Barbara Benjamin Benoît Bernard Brandon Brian "
    "Bruno Camille Carl Carlos Carol Caroline Catherine Cédric Chantal Charles Charlotte Chloé Chris Christian Christina Christine Christopher Claire Colin Craig Cynthia Daniel Danielle David Deborah Denis Diana Diane "
    "Dominic Dominique Donald Donna Dorothy Douglas Edward Elena Élise Elizabeth Élodie Emily Emma Emmanuel Éric Eric Erin Étienne Eva Evelyn Fatima Félix Fiona Florence François Françoise Frédéric Gabriel Gabrielle Gary "
    "Geneviève George Gérard Gilles Giselle Gregory Guillaume Guy Hannah Hassan Hélène Henry Hugo Ian Isabelle Jack Jacob Jacques James Jamie Jane Janet Jason Jean Jeffrey Jennifer Jeremy Jérôme Jessica Joan Joanne Joël Johanne "
    "John Jonathan José Joseph Joshua Josée Judith Julia Julie Julien Justin Karen Karim Karine Katherine Kathleen Kelly Kenneth Kevin Kim Kyle Laura Laurence Laurent Léa Leah Leo Leslie Linda Lisa Louis Louise Luc Lucas Lucie "
    "Lynn Madeleine Manon Marc Margaret Maria Marie Marilyn Mario Marion Marjorie Martin Martine Mary Mathieu Matthew Maude Maxime Megan Mélanie Melissa Michael Michel Michèle Michelle Mireille Mohamed Monique Myriam Nadia Nancy "
    "Natalie Nathalie Nathan Nicholas Nicolas Nicole Nina Noah Noémie Olivia Olivier Omar Oscar Pamela Pascal Patricia Patrick Paul Paula Peter Philip Philippe Pierre Priya Rachel Ralph Raphaël Raymond Rebecca Réjean René Richard "
    "Robert Roger Roland Ronald Roxanne Russell Ruth Ryan Sabrina Samantha Samuel Sandra Sara Sarah Scott Sean Sébastien Serge Sharon Simon Simone Sofia Sonia Sophie Stéphane Stéphanie Stephanie Stephen Steven Susan Suzanne "
    "Sylvain Sylvie Teresa Theresa Thérèse Thierry Thomas Timothy Tracy Tristan Valérie Vanessa Ève Véronique Victor Victoria Vincent Virginie Walter Wendy William Xavier Yann Yannick Yasmine Yves Yvon Zoé"
).split()
_FIRST = "|".join(sorted(FIRST_NAMES, key=len, reverse=True))
_CAP = r"[A-ZÀ-ÖØ-Þ][\w'’]+(?:-[A-ZÀ-ÖØ-Þ][\w'’]+)*"
NAMED = re.compile(
    rf"(?<!\w)(?:{_FIRST})(?:-(?:{_FIRST}))?(?:[ \u00a0](?:{_FIRST}|[A-Z]\.))?[ \u00a0](?:(?:de|du|des|la|le|van|von|der|di|da|El|Al|St|Saint|Ste)[ \u00a0.-]+){{0,2}}{_CAP}(?!\w)"
    rf"|(?<!\w)(?:Mr|Mrs|Ms|Dr|Mme|Mlle|Me|Prof|Monsieur|Madame|M)\.?[ \u00a0](?P<v>{_CAP}(?:[ \u00a0]{_CAP}){{0,2}})(?!\w)"
)


# Larger cities of Canada and a few others that business papers name often.
CITIES = (
    "Toronto|Montr[ée]al|Vancouver|Calgary|Edmonton|Ottawa|Winnipeg|Mississauga|Brampton|Hamilton|Qu[ée]bec City|Surrey|Laval|Halifax|London|Markham|Vaughan|Gatineau|Saskatoon|Kitchener|Longueuil|Burnaby|Windsor|Regina|Richmond Hill"
    "|Oakville|Burlington|Sherbrooke|Oshawa|Saguenay|L[ée]vis|Barrie|Abbotsford|Coquitlam|Trois-Rivi[èe]res|St\\.? Catharines|Guelph|Cambridge|Whitby|Kelowna|Kingston|Ajax|Terrebonne|Saanich|St\\.? John['’]s|Thunder Bay|Waterloo|Delta"
    "|Chatham|Red Deer|Kamloops|Brantford|Repentigny|Lethbridge|Nanaimo|Sudbury|Saint-Jean-sur-Richelieu|Moncton|Brossard|Saint John|Fredericton|Charlottetown|Drummondville|Saint-J[ée]r[ôo]me|Granby|Blainville|Rimouski|Victoriaville|Boucherville"
    "|Yellowknife|Whitehorse|Iqaluit|Dorval|Pointe-Claire|Joliette|Rouyn-Noranda|Val-d['’]Or|Sept-[ÎI]les|Mascouche|Vaudreuil-Dorion"
    "|New York|Chicago|Boston|Houston|Dallas|Atlanta|Seattle|Denver|Detroit|Philadelphia|San Francisco|Los Angeles|San Diego|Miami|Minneapolis|Memphis|Paris|Lyon|Marseille|Toulouse|Nantes|Bordeaux|Lille|Bruxelles|Brussels|Gen[èe]ve|Geneva|Zurich|Berlin|Munich|Madrid|Barcelona|Milan|Dublin|Amsterdam"
)
CITY = re.compile(rf"(?<![\w-])(?:{CITIES})(?![\w-])")


def cities(text: str) -> list[Span]:
    return [Span(m.start(), m.end(), "PLACE", 51, m.group()) for m in CITY.finditer(text)]


def named(text: str) -> list[Span]:
    """People recognized by a common first name or by the way they are addressed."""
    out = []
    for m in NAMED.finditer(text):
        group = "v" if m.group("v") else 0
        value = m.group(group)
        if value.split()[-1].casefold() in _NOT_NAMES:
            continue
        end = m.end(group) + len(re.match(r"(?:-\w+)*", text[m.end(group):]).group())
        out.append(Span(m.start(group), end, "PERSON", 62, text[m.start(group):end]))
    return out


def _tidy(text: str, start: int, end: int) -> tuple[int, int] | None:
    line = text.find("\n", start, end)
    if line > start:
        end = line
    while start < end and not text[start].isalnum():
        start += 1
    while end > start and not (text[end - 1].isalnum() or text[end - 1] == "."):
        end -= 1
    words = [(m.start() + start, m.end() + start) for m in re.finditer(r"[^\s]+", text[start:end])]

    def generic(a: int, b: int) -> bool:
        word = text[a:b].strip(".,:;()'’\"")
        if word[:1].islower() and word not in _PARTICLES and not re.search(r"[A-ZÀ-Þ]", word):
            return True  # an ordinary word the model took along
        word = word.casefold()
        word = re.sub(r"^[ld]['’]", "", word)
        return word in _NOT_NAMES or not word or word in {"the", "le", "la", "les", "de", "du", "des", "of", "and", "et", "this", "our", "your", "notre", "votre", "a", "an", "un", "une"}

    while words and generic(*words[0]):
        words.pop(0)
    while words and generic(*words[-1]):
        words.pop()
    if not words:
        return None
    end = words[-1][1]
    # A name does not stop in the middle of "Mille-Feuilles".
    end += len(re.match(r"(?:-?\w+)*", text[end:]).group())
    return words[0][0], end


@lru_cache(maxsize=1)
def _dictionary() -> frozenset[str]:
    """Ordinary English and French words, from the word lists that come with the language models."""
    if not available():
        return frozenset()
    analyzer, languages = _analyzer()
    words: set[str] = set()
    for lang in languages:
        nlp = analyzer.nlp_engine.nlp[lang]
        words |= nlp.Defaults.stop_words
        if "lemmatizer" not in nlp.pipe_names + nlp.disabled:
            continue
        lookups = nlp.get_pipe("lemmatizer").lookups
        for table in ("lemma_index", "lemma_exc"):
            if table in lookups.tables:
                for group in lookups.get_table(table).values():
                    words |= {nlp.vocab.strings[w] if isinstance(w, int) else w for w in group}
    return frozenset(w.casefold().replace("’", "'") for w in words)


_LITTLE_WORDS = set(
    """this that these those here there where when while what which who whom whose why how whether because although though since until unless upon onto into toward towards within without
    and but nor yet also then thus hence otherwise however moreover furthermore meanwhile instead yourself ourselves themselves itself himself herself someone anyone everyone nobody somebody
    english french spanish german italian chinese japanese canadian american british european quebec québec ontario canada quebecer québécois québécoise français française anglais anglaise canadien canadienne américain américaine européen européenne
    internet email online website ltd inc corp llc llp via etc cf vs re fw hello yours sincerely online offline onboarding kickoff startup startups app apps blog workflow workflows dashboard chatbot cybersecurity
    celui celle ceux celles ceci cela lequel laquelle lesquels lesquelles puisque quoique afin auquel duquel desquels aujourd'hui jusqu'à jusqu'au lorsqu puisqu quelqu""".split()
)
_ENDINGS = (("", ""), ("s", ""), ("es", ""), ("ies", "y"), ("ed", ""), ("ed", "e"), ("ing", ""), ("ing", "e"), ("ly", ""), ("e", ""), ("es", "e"), ("er", ""), ("er", "e"), ("aux", "al"), ("x", ""), ("'s", ""), ("s'", "s"),
    ("ez", "er"), ("ons", "er"), ("ent", "er"), ("ant", "er"), ("é", "er"), ("ée", "er"), ("és", "er"), ("ées", "er"), ("era", "er"), ("eront", "er"), ("issez", "ir"), ("issent", "ir"), ("issant", "ir"))
_CAPITAL_WORD = re.compile(r"(?<![\w@./-])[A-ZÀ-ÖØ-Þ][^\W\d_]+(?:[-'’][^\W\d_]+)*(?![\w@/]|\.\w)")
_BETWEEN = re.compile(r"[ \u00a0](?:(?:de|du|des|la|le|van|von|der|den|di|da|el|al|&)[ \u00a0]){0,2}")


def ordinary(word: str, unsure: bool = True) -> bool:
    """A word that stands in a dictionary, or is known to be no name. unsure is the answer when no dictionary is installed."""
    word = word.casefold().replace("’", "'")
    word = re.sub(r"^(?:l|d|j|m|n|s|t|c|qu|lorsqu|puisqu|quoiqu|jusqu)'|n't$|'(?:ll|re|ve|s)$", "", word)
    if len(word) < 3 or word in _NOT_NAMES or word in _COUNTRIES or word in _LITTLE_WORDS:
        return True
    pieces = [p for p in word.split("-") if p]
    if len(pieces) > 1:
        return all(ordinary(p, unsure) for p in pieces)
    listed = _dictionary()
    if not listed:
        return unsure
    return any(word.endswith(a) and word[: len(word) - len(a)] + b in listed for a, b in _ENDINGS)


def unknown(text: str, everyday: set[str] | frozenset[str] = frozenset()) -> list[Span]:
    """Capitalized words that no dictionary has. They are nearly always the name of somebody or something.

    everyday holds the words this document also writes in small letters: those are no names.
    """
    words = [(m.start(), m.end()) for m in _CAPITAL_WORD.finditer(text)]
    out, i = [], 0
    while i < len(words):
        run = [words[i]]
        while i + 1 < len(words) and _BETWEEN.fullmatch(text, run[-1][1], words[i + 1][0]):
            i += 1
            run.append(words[i])
        i += 1
        strange = [k for k, (a, b) in enumerate(run) if text[a:b].casefold() not in everyday and not ordinary(text[a:b]) and not (text[a:b].isupper() and b - a < 5)]
        if not strange:
            continue
        # Capitalized neighbours belong to the name, except everyday ones like "Employee".
        first, last = strange[0], strange[-1]
        while first > 0 and text[run[first - 1][0] : run[first - 1][1]].casefold() not in _NOT_NAMES and _starts_inside(text, run[first - 1][0]):
            first -= 1
        while last + 1 < len(run) and text[run[last + 1][0] : run[last + 1][1]].casefold() not in _NOT_NAMES:
            last += 1
        start, end = run[first][0], run[last][1]
        start += len(re.match(r"(?:[LDld]['’])?", text[start:end]).group())
        out.append(Span(start, end, "NAME", 20, text[start:end]))
    return out


def _starts_inside(text: str, at: int) -> bool:
    before = text[:at].rstrip()
    return bool(before) and before[-1] not in ".!?:;•\n\t"


def names(text: str, lang: str, everyday: set[str] | frozenset[str] = frozenset()) -> list[Span]:
    analyzer, languages = _analyzer()
    if not any(c.isupper() for c in text):
        return []
    out = []
    for r in analyzer.analyze(text, language=lang if lang in languages else languages[0], entities=list(KINDS)):
        kept = _tidy(text, r.start, r.end)
        if kept is None:
            continue
        start, end = kept
        value = text[start:end]
        kind, priority = KINDS[r.entity_type]
        if kind == "PERSON" and value.casefold() in _WORDS_AS_NAMES:
            continue
        letters = [c for c in value if c.isalpha()]
        if len(letters) < 2 or not any(c.isupper() for c in letters):
            continue
        if unicodedata.normalize("NFC", value).casefold() in _COUNTRIES:
            continue
        # A name that this document also writes in small letters is a defined term, like "License" or "Derivative Works".
        words = [w.strip(".,()'’\"").casefold() for w in value.split()]
        if priority < 60 and all(w in everyday or w in _NOT_NAMES or w in _PARTICLES for w in words):
            continue
        if kind == "PLACE" and len(words) == 1 and ordinary(value):
            continue  # real cities have their own list
        # "The Tenant" and "Le Locataire" are parties to a contract, not places.
        if " " not in value and re.search(r"\b(?:the|a|an|le|la|les|un|une|du|au|aux|des|each|any|chaque|tout)\s+$|\b[ld]['’]$", text[:start], re.I) and ordinary(value):
            continue
        if kind == "PERSON" and _ALL_FORBIDDEN.search(value):
            continue
        out.append(Span(start, end, kind, priority, value))
    return out
