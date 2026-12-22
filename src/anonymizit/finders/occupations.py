"""Words that name a job on their own, in English and French.

Only words that hardly ever mean anything else. "Driver", "guide" or "host" are left out,
because "cost driver" and "user guide" would go too. titles.py finds those from what stands around them.
"""

from __future__ import annotations

import re

_EN = """
accountant actuary acupuncturist administrator anaesthetist anesthesiologist anthropologist apprentice arborist archaeologist archivist armourer astronomer astronaut attorney auctioneer audiologist auditor
babysitter baker bailiff barber barista barrister bartender beautician biochemist biologist blacksmith boilermaker bookbinder bookkeeper botanist brewer bricklayer businessman businesswoman butcher butler
cabinetmaker cameraman captain cardiologist caregiver caretaker carpenter cartographer cashier caterer chambermaid chancellor chaplain chauffeur chemist chiropractor choreographer cinematographer coach cobbler columnist
comptroller concierge conservator constable cook copywriter coroner counsellor courier custodian deckhand demographer dentist dermatologist detective dietitian dietician dietitian diplomat dispatcher doorman dressmaker
drywaller ecologist economist electrician embalmer endocrinologist epidemiologist ergonomist esthetician farmer farrier filmmaker firefighter fisherman fishmonger florist flutist foreman forewoman forester framer fundraiser
gardener gastroenterologist geneticist geographer geologist geophysicist glazier goldsmith governess graphic\\ designer groundskeeper gunsmith gynecologist gynaecologist hairdresser handyman hairstylist historian homemaker horticulturist
housekeeper hydrologist hygienist illustrator immunologist inspector internist interpreter ironworker janitor jeweller jeweler journalist judge kinesiologist laboratory\\ technician labourer landscaper lawyer lecturer librarian lifeguard
linguist lobbyist locksmith logger longshoreman machinist magistrate mathematician mayor mechanic merchandiser metallurgist meteorologist microbiologist midwife millwright miner mortician musician nanny naturopath
neurologist neurosurgeon notary novelist nurse nutritionist obstetrician oncologist ophthalmologist optician optometrist orthodontist osteopath paediatrician painter paralegal paramedic pathologist pediatrician
pedicurist pharmacist phlebotomist photographer physician physicist physiologist physiotherapist pianist pilot pipefitter plasterer plumber podiatrist police\\ officer policeman policewoman politician porter postdoc postman
psychiatrist psychologist psychotherapist publicist radiographer radiologist rancher realtor receptionist rector referee registrar rheumatologist rigger roofer saleswoman salesman salesperson sculptor seamstress sheriff
shipbuilder shopkeeper sociologist solicitor sommelier soldier statistician steelworker stenographer stevedore stewardess stockbroker stockkeeper stonemason storekeeper superintendent surgeon surveyor tailor
tattooist taxidermist teacher telemarketer therapist tiler tinsmith toolmaker toxicologist translator treasurer trucker truck\\ driver bus\\ driver forklift\\ driver delivery\\ driver typist undertaker underwriter upholsterer urologist
usher valet orderly orderlies intern internship\ student trainee sales\ rep landowner groundsman wholesaler retailer veterinarian videographer vintner virologist waiter waitress warehouseman watchmaker welder winemaker woodworker zookeeper zoologist
"""
_EN_PAIRS = (
    r"(?:union|sales|service|patient|student|student\s+union|health|safety|customer\s+service|medical|legal|government|municipal|elected|field|labou?r)\s+(?:representative|delegate|steward|advocate|liaison|ombudsman)"
    r"|(?:managing|senior|junior|founding|equity|general|limited|audit|tax)\s+partner|(?:school|vice|deputy|acting)[- ]principal|(?:shop|floor|store|shift|team|crew|line|section|department|squad|tech|project)\s+(?:lead|leader|boss|chief|captain|head|steward|keeper)"
    r"|(?:bylaw|by-law|police|parole|probation|customs|immigration|privacy|ethics|loan|loans|fire|election|returning|benefits|information|health|safety|border|enforcement|welfare|press|liaison|duty|chief|medical)\s+officer"
    r"|(?:executive|personal|administrative|legal|medical|dental|teaching|research|virtual|office|clinical)\s+assistant(?:\s+to\s+(?:the\s+)?[A-Za-z]+(?:\s+[A-Z][a-z]+)?)?"
    r"|(?:assistant|associate|adjunct|full|visiting|emeritus)\s+professor|(?:board|bank|city|town|county|court|deputy|law|night|desk|data\s+entry|file|payroll|stock)\s+(?:clerk|teller|councillor|councilor|manager|trustee)"
    r"|(?:commercial|residential|real\s+estate|insurance|leasing|travel|literary|talent|estate|customs|mortgage|freight|ticket|call\s+cent(?:er|re))\s+(?:agent|broker|adjuster|appraiser)"
    r"|(?:grant|technical|copy|speech|staff|ghost|content|feature|script)\s+(?:writer|editor)|[a-z]{4,}\s+(?:liaison|ombudsman)"
    r"|chief\s+of\s+[a-z]{4,}(?:\s+(?:and|&)\s+[a-z]{4,})?|[a-z]{4,}['’]s\s+(?:agent|representative|assistant|counsel|lawyer|secretary)|(?:sales|service|account|field|union)\s+rep"
    r"|(?:social|case|support|youth|outreach|personal\s+support|child\s*care|day\s*care|factory|construction|farm|postal|shift|road|line|sheet\s+metal)\s+worker"
    r"|(?:machine|crane|forklift|heavy\s+equipment|switchboard|control\s+room|camera|plant)\s+operator|(?:owner|sole)[- ](?:operator|proprietor)|(?:claims|insurance)\s+(?:adjuster|examiner|handler)"
    r"|(?:security|crossing|prison|night)\s+guard|(?:head|line|pastry|sous|executive)[- ]chef|(?:product|process|scrum|harbour|station|web|head|quarter|post)\s?master|(?:head|physical\s+education|school|music)\s+(?:teacher|coach|nurse|cook|waiter)"
)
_FR = r"""
actuaire acupuncteur acupunctrice agriculteur agricultrice ambulancier ambulancière anesthésiste animateur animatrice anthropologue apiculteur apicultrice arboriculteur archéologue archiviste arpenteuse? artisane?
assembleur assembleuse audiologiste audioprothésiste avocate? bénévole bibliothécaire bijoutier bijoutière biochimiste biologiste botaniste boucher bouchère boulanger boulangère brasseur brasseuse brigadier brigadière
caissier caissière camionneuse? camionneur cardiologue cariste charpentier charpentière chauffeuse? chauffeur chercheuse? chercheur chimiste chiropraticien chiropraticienne chirurgien chirurgienne chroniqueur chroniqueuse coiffeur coiffeuse comptable
concierge conférencier conférencière conservateur conservatrice cordonnier cordonnière coroner couturier couturière couvreuse? couvreur cuisinier cuisinière débardeur débardeuse déménageur déménageuse dentiste dermatologue designer détective
diététicien diététicienne docker douanier douanière ébéniste économiste éducateur éducatrice électricien électricienne enseignante? entrepreneure? ergothérapeute esthéticien esthéticienne étalagiste ferblantier ferblantière fermier fermière
fleuriste forgeron forgeronne formatrice formateur fossoyeur géographe géologue gérante? graphiste greffier greffière horloger horlogère huissier huissière hygiéniste illustrateur illustratrice imprimeur imprimeuse infirmier infirmière informaticien informaticienne
infographiste journaliste juge kinésiologue kinésithérapeute laborantine? libraire linguiste maçonne? magasinier magasinière magistrate? maire mairesse manutentionnaire maraîcher maraîchère mécanicien mécanicienne médecin menuisier menuisière métallurgiste
météorologue mineuse? musicien musicienne naturopathe neurologue notaire nutritionniste oncologue ophtalmologiste opticien opticienne optométriste orthodontiste orthophoniste ostéopathe ouvrier ouvrière paramédic pâtissier pâtissière paysagiste pédiatre
peintre pharmacien pharmacienne photographe physicien physicienne physiothérapeute pilote plombier plombière podiatre policier policière pompier pompière postier postière préfet préfète professeure? programmeur programmeuse psychiatre psychologue psychothérapeute
puéricultrice radiologiste radiologue rédacteur rédactrice relationniste stagiaire doyenne? vice-doyen(?:ne)? aide-soignante? aide-comptable aide-cuisinier aide-cuisinière préposée?\ aux\ bénéficiaires apprentie? régisseure? répartiteur répartitrice réviseure? secrétaire sculpteur sculptrice serrurier serrurière serveur serveuse sociologue sommelier sommelière soudeur soudeuse statisticien statisticienne
sténographe styliste surintendante? surveillante? syndic tailleur tailleuse technologue téléphoniste thérapeute toiletteur toiletteuse traducteur traductrice traiteur trésorier trésorière tuteur tutrice urbaniste urologue vendeur vendeuse vérificateur vérificatrice
vétérinaire vidéaste vigile viticulteur viticultrice zoologiste PDG
"""
_FR_NOT_ALONE = {"serveur", "programmeur", "conservateur", "conservatrice", "brigadier", "docker", "traiteur", "pilote", "tailleur", "designer", "syndic", "entrepreneure?", "concierge", "ouvrier", "ouvrière", "formatrice", "tuteur", "tutrice", "mineuse?", "cuisinière", "assembleur"}
_EN_NOT_ALONE = {"judge", "pilot", "framer", "porter", "coach", "cook", "captain", "miner", "tiler", "logger", "usher", "apprentice", "referee", "baker", "brewer", "butler", "farmer", "nurse", "painter", "inspector", "forester", "courier", "chancellor", "mechanic", "interpreter", "administrator", "taylor", "tailor", "constable", "dispatcher", "registrar", "rector", "porter", "rigger", "gardener", "butcher", "barber"}
_FR_PAIRS = (
    r"(?:gérante?|adjointe?|agente?|conseill(?:er|ère)|associée?|cheffe?|chef|commis|courti(?:er|ère)|délégué(?:e)?|représentante?|inspect(?:eur|rice)|opérat(?:eur|rice)|infirmi(?:er|ère)|avocate?|ingénieure?|technicien(?:ne)?|travailleu(?:r|se)|enseignante?|médecin|professeure?|chargée? de cours)"
    r"[ -](?:de |d['’]|des |du |en |à la |à |au |aux )?(?!notre\b|votre\b|cette?\b|ce\b|la\b|le\b|les\b|l['’])[a-zà-öø-ÿ]{4,}(?:\s+(?:du|de la|des|de|en)\s+[a-zà-öø-ÿ]{4,})?"
    r"|responsable\s+(?!de\b|du\b|des\b|d['’]|envers\b|pour\b|et\b|ou\b|si\b|que\b)[a-zà-öø-ÿ]{5,}"
    r"|chargée? (?:de |d['’]|des )[a-zà-öø-ÿ]{4,}|mécanicien(?:ne)? de machines fixes"
    r"|(?:VP|V\.-P\.|vice-présidence|vice-présidente?)\s+(?:aux\s+|à la\s+|des\s+)?[A-ZÀ-Ý]?[a-zà-öø-ÿ]{4,}(?:\s+et\s+[A-ZÀ-Ý]?[a-zà-öø-ÿ]{4,})?"
)


def _alone(words: str, leave_out: set[str]) -> str:
    items = [w.replace("\0", r"\s+") for w in words.replace("\\ ", "\0").split()]
    return "|".join(sorted((i for i in dict.fromkeys(items) if i not in leave_out), key=len, reverse=True))


ALONE_EN = re.compile(rf"\b(?:{_alone(_EN, _EN_NOT_ALONE)})s?\b", re.I)
ALONE_FR = re.compile(rf"\b(?:{_alone(_FR, _FR_NOT_ALONE)})s?\b", re.I)
PAIRS_EN = re.compile(rf"\b(?:{_EN_PAIRS})s?\b", re.I)
PAIRS_FR = re.compile(rf"\b(?:{_FR_PAIRS})\b", re.I)
# The less certain ones count when an article or a possessive says "this person": "the principal must approve", "notre pilote".
_UNSURE_EN = "|".join(sorted(_EN_NOT_ALONE | {"principal", "director", "manager", "controller", "supervisor", "president", "partner", "secretary", "chair", "driver", "producer", "editor", "professor", "chef", "trustee", "commissioner", "minister"}, key=len, reverse=True))
_UNSURE_FR = "|".join(sorted(_FR_NOT_ALONE | {"direct(?:eur|rice)", "gestionnaire", "contrôleure?", "superviseure?", "chef(?:fe)?", "gérante?", "associée?", "adjointe?", "doyen(?:ne)?", "ministre", "commissaire"}, key=len, reverse=True))
ACTS_EN = re.compile(rf"\b(?:the|our|your|their|his|her|its|a|an|by|new|former)\s+(?P<v>{_UNSURE_EN})(?=\s+(?:must|shall|will|may|can|should|has|had|is|was|who|said|says|approves?|approved|signs?|signed|decides?|decided|reviews?|reviewed|told|asked|wrote|agreed|resigned|retired|left|joined|reports?|earns?|earned|receives?|received|and\s+the)\b|\s*[,.;)]|\s*$)", re.I)
ACTS_FR = re.compile(rf"\b(?:l['’]|(?:le|la|notre|votre|leur|son|sa|un|une|par|ancien(?:ne)?|nouve(?:au|lle))\s+)(?P<v>{_UNSURE_FR})(?=\s+(?:doit|devra|peut|pourra|a|avait|est|était|sera|qui|approuve|signe|décide|gagne|reçoit|et\s+l[ea])\b|\s*[,.;)]|\s*$)", re.I)
