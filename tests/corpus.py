"""Invented documents with known values planted in them, to measure what is missed.

Each set was run once before any rule was changed because of it, and "unseen" gave the first-try numbers
in docs/accuracy.md. The rules have since been fixed for all of them. For a new honest number, write a new set
with other names, titles, number styles and sentences, and run it once.
"""

from __future__ import annotations

import io
import random
from dataclasses import dataclass, field
from pathlib import Path

from fonts import FONT
from PIL import Image, ImageDraw, ImageFont

PEOPLE = [
    "Marie Tremblay", "Paul Gagnon", "Élodie Gagné", "Jean-Luc Bélanger", "Priya Raghunathan", "Oluwaseun Adeyemi", "Nguyen Thi Hoa", "Sarah O'Connell", "Dmitri Volkov",
    "Karine St-Onge", "Mohamed El Amrani", "Gertrude Pelham", "Yuki Tanaka", "Marc-André Lefebvre", "Imani Okafor", "Bartholomew Finch", "Solène Marchetti", "Tobias Rennick", "Xiu Ying Zhao", "Fabienne Desrosiers",
]
COMPANIES = [
    "Boreal Freight Demo Inc.", "Northwind Sample Ltd.", "Fournitures Exemple inc.", "Zentrix Robotics Corp.", "Transport Boréal Démo ltée", "Halcyon Bakery Group", "Quillfeather Partners LLP", "Groupe Mirador Fictif",
    "Tamarack Dental Studio", "Ventures Lumenova", "Pinegrove Textiles Limited", "Atelier Corbeau-Bleu s.e.n.c.", "Osprey & Dunmore LLC", "Kestrel Analytics", "Coopérative Val-Imaginaire",
]
TITLES_EN = ["Chief Financial Officer", "Vice President, Operations", "plant director", "senior project manager", "Accounts Payable Manager", "Director of Human Resources", "yard supervisor", "General Counsel", "Lead Data Engineer", "warehouse coordinator"]
TITLES_FR = ["directrice des finances", "vice-présidente, Opérations", "chef de projet", "gestionnaire de comptes", "directeur général adjoint", "ingénieure en logiciel", "coordonnatrice des ressources humaines", "contremaître de chantier", "conseiller juridique", "responsable des achats"]
STREETS_EN = ["4120 Example Street, Suite 200", "88 Invented Avenue", "1507 Old Mill Road", "12-340 Larkspur Crescent", "9 Harbour Way"]
STREETS_FR = ["4120, rue Fictive", "77 boulevard des Inventions", "1250, chemin du Lac-Imaginaire", "15 avenue de l'Exemple", "300, boul. Saint-Exemple Est"]
CITIES = ["Toronto", "Montréal", "Laval", "Halifax", "Sherbrooke", "Winnipeg"]
POSTAL = ["M5V 2T6", "H7N 1A1", "J1H 4B2", "B3H 0A9", "R3C 1E4"]

SETS = {
    "dev": {
        "en": [
            "This Agreement is made on {date} between {company} and {company2}.",
            "{person}, {title}, will be paid a base salary of {amount} per year plus a {percent} bonus.",
            "Contract {ref} was signed for a total of {amount}.",
            "Please send the invoice to {company}, {street}, {city}, {postal}.",
            "Questions? Call {person} at {phone} or write to {email}.",
            "{company} has {count} and reported revenue of {amount} last year.",
            "The {title} approved invoice no. {invoice} on {date}.",
            "Kickoff with {company} was led by {person} in {city}.",
        ],
        "fr": [
            "La présente entente est conclue le {date} entre {company} et {company2}.",
            "{person}, {title}, recevra un salaire annuel de {amount} et une prime de {percent}.",
            "Le contrat {ref} a été signé pour un montant total de {amount}.",
            "Veuillez envoyer la facture à {company}, {street}, {city} {postal}.",
            "Pour toute question, joindre {person} au {phone} ou à {email}.",
            "{company} compte {count} et a déclaré des revenus de {amount} l'an dernier.",
            "La {title} a approuvé la facture no {invoice} le {date}.",
        ],
    },
    "held": {
        "en": [
            "Further to our call, {company2} accepts the revised price of {amount}, valid until {date}.",
            "Reporting to the {title}, you will join the {city} team on {date}.",
            "Attendees: {person}, {person2} ({company}).",
            "Remit payment to {company}, account {invoice}, quoting PO {ref}.",
            "Since {date}, {person} has overseen {count} for {company}.",
            "{company2} owns {percent} of {company}; the remainder is held by {person2}.",
            "Ship to: {street}, {city} {postal}. Receiving contact {person}, {phone}.",
            "As discussed, {person} (cc {email}) wants the discount raised to {percent}.",
            "Prepared by {person} for {company}",
            "Case study: how {company} saved {amount} in one quarter",
            "Dear {person}, thank you for choosing {company2}.",
            "The incident at the {company} site was reported by the {title}, {person2}.",
        ],
        "fr": [
            "Suite à notre appel, {company2} accepte le prix révisé de {amount}, valide jusqu'au {date}.",
            "Sous l'autorité de la {title}, vous vous joindrez à l'équipe de {city} le {date}.",
            "Présences : {person}, {person2} ({company}).",
            "Payer à l'ordre de {company}, compte {invoice}, bon de commande {ref}.",
            "Depuis le {date}, {person} supervise {count} pour {company}.",
            "{company2} détient {percent} de {company}; le solde appartient à {person2}.",
            "Livrer au {street}, {city} {postal}. Contact : {person}, {phone}.",
            "Préparé par {person} pour {company}",
            "Bonjour {person}, merci d'avoir choisi {company2}.",
            "L'incident survenu chez {company} a été signalé par {person2}, {title}.",
        ],
    },
}
FRESH = {
    "people": ["Anselm Okoro", "Wilhelmina Achterberg", "Thanh Pham", "Ioana Dragomirescu", "Kwame Boateng", "Ségolène Quintal", "Bjorn Halvorsen", "Lakshmi Venkataraman", "Zoltan Kerekes", "Régine Thibodeau"],
    "companies": ["Marrowstone", "Lumen Orchard", "Vertige Boréal", "Cobalt Fern Logistics", "Maison Tournesol", "Ironvale", "Petrichor Foods", "Clinique du Vieux-Moulin", "BlueKiln", "Novaterre"],
    "titles_en": ["Head of People", "assistant controller", "Regional Sales Lead", "site foreman", "chair of the audit committee", "scrum master", "night shift nurse", "VP Growth", "loan officer", "deputy registrar"],
    "titles_fr": ["cheffe de cabinet", "préposée aux bénéficiaires", "associée principale", "répartiteur de nuit", "administrateur de systèmes", "greffière adjointe", "courtier hypothécaire", "directeur du Nord-Est", "technicienne en paie", "cadre supérieure"],
    "street_en": ["Unit 4, 19 Quarry Lane", "2200-1055 Sample Street West", "6 St. Brendan's Terrace", "PO Box 881", "31B Upper Mews Road"],
    "street_fr": ["C.P. 88", "6, place des Fauvettes", "19-B, rue de la Vieille-Forge", "2020, 3e Avenue", "455, rang Double"],
    "amount_en": ["$1.2M", "US$3,400", "$42k", "two hundred thousand dollars", "3,150.75 USD", "CA$ 18,000", "$950", "4.75 million dollars"],
    "amount_fr": ["1,2 M$", "3 400 $ US", "42 k$", "deux cent mille dollars", "18 000 $ CA", "950 $", "4,75 millions de dollars", "75 000 dollars"],
    "date_en": ["Sept. 9", "the 3rd of May 2025", "03/05/2025", "14 June 2024", "June 2025", "2025/11/02"],
    "date_fr": ["1er juin 2025", "le 9 sept. 2024", "2025-11-02", "03/05/2025", "juin 2025", "14 juillet"],
    "ref": ["WO#44-1902", "500-11-060355-224", "7Q-118", "BX-2290/1", "INV00231", "T-1882-24"],
    "count_en": ["37 people", "4 plants", "1,150 employees", "12 delivery trucks"],
    "count_fr": ["37 personnes", "4 usines", "1 150 employés", "12 camions"],
}
SETS["fresh"] = {
    "en": [
        "{company} walked away from the {company2} deal when the price hit {amount}.",
        "Minutes: {person} (chair), {person2}, regrets from the {title}.",
        "{person2} joined {company2} as {title} on {date}.",
        "We budgeted {amount} but the final bill, file {ref}, came to more.",
        "Per {person}, the {percent} rebate ends {date}.",
        "Mail the originals to {street}, {city} {postal}.",
        "{company} runs {count} out of {city}.",
        "If {company2} misses the target, {person} may waive the {amount} penalty.",
        "Reference {ref}: complaint filed against {person2}, {title} at {company}.",
        "{person}'s severance equals {amount}, less {percent} already paid.",
        "Text {phone} or email {email} before {date}.",
        "Why {company} chose us over {company2}",
    ],
    "fr": [
        "{company} s'est retirée de la vente à {company2} lorsque le prix a atteint {amount}.",
        "Procès-verbal : {person} (présidence), {person2}, absence de la {title}.",
        "{person2} s'est jointe à {company2} à titre de {title}, {date}.",
        "Nous avions prévu {amount}, mais la note finale, dossier {ref}, est plus élevée.",
        "Selon {person}, le rabais de {percent} prend fin {date}.",
        "Postez les originaux au {street}, {city} {postal}.",
        "{company} exploite {count} à partir de {city}.",
        "Si {company2} rate la cible, {person} peut renoncer à la pénalité de {amount}.",
        "Référence {ref} : plainte visant {person2}, {title} chez {company}.",
        "L'indemnité de {person} équivaut à {amount}, moins {percent} déjà versés.",
        "Textez au {phone} ou écrivez à {email} avant {date}.",
        "Pourquoi {company} nous a choisis plutôt que {company2}",
    ],
}
FINAL = {
    "people": ["Rosalind Vandermeer", "Tariq Haddad", "Maëlle Courtemanche", "Pilar Echeverría", "Gordon McAllister", "Agnieszka Wróbel", "Chidi Nwosu", "Étienne Laframboise", "Hyun-woo Park", "Delphine Arsenault", "Rohan Mehta", "Astrid Lindqvist"],
    "companies": ["Thistle & Crane", "Hollowbrook Capital", "Bleu Tonnerre", "Sundial Mechanical Ltd.", "Aqueduc Conseil", "Redpoll Media", "Brindleway", "Les Entreprises Pivoine", "Oxbow Rail Services", "Kitewood Pharma", "Traiteur Mille-Feuilles", "Greywacke Mining Corp."],
    "titles_en": ["Chief Revenue Officer", "payroll supervisor", "managing partner", "union representative", "process safety engineer", "executive assistant to the CEO", "store manager", "treasurer", "Director, Investor Relations", "physiotherapist", "principal", "bylaw officer"],
    "titles_fr": ["directrice générale", "chef d'équipe", "agent immobilier", "trésorière", "ingénieur de procédés", "adjointe administrative", "responsable de la paie", "infirmière clinicienne", "avocat-conseil", "gérant de magasin", "notaire", "VP Ventes"],
    "street_en": ["Suite 1900, 55 Lantern Square", "742 County Road 12", "18 The Esplanade", "3rd Floor, 210 Foundry Lane", "905 Pretend Blvd. NW"],
    "street_fr": ["1000, rue du Moulin-Inventé, bureau 300", "56, côte des Merles", "8, impasse Jolie", "2405, route 132 Ouest", "71, quai des Brumes"],
    "amount_en": ["$2,450,000", "$87.5 million", "EUR 12,900", "$19.99", "$310K", "£6,250", "half a million dollars", "$64,000.00"],
    "amount_fr": ["2 450 000 $", "87,5 M$", "12 900 €", "19,99 $", "310 k$", "un demi-million de dollars", "64 000,00 $", "6 250 $ CAN"],
    "date_en": ["January 9th, 2026", "9 Jan 2026", "Q3 2025", "11/30/2025", "Tuesday, March 4", "2024-07-19"],
    "date_fr": ["le 9 janvier 2026", "mardi 4 mars", "T3 2025", "30/11/2025", "19 juill. 2024", "2024-07-19"],
    "ref": ["CLM-0093841", "RFP 2025-17", "SO-55120-B", "C.A. 2024-311", "HR/2025/0098", "LOT-77Z3"],
    "count_en": ["212 staff", "a fleet of 48 trucks", "6 warehouses", "3,400 customers"],
    "count_fr": ["212 employés", "une flotte de 48 camions", "6 entrepôts", "3 400 clients"],
}
SETS["final"] = {
    "en": [
        "Following the site visit on {date}, {person} recommended that {company} replace the roof.",
        "{company2} was awarded the work for {amount} (see {ref}).",
        "Your new salary of {amount} takes effect {date}, {person}.",
        "The claim {ref} concerns an injury suffered by {person2}, {title}.",
        "Both {company} and {company2} declined to comment.",
        "{person} reports to {person2}, our {title}.",
        "Head office: {street}, {city} {postal}",
        "Net debt fell to {amount}, or {percent} of sales.",
        "With {count}, {company} is the largest tenant in {city}.",
        "Regards, {person}",
        "The {title} must approve anything above {amount}.",
        "Contact our agent at {phone}; written notices go to {email}.",
        "Lunch with {person2} moved to {date}",
        "Under the settlement, {company2} pays {person} {amount} and admits nothing.",
    ],
    "fr": [
        "À la suite de la visite du {date}, {person} a recommandé à {company} de refaire la toiture.",
        "{company2} a obtenu le contrat pour {amount} (voir {ref}).",
        "Votre nouveau salaire de {amount} entre en vigueur {date}, {person}.",
        "La réclamation {ref} porte sur une blessure subie par {person2}, {title}.",
        "{company} et {company2} ont refusé de commenter.",
        "{person} relève de {person2}, {title}.",
        "Siège social : {street}, {city} {postal}",
        "La dette nette a reculé à {amount}, soit {percent} des ventes.",
        "Avec {count}, {company} est le plus grand locataire à {city}.",
        "Cordialement, {person}",
        "Toute dépense de plus de {amount} doit être approuvée par notre {title}.",
        "Joignez notre agent au {phone}; les avis écrits vont à {email}.",
        "Dîner avec {person2} reporté au {date}",
        "Selon le règlement, {company2} verse {amount} à {person} sans rien admettre.",
    ],
}
PROOF = {
    "people": ["Cordelia Ashgrove", "Ibrahim Traoré", "Noëlla Turcotte", "Svetlana Morozova", "Desmond O'Hare", "Mei-Ling Chow", "Réal Charbonneau", "Fernanda Lima", "Gurpreet Dhillon", "Aurèle Saint-Amour", "Beatrix van der Hoek", "Kofi Asante"],
    "companies": ["Saltmarsh Foods Inc.", "Culver & Nye", "Fonderie Grondin", "Skylark Dental", "Mistral Énergie", "Harrowgate Insurance", "Papeterie Lunaire inc.", "Tesselade", "Northfork Lumber Co.", "Clinique Aurore", "Wexcombe Holdings", "Groupe Sablier"],
    "titles_en": ["Chief Nursing Officer", "groundskeeper", "corporate secretary", "field service technician", "head of procurement", "bus driver", "Senior Counsel", "tenant liaison", "vice-chair of the board", "grant writer", "customs broker", "team lead"],
    "titles_fr": ["directeur des opérations", "soudeuse", "secrétaire générale", "chef cuisinier", "agente de recouvrement", "chauffeur d'autobus", "conseillère en placement", "présidente du conseil", "régisseur", "chargé de projet", "mécanicien de machines fixes", "archiviste"],
    "street_en": ["14 Copperfield Mews", "Bldg C, 3300 Imaginary Pkwy", "R.R. 2", "67 Upper Canada Drive, Unit 5B", "1 Yonder Place"],
    "street_fr": ["320, rang Saint-Fictif", "12 bis, rue des Glaïeuls", "4500, autoroute des Songes", "89, montée du Clocher", "500, place du Marché-Rêvé, 4e étage"],
    "amount_en": ["$7,315.42", "$3.4B", "15,000 euros", "$0.08", "$22 million", "thirty-five thousand dollars", "USD 1.1 million", "$5k"],
    "amount_fr": ["7 315,42 $", "3,4 G$", "15 000 euros", "0,08 $", "22 millions $", "trente-cinq mille dollars", "1,1 million de dollars", "5000$"],
    "date_en": ["the 21st of August", "Aug 21, 2024", "21-Aug-2024", "fiscal 2024", "8/21/24", "mid-August 2024"],
    "date_fr": ["le 21 août", "21-08-2024", "l'exercice 2024", "21/08/24", "la mi-août 2024", "le jeudi 21 août 2024"],
    "ref": ["PRJ_2024_019", "Lot 4 417 902", "CV-24-00718532", "2024.118", "K9042", "AB/77/2024"],
    "count_en": ["58 nurses", "11 branches", "some 900 tenants", "two factories"],
    "count_fr": ["58 infirmières", "11 succursales", "quelque 900 locataires", "deux usines"],
}
SETS["proof"] = {
    "en": [
        "{person} asked us to move the hearing to {date}.",
        "{company} owes {company2} {amount} for work done in {city}.",
        "Employee {person2}, {title}, received a written warning on {date}.",
        "Tender {ref} closed with {company} as the low bidder at {amount}.",
        "Our {title} will call {person} back at {phone}.",
        "The premises at {street}, {city} {postal} are leased to {company2}.",
        "Margins slipped to {percent} after {company} raised prices.",
        "Thanks to {person}, {company2} now serves {count}.",
        "Send a copy to {person2} ({email}).",
        "Interest runs at {percent} from {date} until paid.",
        "In file {ref}, the {title} found no fault with {company}.",
        "Sold to {company2}: 3 pallets, {amount}",
        "{person} and {person2} have worked together since {date}.",
        "{company} bought its rival {company2} for {amount}",
    ],
    "fr": [
        "{person} nous a demandé de reporter l'audience à {date}.",
        "{company} doit {amount} à {company2} pour des travaux faits à {city}.",
        "{person2}, {title}, a reçu un avertissement écrit, {date}.",
        "L'appel d'offres {ref} s'est conclu avec {company} comme plus bas soumissionnaire, à {amount}.",
        "Notre {title} rappellera {person} au {phone}.",
        "Les lieux situés au {street}, {city} {postal} sont loués à {company2}.",
        "Les marges ont glissé à {percent} après la hausse des prix chez {company}.",
        "Grâce à {person}, {company2} sert maintenant {count}.",
        "Envoyez une copie à {person2} ({email}).",
        "L'intérêt court à {percent} jusqu'au paiement complet.",
        "Dans le dossier {ref}, {company} n'a commis aucune faute.",
        "Vendu à {company2} : 3 palettes, {amount}",
        "{person} et {person2} travaillent ensemble depuis {date}.",
        "{company} a acheté sa rivale {company2} pour {amount}",
    ],
}
UNSEEN = {
    "people": ["Theodora Blackwood", "Yannick Desruisseaux", "Amara Diallo", "Lorne Pickering", "Xavier Montpetit", "Harpreet Gill", "Ulrike Baumgartner", "Joséphine Lachance", "Dariusz Kowalczyk", "Candice Whitehorn", "Félicité Bérubé", "Tomás Rivera"],
    "companies": ["Pemberline Group", "Oakhaven Legal", "Déneigement Boréalis", "Silver Heron Capital", "Crémerie du Coin", "Vantora", "Hudson & Pike Architects", "Imprimerie Sansregret", "Glasswing Software", "Les Fermes Valmont", "Tidewater Marine Ltd.", "Éditions Passerose"],
    "titles_en": ["Chief of Surgery", "landlord's agent", "assistant superintendent", "data protection officer", "crane operator", "Head Librarian", "sales rep", "board treasurer", "interim CEO", "quality lead", "hospital orderly", "partner"],
    "titles_fr": ["doyenne", "chef des achats", "aide-soignante", "opérateur de grue", "directrice adjointe", "agent de sécurité", "conseiller municipal", "responsable qualité", "stagiaire", "vice-doyen", "commis de bureau", "PDG par intérim"],
    "street_en": ["2-88 Harbourfront Row", "RR 3, Site 12, Box 40", "9 1/2 Mill Street", "The Annex, 400 Kingsway Crt", "Level 7, 60 Pearl St. E."],
    "street_fr": ["45, rue Sainte-Inventée Ouest, app. 12", "3, carré des Tilleuls", "1111, boul. du Faux-Pont, local 2", "27, croissant Bellevue", "case postale 455"],
    "amount_en": ["$1,000,000.00", "$250/hour", "CAD$72,500", "1.5M USD", "$33.6K", "$2-3 million", "ninety dollars", "$120.50"],
    "amount_fr": ["1 000 000,00 $", "250 $/h", "72 500 $CAD", "1,5 M$ US", "33,6 k$", "2 à 3 millions de dollars", "quatre-vingt-dix dollars", "120,50 $"],
    "percent_en": ["2.75%", "30 percent", "150 bps", "8 1/2%", "110%"],
    "percent_fr": ["2,75 %", "30 pour cent", "150 points de base", "8 ½ %", "110 %"],
    "date_en": ["Dec. 1st, 2025", "1 December", "December 2025", "2025.12.01", "Monday the 1st of December", "FY2025-26", "12-01-2025", "winter 2025"],
    "date_fr": ["le 1er décembre 2025", "1er déc.", "décembre 2025", "2025.12.01", "le lundi 1er décembre", "l'exercice 2025-2026", "01-12-2025", "l'hiver 2025"],
    "ref": ["Matter 11-4820", "QC-2025-00417-B", "SN 4471-QX-09", "JIRA-8841", "PIN 04417-0092", "Case 3:24-cv-01187"],
    "count_en": ["1,870 patients", "a crew of 9", "46 stores", "around 2,000 subscribers"],
    "count_fr": ["1 870 patients", "une équipe de 9", "46 magasins", "environ 2 000 abonnés"],
}
SETS["unseen"] = {
    "en": [
        "Please welcome {person}, who starts as {title} at {company} on {date}.",
        "{company2} disputes the charge of {amount} under {ref}.",
        "We met {person2} at the {city} office to talk about the {amount} shortfall.",
        "According to {person}, sales at {company} dropped {percent} in one season.",
        "Deliver to {street}, {city}, {postal}, attention {person2}.",
        "My lawyer, {person}, wrote to {company2} on {date} about {ref}.",
        "The {title} earns {amount}; the previous one earned less.",
        "{company} looks after {count} and wants to grow by {percent}.",
        "{person2} (tel. {phone}, {email}) is away until {date}.",
        "If the {title} is absent, {person} signs for {company}.",
        "Interview with {person2}, {title}, {company2}",
        "Loan of {amount} at {percent}, secured by the building at {street}.",
        "{company}, {company2} and the City of {city} share the cost.",
        "P.S. {person} says hello.",
    ],
    "fr": [
        "Souhaitez la bienvenue à {person}, qui devient {title} chez {company}, {date}.",
        "{company2} conteste les frais de {amount} au titre de {ref}.",
        "Nous avons vu {person2} au bureau de {city} pour parler du manque à gagner de {amount}.",
        "Selon {person}, les ventes de {company} ont chuté de {percent} en une saison.",
        "Livrez au {street}, {city}, {postal}, à l'attention de {person2}.",
        "Mon avocat, {person}, a écrit à {company2} au sujet de {ref}, {date}.",
        "Le poste de {title} est payé {amount}; c'est plus qu'avant.",
        "{company} s'occupe de {count} et veut croître de {percent}.",
        "{person2} (tél. {phone}, {email}) est en congé.",
        "En l'absence de {person2}, {person} signe pour {company}.",
        "Entrevue avec {person2}, {title}, {company2}",
        "Prêt de {amount} à {percent}, garanti par l'immeuble du {street}.",
        "{company}, {company2} et la Ville de {city} partagent les coûts.",
        "P.-S. {person} vous salue.",
    ],
}
# Many job titles and company names made of ordinary words. Written to measure GLiNER, before it was added.
ROLES = {
    "people": ["Clementina Asare", "Bastien Rocheleau", "Oksana Petrenko", "Dashiell Crane", "Mireya Santoro", "Thaddeus Nkemelu", "Anouk Verreault", "Haruto Ishikawa", "Winifred Ashby", "Laurier Desmarais", "Zeynep Aksoy", "Philémon Garneau", "Saoirse Kilbride", "Emeka Obi", "Capucine Morel", "Gustav Lindholm", "Rukhsana Mirza", "Edmond Lacasse", "Tamsin Holloway", "Ignacio Ferreyra"],
    "companies": ["Halvorsen Pumps Ltd.", "Brumeline", "Ottercrest Holdings", "Les Aliments Fortier-Gale", "Quanterra Labs", "Sylvanor inc.", "Dorvane Steel", "Peakwise", "High Tide Seafood", "Golden Oak Furniture", "Fast Lane Couriers", "Simple Table Foods", "Bonne Route", "Les Trois Clochers", "Jardin Secret", "Bois Franc Meubles", "Clear Sky Roofing", "White Horse Transit"],
    "titles_en": ["Chief Commercial Officer", "director of nursing", "EVP Risk", "recruitment consultant", "database administrator", "pastry cook", "Head of Legal Affairs", "branch manager", "bulldozer operator", "vice-dean", "sustainability officer", "Salesforce administrator", "senior pension analyst", "court clerk", "cost estimator", "delivery manager", "Area Manager, Prairies", "dock supervisor", "compensation analyst", "tendering officer", "duty manager", "security architect", "general manager", "accounts receivable clerk", "partnership manager", "school trustee", "knowledge manager", "operational auditor", "urban planner", "actuarial analyst", "turnaround manager", "category manager", "graphic artist", "divisional controller", "VP Supply Chain", "insurance broker", "millwright foreman", "medical secretary", "volunteer coordinator", "occupational therapist", "transformation lead", "treasury analyst", "production scheduler", "first officer", "sub-editor", "service desk lead", "reliability engineer", "board secretary", "portfolio manager", "site administrator"],
    "titles_fr": ["cheffe de la direction commerciale", "directeur des soins infirmiers", "PVP Risques", "conseillère en recrutement", "administratrice de bases de données", "cuisinier pâtissier", "chef des affaires juridiques", "directrice de succursale", "conducteur de bouteur", "vice-doyenne", "agent de développement durable", "administrateur Salesforce", "analyste principale en régimes de retraite", "greffier de la cour", "estimatrice de coûts", "gestionnaire de livraison", "chef de secteur, Prairies", "superviseure de quai", "analyste de la rémunération", "agente aux appels d'offres", "directeur de garde", "architecte en sécurité", "directrice générale adjointe", "commis aux comptes clients", "gestionnaire de partenariats", "commissaire scolaire", "gestionnaire des connaissances", "auditeur opérationnel", "urbaniste principale", "analyste en actuariat", "responsable du redressement", "gestionnaire de catégorie", "artiste graphique", "contrôleuse divisionnaire", "VP Chaîne d'approvisionnement", "courtière d'assurance", "contremaître mécanicien", "secrétaire médicale", "coordonnateur des bénévoles", "ergothérapeute principale", "cheffe de la transformation", "analyste de trésorerie", "ordonnancier de production", "premier officier", "secrétaire de rédaction", "chef du centre de services", "ingénieur en fiabilité", "secrétaire du conseil", "gestionnaire de portefeuille", "administrateur de site"],
    "city": ["Guelph", "Saguenay", "Whitehorse", "Matane", "Penticton", "Tadoussac", "Lethbridge", "Granby"],
}
SETS["roles"] = {
    "en": [
        "{person} ({title}) will chair the call.",
        "Ask the {title} for the signed copy.",
        "{company} disputes the claim made by {person}.",
        "On leave: {person}, {title}",
        "{company2} appointed {person} as {title}.",
        "The {title} at {company} wants a refund.",
        "{person} drove to {city} to see the {company2} plant.",
        "A {title} earns more here than at {company2}.",
        "Without the {title}, nobody at {company} can approve it.",
        "{company} beat {company2} on price in {city}.",
        "{person} once worked as {title} in {city}.",
        "Please forward this to {person} and to {company}.",
    ],
    "fr": [
        "{person} ({title}) présidera l'appel.",
        "Demandez la copie signée à {title}.",
        "{company} conteste la réclamation de {person}.",
        "En congé : {person}, {title}",
        "{company2} a nommé {person} au poste de {title}.",
        "{title} de {company}, {person} veut un remboursement.",
        "{person} s'est rendu à {city} pour voir l'usine de {company2}.",
        "Le salaire pour {title} est plus élevé ici que chez {company2}.",
        "Sans {title}, personne chez {company} ne peut l'approuver.",
        "{company} a battu {company2} sur le prix à {city}.",
        "{person} a déjà travaillé comme {title} à {city}.",
        "Veuillez transmettre ceci à {person} et à {company}.",
    ],
}
SCENES = {"fresh": FRESH, "final": FINAL, "proof": PROOF, "unseen": UNSEEN, "roles": ROLES}
PLAIN_FINAL = {
    "en": ["Rain delayed the concrete pour, so the schedule slipped a little.", "The Agreement renews every year unless a Party objects.", "Please read the Safety Manual before entering the plant.", "Customers told us the new portal is easier to use.", "Section 4 describes how changes are approved."],
    "fr": ["La pluie a retardé le coulage du béton, et le calendrier a glissé un peu.", "L'Entente se renouvelle chaque année, sauf si une Partie s'y oppose.", "Veuillez lire le Manuel de sécurité avant d'entrer dans l'usine.", "Les clients trouvent le nouveau portail plus facile à utiliser.", "La section 4 décrit comment les changements sont approuvés."],
}
PLAIN_PROOF = {
    "en": ["Snow removal is included from the first storm of the season.", "The Tenant repairs any damage it causes.", "Minor defects do not delay acceptance.", "All staff complete the First Aid course.", "Keep this letter with your records."],
    "fr": ["Le déneigement est inclus dès la première tempête.", "Le Locataire répare les dommages qu'il cause.", "Les défauts mineurs ne retardent pas l'acceptation.", "Tout le personnel suit le cours de Premiers soins.", "Conservez cette lettre dans vos dossiers."],
}
PLAIN_UNSEEN = {
    "en": ["Late payments carry interest at the rate set out in Schedule A.", "Visitors sign in at the front desk and wear a badge.", "The Borrower gives notice before any early repayment.", "Our team tested the new process twice and found no problem.", "Remember to back up your files every Friday."],
    "fr": ["Les paiements en retard portent intérêt au taux prévu à l'annexe A.", "Les visiteurs s'inscrivent à la réception et portent un insigne.", "L'Emprunteur donne un préavis avant tout remboursement anticipé.", "Notre équipe a essayé le nouveau processus deux fois sans problème.", "Pensez à sauvegarder vos fichiers chaque vendredi."],
}
PLAIN_ROLES = {
    "en": [
        "Shipping costs rose faster than expected.",
        "The Licensee may not copy the Software.",
        "Accounting closes the books on Tuesday.",
        "Handle glass parts with gloves.",
        "The purchasing policy applies to every branch.",
        "Our legal team has no comment.",
        "Engineering tested the valve twice.",
        "A supervisor code unlocks the screen.",
        "The Contractor cleans the site each evening.",
        "Lunch is served in the main hall.",
        "The master key hangs behind the door.",
        "Two agents of corrosion were found in the pipe.",
        "The executive floor is being painted.",
        "Consulting hours are listed online.",
        "Dispatch notes travel with the goods.",
        "The cleaning product must be diluted.",
        "Every login is recorded.",
        "The staff survey opens on Monday.",
        "Human resources moved to the second floor.",
        "The project partner network keeps growing.",
        "Production stops during the inventory count.",
        "The captain's table is reserved.",
        "The analyst report can be downloaded.",
        "Print one label for each box.",
        "The nursing home has a new roof.",
        "Spare filters are in the lower drawer.",
        "Policy changes take effect in spring.",
        "The operator panel shows a red light.",
        "Operations will be slower in winter.",
        "The teaching material is free.",
    ],
    "fr": [
        "Les coûts d'expédition ont augmenté plus vite que prévu.",
        "Le Licencié ne peut pas copier le Logiciel.",
        "La comptabilité ferme les livres mardi.",
        "Manipulez les pièces de verre avec des gants.",
        "La politique d'achat vise chaque succursale.",
        "Notre équipe juridique n'a aucun commentaire.",
        "L'ingénierie a testé la valve deux fois.",
        "Un code de superviseur déverrouille l'écran.",
        "L'Entrepreneur nettoie le chantier chaque soir.",
        "Le dîner est servi dans la grande salle.",
        "La clé maîtresse est accrochée derrière la porte.",
        "Deux agents de corrosion ont été trouvés dans le tuyau.",
        "L'étage de la direction est en peinture.",
        "Les heures de consultation sont affichées en ligne.",
        "Les bons de livraison voyagent avec la marchandise.",
        "Le produit de nettoyage doit être dilué.",
        "Chaque connexion est enregistrée.",
        "Le sondage du personnel ouvre lundi.",
        "Les ressources humaines ont déménagé au deuxième étage.",
        "Le réseau de partenaires du projet continue de croître.",
        "La production arrête pendant l'inventaire.",
        "La table du capitaine est réservée.",
        "Le rapport d'analyste peut être téléchargé.",
        "Imprimez une étiquette pour chaque boîte.",
        "La maison de soins a un nouveau toit.",
        "Les filtres de rechange sont dans le tiroir du bas.",
        "Les changements de politique entrent en vigueur au printemps.",
        "Le panneau de l'opérateur affiche un voyant rouge.",
        "Les opérations seront plus lentes en hiver.",
        "Le matériel d'enseignement est gratuit.",
    ],
}
PLAINS = {"final": PLAIN_FINAL, "proof": PLAIN_PROOF, "unseen": PLAIN_UNSEEN, "roles": PLAIN_ROLES}
PLAIN = {
    "en": ["The supplier shall deliver the work described below.", "Each party keeps the information it receives confidential.", "Next steps are listed at the end of this document.", "Quality checks happen before every delivery.", "Either party may end this agreement in writing."],
    "fr": ["Le fournisseur livre les travaux décrits ci-dessous.", "Chaque partie garde confidentielle l'information reçue.", "Les prochaines étapes figurent à la fin du document.", "Un contrôle de la qualité précède chaque livraison.", "Chaque partie peut mettre fin à l'entente par écrit."],
}
MONTHS = {"en": "January February March April May June July August September October November December".split(), "fr": "janvier février mars avril mai juin juillet août septembre octobre novembre décembre".split()}


@dataclass
class Planted:
    path: Path
    company: str
    values: list[tuple[str, str]] = field(default_factory=list)
    plain: list[str] = field(default_factory=list)


class Writer:
    def __init__(self, seed: int, which: str) -> None:
        self.r = random.Random(f"{which}-{seed}")
        self.which = which
        self.lang = "fr" if self.r.random() < 0.4 else "en"
        self.scene = SCENES.get(which, {})
        self.company, self.company2 = self.r.sample(self.scene.get("companies", COMPANIES), 2)
        self.person, self.person2 = self.r.sample(self.scene.get("people", PEOPLE), 2)
        self.values: list[tuple[str, str]] = []
        self.plain: list[str] = []

    def _value(self, name: str) -> str:
        r, fr = self.r, self.lang == "fr"
        if name in {"company", "company2", "person", "person2"}:
            return getattr(self, name)
        pool = {"title": "titles"}.get(name, name)
        for key in (f"{pool}_{self.lang}", pool):
            if key in self.scene:
                return r.choice(self.scene[key])
        if name == "title":
            return r.choice(TITLES_FR if fr else TITLES_EN)
        if name == "street":
            return r.choice(STREETS_FR if fr else STREETS_EN)
        if name == "city":
            return r.choice(CITIES)
        if name == "postal":
            return r.choice(POSTAL)
        if name == "amount":
            n = r.choice([r.randint(41, 260) * 500, r.randint(1001, 9999), r.randint(2, 90) * 100_000 + 37_250])
            grouped = f"{n:,}"
            return grouped.replace(",", "\u00a0") + " $" if fr else r.choice([f"${grouped}", f"CAD {grouped}", f"${grouped}.00"])
        if name == "percent":
            n = r.choice(["15", "7.5", "49", "12.25"])
            return n.replace(".", ",") + " %" if fr else n + "%"
        if name == "date":
            d, m, y = r.randint(1, 28), r.randint(0, 11), r.randint(2019, 2026)
            return f"{d} {MONTHS['fr'][m]} {y}" if fr else r.choice([f"{MONTHS['en'][m]} {d}, {y}", f"{y}-{m + 1:02d}-{d:02d}"])
        if name == "ref":
            return f"{r.choice(['MSA', 'PO', 'CT', 'AGR'])}-{r.randint(2019, 2026)}-{r.randint(100, 9999):04d}"
        if name == "invoice":
            return str(r.randint(10_000, 999_999))
        if name == "phone":
            return f"{r.choice(['514', '416', '902'])}-555-01{r.randint(10, 99)}"
        if name == "email":
            return f"contact{r.randint(1, 99)}@{r.choice(['boreal', 'northwind', 'zentrix'])}-demo.example"
        if name == "count":
            return f"{r.randint(12, 900)} {'employés' if fr else 'employees'}"
        raise KeyError(name)

    def sentence(self, template: str) -> str:
        names = [p.split("}")[0] for p in template.split("{")[1:]]
        chosen = {n: self._value(n) for n in dict.fromkeys(names)}
        self.values += [(n.rstrip("2"), v) for n, v in chosen.items()]
        return template.format(**chosen)

    def lines(self, count: int) -> list[str]:
        templates = SETS[self.which][self.lang]
        out = [self.sentence(t) for t in self.r.sample(templates, min(count, len(templates)))]
        extra = self.r.sample(PLAINS.get(self.which, PLAIN)[self.lang], 2)
        self.plain += extra
        for line in extra:
            out.insert(self.r.randint(0, len(out)), line)
        return out

    def hidden(self, name: str) -> str:
        value = self._value(name)
        self.values.append((name.rstrip("2"), value))
        return value


def _logo(r: random.Random) -> io.BytesIO:
    image = Image.new("RGB", (240, 90), (r.randint(0, 200), 40, r.randint(0, 200)))
    ImageDraw.Draw(image).ellipse((10, 10, 80, 80), fill="white")
    out = io.BytesIO()
    image.save(out, "PNG")
    out.seek(0)
    return out


def make_docx(w: Writer, path: Path) -> None:
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches

    d = docx.Document()
    head = d.sections[0].header.paragraphs[0]
    head.add_run().add_picture(_logo(w.r), width=Inches(1))
    head.add_run(" " + w.hidden("company"))
    d.sections[0].footer.paragraphs[0].text = w.hidden("email")
    d.add_heading({"en": "Working paper", "fr": "Document de travail"}[w.lang], 1)
    for line in w.lines(6):
        p = d.add_paragraph()
        # Word cuts text into runs at random places. So does this.
        while line:
            n = w.r.randint(3, 25)
            run = p.add_run(line[:n])
            run.bold = w.r.random() < 0.2
            line = line[n:]
    rows = [["Poste", "Salaire", "Début"] if w.lang == "fr" else ["Role", "Salary", "Start"]]
    rows += [[w.hidden("title"), w.hidden("amount"), w.hidden("date")] for _ in range(2)]
    table = d.add_table(len(rows), 3)
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            table.cell(i, j).text = value
    p = d.add_paragraph("Notes")
    d.add_comment(p.runs[0], text=w.sentence("Check with {person2} first."), author=w.hidden("person"), initials="XX")
    deleted, run, text = OxmlElement("w:del"), OxmlElement("w:r"), OxmlElement("w:delText")
    deleted.set(qn("w:author"), w.hidden("person2"))
    text.text = w.hidden("company2")
    run.append(text)
    deleted.append(run)
    p._p.append(deleted)
    d.core_properties.author = w.hidden("person")
    d.core_properties.title = w.hidden("company")
    d.save(path)


def make_pptx(w: Writer, path: Path) -> None:
    import pptx
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    s = pptx.Presentation()
    for _ in range(2):
        slide = s.slides.add_slide(s.slide_layouts[1])
        slide.shapes.title.text = {"en": "Project update", "fr": "Suivi du projet"}[w.lang]
        slide.placeholders[1].text = "\n".join(w.lines(4))
        slide.shapes.add_picture(_logo(w.r), Inches(8), 0, width=Inches(1.5)).name = "Logo " + w.hidden("company")
        slide.notes_slide.notes_text_frame.text = "\n".join(w.lines(2))
    chart = CategoryChartData()
    chart.categories = [w.hidden("company"), w.hidden("company2")]
    chart.add_series("Total", (1_250_000, 980_000))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(5), Inches(5), Inches(2), chart)
    s.core_properties.author = w.hidden("person")
    s.save(path)


def make_pdf(w: Writer, path: Path) -> None:
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Image as Picture
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table

    pdfmetrics.registerFont(TTFont("Demo", FONT))
    style = getSampleStyleSheet()["BodyText"]
    if w.r.random() < 0.6:
        style.fontName = "Demo"
    style.alignment = w.r.choice([0, 4])
    story = [Picture(_logo(w.r), 96, 36), Spacer(1, 12)]
    for line in w.lines(7):
        story += [Paragraph(line.replace("&", "&amp;"), style), Spacer(1, 6)]
    rows = [["Poste", "Salaire", "Début"] if w.lang == "fr" else ["Role", "Salary", "Start"]]
    rows += [[w.hidden("title"), w.hidden("amount").replace("\u00a0", " "), w.hidden("date")] for _ in range(2)]
    story.append(Table(rows))
    SimpleDocTemplate(str(path), author=w.hidden("person"), title=w.hidden("company")).build(story)


def _page(w: Writer) -> Image.Image:
    font = ImageFont.truetype(FONT, 28)
    image = Image.new("RGB", (1654, 1500), "white")
    draw = ImageDraw.Draw(image)
    image.paste(Image.open(_logo(w.r)), (120, 40))
    y = 260
    for line in w.lines(6):
        words, row = line.replace("\u00a0", " ").split(" "), ""
        for word in words:
            if draw.textlength(f"{row} {word}", font=font) > 1380:
                draw.text((130, y), row, font=font, fill="black")
                row, y = word, y + 44
            else:
                row = f"{row} {word}".strip()
        draw.text((130, y), row, font=font, fill="black")
        y += 80
    return image


def make_png(w: Writer, path: Path) -> None:
    _page(w).save(path, dpi=(200, 200))


def make_scan(w: Writer, path: Path) -> None:
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    image = _page(w).rotate(w.r.uniform(-0.5, 0.5), fillcolor="white")
    c = canvas.Canvas(str(path), pagesize=(595, 540))
    c.drawImage(ImageReader(image), 0, 0, 595, 540)
    c.showPage()
    c.save()


MAKERS = {"docx": (make_docx, "docx"), "pptx": (make_pptx, "pptx"), "pdf": (make_pdf, "pdf"), "scan": (make_scan, "pdf"), "png": (make_png, "png")}


def make(kind: str, seed: int, which: str, folder: Path) -> Planted:
    maker, suffix = MAKERS[kind]
    writer = Writer(seed, f"{which}")
    path = folder / f"{kind}-{seed}.{suffix}"
    maker(writer, path)
    return Planted(path, writer.company, list(dict.fromkeys(writer.values)), writer.plain)
