"""
build_timeline.py
-----------------
Generates timeline.xlsx from hardcoded data.
Run:  python build_timeline.py
Requires: pip install openpyxl
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Data – 43 timeline entries
# Each tuple: (ID, Date, Title, Description, Status, Topics, Actors,
#              Src1Title, Src1URL, Src2Title, Src2URL, Src3Title, Src3URL)
# ---------------------------------------------------------------------------
ROWS = [
    ("T040", "2024-09-01",
     "Trump uses \"remigration\" publicly for first time",
     "Donald Trump used the term \"remigration\" in a post on X, marking the first time he deployed the term publicly. Austrian far-right activist Martin Sellner, who coined the term's modern political usage and proposed mass deportations at the 2023 Potsdam meeting, credited Trump for \"exploding\" the concept transnationally.",
     "confirmed", "Far Right", "Donald Trump, Martin Sellner",
     "HuffPost", "https://www.huffpost.com/entry/trump-remigration-fascist-martin-sellner-europe_n_66ed912be4b07a173e51416d",
     "", "", "", ""),

    ("T031", "2024-12-20",
     "Musk endorses AfD on X",
     "Elon Musk posted \"Only the AfD can save Germany\" on X, his first explicit endorsement of the German far-right party. The post reached his 200+ million followers and set off international controversy and accusations of electoral interference from the German government. CDU leader Friedrich Merz called it unprecedented meddling in allied democracy.",
     "confirmed", "Musk/X, Far Right", "Elon Musk, AfD, Naomi Seibt",
     "CNN", "https://www.cnn.com/2024/12/20/media/elon-musk-afd-germany-politics-far-right/index.html",
     "Axios", "https://www.axios.com/2024/12/20/musk-germany-afd-party",
     "Fortune", "https://fortune.com/europe/2024/12/31/afd-elon-musk-far-right-sways-german-elections/"),

    ("T032", "2024-12-29",
     "Musk publishes guest column in German newspaper calling AfD \"last spark of hope\"",
     "Musk published a guest opinion column in Welt am Sonntag (Axel Springer) elaborating his AfD endorsement, calling the party \"the last spark of hope\" for Germany. The publication prompted the newspaper's opinion editor to resign in protest.",
     "confirmed", "Musk/X, Far Right", "Elon Musk, AfD",
     "The Hill", "https://thehill.com/policy/international/5058480-musk-german-afd-endorsement/",
     "Fortune", "https://fortune.com/2024/12/29/elon-musk-germany-endorsement-afd-far-right-populists-alice-weidel/",
     "", ""),

    ("T033", "2025-01-09",
     "Musk hosts AfD leader Alice Weidel on X livestream",
     "Musk conducted an 80-minute live-streamed interview with AfD chancellor candidate Alice Weidel on X Spaces, watched by approximately 190,000+ viewers. He introduced her as \"the leading candidate to run Germany,\" called her \"a very reasonable person,\" and repeated \"only the AfD can save Germany\" twice during the conversation. Topics ranged from immigration and nuclear power to SpaceX and dinosaurs. The European Commission monitored the broadcast for potential DSA violations.",
     "confirmed", "Musk/X, Far Right, DSA/DMA", "Elon Musk, Alice Weidel, AfD",
     "NPR", "https://www.npr.org/2025/01/10/nx-s1-5252473/elon-musk-germany-election-afd-candidate-alice-weidel",
     "Washington Post", "https://www.washingtonpost.com/world/2025/01/09/elon-musk-alice-weidel-afd-germany/",
     "CNN", "https://www.cnn.com/2025/01/09/world/musk-livestream-afd-weidel-germany-intl/index.html"),

    ("T004", "2025-01-15",
     "Jim Jordan sends letter to EU Commissioner Virkkunen",
     "House Judiciary Committee Chairman Jim Jordan sends a letter to EU Commissioner Henna Virkkunen, challenging the DSA's requirements for US-based technology companies and framing European content moderation as a threat to American free speech.",
     "confirmed", "Congress, DSA/DMA", "Jim Jordan, House Judiciary Committee, Henna Virkkunen",
     "House Judiciary Committee", "https://judiciary.house.gov/",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", ""),

    ("T003", "2025-01-20",
     "Trump inauguration; DRL refocuses on Western Europe",
     "Following Trump's inauguration, the State Department's Bureau of Democracy, Human Rights, and Labor (DRL) immediately begins refocusing attention on Western European countries, reframing \"free speech\" concerns around European content moderation laws.",
     "confirmed", "State Dept", "Trump administration, State Department, DRL",
     "White House", "https://www.whitehouse.gov/briefing-room/",
     "", "", "", ""),

    ("T035", "2025-01-25",
     "Musk appears via video at AfD campaign rally in Halle",
     "Musk addressed over 4,000 AfD supporters via video link at a campaign rally in Halle, Germany, calling the party \"the best hope for Germany\" and urging Germans to move beyond \"past guilt\" -- a statement drawing international condemnation as it came days before Holocaust Remembrance Day. Protesters outside numbered approximately 8,000.",
     "confirmed", "Musk/X, Far Right", "Elon Musk, AfD, Alice Weidel",
     "Washington Post", "https://www.washingtonpost.com/politics/2025/01/25/elon-musk-afd-germany-rally/",
     "CNN", "https://www.cnn.com/2025/01/25/world/musk-livestream-afd-weidel-germany-intl/index.html",
     "NPR", "https://www.npr.org/2025/01/27/nx-s1-5276084/elon-musk-german-far-right-afd-holocaust"),

    ("T007", "2025-02-01",
     "Jordan subpoenas eight tech companies over DSA compliance",
     "House Judiciary Committee Chairman Jim Jordan issues subpoenas to eight US technology companies, demanding information about their compliance with the EU's Digital Services Act and framing such compliance as participation in foreign censorship. The subpoenas were later expanded to ten companies.",
     "confirmed", "Congress, DSA/DMA", "Jim Jordan, House Judiciary Committee",
     "House Judiciary Committee", "https://judiciary.house.gov/",
     "", "", "", ""),

    ("T036", "2025-02-14",
     "VP Vance attacks EU digital regulation at Munich Security Conference",
     "Vice President JD Vance delivered a speech at the Munich Security Conference arguing that Europe's principal threat was \"erosion of democratic norms -- especially censorship, suppression of dissent, and exclusion of populist voices.\" He specifically attacked the Digital Services Act as imposing penalties on platforms for failing to censor \"illegal content.\" ",
     "confirmed", "White House, DSA/DMA, State Dept", "JD Vance",
     "Wikipedia", "https://en.wikipedia.org/wiki/2025_JD_Vance_speech_at_the_Munich_Security_Conference",
     "", "", "", ""),

    ("T008", "2025-02-21",
     "Trump signs memoraundum \"to Prevent the Unfair Exploitation of American Innovation\"",
     "Trump signs a memorandum to \"defend American companies and innovators from overseas extortion,\" singling out the European Union and United Kingdom.",
     "confirmed", "White House", "Donald Trump",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "Fact Sheet: President Donald J. Trump Issues Directive to Prevent the Unfair Exploitation of American Innovation",
     "https://www.whitehouse.gov/fact-sheets/2025/02/fact-sheet-president-donald-j-trump-issues-directive-to-prevent-the-unfair-exploitation-of-american-innovation/",
     "", ""),

    ("T037", "2025-02-23",
     "AfD achieves record result in German federal election",
     "The AfD won 20.8% of the vote and 152 seats in the Bundestag, finishing second and nearly doubling its 2021 result (10.4%). This was the highest result for a far-right party in Germany since WWII. Despite the strong showing, all major parties maintained their firewall, refusing to form a coalition with AfD. Alice Weidel's daily X audience had surged from 230,000 to 2.2 million on days Musk interacted with her posts.",
     "confirmed", "Far Right", "AfD, Alice Weidel",
     "Wikipedia", "https://en.wikipedia.org/wiki/2025_German_federal_election",
     "NPR", "https://www.npr.org/2025/02/23/nx-s1-5306403/center-right-germany-election-results-far-right-afd",
     "", ""),

    ("T038", "2025-03-11",
     "Heritage Foundation hosts closed-door workshop on dismantling the EU",
     "The Heritage Foundation convened representatives from MCC (Hungary's Mathias Corvinus Collegium), Ordo Iuris (Poland), and ADF International in Washington to debate a paper proposing the dismantlement of the European Commission, abolition of the European Court of Justice, and renaming the EU the \"European Community of Nations\" to restore \"member state sovereignty.\"",
     "confirmed", "Far Right, DSA/DMA, Congress", "Heritage Foundation, MCC, Ordo Iuris, ADF International",
     "DeSmog", "https://www.desmog.com/2025/03/14/heritage-foundation-project-2025-allies-mcc-ordo-iuris-discuss-dismantling-the-eu-european-union/",
     "VSquare", "https://vsquare.org/heritage-foundation-mcc-ordo-iuris-russia-european-union-european-court-of-justice/",
     "", ""),

    ("T039", "2025-04-28",
     "French magistrate raises foreign interference alarm about MAGA-aligned groups",
     "French magistrate Magali Lafourcade raised concerns with the Foreign Ministry about MAGA-aligned organizations operating in France, including groups like Western Arc. Nicolas Conquer, founder of Western Arc and spokesperson for Republicans Overseas France, called the allegations \"slander.\"",
     "confirmed", "Far Right", "Western Arc, Nicolas Conquer, Magali Lafourcade",
     "Tempo.co", "https://en.tempo.co/read/2089449/france-pushes-back-against-maga-political-meddling",
     "", "", "", ""),

    ("T009", "2025-05-01",
     "Rubio issues visa restriction policy",
     "Secretary of State Marco Rubio issues a new visa restriction policy that would later be used to ban European civil society figures and former officials involved in content moderation and disinformation research.",
     "confirmed", "State Dept, NGOs", "Marco Rubio, State Department",
     "State Department", "https://www.state.gov/",
     "", "", "", ""),

    ("T014", "2025-06-01",
     "Three European NGOs receive letters from Jim Jordan",
     "In the second half of 2025, three European NGOs operating in both the EU and the US receive letters from Jordan demanding their cooperation with his investigation. ",
     "confirmed", "Congress, NGOs", "Jim Jordan",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", "", "", ""),

    ("T010", "2025-07-01",
     "House Judiciary releases first \"Foreign Censorship Threat\" report",
     "The House Judiciary Committee publishes its first \"Foreign Censorship Threat\" report, arguing that the EU's Digital Services Act compels American technology companies to suppress speech that would be protected under the First Amendment.",
     "confirmed", "Congress, DSA/DMA", "Jim Jordan, House Judiciary Committee",
     "House Judiciary Committee", "https://judiciary.house.gov/media/press-releases/foreign-censorship-threat-how-european-unions-digital-services-act-compels",
     "", "", "", ""),

    ("T011", "2025-07-01",
     "Jim Jordan travels to Europe to pressure regulators",
     "House Judiciary Committee Chairman Jim Jordan travels to Europe to directly pressure European regulators over the Digital Services Act, escalating Congressional interference in EU regulatory processes.",
     "reported", "Congress, DSA/DMA", "Jim Jordan",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", "", "", ""),

    ("T013", "2025-07-01",
     "UK Online Safety Act enters into force",
     "The UK's Online Safety Act enters into force, establishing content moderation requirements for platforms operating in the United Kingdom. Sarah Rogers would later describe it as \"tyrannical and absurd.\"",
     "confirmed", "DSA/DMA", "UK government, Ofcom",
     "UK Legislation", "https://www.legislation.gov.uk/ukpga/2023/50/contents",
     "Ofcom", "https://www.ofcom.org.uk/online-safety/",
     "", ""),

    ("T012", "2025-07-15",
     "Rubio cable instructs diplomats to lobby against DSA",
     "Secretary of State Marco Rubio issues a diplomatic cable instructing US diplomats in Europe to lobby host governments against the Digital Services Act, formalizing State Department opposition to European content moderation law.",
     "reported", "State Dept, DSA/DMA", "Marco Rubio, State Department, US diplomats",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", "", "", ""),

    ("T042", "2025-08-21",
     "FTC Chairman Ferguson sends letters to 14 major tech companies warning against DSA/OSA compliance",
     "FTC Chairman Andrew Ferguson sent letters to 14 major tech companies (Akamai, Alphabet, Amazon, Apple, Cloudflare, Discord, GoDaddy, Meta, Microsoft, Reddit, Signal, Snap, Slack, and X) warning that complying with the EU's Digital Services Act or UK's Online Safety Act by censoring Americans or weakening encryption may violate Section 5 of the FTC Act. Companies were given until August 28 to respond. ",
     "confirmed", "Big Tech, DSA/DMA", "FTC, Andrew Ferguson, Big Tech platforms",
     "FTC Press Release", "https://www.ftc.gov/news-events/news/press-releases/2025/08/ftc-chairman-ferguson-warns-companies-against-censoring-or-weakening-data-security-americans-behest",
     "FTC Model Letter", "https://www.ftc.gov/legal-library/browse/cases-proceedings/staff-letters/model-letter-sent-tech-companies-chairman-andrew-n-ferguson",
     "", ""),

    ("T015", "2025-08-25",
     "Trump announses additional tariffs on countries with \"digital taxes, legislation, rules, or regulations\"",
     "Days after announcing a trade agreement with the EU, Trump posts to Truth Social that he will impose tariffs on any country which applies digital regulation or taxes to US companies.  ",
     "confirmed", "White House", "Trump",
     "Truth Social", "https://truthsocial.com/@realDonaldTrump/posts/115092243259973570",
     "Tech Policy Press", "https://www.techpolicy.press/europe-cannot-wait-to-fight-trumps-assault-on-democracy/",
     "", ""),

    ("T041", "2025-09-03",
     "House Judiciary hearing \"Europe's Threat to American Speech and Innovation\" with Farage",
     "The House Judiciary Committee held a hearing titled \"Europe's Threat to American Speech and Innovation\" with four witnesses: Nigel Farage (Reform UK leader), Lorcan Price (ADF International), Morgan Reed (App Association), and David Kaye (UC Irvine, former UN Special Rapporteur). ",
     "confirmed", "Congress, Far Right, DSA/DMA", "Jim Jordan, Nigel Farage, Lorcan Price, David Kaye, Jamie Raskin",
     "Tech Policy Press", "https://www.techpolicy.press/transcript-us-house-judiciary-hearing-on-europes-threat-to-american-speech-and-innovation/",
     "The Hill", "https://thehill.com/homenews/house/5473530-jim-jordan-invites-nigel-farage-to-capitol-hill-for-hearing-on-free-speech/",
     "Daily Signal", "https://www.dailysignal.com/2025/09/03/just-drive-by-hit-fireworks-judiciary-committee-hearing/"),

    ("T044", "2025-10-01",
     "James Orr appointed senior adviser to Nigel Farage",
     "James Orr, a Cambridge theologian and philosopher described by JD Vance as his \"British sherpa,\" was appointed senior adviser to Reform UK leader Nigel Farage. The appointment institutionalized the Vance-Farage ideological connection within British party politics. Orr chairs the Centre for a Better Britain (formerly Resolute 1850), which is attempting to raise 25 million pounds and explicitly models itself on the Heritage Foundation as a \"British Project 2025.\"",
     "confirmed", "Far Right", "James Orr, Nigel Farage, Reform UK, JD Vance",
     "Premier Christian News", "https://premierchristian.news/en/news/article/christian-cambridge-academic-james-orr-appointed-reform-uk-head-of-policy",
     "", "", "", ""),

    ("T045", "2025-10-01",
     "German Digital Minister Wildberger meets US diplomat from Berlin embassy",
     "German Digital Minister Karsten Wildberger (Federal Minister for Digital Affairs and Government Modernization) met with a US diplomat from Berlin's embassy. Days later, Wildberger told Politico that \"the pendulum has swung way too far\" on European digital regulation. ",
     "confirmed", "State Dept, DSA/DMA", "Karsten Wildberger, US embassy Berlin",
     "FTM", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", "", "", ""),

    ("T043", "2025-10-10",
     "Sarah Rogers confirmed as Under Secretary of State for Public Diplomacy",
     "Sarah B. Rogers, a litigation attorney who represented the NRA, Charlie Kirk/Turning Point USA, and major tobacco manufacturers, was confirmed as Under Secretary of State for Public Diplomacy and Public Affairs. ",
     "confirmed", "State Dept", "Sarah Rogers",
     "Wikipedia", "https://en.wikipedia.org/wiki/Sarah_B._Rogers",
     "State Department", "https://www.state.gov/biographies/sarah-b-rogers",
     "", ""),

    ("T046", "2025-11-01",
     "Rogers meets with Miklos Szantho, Director General of Hungary's Center for Fundamental Rights",
     "Under Secretary Rogers met with Miklos Szantho, Director General of Hungary's Center for Fundamental Rights (an Orban-linked think tank that organizes CPAC Hungary and co-organized the NYYRC gala). Szantho posted about the meeting praising Rogers as \"a true freedom fighter\" and stating they \"support her mission.\"",
     "reported", "State Dept, Far Right", "Sarah Rogers, Miklos Szantho, Center for Fundamental Rights",
     "Global Extremism", "https://globalextremism.org/post/sarah-rogers/",
     "Hungarian Conservative", "https://www.hungarianconservative.com/articles/current/budapest-global-dialogue-hiia-sarah-b-rogers-balazs-orban-censorship-transatlantic-alliance-values/",
     "", ""),

    ("T047", "2025-11-18",
     "US embassy \"seeks explanations\" from organizers of European Summit for Digital Sovereignty in Berlin",
     "The US embassy in Berlin \"sought explanations\" from organizers of the Franco-German \"European Summit for Digital Sovereignty\" in Berlin, indicating active US government pushback against European digital sovereignty initiatives.",
     "confirmed", "State Dept, DSA/DMA", "US embassy Berlin, Franco-German summit organizers",
     "Digitale Rechte", "https://en.digitalrechte.de/news/us-botschaft-interveniert-vor-digitalgipfel-zu-digitale-souveraenitaet",
     "", "", "", ""),

    ("T049", "2025-11-24",
     "Commerce Secretary Lutnick conditions steel/aluminium tariff relief on EU weakening DMA and DSA enforcement",
     "US Commerce Secretary Howard Lutnick explicitly conditioned any reduction of the 50% tariffs on European aluminium and steel on the EU weakening its DMA and DSA enforcement. He stated if EU countries took \"the foot off this regulatory framework and make it more inviting for our companies, they can get the benefit of hundreds of billions, possibly $1 trillion of investment.\" EU Vice President Teresa Ribera characterized this as \"blackmail.\"",
     "confirmed", "DSA/DMA, Big Tech", "Howard Lutnick, Teresa Ribera",
     "Euronews", "https://www.euronews.com/business/2025/11/24/us-to-cut-steel-tariffs-only-if-eu-agrees-to-soften-digital-rules-enforcement-in-return",
     "Bloomberg", "https://www.bloomberg.com/news/newsletters/2025-11-24/lutnick-says-deal-on-eu-metal-tariffs-depends-on-changes-to-digital-rules",
     "", ""),

    ("T050", "2025-12-02",
     "Rogers begins \"freedom of speech\" European tour (London, Paris, Rome, Milan)",
     "Under Secretary Rogers traveled to London, Paris, Rome, and Milan (Dec 2-8), meeting Reform UK officials including head of policy Zia Yusuf, European right-wing think tanks, and government counterparts. She shared a panel with Yusuf at a \"British free speech event\" and discussed \"deploying grants to spread 'American values'\" with Reform UK figures. Rogers also engaged with the Free Speech Union (Toby Young's organization). In Rome, she signed an extension of the U.S.-Italy Cultural Property Agreement. She recorded a viral video from a European hotel room reciting statements that had led to investigations or jail time under European speech laws. The Financial Times reported that Rogers discussed establishing a State Dept fund for MAGA-aligned European organizations tied to America250 celebrations.",
     "confirmed", "State Dept, Far Right, DSA/DMA", "Sarah Rogers, Reform UK, Zia Yusuf, Free Speech Union",
     "State Department", "https://www.state.gov/releases/office-of-the-spokesperson/2025/12/under-secretary-rogerss-travel-to-the-united-kingdom-france-and-italy",
     "DeSmog", "https://www.desmog.com/2026/02/10/donald-trump-uk-eu-maga-slush-fund-financial-times/",
     "", ""),

    ("T017", "2025-12-05",
     "European Commission fines X \u20ac120M under DSA",
     "The European Commission issues a \u20ac120M fine against X (formerly Twitter) for violations of the Digital Services Act, marking the first major DSA enforcement action. Elon Musk responds by calling for the abolition of the EU.",
     "confirmed", "Musk/X, DSA/DMA", "European Commission, Elon Musk, X",
     "European Commission", "https://ec.europa.eu/commission/presscorner/detail/en/ip_25_3409",
     "Reuters", "https://www.reuters.com/technology/eu-fines-x-120-million-euros-over-dsa-violations-2025-12-05/",
     "", ""),

    ("T051", "2025-12-13",
     "Hungary's Center for Fundamental Rights co-organizes NYYRC gala; AfD's Frohnmaier receives Allen Dulles Award",
     "Hungary's Center for Fundamental Rights co-organized the New York Young Republican Club's 113th Annual Gala. AfD foreign policy spokesman Markus Frohnmaier (leading a 20-person AfD delegation) received the Allen W. Dulles Award for AfD's \"courageous work\" in a \"hostile political environment.\" Over 20 elected European lawmakers from Germany and Italy attended. The CFR and NYYRC had signed a formal partnership agreement in 2023 \"to formally reaffirm our joint efforts to make Western Civilization, based on Judeo-Christian culture, and the transatlantic conservative relationship even stronger.\"",
     "confirmed", "Far Right, State Dept", "Center for Fundamental Rights, Markus Frohnmaier, NYYRC, AfD",
     "DeSmog", "https://www.desmog.com/2025/12/18/group-linked-to-hungarys-orban-co-organises-young-republican-gala/",
     "Haaretz", "https://www.haaretz.com/us-news/2025-12-17/ty-article-magazine/white-nationalists-antisemitic-conspiracy-theorists-inside-ny-young-republicans-gala/0000019b-2b06-d5c5-a3df-bfe6b1470000",
     "", ""),

    ("T019", "2025-12-15",
     "National Security Strategy released",
     "The Trump administration releases its National Security Strategy, which includes language relevant to technology regulation and US-EU digital governance disputes.",
     "confirmed", "State Dept", "Trump administration",
     "White House", "https://www.whitehouse.gov/nss/",
     "Al Jazeera", "https://www.aljazeera.com/news/2025/12/national-security-strategy",
     "", ""),

    ("T021", "2025-12-15",
     "USTR threatens economic retaliation over EU tech regulation",
     "The US Trade Representative threatens economic retaliation against EU technology regulation, specifically naming European companies Spotify, DHL, Siemens, and Accenture as potential targets, escalating the confrontation from diplomatic pressure to trade threats.",
     "confirmed", "State Dept, DSA/DMA", "USTR",
     "Euronews", "https://www.euronews.com/business/2025/11/24/us-to-cut-steel-tariffs-only-if-eu-agrees-to-soften-digital-rules-enforcement-in-return",
     "USTR", "https://ustr.gov/",
     "", ""),

    ("T052", "2025-12-16",
     "AfD's Frohnmaier meets Under Secretary Rogers in Washington",
     "AfD foreign policy spokesman Markus Frohnmaier, leading a 20-person AfD delegation to Washington, met with Under Secretary of State Sarah Rogers. Frohnmaier posted on X about discussing Trump's national security strategy and reported that Washington was \"seeking a strong German partner.\" Rogers subsequently tweeted praising AfD's \"anti-censorship stance\": \"Unlike the Russian government (and the current German one), AfD took an anti-censorship stance in its meeting with me last week. One reason they're gaining popularity in Germany.\" This was particularly controversial because Frohnmaier was identified in a 2019 leaked Russian strategy document as someone the Kremlin would have as \"our own absolutely controlled MP.\"",
     "confirmed", "State Dept, Far Right", "Markus Frohnmaier, Sarah Rogers, AfD",
     "Jewish Insider", "https://jewishinsider.com/2025/12/state-dept-gop-lawmakers-meet-with-members-of-germanys-far-right-afd-party/",
     "Rogers on X", "https://x.com/UnderSecPD/status/2000254609106026582",
     "Frohnmaier on X", "https://x.com/Frohnmaier_AfD/status/1999772323960746107"),

    ("T053", "2025-12-23",
     "US imposes visa bans on five Europeans over \"censorship\"; attempts to deport Imran Ahmed",
     "The State Department, under Rogers and Secretary Rubio, imposed visa bans on five Europeans: former EU Commissioner Thierry Breton (DSA architect), HateAid co-founders Anna-Lena von Hodenberg and Josephine Ballon, GDI CEO Clare Melford, and CCDH CEO Imran Ahmed. Rogers called Breton the \"mastermind\" of the DSA and warned that those who \"foment censorship of American speech\" are \"unwelcome on American soil.\" Ahmed, who was physically in the US as a permanent resident, faced arrest and deportation. On December 25, US District Judge Vernon S. Broderick issued an emergency temporary restraining order blocking Ahmed's detention. The European Commission \"strongly condemned\" the bans; the European Parliament \"firmly rejected\" them in a formal statement.",
     "confirmed", "State Dept, DSA/DMA, NGOs", "Marco Rubio, Sarah Rogers, Thierry Breton, Imran Ahmed, Anna-Lena von Hodenberg, Josephine Ballon, Clare Melford",
     "Euronews", "https://www.euronews.com/my-europe/2025/12/24/us-visa-ban-targets-former-eu-commissioner-breton-over-alleged-social-media-censorship",
     "CCDH", "https://counterhate.com/blog/statement-on-the-unconstitutional-attempt-to-arrest-and-expel-imran-ahmed-from-the-united-states/",
     "PBS NewsHour", "https://www.pbs.gov/newshour/politics/u-s-bars-five-europeans-it-says-pressured-tech-firms-to-censor-american-viewpoints-online"),

    ("T054", "2026-01-01",
     "German digital rights NGO Digitale Gesellschaft declines State Department invitation",
     "Digitale Gesellschaft (a German digital rights NGO) declined a January 2026 State Department invitation to meet at Berlin's US embassy, with the organization asserting such meetings could be used to weaponize their statements. This followed a pattern of US diplomatic pressure on European civil society organizations involved in digital rights and platform accountability work.",
     "confirmed", "NGOs, State Dept", "Digitale Gesellschaft, US embassy Berlin",
     "Follow the Money", "https://www.ftm.eu/articles/trump-allies-fight-target-europe-battle-big-tech",
     "", "", "", ""),

    ("T055", "2026-02-03",
     "House Judiciary releases \"Foreign Censorship Threat Part II\" (160pp) and holds follow-up hearing",
     "The House Judiciary Committee released a 160-page report \"The Foreign Censorship Threat Part II,\" accompanied by thousands of pages of annexed Big Tech internal documents obtained under subpoena. The report claimed the European Commission held \"more than 100 closed-door meetings since at least 2020\" to pressure platforms on content moderation. Civil society staff names were left unredacted in the annexes while platform employees' names were redacted. A follow-up hearing on February 4 featured Finnish MP Paivi Rasanen and Lorcan Price (ADF International).",
     "confirmed", "Congress, DSA/DMA, NGOs", "Jim Jordan, House Judiciary Committee, European Commission",
     "House Judiciary Committee", "https://judiciary.house.gov/media/press-releases/new-report-exposes-european-commission-decade-long-campaign-censor-american",
     "EUobserver", "https://euobserver.com/202908/anger-as-us-report-on-eu-censorship-leaves-commission-ngos-names-unredacted",
     "", ""),

    ("T056", "2026-02-04",
     "PNfV VII Transatlantic Summit held inside European Parliament",
     "The Political Network for Values held its seventh Transatlantic Summit in the European Parliament, co-organized by Patriots for Europe (Santiago Abascal) and ECR (Mateusz Morawiecki), themed \"Free Speech vs. Regulated Speech: Strengthening the Pillars of Democracy.\" Speakers from the Heritage Foundation, ADF International, and Family Watch International attacked the EU's Digital Services Act. An early version of the event programme showed both ADF International and Heritage Foundation as sponsors, along with the Foundation for a Civic Hungary, but this version was \"quietly removed\" from PNfV's website to show no sponsors (speakers from both groups remained on the updated programme). Delegates from 35+ countries attended. 29 MEPs from progressive groups urged EP President Roberta Metsola to cancel the event.",
     "confirmed", "Far Right, DSA/DMA, Congress", "PNfV, Heritage Foundation, ADF International, Patriots for Europe, ECR, Stephen Bartulica, Santiago Abascal, Mateusz Morawiecki",
     "DeSmog", "https://www.desmog.com/2026/02/06/maga-gathers-in-european-parliament-to-attack-eu-laws/",
     "PNfV", "https://politicalnetworkforvalues.org/en/what-we-do/transatlantic-summit/brussels-2026/",
     "", ""),

    ("T057", "2026-02-05",
     "Rogers begins second European tour (Dublin, Budapest, Warsaw, Munich)",
     "Under Secretary Rogers traveled February 5-15, 2026 to Dublin, Budapest, Warsaw, and Munich (including Munich Security Conference). The trip was announced to \"advance freedom of speech and digital freedom.\" In Budapest on February 9-10, Rogers participated in the Budapest Global Dialogue organized by the Hungarian Institute of International Affairs (HIIA), sharing a panel with Balazs Orban (Political Director to PM Orban), Sohrab Ahmari (UnHerd editor), and Paul Coleman (ADF International Executive Director). Panel moderated by Gladden Pappin (HIIA president). Rogers stated: \"I want to promote free speech in Western allied democracies, and ... that's what my grant making is going to be doing.\"",
     "confirmed", "State Dept, Far Right", "Sarah Rogers, Balazs Orban, Sohrab Ahmari, Paul Coleman, Gladden Pappin",
     "State Department", "https://www.state.gov/releases/office-of-the-spokesperson/2026/02/under-secretary-rogerss-travel-to-ireland-hungary-poland-and-germany",
     "Hungarian Conservative", "https://www.hungarianconservative.com/articles/current/budapest-global-dialogue-hiia-sarah-b-rogers-balazs-orban-censorship-transatlantic-alliance-values/",
     "", ""),

    ("T058", "2026-02-10",
     "Financial Times reports on State Dept fund for MAGA-aligned European organizations",
     "The Financial Times reported that the Trump administration, via Under Secretary Rogers, was planning to establish a fund to promote American values through European right-wing organizations, tied to America250 celebrations. Heritage Foundation had identified Western Arc (France) and other groups as potential recipients. The fund would represent direct US government funding of MAGA-aligned think tanks and political organizations in Europe.",
     "confirmed", "State Dept, Far Right", "Sarah Rogers, State Dept, Heritage Foundation, Western Arc",
     "DeSmog", "https://www.desmog.com/2026/02/10/donald-trump-uk-eu-maga-slush-fund-financial-times/",
     "Harici", "https://harici.com.tr/en/us-state-department-to-fund-maga-aligned-organizations-across-europe/",
     "", ""),

    ("T028", "2026-02-18",
     "Reuters reports US planning portal to bypass European content bans",
     "Reuters reports that the US government is planning a portal that would allow users to bypass European content moderation restrictions, representing a direct technological intervention against EU regulatory enforcement.",
     "reported", "State Dept, DSA/DMA", "US government",
     "Reuters", "https://www.reuters.com/technology/us-planning-portal-bypass-european-content-bans-2026-02-18/",
     "", "", "", ""),

    ("T059", "2026-02-18",
     "James Orr named Reform UK head of policy",
     "When Nigel Farage unveiled Reform UK's shadow cabinet, James Orr was named head of policy, succeeding Zia Yusuf. The Centre for a Better Britain, which Orr chairs and which explicitly models itself on the Heritage Foundation, was attempting to raise 25 million pounds for Reform policy development. Orr is described by JD Vance as his \"British sherpa\" and intellectual mentor; they met in 2019 when Vance converted to Catholicism and have maintained regular contact including vacation visits and regular texts.",
     "confirmed", "Far Right", "James Orr, Nigel Farage, Centre for a Better Britain, JD Vance",
     "Wikipedia", "https://en.wikipedia.org/wiki/James_Orr_(philosopher)",
     "NPR", "https://www.npr.org/2024/10/27/nx-s1-5153343/meet-jd-vances-british-sherpa-mentor",
     "", ""),

    ("T060", "2026-02-25",
     "EU Parliament IMCO Committee holds hearing \"When US Sanctions Target EU Citizens\"",
     "The Internal Market and Consumer Protection Committee held a hearing with four witnesses: Thierry Breton (former EU Commissioner), Anna-Lena von Hodenberg (HateAid co-founder), Josephine Ballon (HateAid co-founder), and Clare Melford (GDI CEO). Breton called US posture a \"deliberate political choice,\" not a misunderstanding, and advocated for \"political engagement at the highest level\" rather than legal remedies. Von Hodenberg warned banned Europeans are \"just a pawn in a wider transatlantic struggle\" and raised the possibility of escalation including bank account cancellations. Ballon highlighted selective document redaction in House Judiciary materials making \"it impossible to safely engage with online platforms.\" MEPs across political groups demanded stronger Commission defense of the DSA and concrete protections for European regulators and civil society from external pressure.",
     "confirmed", "DSA/DMA, NGOs", "Thierry Breton, Anna-Lena von Hodenberg, Josephine Ballon, Clare Melford, EU Parliament IMCO",
     "Tech Policy Press", "https://www.techpolicy.press/eu-parliament-committee-confronts-us-visa-bans-over-dsa-urges-commission-action/",
     "EUNews", "https://www.eunews.it/en/2026/02/23/travel-ban-to-the-us-for-breton-and-other-european-politicians-the-european-parliament-opens-the-debate/",
     "", ""),
]

HEADERS = [
    "ID", "Date", "Title", "Description", "Status", "Topics", "Actors",
    "Source 1 Title", "Source 1 URL", "Source 2 Title", "Source 2 URL",
    "Source 3 Title", "Source 3 URL",
]

# Column widths (characters)
COL_WIDTHS = [8, 12, 40, 70, 12, 25, 40, 20, 45, 20, 45, 20, 45]


def build():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Timeline"

    # ---- Header row styling ----
    header_fill = PatternFill("solid", fgColor="1F3864")   # dark navy
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="CCCCCC")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = cell_border

    ws.row_dimensions[1].height = 22

    # ---- Data rows ----
    alt_fill = PatternFill("solid", fgColor="EEF2F7")      # light blue-grey
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    wrap_align = Alignment(vertical="top", wrap_text=True)
    url_font = Font(name="Calibri", size=10, color="1155CC", underline="single")

    for row_idx, row_data in enumerate(ROWS, start=2):
        fill = alt_fill if row_idx % 2 == 0 else white_fill

        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = fill
            cell.border = cell_border
            cell.alignment = wrap_align

            # URL columns get link styling
            if col_idx in (9, 11, 13) and value:
                cell.font = url_font
            else:
                cell.font = data_font

    # ---- Column widths ----
    for col_idx, width in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # ---- Freeze header row ----
    ws.freeze_panes = "A2"

    # ---- Auto-filter ----
    ws.auto_filter.ref = ws.dimensions

    output = "timeline.xlsx"
    wb.save(output)
    print(f"Saved {output} ({len(ROWS)} entries)")


if __name__ == "__main__":
    build()
