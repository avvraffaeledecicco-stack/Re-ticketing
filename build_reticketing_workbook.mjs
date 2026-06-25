import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = path.resolve("outputs", "reticketing_seed_2026_06_25");
const outputPath = path.join(outputDir, "reticketing_database.xlsx");

function makeDate(year, month, day) {
  return new Date(Date.UTC(year, month - 1, day));
}

function padId(n, width = 3) {
  return String(n).padStart(width, "0");
}

function urlFor(domain) {
  return domain.startsWith("http://") || domain.startsWith("https://")
    ? domain
    : `https://${domain}`;
}

const eventRows = [
  {
    eventId: "EVT001",
    eventName: "FIFA World Cup 2026",
    category: "Sport",
    subcategory: "Football",
    country: "USA / Canada / Mexico",
    city: "Multi-city",
    venue: "16 host cities",
    startDate: makeDate(2026, 6, 11),
    endDate: makeDate(2026, 7, 19),
    primaryDomain: "fifa.com",
    sourceUrl: "https://www.fifa.com/worldcup/fifaworldcup2026/",
    note: "Tournament-wide ticketing and fan festival inventory.",
  },
  {
    eventId: "EVT002",
    eventName: "Wimbledon Championships 2026",
    category: "Sport",
    subcategory: "Tennis",
    country: "United Kingdom",
    city: "London",
    venue: "All England Club",
    startDate: makeDate(2026, 6, 29),
    endDate: makeDate(2026, 7, 12),
    primaryDomain: "wimbledon.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_Wimbledon_Championships",
    note: "Official ballot and ticket resale ecosystem.",
  },
  {
    eventId: "EVT003",
    eventName: "Tour de France 2026",
    category: "Sport",
    subcategory: "Cycling",
    country: "France / Spain",
    city: "Barcelona to Paris",
    venue: "Grand Depart and road stages",
    startDate: makeDate(2026, 7, 4),
    endDate: makeDate(2026, 7, 26),
    primaryDomain: "letour.fr",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_Tour_de_France",
    note: "Primary interest is hospitality and official experiences.",
  },
  {
    eventId: "EVT004",
    eventName: "U.S. Open (Golf) 2026",
    category: "Sport",
    subcategory: "Golf",
    country: "United States",
    city: "Southampton, New York",
    venue: "Shinnecock Hills Golf Club",
    startDate: makeDate(2026, 6, 18),
    endDate: makeDate(2026, 6, 21),
    primaryDomain: "seatgeek.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_U.S._Open_(golf)",
    note: "SeatGeek is the 2026 USGA ticketing provider.",
  },
  {
    eventId: "EVT005",
    eventName: "Coachella 2026",
    category: "Music",
    subcategory: "Festival",
    country: "United States",
    city: "Indio, California",
    venue: "Empire Polo Club",
    startDate: makeDate(2026, 4, 10),
    endDate: makeDate(2026, 4, 19),
    primaryDomain: "coachella.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Coachella_2026",
    note: "Two-weekend format.",
  },
  {
    eventId: "EVT006",
    eventName: "Ultra Music Festival 2026",
    category: "Music",
    subcategory: "EDM Festival",
    country: "United States",
    city: "Miami",
    venue: "Bayfront Park",
    startDate: makeDate(2026, 3, 27),
    endDate: makeDate(2026, 3, 29),
    primaryDomain: "ultramusicfestival.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Ultra_Music_Festival",
    note: "Flagship Miami edition.",
  },
  {
    eventId: "EVT007",
    eventName: "Primavera Sound 2026",
    category: "Music",
    subcategory: "Festival",
    country: "Spain",
    city: "Barcelona",
    venue: "Parc del Forum",
    startDate: makeDate(2026, 6, 4),
    endDate: makeDate(2026, 6, 6),
    primaryDomain: "primaverasound.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Primavera_Sound_2026",
    note: "Main festival dates; city program runs around them.",
  },
  {
    eventId: "EVT008",
    eventName: "Lollapalooza 2026",
    category: "Music",
    subcategory: "Festival",
    country: "United States",
    city: "Chicago",
    venue: "Grant Park",
    startDate: makeDate(2026, 7, 30),
    endDate: makeDate(2026, 8, 2),
    primaryDomain: "lollapalooza.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Lollapalooza",
    note: "Chicago flagship edition.",
  },
  {
    eventId: "EVT009",
    eventName: "Burning Man 2026",
    category: "Festival",
    subcategory: "Desert / Art",
    country: "United States",
    city: "Black Rock City, Nevada",
    venue: "Black Rock Desert",
    startDate: makeDate(2026, 8, 30),
    endDate: makeDate(2026, 9, 7),
    primaryDomain: "burningman.org",
    sourceUrl: "https://en.wikipedia.org/wiki/Burning_Man",
    note: "Date window based on current 2026 public reporting.",
  },
  {
    eventId: "EVT010",
    eventName: "South by Southwest 2026",
    category: "Conference",
    subcategory: "Film / Music / Tech",
    country: "United States",
    city: "Austin, Texas",
    venue: "Multiple venues",
    startDate: makeDate(2026, 3, 12),
    endDate: makeDate(2026, 3, 18),
    primaryDomain: "sxsw.com",
    sourceUrl: "https://en.wikipedia.org/wiki/South_by_Southwest",
    note: "Includes film, music, and conference inventory.",
  },
  {
    eventId: "EVT011",
    eventName: "Sundance Film Festival 2026",
    category: "Entertainment",
    subcategory: "Film Festival",
    country: "United States",
    city: "Park City / Salt Lake City",
    venue: "Multiple venues",
    startDate: makeDate(2026, 1, 22),
    endDate: makeDate(2026, 2, 1),
    primaryDomain: "festival.sundance.org",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_Sundance_Film_Festival",
    note: "Last Utah edition before Boulder move in 2027.",
  },
  {
    eventId: "EVT012",
    eventName: "Tomorrowland Belgium 2026",
    category: "Music",
    subcategory: "EDM Festival",
    country: "Belgium",
    city: "Boom",
    venue: "De Schorre",
    startDate: makeDate(2026, 7, 17),
    endDate: makeDate(2026, 7, 26),
    primaryDomain: "tomorrowland.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Tomorrowland_(festival)",
    note: "Two weekends: 17-19 and 24-26 July 2026.",
  },
  {
    eventId: "EVT013",
    eventName: "Tomorrowland Thailand 2026",
    category: "Music",
    subcategory: "EDM Festival",
    country: "Thailand",
    city: "Pattaya",
    venue: "Wisdom Valley",
    startDate: makeDate(2026, 12, 11),
    endDate: makeDate(2026, 12, 13),
    primaryDomain: "tomorrowland.com",
    sourceUrl: "https://www.tomorrowland.com/",
    note: "First Asian edition.",
  },
  {
    eventId: "EVT014",
    eventName: "Austin City Limits Music Festival 2026",
    category: "Music",
    subcategory: "Festival",
    country: "United States",
    city: "Austin, Texas",
    venue: "Zilker Park",
    startDate: makeDate(2026, 10, 2),
    endDate: makeDate(2026, 10, 11),
    primaryDomain: "aclfestival.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Austin_City_Limits_Music_Festival",
    note: "Two weekends: 2-4 and 9-11 October 2026.",
  },
  {
    eventId: "EVT015",
    eventName: "Electric Daisy Carnival Las Vegas 2026",
    category: "Music",
    subcategory: "EDM Festival",
    country: "United States",
    city: "Las Vegas, Nevada",
    venue: "Las Vegas Motor Speedway",
    startDate: makeDate(2026, 5, 15),
    endDate: makeDate(2026, 5, 17),
    primaryDomain: "electricdaisycarnival.com",
    sourceUrl: "https://en.wikipedia.org/wiki/Electric_Daisy_Carnival",
    note: "Flagship Las Vegas edition.",
  },
  {
    eventId: "EVT016",
    eventName: "World Series of Poker 2026",
    category: "Entertainment",
    subcategory: "Poker",
    country: "United States",
    city: "Las Vegas, Nevada",
    venue: "Horseshoe and Paris Las Vegas",
    startDate: makeDate(2026, 5, 26),
    endDate: makeDate(2026, 7, 15),
    primaryDomain: "wsop.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_World_Series_of_Poker",
    note: "Festival of tournaments, not a single show.",
  },
  {
    eventId: "EVT017",
    eventName: "ATP Finals 2026",
    category: "Sport",
    subcategory: "Tennis",
    country: "Italy",
    city: "Turin",
    venue: "Inalpi Arena",
    startDate: makeDate(2026, 11, 15),
    endDate: makeDate(2026, 11, 22),
    primaryDomain: "nittoatpfinals.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_ATP_Finals",
    note: "Season-ending ATP event.",
  },
  {
    eventId: "EVT018",
    eventName: "WTA Finals 2026",
    category: "Sport",
    subcategory: "Tennis",
    country: "Saudi Arabia",
    city: "Riyadh",
    venue: "Riyadh venue",
    startDate: makeDate(2026, 11, 7),
    endDate: makeDate(2026, 11, 14),
    primaryDomain: "wtatennis.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_WTA_Finals",
    note: "Official year-end WTA championship.",
  },
  {
    eventId: "EVT019",
    eventName: "BNP Paribas Open 2026",
    category: "Sport",
    subcategory: "Tennis",
    country: "United States",
    city: "Indian Wells, California",
    venue: "Indian Wells Tennis Garden",
    startDate: makeDate(2026, 3, 4),
    endDate: makeDate(2026, 3, 15),
    primaryDomain: "bnpparibasopen.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_BNP_Paribas_Open",
    note: "Indian Wells Masters 1000 / WTA 1000 event.",
  },
  {
    eventId: "EVT020",
    eventName: "Miami Grand Prix 2026",
    category: "Sport",
    subcategory: "Formula 1",
    country: "United States",
    city: "Miami Gardens, Florida",
    venue: "Miami International Autodrome",
    startDate: makeDate(2026, 5, 1),
    endDate: makeDate(2026, 5, 3),
    primaryDomain: "f1miamigp.com",
    sourceUrl: "https://en.wikipedia.org/wiki/2026_Miami_Grand_Prix",
    note: "Sprint weekend.",
  },
];

const eventSignals = {
  EVT001: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Quadrennial",
    overbookingRisk: "High",
    priorityScore: 98,
    alertReason: "Richiamo globale e inventario scarso; monitora le finestre di registrazione e i drop.",
  },
  EVT002: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 96,
    alertReason: "Domanda guidata dal sorteggio e pressione del resale sono i segnali chiave.",
  },
  EVT003: {
    eticketMode: "Mixed",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Low",
    priorityScore: 70,
    alertReason: "Più orientato all'hospitality che ai fan presale; monitora i pacchetti ufficiali.",
  },
  EVT004: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 84,
    alertReason: "Fornitore ufficiale via SeatGeek; acquista presto per l'inventario premium.",
  },
  EVT005: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 97,
    alertReason: "Sellout rapidi e dinamiche di waitlist rendono critica la sorveglianza delle prevendite.",
  },
  EVT006: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 96,
    alertReason: "Evento EDM di punta con sellout frequenti; monitora early-bird e codici accesso.",
  },
  EVT007: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 95,
    alertReason: "Festival ad alta domanda; traccia i day split e gli annunci di vendita anticipata.",
  },
  EVT008: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 94,
    alertReason: "Festival ricorrente di grande scala con vendita rapida e forte domanda secondaria.",
  },
  EVT009: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 92,
    alertReason: "I biglietti possono sparire rapidamente; considera i drop ufficiali come urgenti.",
  },
  EVT010: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 89,
    alertReason: "I livelli di pass e le finestre temporali contano; controlla da vicino le date di lancio.",
  },
  EVT011: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 88,
    alertReason: "Domanda elevata, soprattutto per le anteprime e le proiezioni di punta.",
  },
  EVT012: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "Very High",
    priorityScore: 99,
    alertReason: "Pre-registrazione e controllo accessi sono cruciali; questo è l'evento alert principale.",
  },
  EVT013: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "First edition",
    overbookingRisk: "Medium",
    priorityScore: 87,
    alertReason: "Nuovo lancio di mercato; monitora allocazioni iniziali e ondate di prevendita.",
  },
  EVT014: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "Check",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 95,
    alertReason: "Domanda su due weekend e pressione dei top headliner possono causare sellout rapidi.",
  },
  EVT015: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 95,
    alertReason: "Evento EDM di punta con forte domanda iniziale e attività di resale.",
  },
  EVT016: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 83,
    alertReason: "Programma multi-evento; monitora i marquee bracelet e gli eventi ad alto buy-in.",
  },
  EVT017: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 82,
    alertReason: "Finali di fine stagione con posti limitati e inventario hospitality premium.",
  },
  EVT018: {
    eticketMode: "eTicket",
    amexSignal: "Unknown",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 81,
    alertReason: "Evento ufficiale di fine stagione; usa la prima finestra di acquisto disponibile.",
  },
  EVT019: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "Medium",
    priorityScore: 84,
    alertReason: "L'inventario Masters 1000 può essere stretto per le sessioni premium.",
  },
  EVT020: {
    eticketMode: "eTicket",
    amexSignal: "Potential",
    fanClubAlert: "No",
    recurrence: "Annual",
    overbookingRisk: "High",
    priorityScore: 90,
    alertReason: "La domanda Formula 1 esplode sulle finestre ufficiali e sui drop hospitality.",
  },
};

const siteClickScoreByBrand = {
  ticketmaster: 100,
  eventim: 97,
  seetickets: 94,
  seatgeek: 93,
  stubhub: 92,
  viagogo: 91,
  axs: 90,
  eventbrite: 89,
  ticketek: 88,
  livenation: 87,
  tixr: 86,
  ticketiq: 85,
  ticketnetwork: 84,
  ticketcity: 83,
  ticketliquidator: 82,
  tickpick: 81,
  universe: 80,
  tickettailor: 79,
  etix: 78,
  showclix: 77,
  ticketbud: 76,
  ticketleap: 75,
  showpass: 74,
  yapsody: 73,
  vivenu: 72,
  intix: 71,
  fienta: 70,
  getyourguide: 69,
  klook: 68,
  headout: 67,
  tiqets: 66,
  musement: 65,
  viator: 64,
  fever: 63,
  todaytix: 62,
  goldstar: 61,
  eventfinda: 60,
  passline: 59,
  sympla: 58,
  ingresse: 57,
  ingresso: 56,
  p1travel: 55,
  tixel: 54,
  eventfrog: 53,
  billetlugen: 52,
  ticketportal: 51,
  ticketone: 50,
  ticketswap: 49,
  humanitix: 48,
  billetto: 47,
};

const officialSiteClickScoreByBrand = {
  "fifa tickets": 99,
  wimbledon: 96,
  "tomorrowland": 98,
  "coachella": 95,
  "ultra music festival": 94,
  "primavera sound": 93,
  "lollapalooza": 92,
  "electric daisy carnival": 94,
  "burning man": 90,
  sxsw: 89,
  sundance: 88,
  "acl festival": 92,
  "world series of poker": 87,
  "nitto atp finals": 85,
  "wta finals": 84,
  "bnp paribas open": 85,
  "miami grand prix": 89,
  "formula 1": 90,
  "tour de france": 86,
  "usga": 88,
  "monte-carlo masters": 84,
  silverstone: 87,
  "us open tennis": 93,
  "the open": 92,
  wembley: 87,
  "the o2": 86,
  "madison square garden": 88,
  "barclays center": 85,
  "scotiabank arena": 84,
  "rogers centre": 84,
  "hard rock stadium": 86,
  bonnaroo: 90,
  "governors ball": 88,
  "reading festival": 86,
  "leeds festival": 86,
  "download festival": 87,
  "sziget festival": 85,
  creamfields: 87,
  "wacken open air": 84,
  "electric forest": 83,
  "rock in rio": 88,
};

function normalizeKey(value) {
  return String(value || "").trim().toLowerCase();
}

function computeSiteClickScore(brand, domain, siteType) {
  const brandKey = normalizeKey(brand);
  const officialScore = officialSiteClickScoreByBrand[brandKey];
  if (typeof officialScore === "number") {
    return officialScore;
  }
  const siteScore = siteClickScoreByBrand[brandKey];
  if (typeof siteScore === "number") {
    return siteScore;
  }
  if (siteType === "Official Portal") return 80;
  if (siteType === "Primary Platform") return 68;
  if (siteType === "Marketplace") return 60;
  if (siteType === "Secondary Marketplace") return 58;
  if (siteType === "Experience Marketplace") return 55;
  if (siteType === "Travel / Event Packages") return 52;
  return 50;
}

function clickTier(score) {
  if (score >= 90) return "Tier 1";
  if (score >= 80) return "Tier 2";
  if (score >= 70) return "Tier 3";
  return "Tier 4";
}

const familyDefinitions = [
  {
    brand: "Ticketmaster",
    prefix: "ticketmaster",
    tlds: [
      ".com",
      ".ca",
      ".co.uk",
      ".de",
      ".es",
      ".fr",
      ".it",
      ".nl",
      ".com.au",
      ".co.nz",
      ".mx",
      ".ie",
      ".be",
      ".ch",
      ".dk",
      ".se",
      ".no",
      ".fi",
      ".pl",
      ".cz",
      ".hu",
      ".ro",
      ".tr",
      ".cl",
    ],
    siteType: "Regional Platform",
    primaryUse: "Concerts / Sports / Festivals",
    region: "Global",
  },
  {
    brand: "Eventim",
    prefix: "eventim",
    tlds: [
      ".de",
      ".com",
      ".co.uk",
      ".fr",
      ".it",
      ".nl",
      ".es",
      ".pl",
      ".cz",
      ".hu",
      ".ro",
      ".sk",
      ".hr",
      ".rs",
      ".si",
      ".bg",
      ".at",
      ".ch",
      ".dk",
      ".se",
      ".fi",
      ".no",
      ".tr",
    ],
    siteType: "Regional Platform",
    primaryUse: "Concerts / Sports / Festivals",
    region: "Europe",
  },
  {
    brand: "See Tickets",
    prefix: "seetickets",
    tlds: [
      ".com",
      ".co.uk",
      ".fr",
      ".de",
      ".es",
      ".it",
      ".nl",
      ".be",
      ".ch",
      ".com.au",
      ".co.nz",
      ".us",
    ],
    siteType: "Regional Platform",
    primaryUse: "Concerts / Festivals",
    region: "Global",
  },
  {
    brand: "Billetto",
    prefix: "billetto",
    tlds: [".com", ".co.uk", ".dk", ".se", ".no", ".fi", ".nl", ".de", ".fr", ".at"],
    siteType: "Regional Platform",
    primaryUse: "Community / Events",
    region: "Europe",
  },
  {
    brand: "Viagogo",
    prefix: "viagogo",
    tlds: [".com", ".co.uk", ".de", ".fr", ".es", ".it", ".nl", ".ca", ".com.au", ".be"],
    siteType: "Secondary Marketplace",
    primaryUse: "Resale",
    region: "Global",
  },
  {
    brand: "Eventbrite",
    prefix: "eventbrite",
    tlds: [".com", ".co.uk", ".ca", ".com.au", ".ie", ".de", ".fr", ".nl"],
    siteType: "Marketplace",
    primaryUse: "Live events / community",
    region: "Global",
  },
  {
    brand: "Humanitix",
    prefix: "humanitix",
    tlds: [".com", ".com.au", ".co.nz", ".co.uk", ".ca", ".sg"],
    siteType: "Marketplace",
    primaryUse: "Community / Non-profit",
    region: "Global",
  },
  {
    brand: "AXS",
    prefix: "axs",
    tlds: [".com", ".co.uk", ".com.au", ".ca", ".de"],
    siteType: "Primary Platform",
    primaryUse: "Sports / Concerts",
    region: "Global",
  },
  {
    brand: "Ticketek",
    prefix: "ticketek",
    tlds: [".com.au", ".co.nz", ".com"],
    siteType: "Primary Platform",
    primaryUse: "Sports / Concerts",
    region: "Oceania",
  },
  {
    brand: "TicketOne",
    prefix: "ticketone",
    tlds: [".it", ".de", ".com"],
    siteType: "Primary Platform",
    primaryUse: "Concerts / Sports",
    region: "Europe",
  },
  {
    brand: "Ticketportal",
    prefix: "ticketportal",
    tlds: [".cz", ".sk", ".hu", ".pl", ".ro"],
    siteType: "Primary Platform",
    primaryUse: "Concerts / Sports",
    region: "Central Europe",
  },
  {
    brand: "TicketSwap",
    prefix: "ticketswap",
    tlds: [".com", ".nl", ".de", ".fr", ".be", ".es"],
    siteType: "Secondary Marketplace",
    primaryUse: "Resale",
    region: "Global",
  },
];

const globalSites = [
  ["SeatGeek", "seatgeek.com", "Secondary Marketplace", "Concerts / Sports / Theater", "Global"],
  ["StubHub", "stubhub.com", "Secondary Marketplace", "Concerts / Sports / Theater", "Global"],
  ["Vivid Seats", "vividseats.com", "Secondary Marketplace", "Concerts / Sports / Theater", "North America"],
  ["TickPick", "tickpick.com", "Secondary Marketplace", "Concerts / Sports / Theater", "North America"],
  ["TicketIQ", "ticketiq.com", "Aggregator", "Concerts / Sports / Theater", "North America"],
  ["TicketNetwork", "ticketnetwork.com", "Secondary Marketplace", "Concerts / Sports / Theater", "North America"],
  ["TicketCity", "ticketcity.com", "Secondary Marketplace", "Concerts / Sports / Theater", "North America"],
  ["TicketLiquidator", "ticketliquidator.com", "Secondary Marketplace", "Concerts / Sports / Theater", "North America"],
  ["GameTime", "gametime.co", "Secondary Marketplace", "Sports / Concerts", "North America"],
  ["RazorGator", "razorgator.com", "Secondary Marketplace", "Sports / Concerts", "North America"],
  ["Universe", "universe.com", "Marketplace", "Concerts / Festivals / Community", "Global"],
  ["Tixr", "tixr.com", "Primary Platform", "Concerts / Festivals / Sports", "Global"],
  ["Ticket Tailor", "tickettailor.com", "Primary Platform", "Community / Events", "Global"],
  ["Etix", "etix.com", "Primary Platform", "Concerts / Festivals / Sports", "North America"],
  ["Front Gate Tickets", "frontgatetickets.com", "Primary Platform", "Festivals / Concerts", "North America"],
  ["Brown Paper Tickets", "brownpapertickets.com", "Marketplace", "Community / Theater / Music", "North America"],
  ["Showclix", "showclix.com", "Primary Platform", "Festivals / Live events", "North America"],
  ["Ticketbud", "ticketbud.com", "Primary Platform", "Community / Events", "North America"],
  ["TicketLeap", "ticketleap.com", "Marketplace", "Community / Festivals", "North America"],
  ["Showpass", "showpass.com", "Primary Platform", "Sports / Venues / Attractions", "North America"],
  ["Yapsody", "yapsody.com", "Primary Platform", "Concerts / Festivals / Community", "Global"],
  ["Ticketsource", "ticketsource.co.uk", "Primary Platform", "UK events / Community", "United Kingdom"],
  ["Vivenu", "vivenu.com", "Primary Platform", "Concerts / Sports / Venues", "Global"],
  ["Intix", "intix.com", "Primary Platform", "Concerts / Events", "Australia / Asia"],
  ["Fienta", "fienta.com", "Primary Platform", "Community / Events", "Europe"],
  ["GetYourGuide", "getyourguide.com", "Experience Marketplace", "Attractions / Tours", "Global"],
  ["Klook", "klook.com", "Experience Marketplace", "Attractions / Tours", "Asia Pacific"],
  ["Headout", "headout.com", "Experience Marketplace", "Attractions / Tours", "Global"],
  ["Tiqets", "tiqets.com", "Experience Marketplace", "Attractions / Museums", "Global"],
  ["Musement", "musement.com", "Experience Marketplace", "Attractions / Tours", "Global"],
  ["Viator", "viator.com", "Experience Marketplace", "Attractions / Tours", "Global"],
  ["Fever", "feverup.com", "Experience Marketplace", "Immersive events / nightlife", "Global"],
  ["TodayTix", "todaytix.com", "Experience Marketplace", "Theater / Arts", "Global"],
  ["Goldstar", "goldstar.com", "Experience Marketplace", "Theater / Comedy / Music", "North America"],
  ["Eventfinda", "eventfinda.co.nz", "Marketplace", "Events / Entertainment", "Oceania"],
  ["Passline", "passline.com", "Primary Platform", "Concerts / Sports / Festivals", "Latin America"],
  ["Sympla", "sympla.com.br", "Primary Platform", "Brazil events", "Latin America"],
  ["Ingresse", "ingresse.com", "Primary Platform", "Brazil events / nightlife", "Latin America"],
  ["Ingresso", "ingresso.com", "Primary Platform", "Brazil events", "Latin America"],
  ["P1 Travel", "p1travel.com", "Travel / Event Packages", "Sports / Concerts / Packages", "Europe"],
  ["Live Nation", "livenation.com", "Primary Platform", "Concerts / Festivals", "Global"],
  ["Tixel", "tixel.com", "Secondary Marketplace", "Resale", "Australia / Global"],
  ["Eventfrog", "eventfrog.ch", "Marketplace", "Events / Community", "Switzerland"],
  ["Billetlugen", "billetlugen.dk", "Primary Platform", "Concerts / Sports / Festivals", "Denmark"],
];

const officialPortalSites = [
  ["FIFA Tickets", "fifa.com", "Official Portal", "Sports / Football", "Global"],
  ["Wimbledon", "wimbledon.com", "Official Portal", "Sports / Tennis", "United Kingdom"],
  ["Tour de France", "letour.fr", "Official Portal", "Sports / Cycling", "France"],
  ["USGA", "usga.org", "Official Portal", "Sports / Golf", "United States"],
  ["Coachella", "coachella.com", "Official Portal", "Music / Festival", "United States"],
  ["Ultra Music Festival", "ultramusicfestival.com", "Official Portal", "Music / EDM", "United States"],
  ["Primavera Sound", "primaverasound.com", "Official Portal", "Music / Festival", "Spain"],
  ["Lollapalooza", "lollapalooza.com", "Official Portal", "Music / Festival", "United States"],
  ["Burning Man", "burningman.org", "Official Portal", "Festival / Art", "United States"],
  ["SXSW", "sxsw.com", "Official Portal", "Conference / Festival", "United States"],
  ["Sundance", "festival.sundance.org", "Official Portal", "Film Festival", "United States"],
  ["Tomorrowland", "tomorrowland.com", "Official Portal", "Music / EDM", "Belgium / Thailand"],
  ["ACL Festival", "aclfestival.com", "Official Portal", "Music / Festival", "United States"],
  ["EDC", "electricdaisycarnival.com", "Official Portal", "Music / EDM", "United States"],
  ["WSOP", "wsop.com", "Official Portal", "Poker", "United States"],
  ["Nitto ATP Finals", "nittoatpfinals.com", "Official Portal", "Sports / Tennis", "Italy"],
  ["WTA Finals", "wtatennis.com", "Official Portal", "Sports / Tennis", "Global"],
  ["BNP Paribas Open", "bnpparibasopen.com", "Official Portal", "Sports / Tennis", "United States"],
  ["Miami Grand Prix", "f1miamigp.com", "Official Portal", "Sports / Formula 1", "United States"],
  ["Formula 1", "formula1.com", "Official Portal", "Sports / Formula 1", "Global"],
  ["Monte-Carlo Masters", "montecarlotennismasters.com", "Official Portal", "Sports / Tennis", "Monaco"],
  ["Silverstone", "silverstone.co.uk", "Official Portal", "Sports / Motorsport", "United Kingdom"],
  ["US Open Tennis", "usopen.com", "Official Portal", "Sports / Tennis", "United States"],
  ["The Open", "theopen.com", "Official Portal", "Sports / Golf", "United Kingdom"],
  ["Wembley Stadium", "wembleystadium.com", "Official Portal", "Venue / Sports / Concerts", "United Kingdom"],
  ["The O2", "theo2.co.uk", "Official Portal", "Venue / Concerts / Sports", "United Kingdom"],
  ["Madison Square Garden", "madisonsquaregarden.com", "Official Portal", "Venue / Concerts / Sports", "United States"],
  ["Barclays Center", "barclayscenter.com", "Official Portal", "Venue / Concerts / Sports", "United States"],
  ["Scotiabank Arena", "scotiabankarena.com", "Official Portal", "Venue / Concerts / Sports", "Canada"],
  ["Rogers Centre", "rogerscentre.com", "Official Portal", "Venue / Sports / Concerts", "Canada"],
  ["Hard Rock Stadium", "hardrockstadium.com", "Official Portal", "Venue / Sports / Concerts", "United States"],
  ["Bonnaroo", "bonnaroo.com", "Official Portal", "Music / Festival", "United States"],
  ["Governors Ball", "govball.com", "Official Portal", "Music / Festival", "United States"],
  ["Reading Festival", "readingfestival.com", "Official Portal", "Music / Festival", "United Kingdom"],
  ["Leeds Festival", "leedsfestival.com", "Official Portal", "Music / Festival", "United Kingdom"],
  ["Download Festival", "downloadfestival.co.uk", "Official Portal", "Music / Festival", "United Kingdom"],
  ["Sziget Festival", "szigetfestival.com", "Official Portal", "Music / Festival", "Hungary"],
  ["Creamfields", "creamfields.com", "Official Portal", "Music / EDM Festival", "United Kingdom"],
  ["Wacken Open Air", "wacken.com", "Official Portal", "Music / Metal Festival", "Germany"],
  ["Electric Forest", "electricforest.com", "Official Portal", "Music / Festival", "United States"],
  ["Rock in Rio", "rockinrio.com", "Official Portal", "Music / Festival", "Brazil / Portugal"],
];

function buildSiteRows() {
  const rows = [];
  const seen = new Set();
  let counter = 1;

  const addRow = (brand, domain, siteType, primaryUse, region, notes = "") => {
    const normalized = domain.toLowerCase();
    if (seen.has(normalized)) {
      return;
    }
    seen.add(normalized);
    const clickScoreProxy = computeSiteClickScore(brand, domain, siteType);
    rows.push({
      siteId: `TS${padId(counter++)}`,
      brand,
      domain: urlFor(domain),
      siteType,
      primaryUse,
      region,
      sourceUrl: urlFor(domain),
      notes,
      clickScoreProxy,
      clickTier: clickTier(clickScoreProxy),
    });
  };

  for (const family of familyDefinitions) {
    for (const tld of family.tlds) {
      addRow(
        family.brand,
        `${family.prefix}${tld}`,
        family.siteType,
        family.primaryUse,
        family.region,
        `${family.brand} regional site`
      );
    }
  }

  for (const [brand, domain, siteType, primaryUse, region] of globalSites) {
    addRow(brand, domain, siteType, primaryUse, region);
  }

  for (const [brand, domain, siteType, primaryUse, region] of officialPortalSites) {
    addRow(brand, domain, siteType, primaryUse, region, "Official ticketing or venue portal");
  }

  if (rows.length < 200) {
    throw new Error(`Only built ${rows.length} site rows; expected at least 200.`);
  }

  rows.sort((a, b) => b.clickScoreProxy - a.clickScoreProxy || a.brand.localeCompare(b.brand) || a.domain.localeCompare(b.domain));
  const renumberedRows = rows.slice(0, 200).map((row, index) => ({
    ...row,
    siteId: `TS${padId(index + 1)}`,
  }));
  return renumberedRows;
}

const siteRows = buildSiteRows();
const siteIdByDomain = new Map(siteRows.map((row) => [row.domain.replace(/^https:\/\//, ""), row.siteId]));

const eventSiteDomainById = new Map([
  ["EVT001", "fifa.com"],
  ["EVT002", "wimbledon.com"],
  ["EVT003", "letour.fr"],
  ["EVT004", "seatgeek.com"],
  ["EVT005", "coachella.com"],
  ["EVT006", "ultramusicfestival.com"],
  ["EVT007", "primaverasound.com"],
  ["EVT008", "lollapalooza.com"],
  ["EVT009", "burningman.org"],
  ["EVT010", "sxsw.com"],
  ["EVT011", "festival.sundance.org"],
  ["EVT012", "tomorrowland.com"],
  ["EVT013", "tomorrowland.com"],
  ["EVT014", "aclfestival.com"],
  ["EVT015", "electricdaisycarnival.com"],
  ["EVT016", "wsop.com"],
  ["EVT017", "nittoatpfinals.com"],
  ["EVT018", "wtatennis.com"],
  ["EVT019", "bnpparibasopen.com"],
  ["EVT020", "f1miamigp.com"],
]);

const eventTableRows = eventRows.map((event) => {
  const domain = eventSiteDomainById.get(event.eventId);
  const siteId = siteIdByDomain.get(domain);
  return {
    ...event,
    primarySiteId: siteId,
  };
});

const workbook = Workbook.create();
const eventsSheet = workbook.worksheets.add("Eventi");
const sitesSheet = workbook.worksheets.add("TicketingSites");
const mapBaseSheet = workbook.worksheets.add("MappaBase");
const mapSheet = workbook.worksheets.add("Mappa");
const analysisSheet = workbook.worksheets.add("Analisi");

function styleTitleBlock(sheet, usedCols, title, subtitle) {
  const titleRange = sheet.getRange(`A1:${usedCols}1`);
  titleRange.merge();
  titleRange.values = [[title]];
  titleRange.format.fill = "#0F172A";
  titleRange.format.font = { color: "#FFFFFF", bold: true, size: 14 };
  titleRange.format.horizontalAlignment = "left";
  titleRange.format.verticalAlignment = "center";
  titleRange.format.rowHeight = 28;

  const subtitleRange = sheet.getRange(`A2:${usedCols}2`);
  subtitleRange.merge();
  subtitleRange.values = [[subtitle]];
  subtitleRange.format.fill = "#1E293B";
  subtitleRange.format.font = { color: "#E2E8F0", italic: true, size: 10 };
  subtitleRange.format.horizontalAlignment = "left";
  subtitleRange.format.verticalAlignment = "center";
  subtitleRange.format.rowHeight = 22;
}

function styleHeader(range) {
  range.format.fill = "#0F766E";
  range.format.font = { color: "#FFFFFF", bold: true };
  range.format.horizontalAlignment = "center";
  range.format.verticalAlignment = "center";
  range.format.wrapText = true;
}

function styleData(range) {
  range.format.fill = "#FFFFFF";
  range.format.font = { color: "#0F172A" };
  range.format.borders = { preset: "all", style: "thin", color: "#E2E8F0" };
  range.format.verticalAlignment = "center";
}

function setColWidths(sheet, widths) {
  widths.forEach((width, index) => {
    sheet.getRange(`${String.fromCharCode(65 + index)}1`).format.columnWidth = width;
  });
}

eventsSheet.showGridLines = false;
sitesSheet.showGridLines = false;
mapSheet.showGridLines = false;
analysisSheet.showGridLines = false;

styleTitleBlock(
  eventsSheet,
  "Q",
  "Database Eventi Globali - Seed Operativo",
  "Aggiornato al 2026-06-25 | 20 eventi curati con seller primario e fonti tracciabili"
);
styleTitleBlock(
  sitesSheet,
  "J",
  "Catalogo Ticketing Mondiale",
  "200 siti tra marketplace, piattaforme regionali, experience marketplace e portali ufficiali con proxy click"
);
styleTitleBlock(
  mapBaseSheet,
  "I",
  "Mappa Evento -> Seller",
  "Relazione primaria usata per la pipeline di reticketing e per i controlli giornalieri"
);
styleTitleBlock(
  mapSheet,
  "K",
  "Mappa Evento -> Seller",
  "Vista operativa: solo eventi futuri nei prossimi 2 anni, countdown in rosso e con segno meno"
);
styleTitleBlock(
  analysisSheet,
  "L",
  "Bot Analitico - Priorita e Alert",
  "Classifica eventi e siti con logica di acquisto anticipato, pre-sale e rischio sellout"
);

const eventHeaders = [
  "EventID",
  "Evento",
  "Categoria",
  "Sottocategoria",
  "Paese",
  "Citta",
  "Venue",
  "StartDate",
  "EndDate",
  "PrimarySiteID",
  "PrimarySite",
  "PrimarySiteURL",
  "FonteEvento",
  "DaysToEvent",
  "Window",
  "Status",
  "Note",
];
eventsSheet.getRange("A4:Q4").values = [eventHeaders];
styleHeader(eventsSheet.getRange("A4:Q4"));

const eventDataStartRow = 5;
const eventValues = eventTableRows.map((event) => [
  event.eventId,
  event.eventName,
  event.category,
  event.subcategory,
  event.country,
  event.city,
  event.venue,
  event.startDate,
  event.endDate,
  event.primarySiteId,
  null,
  null,
  event.sourceUrl,
  null,
  null,
  null,
  event.note,
]);

eventsSheet.getRange(`A${eventDataStartRow}:Q${eventDataStartRow + eventValues.length - 1}`).values = eventValues;
for (let i = 0; i < eventValues.length; i += 1) {
  const row = eventDataStartRow + i;
  eventsSheet.getRange(`K${row}:P${row}`).formulas = [[
    `=IFERROR(INDEX('TicketingSites'!$B$5:$B$204,MATCH(J${row},'TicketingSites'!$A$5:$A$204,0)),"")`,
    `=IFERROR(INDEX('TicketingSites'!$C$5:$C$204,MATCH(J${row},'TicketingSites'!$A$5:$A$204,0)),"")`,
    null,
    `=TEXT(ROUND(H${row}-TODAY(),0),"0")`,
    `=IF(VALUE(N${row})<0,"Passato",IF(VALUE(N${row})<=30,"0-30 giorni",IF(VALUE(N${row})<=90,"31-90 giorni","90+ giorni")))`,
    `=IF(VALUE(N${row})<0,"Expired",IF(VALUE(N${row})<=7,"Urgent",IF(VALUE(N${row})<=30,"Hot","Watch")))`,
  ]];
}
eventsSheet.getRange(`H${eventDataStartRow}:I${eventDataStartRow + eventValues.length - 1}`).format.numberFormat = "yyyy-mm-dd";
eventsSheet.getRange(`A${eventDataStartRow}:Q${eventDataStartRow + eventValues.length - 1}`).format.wrapText = true;
eventsSheet.getRange(`A${eventDataStartRow}:Q${eventDataStartRow + eventValues.length - 1}`).format.autofitRows();
styleData(eventsSheet.getRange(`A${eventDataStartRow}:Q${eventDataStartRow + eventValues.length - 1}`));
eventsSheet.getRange(`N${eventDataStartRow}:P${eventDataStartRow + eventValues.length - 1}`).format.numberFormat = "@";

setColWidths(eventsSheet, [10, 28, 14, 16, 18, 18, 24, 12, 12, 14, 22, 24, 34, 12, 16, 12, 34]);
eventsSheet.freezePanes.freezeRows(4);
eventsSheet.dataValidations.add({
  range: `C${eventDataStartRow}:C${eventDataStartRow + eventValues.length - 1}`,
  rule: { type: "list", values: ["Sport", "Music", "Festival", "Entertainment", "Conference"] },
});

const siteHeaders = [
  "SiteID",
  "Brand",
  "Domain",
  "SiteType",
  "PrimaryUse",
  "Region",
  "SourceURL",
  "ClickScoreProxy",
  "ClickTier",
  "Notes",
];
sitesSheet.getRange("A4:J4").values = [siteHeaders];
styleHeader(sitesSheet.getRange("A4:J4"));

const siteDataStartRow = 5;
const siteValues = siteRows.map((site) => [
  site.siteId,
  site.brand,
  site.domain,
  site.siteType,
  site.primaryUse,
  site.region,
  site.sourceUrl,
  site.clickScoreProxy,
  site.clickTier,
  site.notes,
]);

sitesSheet.getRange(`A${siteDataStartRow}:J${siteDataStartRow + siteValues.length - 1}`).values = siteValues;
styleData(sitesSheet.getRange(`A${siteDataStartRow}:J${siteDataStartRow + siteValues.length - 1}`));
sitesSheet.getRange(`A${siteDataStartRow}:J${siteDataStartRow + siteValues.length - 1}`).format.wrapText = true;
sitesSheet.getRange(`A${siteDataStartRow}:J${siteDataStartRow + siteValues.length - 1}`).format.autofitRows();
sitesSheet.dataValidations.add({
  range: `D${siteDataStartRow}:D${siteDataStartRow + siteValues.length - 1}`,
  rule: {
    type: "list",
    values: ["Regional Platform", "Primary Platform", "Marketplace", "Secondary Marketplace", "Experience Marketplace", "Official Portal", "Travel / Event Packages"],
  },
});
setColWidths(sitesSheet, [10, 24, 28, 22, 28, 16, 34, 14, 12, 30]);
sitesSheet.freezePanes.freezeRows(4);

const mapHeaders = [
  "EventID",
  "Evento",
  "Categoria",
  "PrimarySiteID",
  "SiteBrand",
  "SiteDomain",
  "MatchReason",
  "SourceEvent",
  "SourceSite",
];
mapBaseSheet.getRange("A4:I4").values = [mapHeaders];
styleHeader(mapBaseSheet.getRange("A4:I4"));

const mapDataStartRow = 5;
const mapValues = eventTableRows.map((event) => [
  event.eventId,
  event.eventName,
  event.category,
  event.primarySiteId,
  null,
  null,
  event.note,
  event.sourceUrl,
  null,
]);
mapBaseSheet.getRange(`A${mapDataStartRow}:I${mapDataStartRow + mapValues.length - 1}`).values = mapValues;
for (let i = 0; i < mapValues.length; i += 1) {
  const row = mapDataStartRow + i;
  mapBaseSheet.getRange(`E${row}:F${row}`).formulas = [[
    `=IFERROR(INDEX('TicketingSites'!$B$5:$B$204,MATCH(D${row},'TicketingSites'!$A$5:$A$204,0)),"")`,
    `=IFERROR(INDEX('TicketingSites'!$C$5:$C$204,MATCH(D${row},'TicketingSites'!$A$5:$A$204,0)),"")`,
  ]];
  mapBaseSheet.getRange(`I${row}`).formulas = [[
    `=IFERROR(INDEX('TicketingSites'!$G$5:$G$204,MATCH(D${row},'TicketingSites'!$A$5:$A$204,0)),"")`,
  ]];
}
styleData(mapBaseSheet.getRange(`A${mapDataStartRow}:I${mapDataStartRow + mapValues.length - 1}`));
mapBaseSheet.getRange(`A${mapDataStartRow}:I${mapDataStartRow + mapValues.length - 1}`).format.wrapText = true;
mapBaseSheet.getRange(`A${mapDataStartRow}:I${mapDataStartRow + mapValues.length - 1}`).format.autofitRows();
setColWidths(mapBaseSheet, [10, 28, 14, 14, 24, 28, 28, 34, 34]);
mapBaseSheet.freezePanes.freezeRows(4);

const futureMapHeaders = [
  "EventID",
  "Countdown",
  "Data Evento",
  "Evento",
  "Categoria",
  "PrimarySiteID",
  "SiteBrand",
  "SiteDomain",
  "MatchReason",
  "SourceEvent",
  "SourceSite",
];
mapSheet.getRange("A4:K4").values = [futureMapHeaders];
styleHeader(mapSheet.getRange("A4:K4"));
mapSheet.getRange("A5").formulas = [[
  `=FILTER({'MappaBase'!A5:A204\\ARRAYFORMULA(TODAY()-IFERROR(VLOOKUP('MappaBase'!A5:A204;'Eventi'!$A$5:$H$204;8;FALSE);""))\\ARRAYFORMULA(IFERROR(VLOOKUP('MappaBase'!A5:A204;'Eventi'!$A$5:$H$204;8;FALSE);""))\\'MappaBase'!B5:B204\\'MappaBase'!C5:C204\\'MappaBase'!D5:D204\\'MappaBase'!E5:E204\\'MappaBase'!F5:F204\\'MappaBase'!G5:G204\\'MappaBase'!H5:H204\\'MappaBase'!I5:I204};ARRAYFORMULA('MappaBase'!A5:A204<>"");ARRAYFORMULA(IFERROR(VLOOKUP('MappaBase'!A5:A204;'Eventi'!$A$5:$H$204;8;FALSE);""))>=TODAY();ARRAYFORMULA(IFERROR(VLOOKUP('MappaBase'!A5:A204;'Eventi'!$A$5:$H$204;8;FALSE);""))<=TODAY()+730)`,
]];
styleData(mapSheet.getRange("A5:K204"));
mapSheet.getRange("A5:K204").format.wrapText = true;
mapSheet.getRange("A5:K204").format.autofitRows();
mapSheet.getRange("B5:B204").format.numberFormat = "0";
mapSheet.getRange("C5:C204").format.numberFormat = "yyyy-mm-dd";
mapSheet.getRange("B5:B204").format.font = { color: "#CC0000", bold: true };
setColWidths(mapSheet, [10, 28, 14, 14, 24, 28, 28, 34, 34, 12, 10]);
mapSheet.freezePanes.freezeRows(4);

const analysisEventRows = eventTableRows
  .map((event) => {
    const signal = eventSignals[event.eventId];
    const siteRow = siteRows.find((row) => row.siteId === event.primarySiteId);
    return {
      eventId: event.eventId,
      eventName: event.eventName,
      startDate: event.startDate,
      primarySite: siteRow ? siteRow.brand : "",
      ticketingMode: signal.eticketMode,
      amexSignal: signal.amexSignal,
      fanClubAlert: signal.fanClubAlert,
      recurrence: signal.recurrence,
      overbookingRisk: signal.overbookingRisk,
      priorityScore: signal.priorityScore,
      alertReason: signal.alertReason,
    };
  })
  .sort((a, b) => b.priorityScore - a.priorityScore || a.eventName.localeCompare(b.eventName));

const analysisSiteRows = siteRows.slice(0, 20).map((site) => ({
  siteId: site.siteId,
  brand: site.brand,
  domain: site.domain,
  clickScoreProxy: site.clickScoreProxy,
  clickTier: site.clickTier,
  siteType: site.siteType,
  region: site.region,
  whyRanked: site.clickScoreProxy >= 90
    ? "Major global demand and direct ticketing reach."
    : site.clickScoreProxy >= 80
      ? "Strong general ticketing visibility."
      : "Useful niche or regional coverage.",
}));

analysisSheet.getRange("A4:B4").merge();
analysisSheet.getRange("A4:B4").values = [["Totale eventi"]];
analysisSheet.getRange("A5:B5").merge();
analysisSheet.getRange("A5:B5").formulas = [[`=COUNTA(A9:A${8 + analysisEventRows.length})`]];
analysisSheet.getRange("C4:D4").merge();
analysisSheet.getRange("C4:D4").values = [["Alert alti/critici"]];
analysisSheet.getRange("C5:D5").merge();
analysisSheet.getRange("C5:D5").formulas = [[`=COUNTIF(K9:K${8 + analysisEventRows.length},"High")+COUNTIF(K9:K${8 + analysisEventRows.length},"Critical")`]];
analysisSheet.getRange("E4:F4").merge();
analysisSheet.getRange("E4:F4").values = [["Controllo fan club"]];
analysisSheet.getRange("E5:F5").merge();
analysisSheet.getRange("E5:F5").formulas = [[`=COUNTIF(G9:G${8 + analysisEventRows.length},"Check")`]];
analysisSheet.getRange("G4:H4").merge();
analysisSheet.getRange("G4:H4").values = [["Overbooking alto"]];
analysisSheet.getRange("G5:H5").merge();
analysisSheet.getRange("G5:H5").formulas = [[`=COUNTIF(I9:I${8 + analysisEventRows.length},"High")+COUNTIF(I9:I${8 + analysisEventRows.length},"Very High")`]];
analysisSheet.getRange("I4:J4").merge();
analysisSheet.getRange("I4:J4").values = [["Prima e-ticket"]];
analysisSheet.getRange("I5:J5").merge();
analysisSheet.getRange("I5:J5").formulas = [[`=COUNTIF(E9:E${8 + analysisEventRows.length},"eTicket")`]];
analysisSheet.getRange("K4:L4").merge();
analysisSheet.getRange("K4:L4").values = [["Siti ticketing top"]];
analysisSheet.getRange("K5:L5").merge();
analysisSheet.getRange("K5:L5").formulas = [[`=COUNTIF('TicketingSites'!$H$5:$H$204,">=90")`]];

for (const titleRange of ["A4:B4", "C4:D4", "E4:F4", "G4:H4", "I4:J4", "K4:L4"]) {
  analysisSheet.getRange(titleRange).format.fill = "#1E293B";
  analysisSheet.getRange(titleRange).format.font = { color: "#FFFFFF", bold: true };
  analysisSheet.getRange(titleRange).format.horizontalAlignment = "center";
  analysisSheet.getRange(titleRange).format.verticalAlignment = "center";
}
for (const valueRange of ["A5:B5", "C5:D5", "E5:F5", "G5:H5", "I5:J5", "K5:L5"]) {
  analysisSheet.getRange(valueRange).format.fill = "#E2E8F0";
  analysisSheet.getRange(valueRange).format.font = { color: "#0F172A", bold: true, size: 12 };
  analysisSheet.getRange(valueRange).format.horizontalAlignment = "center";
  analysisSheet.getRange(valueRange).format.verticalAlignment = "center";
}

const analysisEventHeaders = [
  "EventID",
  "Evento",
  "DataInizio",
  "PrimarySite",
  "ModalitàTicketing",
  "SegnaleAmEx",
  "AlertFanClub",
  "Ricorrenza",
  "RischioOverbooking",
  "PunteggioPriorità",
  "LivelloAlert",
  "MotivazioneAlert",
];
analysisSheet.getRange("A8:L8").values = [analysisEventHeaders];
styleHeader(analysisSheet.getRange("A8:L8"));

const analysisEventStartRow = 9;
const analysisEventValues = analysisEventRows.map((event) => [
  event.eventId,
  event.eventName,
  event.startDate,
  event.primarySite,
  event.ticketingMode,
  event.amexSignal,
  event.fanClubAlert,
  event.recurrence,
  event.overbookingRisk,
  event.priorityScore,
  null,
  event.alertReason,
]);
analysisSheet.getRange(`A${analysisEventStartRow}:L${analysisEventStartRow + analysisEventValues.length - 1}`).values = analysisEventValues;
for (let i = 0; i < analysisEventValues.length; i += 1) {
  const row = analysisEventStartRow + i;
  analysisSheet.getRange(`K${row}`).formulas = [[`=IF(J${row}>=95,"Critical",IF(J${row}>=90,"High",IF(J${row}>=80,"Medium","Low")))`]];
}
analysisSheet.getRange(`C${analysisEventStartRow}:C${analysisEventStartRow + analysisEventValues.length - 1}`).format.numberFormat = "yyyy-mm-dd";
styleData(analysisSheet.getRange(`A${analysisEventStartRow}:L${analysisEventStartRow + analysisEventValues.length - 1}`));
analysisSheet.getRange(`A${analysisEventStartRow}:L${analysisEventStartRow + analysisEventValues.length - 1}`).format.wrapText = true;
analysisSheet.getRange(`A${analysisEventStartRow}:L${analysisEventStartRow + analysisEventValues.length - 1}`).format.autofitRows();

for (let i = 0; i < analysisEventValues.length; i += 1) {
  const row = analysisEventStartRow + i;
  const score = analysisEventRows[i].priorityScore;
  const rowRange = analysisSheet.getRange(`A${row}:L${row}`);
  if (score >= 95) {
    rowRange.format.fill = "#FEE2E2";
  } else if (score >= 90) {
    rowRange.format.fill = "#FEF3C7";
  }
}

const analysisSiteStartRow = analysisEventStartRow + analysisEventValues.length + 5;
analysisSheet.getRange(`A${analysisSiteStartRow}:H${analysisSiteStartRow}`).values = [[
  "SiteID",
  "Brand",
  "Domain",
  "ClickScoreProxy",
  "ClickTier",
  "SiteType",
  "Region",
  "WhyRanked",
]];
styleHeader(analysisSheet.getRange(`A${analysisSiteStartRow}:H${analysisSiteStartRow}`));
const analysisSiteValueRows = analysisSiteRows.map((site) => [
  site.siteId,
  site.brand,
  site.domain,
  site.clickScoreProxy,
  site.clickTier,
  site.siteType,
  site.region,
  site.whyRanked,
]);
analysisSheet.getRange(`A${analysisSiteStartRow + 1}:H${analysisSiteStartRow + analysisSiteValueRows.length}`).values = analysisSiteValueRows;
styleData(analysisSheet.getRange(`A${analysisSiteStartRow + 1}:H${analysisSiteStartRow + analysisSiteValueRows.length}`));
analysisSheet.getRange(`A${analysisSiteStartRow + 1}:H${analysisSiteStartRow + analysisSiteValueRows.length}`).format.wrapText = true;
analysisSheet.getRange(`A${analysisSiteStartRow + 1}:H${analysisSiteStartRow + analysisSiteValueRows.length}`).format.autofitRows();
analysisSheet.getRange(`D${analysisSiteStartRow + 1}:D${analysisSiteStartRow + analysisSiteValueRows.length}`).format.numberFormat = "0";

setColWidths(analysisSheet, [12, 26, 12, 24, 14, 14, 14, 16, 16, 12, 12, 34]);
analysisSheet.freezePanes.freezeRows(8);

await fs.mkdir(outputDir, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);

console.log(JSON.stringify({
  outputPath,
  eventCount: eventTableRows.length,
  siteCount: siteRows.length,
}, null, 2));
