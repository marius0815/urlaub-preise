// Kleine Nachschlagetabelle IATA-Code -> Ort (fuer Anzeige und Vorschlaege beim Eingeben).
// Unbekannte Codes sind erlaubt; sie werden nur ohne Ortsnamen angezeigt.
const FLUGHAEFEN = {
  // Deutschland & Nachbarn (typische Abflughaefen)
  FRA:"Frankfurt", MUC:"München", BER:"Berlin", HAM:"Hamburg", DUS:"Düsseldorf", CGN:"Köln/Bonn", STR:"Stuttgart",
  HAJ:"Hannover", NUE:"Nürnberg", LEJ:"Leipzig", DRS:"Dresden", BRE:"Bremen", DTM:"Dortmund", FMO:"Münster",
  PAD:"Paderborn", HHN:"Hahn", FKB:"Karlsruhe/Baden", SCN:"Saarbrücken", AMS:"Amsterdam", BRU:"Brüssel",
  LUX:"Luxemburg", ZRH:"Zürich", BSL:"Basel", GVA:"Genf", VIE:"Wien", SZG:"Salzburg", PRG:"Prag", CPH:"Kopenhagen",
  EIN:"Eindhoven", WAW:"Warschau",
  // Europa
  PMI:"Mallorca", LIS:"Lissabon", OPO:"Porto", FAO:"Faro", FNC:"Madeira", PDL:"Azoren", MAD:"Madrid", BCN:"Barcelona",
  AGP:"Málaga", ALC:"Alicante", VLC:"Valencia", IBZ:"Ibiza", TFS:"Teneriffa Süd", LPA:"Gran Canaria",
  ACE:"Lanzarote", FUE:"Fuerteventura", SVQ:"Sevilla", CDG:"Paris", ORY:"Paris Orly", NCE:"Nizza", LHR:"London",
  LGW:"London Gatwick", DUB:"Dublin", EDI:"Edinburgh", KEF:"Reykjavík", OSL:"Oslo", ARN:"Stockholm", HEL:"Helsinki",
  FCO:"Rom", MXP:"Mailand", VCE:"Venedig", NAP:"Neapel", CTA:"Catania", PMO:"Palermo", CAG:"Cagliari", OLB:"Olbia",
  ATH:"Athen", HER:"Kreta Heraklion", CHQ:"Kreta Chania", RHO:"Rhodos", JTR:"Santorini", JMK:"Mykonos", CFU:"Korfu",
  KGS:"Kos", SPU:"Split", DBV:"Dubrovnik", IST:"Istanbul", SAW:"Istanbul Sabiha", AYT:"Antalya", DLM:"Dalaman",
  BJV:"Bodrum", LCA:"Larnaka", PFO:"Paphos", MLA:"Malta",
  // Nordafrika & Nahost
  RAK:"Marrakesch", AGA:"Agadir", CMN:"Casablanca", TUN:"Tunis", DJE:"Djerba", HRG:"Hurghada", SSH:"Sharm el-Sheikh",
  RMF:"Marsa Alam", CAI:"Kairo", DXB:"Dubai", AUH:"Abu Dhabi", DOH:"Doha", MCT:"Muscat", AMM:"Amman", TLV:"Tel Aviv",
  // Afrika
  NBO:"Nairobi", MBA:"Mombasa", ZNZ:"Sansibar", JRO:"Kilimandscharo", DAR:"Daressalam", ADD:"Addis Abeba",
  CPT:"Kapstadt", JNB:"Johannesburg", WDH:"Windhoek", MRU:"Mauritius", SEZ:"Seychellen", RUN:"Réunion",
  TNR:"Antananarivo", NOS:"Nosy Be", SID:"Kap Verde Sal", BVC:"Boa Vista", DSS:"Dakar", ACC:"Accra", KGL:"Kigali",
  // Asien
  BKK:"Bangkok", DMK:"Bangkok Don Mueang", HKT:"Phuket", CNX:"Chiang Mai", USM:"Koh Samui", KBV:"Krabi",
  SGN:"Ho-Chi-Minh-Stadt", HAN:"Hanoi", DAD:"Da Nang", PQC:"Phu Quoc", CXR:"Nha Trang", REP:"Siem Reap",
  PNH:"Phnom Penh", VTE:"Vientiane", LPQ:"Luang Prabang", KUL:"Kuala Lumpur", PEN:"Penang", LGK:"Langkawi",
  BKI:"Kota Kinabalu", SIN:"Singapur", CGK:"Jakarta", DPS:"Bali", LOP:"Lombok", MNL:"Manila", CRK:"Clark",
  CEB:"Cebu", PPS:"Puerto Princesa", MPH:"Boracay Caticlan", HKG:"Hongkong", MFM:"Macau", TPE:"Taipeh",
  NRT:"Tokio Narita", HND:"Tokio Haneda", KIX:"Osaka", ICN:"Seoul", PEK:"Peking", PVG:"Shanghai", CAN:"Guangzhou",
  DEL:"Delhi", BOM:"Mumbai", GOI:"Goa", COK:"Kochi", BLR:"Bangalore", MAA:"Chennai", CMB:"Colombo", MLE:"Malediven",
  KTM:"Kathmandu",
  // Ozeanien
  SYD:"Sydney", MEL:"Melbourne", BNE:"Brisbane", PER:"Perth", CNS:"Cairns", ADL:"Adelaide", AKL:"Auckland",
  CHC:"Christchurch", ZQN:"Queenstown", NAN:"Fidschi", PPT:"Tahiti",
  // Nordamerika & Karibik
  JFK:"New York JFK", EWR:"New York Newark", NYC:"New York (alle)", BOS:"Boston", IAD:"Washington", ORD:"Chicago",
  MIA:"Miami", MCO:"Orlando", FLL:"Fort Lauderdale", TPA:"Tampa", ATL:"Atlanta", LAX:"Los Angeles",
  SFO:"San Francisco", SEA:"Seattle", LAS:"Las Vegas", SAN:"San Diego", DEN:"Denver", HNL:"Honolulu", OGG:"Maui",
  ANC:"Anchorage", YVR:"Vancouver", YYZ:"Toronto", YUL:"Montréal", YYC:"Calgary", CUN:"Cancún", MEX:"Mexiko-Stadt",
  PVR:"Puerto Vallarta", SJD:"Los Cabos", HAV:"Havanna", VRA:"Varadero", HOG:"Holguín", PUJ:"Punta Cana",
  SDQ:"Santo Domingo", POP:"Puerto Plata", MBJ:"Montego Bay", NAS:"Nassau", AUA:"Aruba", CUR:"Curaçao",
  BGI:"Barbados", SXM:"St. Maarten", PTP:"Guadeloupe", FDF:"Martinique", ANU:"Antigua",
  // Mittel- & Suedamerika
  SJO:"San José (Costa Rica)", LIR:"Liberia (Costa Rica)", SJC:"San José (Kalifornien)", PTY:"Panama-Stadt",
  BZE:"Belize", GUA:"Guatemala-Stadt", BOG:"Bogotá", CTG:"Cartagena", MDE:"Medellín", LIM:"Lima", CUZ:"Cusco",
  UIO:"Quito", GYE:"Guayaquil", GPS:"Galápagos", GRU:"São Paulo", GIG:"Rio de Janeiro", SSA:"Salvador",
  FOR:"Fortaleza", REC:"Recife", EZE:"Buenos Aires", SCL:"Santiago de Chile", MVD:"Montevideo", LPB:"La Paz",
};
function flughafenName(code){
  return String(code || "").split("/").map(c => FLUGHAEFEN[c] || "").filter(Boolean).join(" / ");
}
