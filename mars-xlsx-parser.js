/**
 * Client-side MARS Spare Part Price List parser & Firestore chunk builder.
 *
 * Ports parse_mars_pricelist.py + upload_to_firestore.py so an authenticated
 * Shop Admin can upload a MARS .xlsx workbook directly in the browser and
 * publish clean public_catalog/* and private shop_private/* docs to Firestore.
 */

export const DEFAULT_MARKUP = 2;
export const DEFAULT_SERVICE_FEE = 30;
export const CHUNK_SIZE = 3000;

export const BRAND_PRIORITY = [
  "Apple", "Samsung", "OPPO", "Realme", "Vivo", "Xiaomi", "POCO",
  "Huawei", "Honor", "OnePlus", "Infinix", "Tecno", "Google", "Nothing",
  "Asus", "Sony", "Lenovo", "Nokia", "Itel", "ZTE", "Motorola", "HTC",
  "LG", "Alcatel", "Meizu", "Meitu", "China Mobile"
];

const BRAND_RANK = Object.fromEntries(BRAND_PRIORITY.map((b, i) => [b, i]));

const BUILTIN_SAMSUNG_CODES = {
  A013: "Galaxy A01 Core",
  A015: "Galaxy A01",
  A022: "Galaxy A02",
  A025: "Galaxy A02s",
  A032: "Galaxy A03 Core",
  A035: "Galaxy A03",
  A037: "Galaxy A03s",
  A042: "Galaxy A04e",
  A045: "Galaxy A04",
  A047: "Galaxy A04s",
  A055: "Galaxy A05",
  A057: "Galaxy A05s",
  A065: "Galaxy A06",
  A066: "Galaxy A06 5G",
  A075: "Galaxy A07",
  A076: "Galaxy A07 5G",
  A105: "Galaxy A10",
  A107: "Galaxy A10s",
  A115: "Galaxy A11",
  A125: "Galaxy A12",
  A127: "Galaxy A12 Nacho",
  A135: "Galaxy A13",
  A136: "Galaxy A13 5G",
  A145: "Galaxy A14",
  A146: "Galaxy A14 5G",
  A155: "Galaxy A15",
  A156: "Galaxy A15 5G",
  A165: "Galaxy A16",
  A166: "Galaxy A16 5G",
  A205: "Galaxy A20",
  A207: "Galaxy A20s",
  A217: "Galaxy A21s",
  A225: "Galaxy A22",
  A226: "Galaxy A22 5G",
  A235: "Galaxy A23",
  A236: "Galaxy A23 5G",
  A245: "Galaxy A24",
  A256: "Galaxy A25 5G",
  A266: "Galaxy A26 5G",
  A300: "Galaxy A3 (2015)",
  A305: "Galaxy A30",
  A307: "Galaxy A30s",
  A310: "Galaxy A3 (2016)",
  A315: "Galaxy A31",
  A320: "Galaxy A3 (2017)",
  A325: "Galaxy A32",
  A326: "Galaxy A32 5G",
  A336: "Galaxy A33 5G",
  A346: "Galaxy A34 5G",
  A356: "Galaxy A35 5G",
  A366: "Galaxy A36 5G",
  A405: "Galaxy A40",
  A415: "Galaxy A41",
  A426: "Galaxy A42 5G",
  A500: "Galaxy A5 (2015)",
  A505: "Galaxy A50",
  A507: "Galaxy A50s",
  A510: "Galaxy A5 (2016)",
  A515: "Galaxy A51",
  A516: "Galaxy A51 5G",
  A520: "Galaxy A5 (2017)",
  A525: "Galaxy A52",
  A526: "Galaxy A52 5G",
  A528: "Galaxy A52s 5G",
  A530: "Galaxy A8 (2018)",
  A536: "Galaxy A53 5G",
  A546: "Galaxy A54 5G",
  A556: "Galaxy A55 5G",
  A566: "Galaxy A56 5G",
  A600: "Galaxy A6",
  A605: "Galaxy A6+",
  A700: "Galaxy A7 (2015)",
  A705: "Galaxy A70",
  A707: "Galaxy A70s",
  A710: "Galaxy A7 (2016)",
  A715: "Galaxy A71",
  A716: "Galaxy A71 5G",
  A720: "Galaxy A7 (2017)",
  A725: "Galaxy A72",
  A730: "Galaxy A8+ (2018)",
  A736: "Galaxy A73 5G",
  A750: "Galaxy A7 (2018)",
  A800: "Galaxy A8",
  A805: "Galaxy A80",
  A810: "Galaxy A8 (2016)",
  A900: "Galaxy A9",
  A910: "Galaxy A9 Pro",
  A920: "Galaxy A9 (2018)",
  E500: "Galaxy E5",
  E700: "Galaxy E7",
  F127: "Galaxy F12",
  F146: "Galaxy F14 5G",
  F415: "Galaxy F41",
  F526: "Galaxy F52 5G",
  F700: "Galaxy Z Flip",
  F707: "Galaxy Z Flip 5G",
  F711: "Galaxy Z Flip3 5G",
  F721: "Galaxy Z Flip4",
  F731: "Galaxy Z Flip5",
  F741: "Galaxy Z Flip6",
  F900: "Galaxy Fold",
  F916: "Galaxy Z Fold2 5G",
  F926: "Galaxy Z Fold3 5G",
  F936: "Galaxy Z Fold4",
  F946: "Galaxy Z Fold5",
  F956: "Galaxy Z Fold6",
  G355: "Galaxy Core 2",
  G360: "Galaxy Core Prime",
  G530: "Galaxy Grand Prime",
  G531: "Galaxy Grand Prime VE",
  G532: "Galaxy J2 Prime",
  G570: "Galaxy J5 Prime",
  G610: "Galaxy J7 Prime",
  G611: "Galaxy J7 Prime 2",
  G7102: "Galaxy Grand 2",
  G720: "Galaxy Grand Max",
  G770: "Galaxy S10 Lite",
  G780: "Galaxy S20 FE",
  G781: "Galaxy S20 FE 5G",
  G900: "Galaxy S5",
  G920: "Galaxy S6",
  G925: "Galaxy S6 Edge",
  G928: "Galaxy S6 Edge+",
  G930: "Galaxy S7",
  G935: "Galaxy S7 Edge",
  G950: "Galaxy S8",
  G955: "Galaxy S8+",
  G960: "Galaxy S9",
  G965: "Galaxy S9+",
  G970: "Galaxy S10e",
  G973: "Galaxy S10",
  G975: "Galaxy S10+",
  G977: "Galaxy S10 5G",
  G980: "Galaxy S20",
  G981: "Galaxy S20 5G",
  G985: "Galaxy S20+",
  G986: "Galaxy S20+ 5G",
  G988: "Galaxy S20 Ultra",
  G990: "Galaxy S21 FE 5G",
  G991: "Galaxy S21 5G",
  G996: "Galaxy S21+ 5G",
  G996B: "Galaxy S21+ 5G",
  G998: "Galaxy S21 Ultra 5G",
  I8552: "Galaxy Win",
  I9300: "Galaxy S3",
  I9500: "Galaxy S4",
  J100: "Galaxy J1",
  J105: "Galaxy J1 Mini",
  J110: "Galaxy J1 Ace",
  J120: "Galaxy J1 (2016)",
  J200: "Galaxy J2",
  J250: "Galaxy J2 Pro",
  J260: "Galaxy J2 Core",
  J320: "Galaxy J3 (2016)",
  J330: "Galaxy J3 Pro",
  J400: "Galaxy J4",
  J410: "Galaxy J4 Core",
  J415: "Galaxy J4+",
  J500: "Galaxy J5",
  J510: "Galaxy J5 (2016)",
  J530: "Galaxy J5 Pro",
  J600: "Galaxy J6",
  J610: "Galaxy J6+",
  J700: "Galaxy J7",
  J701: "Galaxy J7 Core",
  J710: "Galaxy J7 (2016)",
  J720: "Galaxy J7 Duo",
  J730: "Galaxy J7 Pro",
  J810: "Galaxy J8",
  M015: "Galaxy M01",
  M022: "Galaxy M02",
  M025: "Galaxy M02s",
  M045: "Galaxy M04",
  M10: "Galaxy M10",
  M105: "Galaxy M10",
  M115: "Galaxy M11",
  M127: "Galaxy M12",
  M135: "Galaxy M13",
  M146: "Galaxy M14 5G",
  M20: "Galaxy M20",
  M205: "Galaxy M20",
  M215: "Galaxy M21",
  M225: "Galaxy M22",
  M236: "Galaxy M23 5G",
  M305: "Galaxy M30",
  M307: "Galaxy M30s",
  M315: "Galaxy M31",
  M317: "Galaxy M31s",
  M325: "Galaxy M32",
  M336: "Galaxy M33 5G",
  M346: "Galaxy M34 5G",
  M515: "Galaxy M51",
  M526: "Galaxy M52 5G",
  M536: "Galaxy M53 5G",
  M546: "Galaxy M54 5G",
  M625: "Galaxy M62",
  N7100: "Galaxy Note 2",
  N7505: "Galaxy Note 3 Neo",
  N770: "Galaxy Note 10 Lite",
  N900: "Galaxy Note 3",
  N9005: "Galaxy Note 3",
  N910: "Galaxy Note 4",
  N910F: "Galaxy Note 4",
  N915: "Galaxy Note Edge",
  N920: "Galaxy Note 5",
  N9208: "Galaxy Note 5",
  N930: "Galaxy Note 7",
  N950: "Galaxy Note 8",
  N960: "Galaxy Note 9",
  N970: "Galaxy Note 10",
  N971: "Galaxy Note 10 5G",
  N975: "Galaxy Note 10+",
  N976: "Galaxy Note 10+ 5G",
  N980: "Galaxy Note 20",
  N981: "Galaxy Note 20 5G",
  N985: "Galaxy Note 20 Ultra",
  N986: "Galaxy Note 20 Ultra 5G",
  S7560: "Galaxy Trend",
  S901: "Galaxy S22",
  S906: "Galaxy S22+",
  S908: "Galaxy S22 Ultra",
  S911: "Galaxy S23",
  S916: "Galaxy S23+",
  S918: "Galaxy S23 Ultra",
  S921: "Galaxy S24",
  S926: "Galaxy S24+",
  S928: "Galaxy S24 Ultra",
  S931: "Galaxy S25",
  S936: "Galaxy S25+",
  S938: "Galaxy S25 Ultra",
  S711: "Galaxy S23 FE",
  S721: "Galaxy S24 FE",
  T110: "Galaxy Tab 3 Lite 7.0",
  T111: "Galaxy Tab 3 Lite 7.0 3G",
  T210: "Galaxy Tab 3 7.0",
  T211: "Galaxy Tab 3 7.0 3G",
  T220: "Galaxy Tab A7 Lite",
  T225: "Galaxy Tab A7 Lite LTE",
  T230: "Galaxy Tab 4 7.0",
  T231: "Galaxy Tab 4 7.0 3G",
  T280: "Galaxy Tab A 7.0 (2016)",
  T285: "Galaxy Tab A 7.0 LTE (2016)",
  T290: "Galaxy Tab A 8.0 (2019)",
  T295: "Galaxy Tab A 8.0 LTE (2019)",
  T310: "Galaxy Tab 3 8.0",
  T311: "Galaxy Tab 3 8.0 3G",
  T320: "Galaxy Tab Pro 8.4",
  T331: "Galaxy Tab 4 8.0",
  T350: "Galaxy Tab A 8.0 (2015)",
  T355: "Galaxy Tab A 8.0 LTE (2015)",
  T380: "Galaxy Tab A 8.0 (2017)",
  T385: "Galaxy Tab A 8.0 LTE (2017)",
  T500: "Galaxy Tab A7 10.4",
  T505: "Galaxy Tab A7 10.4 LTE",
  T510: "Galaxy Tab A 10.1 (2019)",
  T515: "Galaxy Tab A 10.1 LTE (2019)",
  T530: "Galaxy Tab 4 10.1",
  T535: "Galaxy Tab 4 10.1 LTE",
  T550: "Galaxy Tab A 9.7",
  T555: "Galaxy Tab A 9.7 LTE",
  T560: "Galaxy Tab E 9.6",
  T561: "Galaxy Tab E 9.6 3G",
  T580: "Galaxy Tab A 10.1 (2016)",
  T585: "Galaxy Tab A 10.1 LTE (2016)",
  T590: "Galaxy Tab A 10.5",
  T595: "Galaxy Tab A 10.5 LTE",
  T700: "Galaxy Tab S 8.4",
  T705: "Galaxy Tab S 8.4 LTE",
  T715: "Galaxy Tab S2 8.0",
  T720: "Galaxy Tab S5e",
  T725: "Galaxy Tab S5e LTE",
  T800: "Galaxy Tab S 10.5",
  T805: "Galaxy Tab S 10.5 LTE",
  T815: "Galaxy Tab S2 9.7",
  T820: "Galaxy Tab S3 9.7",
  T825: "Galaxy Tab S3 9.7 LTE",
  T835: "Galaxy Tab S4 10.5",
  T865: "Galaxy Tab S6",
  T870: "Galaxy Tab S7",
  T875: "Galaxy Tab S7 LTE",
  T970: "Galaxy Tab S7+",
  X110: "Galaxy Tab A9",
  X115: "Galaxy Tab A9 LTE",
  X200: "Galaxy Tab A8 10.5",
  X205: "Galaxy Tab A8 10.5 LTE",
  X210: "Galaxy Tab A9+",
  X216: "Galaxy Tab A9+ 5G",
  P355: "Galaxy Tab A 8.0 S Pen",
  P555: "Galaxy Tab A 9.7 S Pen",
  P585: "Galaxy Tab A 10.1 S Pen",
  P610: "Galaxy Tab S6 Lite",
  P615: "Galaxy Tab S6 Lite LTE",
  A175: "Galaxy A17",
  C101: "Galaxy S4 Zoom",
  C7000: "Galaxy C7",
  E2222: "Ch@t 222",
  F907N: "Galaxy Fold 5G",
  G357: "Galaxy Ace 4",
  G615: "Galaxy J7 Max",
  G750: "Galaxy Mega 2",
  G800: "Galaxy S5 Mini",
  G850: "Galaxy Alpha",
  G855: "Galaxy A8s",
  G8870: "Galaxy A8s",
  I8190: "Galaxy S3 Mini",
  I9000: "Galaxy S",
  I9003: "Galaxy SL",
  I9082: "Galaxy Grand",
  I9195: "Galaxy S4 Mini",
  I9200: "Galaxy Mega 6.3",
  I9305: "Galaxy S3 LTE",
  J106: "Galaxy J1 Mini Prime",
  J337: "Galaxy J3 (2018)",
  J737: "Galaxy J7 (2018)",
  P200: "Galaxy Tab A 8.0 S Pen (2019)",
  P350: "Galaxy Tab A 8.0 S Pen",
  P605: "Galaxy Note 10.1 (2014)",
  P5220: "Galaxy Tab 3 10.1 LTE",
  S5570: "Galaxy Mini",
  S6102: "Galaxy Y Duos",
  T215: "Galaxy Tab 3 7.0 LTE",
  T235: "Galaxy Tab 4 7.0 LTE",
  T321: "Galaxy Tab Pro 8.4 3G",
  T325: "Galaxy Tab Pro 8.4 LTE",
  T330: "Galaxy Tab 4 8.0",
  T335: "Galaxy Tab 4 8.0 LTE",
  T375: "Galaxy Tab E 8.0",
  T531: "Galaxy Tab 4 10.1 3G",
  T810: "Galaxy Tab S2 9.7",
  T819: "Galaxy Tab S2 9.7 LTE",
  T819Y: "Galaxy Tab S2 9.7 LTE",
  T3777: "Galaxy Tab E 8.0"
};

const BUILTIN_BRAND_CODES = {
  Sony: {
    C1505: "Xperia E",
    C1905: "Xperia M",
    C2105: "Xperia L",
    C2305: "Xperia C",
    C5303: "Xperia SP",
    C6603: "Xperia Z",
    C6683: "Xperia Z",
    C6833: "Xperia Z Ultra",
    C6903: "Xperia Z1",
    D2004: "Xperia E1",
    D2005: "Xperia E1",
    D2104: "Xperia E1 Dual",
    D2203: "Xperia E3",
    D2303: "Xperia M2",
    D2305: "Xperia M2",
    D2533: "Xperia C3",
    D5103: "Xperia T3",
    D5303: "Xperia T2 Ultra",
    D5503: "Xperia Z1 Compact",
    D5833: "Xperia Z3 Compact",
    D6503: "Xperia Z2",
    D6533: "Xperia Z2",
    D6553: "Xperia Z2",
    D6603: "Xperia Z3",
    D6653: "Xperia Z3",
    E2105: "Xperia E4",
    E2115: "Xperia E4",
    E2312: "Xperia M4 Aqua",
    E2313: "Xperia M4 Aqua",
    E5303: "Xperia C4",
    E5333: "Xperia C4",
    E5553: "Xperia C5 Ultra",
    E5663: "Xperia M5",
    E5803: "Xperia Z5 Compact",
    E5823: "Xperia Z5 Compact",
    E6533: "Xperia Z3+",
    E6553: "Xperia Z3+",
    E6653: "Xperia Z5",
    E6683: "Xperia Z5",
    E6833: "Xperia Z5 Premium",
    E6853: "Xperia Z5 Premium",
    E6883: "Xperia Z5 Premium",
    F3116: "Xperia XA",
    F3216: "Xperia XA Ultra",
    F5121: "Xperia X",
    F5122: "Xperia X",
    F8132: "Xperia X Performance",
    F8312: "Xperia XZ",
    F8331: "Xperia XZ",
    F8332: "Xperia XZ",
    G3116: "Xperia XA1",
    G3212: "Xperia XA1 Ultra",
    G3226: "Xperia XA1 Ultra",
    G3312: "Xperia L1",
    G3416: "Xperia XA1 Plus",
    G3426: "Xperia XA1 Plus",
    G8141: "Xperia XZ Premium",
    G8232: "Xperia XZs",
    G8341: "Xperia XZ1",
    H3123: "Xperia XA2",
    H4233: "Xperia XA2 Ultra",
    H8266: "Xperia XZ2",
    LT15: "Xperia Arc",
    LT18: "Xperia Arc S",
    LT22: "Xperia P",
    LT25: "Xperia V"
  },
  OPPO: {
    N5117: "N1 Mini",
    N5206: "N3",
    X909: "Find 5",
    X9006: "Find 7a",
    X9007: "Find 7a",
    X9076: "Find 7",
    X9077: "Find 7"
  },
  Huawei: {
    "KRJ-AL00": "MatePad 10.4",
    "KRJ-W09": "MatePad 10.4",
    G620S: "Ascend G620s",
    G630: "Ascend G630"
  },
  Tecno: {
    LE6J: "Pova Neo"
  },
  Lenovo: {
    "TB-X306X": "Tab M10 HD (2nd Gen)",
    "TB-7305X": "Tab M7",
    "TAB-A1-07": "IdeaTab A1000"
  }
};

const COLOUR_MAP = {
  B: "Black",
  BK: "Black",
  BLK: "Black",
  W: "White",
  WH: "White",
  BL: "Blue",
  BLU: "Blue",
  GD: "Gold",
  SL: "Silver",
  SV: "Silver",
  GY: "Grey",
  GR: "Grey",
  GN: "Green",
  GRN: "Green",
  PK: "Pink",
  PP: "Purple",
  PU: "Purple",
  R: "Red",
  RD: "Red",
  YL: "Yellow",
  OR: "Orange",
  BR: "Brown",
  RG: "Rose Gold",
  TW: "Twilight",
  MCG: "Mystic",
  G: "Grey/Gold"
};

export const SCREEN_GRADE_ORDER = [
  "AAA / AA",
  "TFT",
  "Incell (HD)",
  "Incell (GX)",
  "Incell (BEMAX 1Y)",
  "Super FHD (BEMAX 1Y)",
  "OLED",
  "Hard OLED",
  "Hard OLED (GX)",
  "Hard OLED (BEMAX 1Y)",
  "Soft OLED",
  "Soft OLED (BEMAX 1Y)",
  "Soft OLED Diagnose (BEMAX 1Y)",
  "Super OLED (BEMAX 1Y)",
  "C-ORI",
  "ORI (1:1 / Change Glass)",
  "ORI",
  "ORI (BEMAX 1Y)",
  "Super ORI (BEMAX 1Y)",
  "ORI (Frame)"
];

export const BATTERY_GRADE_ORDER = [
  "AAA / AA",
  "ORI (No Ribbon)",
  "ORI",
  "Super HC (No Ribbon)",
  "Super High Capacity",
  "BEMAX ORI (1Y)",
  "BEMAX Super HC No Ribbon (1Y)",
  "BEMAX Super HC (1Y)",
  "BEMAX-BH (1Y)",
  "Diagnose / Genuine",
  "BEMAX Ultra HC Diagnose (1Y)"
];

const BRAND_NORMALIZE = {
  IPHONE: "Apple",
  APPLE: "Apple",
  IPAD: "Apple",
  IWATCH: "Apple",
  "I WATCH": "Apple",
  SAMSUNG: "Samsung",
  OPPO: "OPPO",
  VIVO: "Vivo",
  REALME: "Realme",
  XIAOMI: "Xiaomi",
  "XIAO MI": "Xiaomi",
  REDMI: "Xiaomi",
  POCO: "POCO",
  POCOPHONE: "POCO",
  HUAWEI: "Huawei",
  HONOR: "Honor",
  "ONE PLUS": "OnePlus",
  ONEPLUS: "OnePlus",
  GOOGLE: "Google",
  PIXEL: "Google",
  INFINIX: "Infinix",
  "INFINIX/TECNO": "Infinix",
  TECNO: "Tecno",
  ITEL: "Itel",
  ASUS: "Asus",
  NOTHING: "Nothing",
  SONY: "Sony",
  LENOVO: "Lenovo",
  ZTE: "ZTE",
  ALCATEL: "Alcatel",
  NOKIA: "Nokia",
  MOTOROLA: "Motorola",
  MOTO: "Motorola",
  HTC: "HTC",
  LG: "LG",
  MEIZU: "Meizu",
  MEITU: "Meitu",
  "CHINA MOBILE": "China Mobile"
};

const SUBCAT_NORMALIZE = {
  "CHARGING UI BOARD/RIBBON": ["Charging & UI Board", "Charging UI Board / Ribbon"],
  "EARPHONE UI": ["Earphone & Mic", "Earphone UI"],
  "MIC UI": ["Earphone & Mic", "Mic UI"],
  "ON OFF UI BOARD": ["Charging & UI Board", "On/Off UI Board"],
  "BATTERY COVER": ["Housing & Cover", "Battery Cover"],
  "FINGER COVER": ["Housing & Cover", "Fingerprint Cover"],
  "INSIDE BATTERY COVER": ["Housing & Cover", "Inside Battery Cover"],
  "DISPLAY COVER": ["Housing & Cover", "Display Cover"],
  "DISPLAY RUBBER": ["Housing & Cover", "Display Rubber"],
  "FRONT COVER": ["Housing & Cover", "Front Cover"],
  "ON OFF VOLUME": ["Ribbon & Flex", "On/Off & Volume Ribbon"],
  "ON OFF/VOLUME": ["Ribbon & Flex", "On/Off & Volume Ribbon"],
  "HOME BACK KEY": ["Ribbon & Flex", "Home & Back Key Ribbon"],
  "BACK KEY": ["Ribbon & Flex", "Back Key Ribbon"],
  "FINGER PRINT N RIBBON": ["Ribbon & Flex", "Fingerprint Ribbon"],
  "SPEAKER RIBBON": ["Ribbon & Flex", "Speaker Ribbon"],
  "DISPLAY RIBBON": ["Ribbon & Flex", "Display Ribbon"],
  "SIM/MMC RIBBON": ["Ribbon & Flex", "SIM / MMC Ribbon"],
  "SIM": ["Ribbon & Flex", "SIM Ribbon"],
  "SIM/MMC": ["Ribbon & Flex", "SIM / MMC Ribbon"],
  "MMC/VOLUME": ["Ribbon & Flex", "MMC / Volume Ribbon"],
  "UI RIBBON": ["Ribbon & Flex", "UI Ribbon"],
  "SENSOR RIBBON": ["Ribbon & Flex", "Sensor Ribbon"],
  "NFC": ["Ribbon & Flex", "NFC Ribbon"],
  "WIRELESS CHARGING RIBBON": ["Ribbon & Flex", "Wireless Charging Ribbon"],
  "PRESSURE SENSITIVE RIBBON": ["Ribbon & Flex", "Pressure Sensitive Ribbon"],
  "FRONT CAMERA MOTOR RIBBON": ["Ribbon & Flex", "Front Camera Motor Ribbon"],
  "FLASH LIGHT RIBBON": ["Ribbon & Flex", "Flash Light Ribbon"],
  "VIBRATOR": ["Ribbon & Flex", "Vibrator Ribbon"],
  "WIFI": ["Ribbon & Flex", "WiFi Ribbon"],
  "BUZZER RIBBON": ["Ribbon & Flex", "Buzzer Ribbon"],
  "I WATCH 3D RIBBON": ["Ribbon & Flex", "Watch 3D Touch Ribbon"],
  "GPS RIBBON": ["Ribbon & Flex", "GPS Ribbon"],
  "TOUCH UI RIBBON": ["Ribbon & Flex", "Touch UI Ribbon"],
  "OPTION KEY RIBBON": ["Ribbon & Flex", "Option Key Ribbon"]
};

const LAYOUTS = {
  OGS: [
    ["LEFT", 0, 1, 2, "Screen (OGS)", "LCD + Touch (OGS)"],
    ["RIGHT", 5, 6, 7, "Screen (OGS)", "LCD + Touch (OGS)"]
  ],
  BATTERY: [
    ["LEFT", 0, 1, null, "Battery", "Battery"],
    ["RIGHT", 5, 6, null, "Battery", "Battery"]
  ],
  "UI CHARGING,EARPHONE,MIC": [
    ["LEFT", 0, 1, null, "Charging & UI Board", "Charging UI Board / Ribbon"],
    ["RIGHT", 3, 4, null, "Charging & UI Board", "Charging UI Board / Ribbon"]
  ],
  COVER: [
    ["LEFT", 0, 1, 2, "Housing & Cover", "Battery Cover"],
    ["RIGHT", 5, 6, 7, "Housing & Cover", "Battery Cover"]
  ],
  LCD: [
    ["LEFT", 0, 1, 2, "LCD Only", "LCD"],
    ["RIGHT", 4, 5, null, "LCD Only", "LCD"]
  ],
  "TOUCH SCREEN": [
    ["LEFT", 0, 1, 2, "Touch Screen", "Touch Screen"],
    ["RIGHT", 5, 6, 7, "Touch Screen", "Touch Screen"]
  ],
  "RIBBON.MOTOR RIBBON": [
    ["LEFT", 0, 1, null, "Ribbon & Flex", "On/Off & Volume Ribbon"],
    ["RIGHT", 4, 5, 6, "Ribbon & Flex", "Home & Back Key Ribbon"]
  ],
  "SIM HOLDER,CHARGING PORT": [
    ["LEFT", 0, 1, null, "Charging Port & SIM", "Charging Port"],
    ["RIGHT", 5, 6, null, "Charging Port & SIM", "SIM Holder"]
  ],
  "SIM TRAY,CAMERA LENS": [
    ["LEFT", 0, 1, 2, "Camera Lens & SIM Tray", "Camera Lens"],
    ["RIGHT", 5, 6, 7, "Camera Lens & SIM Tray", "SIM Tray"]
  ],
  "BUZZER,SPEAKER": [
    ["LEFT", 0, 1, null, "Buzzer & Speaker", "Buzzer"],
    ["RIGHT", 4, 5, null, "Buzzer & Speaker", "Buzzer"]
  ],
  "GLASS,VIBRATOR,S-PEN": [
    ["LEFT", 0, 1, 2, "Glass & Others", "Front Glass"],
    ["RIGHT", 5, 6, 7, "Glass & Others", "Vibrator"]
  ]
};

function escapeRegExp(str) {
  return String(str).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function cellToStr(val) {
  if (val === null || val === undefined || typeof val === "boolean") return "";
  if (typeof val === "number") {
    if (!Number.isFinite(val)) return "";
    if (Number.isInteger(val)) return String(val);
    return String(Number(val.toFixed(6))).replace(/\.0+$/, "");
  }
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    const y = val.getUTCFullYear();
    const m = String(val.getUTCMonth() + 1).padStart(2, "0");
    const d = String(val.getUTCDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return String(val).replace(/\s+/g, " ").trim();
}

function parseNumericPrice(val) {
  if (typeof val === "number" && Number.isFinite(val)) return val;
  return null;
}

function getSheet(sheetsRowsMap, targetName) {
  if (!sheetsRowsMap) return null;
  if (Array.isArray(sheetsRowsMap[targetName])) return sheetsRowsMap[targetName];
  const want = targetName.toUpperCase().trim();
  for (const [k, rows] of Object.entries(sheetsRowsMap)) {
    if (k.toUpperCase().trim() === want && Array.isArray(rows)) return rows;
  }
  return null;
}

function splitOutsideParens(expr, sep = "/") {
  const out = [];
  let start = 0;
  let depth = 0;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === "(") {
      const rest = expr.slice(i + 1, i + 25);
      const closePos = rest.indexOf(")");
      const openPos = rest.indexOf("(");
      if (closePos !== -1 && (openPos === -1 || closePos < openPos)) {
        depth += 1;
      }
    } else if (ch === ")" && depth > 0) {
      depth -= 1;
    } else if (ch === sep && depth === 0) {
      out.push(expr.slice(start, i));
      start = i + 1;
    }
  }
  out.push(expr.slice(start));
  return out;
}

function normalizeBrandName(rawBrand) {
  const up = rawBrand.replace(/\s+/g, " ").trim().toUpperCase();
  if (BRAND_NORMALIZE[up]) return BRAND_NORMALIZE[up];
  for (const [k, v] of Object.entries(BRAND_NORMALIZE)) {
    if (up.startsWith(k + " ") || up.includes(k)) return v;
  }
  return rawBrand
    .replace(/\s+/g, " ")
    .trim()
    .split(" ")
    .map(w => (w ? w[0].toUpperCase() + w.slice(1).toLowerCase() : ""))
    .join(" ") || "Unknown";
}

function cleanBrandHeader(mv) {
  let raw = mv.replace(/\s+/g, " ").trim();
  let up = raw.toUpperCase();
  let dgrade = null;
  if (/\bORI\b/.test(up) || up.includes("(ORI)")) {
    dgrade = "ORI";
  }

  let embSub = null;
  const sortedSubs = Object.keys(SUBCAT_NORMALIZE).sort((a, b) => b.length - a.length);
  for (const subKey of sortedSubs) {
    if (up.includes(subKey)) {
      embSub = subKey;
      raw = raw.replace(new RegExp(escapeRegExp(subKey), "gi"), "").trim();
      up = raw.toUpperCase();
      break;
    }
  }

  raw = raw
    .replace(/\(\s*(?:ORI|AA|AAA|1\s*YEAR\s*WARRANTY)\s*\)/gi, "")
    .replace(/\b(?:DEALER|PRICE|MODEL)\b/gi, "")
    .replace(/[-–:]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!raw) return ["Unknown", embSub, dgrade];
  const brand = normalizeBrandName(raw);
  return [brand, embSub, dgrade];
}

function extractEffectiveDate(ogsRows, fileName) {
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  let y = null, m = null, d = null;

  const setFromUTCDate = dt => {
    if (dt instanceof Date && !Number.isNaN(dt.getTime())) {
      const yy = dt.getUTCFullYear();
      if (yy >= 2020 && yy <= 2035) {
        y = yy;
        m = dt.getUTCMonth() + 1;
        d = dt.getUTCDate();
        return true;
      }
    }
    return false;
  };

  for (let r = 0; r < Math.min(16, ogsRows.length) && !y; r++) {
    const row = ogsRows[r] || [];
    for (let c = 0; c < Math.min(6, row.length); c++) {
      const v = row[c];
      if (v instanceof Date && setFromUTCDate(v)) break;
      if (typeof v === "number" && v > 43000 && v < 60000) {
        const dt = new Date(Math.round((v - 25569) * 86400 * 1000));
        if (setFromUTCDate(dt)) break;
      }
      if (typeof v === "string") {
        const s = v.trim();
        let match = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
        if (match) {
          y = parseInt(match[1], 10);
          m = parseInt(match[2], 10);
          d = parseInt(match[3], 10);
          break;
        }
        match = s.match(/\b(\d{1,2})[-/](\d{1,2})[-/](20\d{2})\b/);
        if (match) {
          d = parseInt(match[1], 10);
          m = parseInt(match[2], 10);
          y = parseInt(match[3], 10);
          break;
        }
      }
    }
  }

  if (!y && fileName) {
    const mFn = String(fileName).match(/(\d{2})-(\d{2})-(20\d{2})/);
    if (mFn) {
      const dd = parseInt(mFn[1], 10);
      const mm = parseInt(mFn[2], 10);
      const yy = parseInt(mFn[3], 10);
      if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
        y = yy;
        m = mm;
        d = dd;
      }
    }
  }

  if (!y) {
    const now = new Date();
    y = now.getFullYear();
    m = now.getMonth() + 1;
    d = now.getDate();
  }

  const mmStr = String(m).padStart(2, "0");
  const ddStr = String(d).padStart(2, "0");
  return {
    effective_date: `${y}-${mmStr}-${ddStr}`,
    effective_date_display: `${d} ${MONTHS[m - 1] || ""} ${y}`.trim()
  };
}

function smartTitleTokens(s) {
  const KEEP_UPPER = new Set([
    "SE", "XR", "XS", "XL", "FE", "GT", "HD", "FHD", "NFC", "LTE", "GPS",
    "4G", "5G", "3G", "4G/5G", "II", "III", "IV", "XT", "CE", "PE", "LE",
    "AI", "NE", "S", "Z", "C", "V", "X", "G", "M", "F", "T", "R", "Y", "A",
    "N", "K", "U", "IQOO", "CMF", "ROG", "LG", "HTC", "ZTE", "OPPO", "POCO"
  ]);
  const SPECIAL_WORDS = {
    IPHONE: "iPhone",
    IPAD: "iPad",
    IWATCH: "Watch",
    PRO: "Pro",
    MAX: "Max",
    PLUS: "Plus",
    MINI: "Mini",
    ULTRA: "Ultra",
    EDGE: "Edge",
    NOTE: "Note",
    FOLD: "Fold",
    FLIP: "Flip",
    LITE: "Lite",
    NEO: "Neo",
    CORE: "Core",
    PRIME: "Prime",
    PLAY: "Play",
    POWER: "Power",
    SMART: "Smart",
    HOT: "Hot",
    SPARK: "Spark",
    CAMON: "Camon",
    POVA: "Pova",
    POP: "Pop",
    PIXEL: "Pixel",
    WATCH: "Watch",
    TAB: "Tab",
    PAD: "Pad",
    AIR: "Air",
    RENO: "Reno",
    FIND: "Find",
    NARZO: "Narzo",
    NORD: "Nord",
    GALAXY: "Galaxy",
    REDMI: "Redmi",
    ZERO: "Zero",
    MAGIC: "Magic",
    VIEW: "View",
    BLACKSHARK: "Black Shark",
    POCOPHONE: "POCO"
  };

  // Mimic Python re.split(r"(\s+|[()/,]|(?<=[0-9])(?=[A-Z]))", s.strip())
  const words = s.trim().split(/(\s+|[()/,]|(?<=[0-9])(?=[A-Z]))/);
  const out = [];
  for (const w of words) {
    if (!w) continue;
    if (/^\s+$/.test(w)) {
      out.push(" ");
      continue;
    }
    const up = w.toUpperCase();
    if (KEEP_UPPER.has(up)) {
      out.push(up);
    } else if (SPECIAL_WORDS[up]) {
      out.push(SPECIAL_WORDS[up]);
    } else if (/^[A-Z]?\d+[A-Z0-9]*$/.test(up)) {
      if (/^\d+S$/.test(up)) {
        out.push(up.slice(0, -1) + "s");
      } else {
        out.push(up);
      }
    } else {
      out.push(w[0].toUpperCase() + w.slice(1).toLowerCase());
    }
  }
  return out.join("").replace(/\s+/g, " ").trim();
}

function normalizeSamsungNameOnly(name) {
  let n = name.trim().replace(/[’‘]/g, "'").replace(/\s+/g, " ");
  n = n.replace(/\((?:FRAME|B|S|W|YELLOW|BLACK|WHITE|04|SAM|TM|HX)\)/gi, "").trim();
  n = n.replace(/'(1[3-9]|2[0-6])\b/g, (_, yr) => ` 20${yr}`);
  n = n.replace(/\((\d+G(?:\/\d+G)?)\)/gi, " $1");
  n = n.replace(/\bPLUS\b/gi, "+");
  n = n.replace(/\)+$/g, "").trim();
  n = n.replace(/\s+/g, " ").trim();
  if (!n) return "";
  if (!n.toUpperCase().startsWith("GALAXY")) {
    n = "Galaxy " + smartTitleTokens(n);
  } else {
    n = smartTitleTokens(n);
  }
  return n.replace(/ \+/g, "+");
}

function buildSamsungCodeDict(rawRows) {
  const learned = { ...BUILTIN_SAMSUNG_CODES };
  for (const row of rawRows) {
    if (row.section_brand !== "Samsung") continue;
    const cleaned = row.raw_text
      .replace(/\s*-\s*(?:ORI|AAA|AA|OLED|TFT|SUPER|INCELL|HARD|SOFT).*$/i, "")
      .trim();
    const m = cleaned.match(/^([A-Z0-9/ ]+?)\s*-\s*(.+)$/i);
    if (!m) continue;
    const left = m[1].trim();
    const right = m[2].trim();
    const codes = splitOutsideParens(left, "/").map(c => c.trim().toUpperCase()).filter(Boolean);
    if (!codes.length || !codes.every(c => /^[A-Z]\d{2,4}[A-Z0-9]*$/.test(c))) continue;
    const names = splitOutsideParens(right, "/").map(n => n.trim()).filter(Boolean);
    if (codes.length === names.length) {
      for (let i = 0; i < codes.length; i++) {
        const normName = normalizeSamsungNameOnly(names[i]);
        if (!learned[codes[i]] && normName) {
          learned[codes[i]] = normName;
        }
      }
    }
  }
  return learned;
}

function peelModelExpression(rawText, partCode) {
  let s = rawText.trim().replace(/（/g, "(").replace(/）/g, ")");
  const PAREN_REMOVE = [
    /\(\s*1\s*YEAR\s*WARRANTY\s*\)/gi,
    /\(\s*BEMAX[^)]*\)/gi,
    /\(\s*APPLE\s+GENUINE[^)]*\)/gi,
    /\(\s*DOUBLE\s*PROTECTION[^)]*\)/gi,
    /\(\s*NO\s*RIBBON[^)]*\)/gi,
    /\(\s*HIGH\s*CAPACITY[^)]*\)/gi,
    /\(\s*MOVE\s*IC\s*\)/gi,
    /\(\s*HD\s*MOVE\s*IC\s*\)/gi,
    /\(\s*HD\s*\)/gi,
    /\(\s*GX\s*\)/gi,
    /\(\s*HX\s*\)/gi,
    /\(\s*TM\s*\)/gi,
    /\(\s*NO\s*FINGER\s*\)/gi,
    /\(\s*WITH\s*FINGER\s*\)/gi,
    /\(\s*SUPER\s*\)/gi,
    /\(\s*SUPER\s*HIGH[^)]*\)/gi,
    /\(\s*GENUINE\s*\)/gi,
    /\(\s*DIAGNOSE[^)]*\)/gi,
    /\(\s*USED\s*\)/gi,
    /\(\s*ORI\s*CHANGE\s*GLASS\s*\)/gi,
    /\(\s*1:1\s*\)/gi,
    /\(\s*C3\/C11\s*\)/gi,
    /\(\s*DTP\s*\)/gi,
    /\(\s*FRAME\s*\)/gi,
    /\(\s*WITH\s*LENS\s*\)/gi,
    /\(\s*OCA\s*\)/gi,
    /\(\s*OCA\s*\+\s*POLARIZER\s*\)/gi,
    /\(\s*LENS\s*\+\s*GLASS\s*\)/gi,
    /\(\s*GLASS\s*\)/gi,
    /\(\s*FRONT\s*\/\s*FACE\s*UNLOCK\s*\)/gi,
    /\(\s*ONE\s*SET\s*\)/gi,
    /\(\s*FULL\s*SET\s*\)/gi,
    /\(\s*[A-Z0-9]*\s*SHORT\s*CONNECTOR\s*\)/gi,
    /\(\s*[A-Z0-9]*\s*LONG\s*CONNECTOR\s*\)/gi,
    /\(\s*外挂电池[^)]*\)/gi,
    /\(\s*OUTSIDE\s*SMALL\s*\)/gi,
    /\(\s*INSIDE\s*BIG\s*FRAME\s*\)/gi,
    /\(\s*BIG\s*\)/gi,
    /\(\s*SMALL\s*\)/gi,
    /\(\s*ON\s*OFF[^)]*\)/gi,
    /\(\s*WITH\s+ON\s*OFF[^)]*\)/gi,
    /\(\s*WITH\s+VOLUME\s*\)/gi,
    /\(\s*VOLUME\s*\)/gi,
    /\(\s*WITH\s+SIM(?:\s*\/\s*MIC)?\s*\)/gi,
    /\(\s*(?:1|2|TWO)\s*SIM\s*\)/gi,
    /\(\s*TOUCH\s*\)/gi,
    /\(\s*BOARD\s*\)/gi,
    /\(\s*RIBBON\s*\)/gi,
    /\(\s*FINGER\s*\)/gi,
    /\(\s*US\s+VERSION\s*\)/gi,
    /\(\s*CHN\s*\)/gi,
    /\(\s*GLOBAL\s*\)/gi,
    /\(\s*5G\s*CHN\s*\)/gi,
    /\(\s*5G\s*INT\s*\)/gi,
    /\(\s*IND\s*5G\s*\)/gi,
    /\(\s*SAM\s*\)/gi,
    /\(\s*JDF(?:-R0)?\s*\)/gi,
    /\(\s*0[45]\s*\)/gi,
    /\(\s*[LRD]\s*\)/gi,
    /\(\s*P[DJ]\s*\)/gi,
    /\(\s*4\s*CURVED\s*\)/gi,
    /\(\s*\d{4}\s*MAH\s*\)/gi
  ];
  for (const pat of PAREN_REMOVE) s = s.replace(pat, "");
  s = s.replace(/[-–]\s*\(\s*[^)]*DIAGNOSE[^)]*\)\s*$/i, "");

  if (partCode) {
    for (const pc of partCode.split("/")) {
      const esc = escapeRegExp(pc).replace(/-/g, "[-=]");
      s = s.replace(new RegExp(`\\(\\s*\\/?\\s*${esc}\\s*\\/?\\s*\\)`, "gi"), "");
      s = s.replace(new RegExp(`\\s*[-–/]*\\s*${esc}\\b`, "gi"), "");
    }
  }
  s = s.replace(/\(\s*\/?\s*\)/g, "").replace(/\(\s*\/?\s*$/g, "").replace(/^[\s/-]+/, "");
  while ((s.match(/\)/g) || []).length > (s.match(/\(/g) || []).length && s.endsWith(")")) {
    s = s.slice(0, -1).trim();
  }

  const GRADE_TAIL =
    "(?:" +
    "SUPER\\s+ORI|SUPER\\s+FHD|SUPER\\s+OLED|SOFT\\s+OLED(?:\\s+120HZ)?|HARD\\s+OLED|" +
    "INCELL(?:\\s+120HZ)?|C\\s*-?\\s*ORI|OLED|TFT|ORI|AAA|AA|" +
    "FULL\\s+SET|SPEAKER\\s+FULL\\s+SET|WITH\\s+LENS|ON\\s*OFF\\s*/\\s*VOLUME|ON\\s*OFF\\s+VOLUME|ON\\s*OFF|VOLUME|" +
    "WIRELESS|FINGER\\s+RIBBON|MULTI\\s+3D|1\\s*S?SIM|2\\s*SIM|" +
    "SENSOR|VIBRATOR|HOME\\s+KEY|BACK\\s+KEY|FINGERPRINT|TOUCH|MIC|BIG|SMALL|" +
    "L-PD|L-PJ|R-PD|R-PJ|DL|DR|UL|UR|PD|PJ|L|R|A\\d{4}" +
    ")";
  const tailRe1 = new RegExp(`\\s*[-–]+\\s*${GRADE_TAIL}\\s*$`, "i");
  const tailRe2 = new RegExp(`\\s+--\\s*${GRADE_TAIL}\\s*$`, "i");
  for (let i = 0; i < 4; i++) {
    const prev = s;
    s = s.replace(tailRe1, "").replace(tailRe2, "").replace(/\s*[-–]+\s*$/, "");
    if (s === prev) break;
  }
  return s.replace(/\s*[-–]+\s*$/, "").trim();
}

function extractGradeAndMeta(rawText, category, _subCategory, defaultGrade = null) {
  const s = rawText.trim().replace(/（/g, "(").replace(/）/g, ")");
  const up = s.toUpperCase();
  const warranty = up.includes("1 YEAR WARRANTY") ? "1 Year Warranty" : "";

  const partCodes = [];
  const codeRe = /(?:^|[-\s(/])((?:BLP[A-Z0-9]|BL[-=]?\d|BM\d|BN\d|BP\d|BS\d|EB-|HB\d|C11P|LIS\d|BLT|HQ-|WT-)[A-Z0-9=_-]*)/g;
  let cm;
  while ((cm = codeRe.exec(up)) !== null) {
    let cand = cm[1].replace(/^[-() ]+|[-() ]+$/g, "").replace(/=/g, "-");
    cand = cand.replace(/-(?:ORI|AAA|AA|SUPER|BEMAX)+$/, "");
    if (cand.length >= 4 && !partCodes.includes(cand)) partCodes.push(cand);
  }
  const partCode = partCodes.join("/");

  const specs = [];
  const specChecks = [
    ["FRAME", "With Frame"],
    ["MOVE IC", "Move IC"],
    ["NO FINGER", "No Fingerprint"],
    ["WITH FINGER", "With Fingerprint"],
    ["DOUBLE PROTECTION", "Double Protection IC"],
    ["NO RIBBON", "No Ribbon"],
    ["HIGH CAPACITY", "High Capacity"],
    ["ULTRA HIGH CAPACITY", "Ultra High Capacity"],
    ["DIAGNOSE", "Diagnose"],
    ["GENUINE", "Genuine"],
    ["120HZ", "120Hz"],
    ["OUTSIDE SMALL", "Outside Small"],
    ["INSIDE BIG FRAME", "Inside Big Frame"],
    ["WITH LENS", "With Lens"],
    ["OCA+POLARIZER", "OCA + Polarizer"],
    ["LENS+GLASS", "Lens + Glass"],
    ["(GLASS)", "Glass"],
    ["(FRONT/FACE UNLOCK)", "Front / Face Unlock"],
    ["SPEAKER FULL SET", "Speaker Full Set"],
    ["FINGER RIBBON", "Fingerprint Ribbon"],
    ["WITH SIM", "With SIM"],
    ["OCA", "OCA"],
    ["ONE SET", "One Set"],
    ["FULL SET", "Full Set"],
    ["ORI CHANGE GLASS", "ORI Change Glass"],
    ["C3/C11", "C3/C11"],
    ["DTP", "DTP"],
    ["SHORT CONNECTOR", "Short Connector"],
    ["LONG CONNECTOR", "Long Connector"],
    ["USED", "Used"],
    ["外挂电池", "External Battery (BH)"]
  ];
  for (const [kw, label] of specChecks) {
    if (up.includes(kw)) {
      if (label === "High Capacity" && specs.includes("Ultra High Capacity")) continue;
      if (label === "Glass" && specs.includes("Lens + Glass")) continue;
      if (label === "OCA" && specs.includes("OCA + Polarizer")) continue;
      if (label === "Full Set" && specs.includes("Speaker Full Set")) continue;
      if (!specs.includes(label)) specs.push(label);
    }
  }
  if (/[-–]\s*WIRELESS\b/i.test(up) && !specs.includes("Wireless Charging")) specs.push("Wireless Charging");
  if (/[-–]\s*ON\s*OFF\b/i.test(up) && !specs.includes("On/Off")) specs.push("On/Off");
  if (/(?:\(\s*1\s*SIM\s*\)|[-–]\s*1\s*S?SIM\b)/i.test(up) && !specs.includes("1 SIM")) specs.push("1 SIM");
  if (/(?:\(\s*(?:2|TWO)\s*SIM\s*\)|[-–]\s*2\s*SIM\b)/i.test(up) && !specs.includes("2 SIM")) specs.push("2 SIM");

  const isFrame = up.includes("FRAME") && !up.includes("INSIDE BIG FRAME");
  const hasBemax = up.includes("BEMAX");
  const hasGx = up.includes("(GX)") || up.includes(" GX");
  const hasSuper = up.includes("SUPER");
  const hasNoRib = up.includes("NO RIBBON");
  const hasHc = up.includes("HIGH CAPACITY");
  const hasDiag = up.includes("DIAGNOSE");
  const hasGen = up.includes("GENUINE");

  let gradeBucket = "Standard";
  let gradeLabel = "Standard";

  if (category === "Screen (OGS)") {
    if (up.includes("SOFT OLED")) {
      if (hasDiag && hasBemax) {
        gradeBucket = "Soft OLED Diagnose (BEMAX 1Y)";
        gradeLabel = "Soft OLED Diagnose (BEMAX 1Y)";
      } else if (hasBemax) {
        gradeBucket = "Soft OLED (BEMAX 1Y)";
        gradeLabel = "Soft OLED (BEMAX 1Y)";
      } else {
        gradeBucket = "Soft OLED";
        gradeLabel = "Soft OLED";
      }
    } else if (up.includes("HARD OLED")) {
      if (hasBemax) {
        gradeBucket = "Hard OLED (BEMAX 1Y)";
        gradeLabel = "Hard OLED (BEMAX 1Y)";
      } else if (hasGx) {
        gradeBucket = "Hard OLED (GX)";
        gradeLabel = "Hard OLED (GX)";
      } else {
        gradeBucket = "Hard OLED";
        gradeLabel = "Hard OLED";
      }
    } else if (up.includes("SUPER OLED")) {
      gradeBucket = hasBemax ? "Super OLED (BEMAX 1Y)" : "OLED";
      gradeLabel = gradeBucket;
    } else if (up.includes("OLED")) {
      if (hasBemax) {
        gradeBucket = (up.includes("HIGH QUALITY OLED") && !up.includes("HARD")) ? "Soft OLED (BEMAX 1Y)" : "OLED";
        gradeLabel = "OLED (BEMAX 1Y)";
      } else if (hasGx) {
        gradeBucket = "Hard OLED (GX)";
        gradeLabel = "OLED (GX)";
      } else {
        gradeBucket = "OLED";
        gradeLabel = "OLED";
      }
    } else if (up.includes("SUPER FHD")) {
      gradeBucket = "Super FHD (BEMAX 1Y)";
      gradeLabel = "Super FHD (BEMAX 1Y)";
    } else if (up.includes("INCELL")) {
      if (hasBemax) {
        gradeBucket = "Incell (BEMAX 1Y)";
        gradeLabel = "Incell (BEMAX 1Y)";
      } else if (hasGx) {
        gradeBucket = "Incell (GX)";
        gradeLabel = "Incell (GX)";
      } else {
        gradeBucket = "Incell (HD)";
        gradeLabel = "Incell (HD)";
      }
    } else if (up.includes("TFT")) {
      gradeBucket = "TFT";
      gradeLabel = "TFT";
    } else if (/C\s*-?\s*ORI/.test(up)) {
      gradeBucket = "C-ORI";
      gradeLabel = "C-ORI";
    } else if (up.includes("ORI CHANGE GLASS") || up.includes("(1:1)")) {
      gradeBucket = "ORI (1:1 / Change Glass)";
      gradeLabel = "ORI (1:1 / Change Glass)";
    } else if (up.includes("SUPER ORI")) {
      gradeBucket = hasBemax ? "Super ORI (BEMAX 1Y)" : "ORI";
      gradeLabel = hasBemax ? "Super ORI (BEMAX 1Y)" : "Super ORI";
    } else if (up.includes("ORI")) {
      if (isFrame) {
        gradeBucket = "ORI (Frame)";
        gradeLabel = "ORI (Frame)";
      } else if (hasDiag && hasGen) {
        gradeBucket = "ORI";
        gradeLabel = "ORI (Apple Genuine Diagnose)";
      } else if (hasBemax) {
        gradeBucket = "ORI (BEMAX 1Y)";
        gradeLabel = "ORI (BEMAX 1Y)";
      } else {
        gradeBucket = "ORI";
        gradeLabel = "ORI";
      }
    } else if (up.includes("AAA") || /(?:^|[-\s])AA(?:\b|$)/.test(up)) {
      gradeBucket = "AAA / AA";
      gradeLabel = up.includes("AAA") ? "AAA" : "AA";
    } else {
      gradeBucket = "ORI";
      gradeLabel = "Standard";
    }
  } else if (category === "Battery") {
    if (up.includes("BEMAX-BH") || up.includes("外挂电池")) {
      gradeBucket = "BEMAX-BH (1Y)";
      gradeLabel = "BEMAX-BH (1Y)";
    } else if (up.includes("ULTRA HIGH CAPACITY")) {
      gradeBucket = "BEMAX Ultra HC Diagnose (1Y)";
      gradeLabel = "BEMAX Ultra High Capacity Diagnose (1Y)";
    } else if (hasBemax && hasSuper && hasNoRib) {
      gradeBucket = "BEMAX Super HC No Ribbon (1Y)";
      gradeLabel = "BEMAX Super High Capacity No Ribbon (1Y)";
    } else if (hasBemax && hasSuper) {
      gradeBucket = "BEMAX Super HC (1Y)";
      gradeLabel = "BEMAX Super High Capacity (1Y)";
    } else if (hasBemax) {
      gradeBucket = "BEMAX ORI (1Y)";
      gradeLabel = "BEMAX ORI (Double Protection IC 1Y)";
    } else if (hasSuper && hasNoRib) {
      gradeBucket = "Super HC (No Ribbon)";
      gradeLabel = "Super ORI High Capacity (No Ribbon)";
    } else if (hasSuper || hasHc) {
      if (hasDiag || hasGen) {
        gradeBucket = "Diagnose / Genuine";
        gradeLabel = "ORI High Capacity Diagnose";
      } else {
        gradeBucket = "Super High Capacity";
        gradeLabel = "Super ORI (High Capacity)";
      }
    } else if (hasDiag || hasGen) {
      gradeBucket = "Diagnose / Genuine";
      gradeLabel = "ORI Diagnose";
    } else if (hasNoRib) {
      gradeBucket = "ORI (No Ribbon)";
      gradeLabel = "ORI (No Ribbon)";
    } else if (up.includes("AAA") || /(?:^|[-\s])AA(?:\b|$)/.test(up)) {
      gradeBucket = "AAA / AA";
      gradeLabel = up.includes("AAA") ? "AAA" : "AA";
    } else if (up.includes("ORI")) {
      gradeBucket = "ORI";
      gradeLabel = "ORI";
    } else {
      gradeBucket = "ORI";
      gradeLabel = "Standard";
    }
  } else {
    if (up.includes("SUPER ORI")) {
      gradeBucket = "ORI";
      gradeLabel = "Super ORI";
    } else if (up.includes("ORI") || defaultGrade === "ORI") {
      gradeBucket = "ORI";
      gradeLabel = "ORI";
    } else if (up.includes("AAA")) {
      gradeBucket = "AAA";
      gradeLabel = "AAA";
    } else if (/(?:^|[-\s])AA(?:\b|$)/.test(up)) {
      gradeBucket = "AA";
      gradeLabel = "AA";
    } else {
      gradeBucket = "Standard";
      gradeLabel = "Standard";
    }
  }

  return {
    model_expr: peelModelExpression(s, partCode),
    grade_label: gradeLabel,
    grade_bucket: gradeBucket,
    warranty,
    part_code: partCode,
    specs: specs.join(", "),
    is_frame: isFrame
  };
}

function detectTokenBrand(token, defaultBrand) {
  const up = token.toUpperCase().trim();
  if (["IPHONE", "IPAD", "I WATCH", "IWATCH"].some(k => up.includes(k)) || /^IP\s+\d/.test(up)) return "Apple";
  if (up.includes("REALME") || up.includes("NARZO")) return "Realme";
  if (up.includes("ONE PLUS") || up.includes("ONEPLUS") || up.includes("NORD") || up.startsWith("1+")) return "OnePlus";
  if (up.includes("POCOPHONE") || /\bPOCO\b/.test(up)) return "POCO";
  if (up.includes("REDMI") || up.includes("XIAOMI") || up.includes("BLACKSHARK") || /^MI\s+/.test(up)) return "Xiaomi";
  if (up.includes("HONOR")) return "Honor";
  if (["HUAWEI", "NOVA", "MATE", "MEDIAPAD", "MEDIA PAD"].some(k => up.includes(k))) return "Huawei";
  if (["OPPO", "RENO", "FIND X", "FIND N"].some(k => up.includes(k))) return "OPPO";
  if (up.includes("VIVO") || up.includes("IQOO")) return "Vivo";
  if (["INFINIX", "HOT ", "ZERO ", "NOTE 12", "SMART "].some(k => up.includes(k)) && (defaultBrand === "Infinix" || defaultBrand === "Tecno")) return "Infinix";
  if (up.includes("INFINIX")) return "Infinix";
  if (up.includes("TECNO") || ["SPARK ", "CAMON ", "POVA ", "POP ", "PHANTOM "].some(k => up.includes(k))) return "Tecno";
  if (up.includes("ITEL")) return "Itel";
  if (up.includes("PIXEL") || up.includes("GOOGLE")) return "Google";
  if (up.includes("NOTHING") || up.includes("CMF")) return "Nothing";
  if (up.includes("ZENFONE") || up.includes("ROG") || up.includes("ASUS")) return "Asus";
  if (up.includes("XPERIA") || up.includes("SONY")) return "Sony";
  if (up.includes("SAMSUNG") || up.includes("GALAXY")) return "Samsung";
  return defaultBrand;
}

function normalizeSingleToken(token, tokenBrand, seriesCtx, samsungDict) {
  const raw = peelModelExpression(token.trim().replace(/[’‘]/g, "'").replace(/\s+/g, " "), "");
  if (tokenBrand === "Samsung") {
    const cleaned = raw.replace(/^SAMSUNG\s+/i, "").trim();
    const upC = cleaned.toUpperCase();
    const codeOnly = upC.match(/^([A-Z]\d{3,4}[A-Z0-9]?|M[12]0)$/);
    if (codeOnly) {
      const code = codeOnly[1];
      if (samsungDict[code]) return ["Samsung", `Samsung ${samsungDict[code]}`, code, seriesCtx];
      if (samsungDict[code.slice(0, -1)]) return ["Samsung", `Samsung ${samsungDict[code.slice(0, -1)]}`, code, seriesCtx];
      return ["Samsung", `Samsung ${code}`, code, seriesCtx];
    }
    const mCp = upC.match(/^([A-Z]\d{3,4}[A-Z0-9]?)\s*(\([^)]+\))$/);
    if (mCp && samsungDict[mCp[1]]) {
      const code = mCp[1];
      return ["Samsung", `Samsung ${samsungDict[code]}`, code, seriesCtx];
    }
    const norm = normalizeSamsungNameOnly(cleaned);
    return ["Samsung", norm ? `Samsung ${norm}` : `Samsung ${cleaned}`, "", seriesCtx];
  }

  let t = raw
    .replace(/\b(\d+)'(\d+)\b/g, '$1.$2"')
    .replace(/'(1[3-9]|2[0-6])(?=\s|$|-|\/)/g, (_, yr) => ` 20${yr}`)
    .replace(/'(11|13)\(/g, '$1" (')
    .replace(/\(\s*(4G|5G|3G)\s*\)/gi, " $1")
    .replace(/\(\s*[BWSG]\s*\)$/i, "")
    .replace(/\s+/g, " ")
    .trim();
  const upT = t.toUpperCase();

  // Resolve known hardware model codes for non-Samsung brands (Sony, OPPO, Huawei, Tecno, Lenovo)
  const brandCodeMap = BUILTIN_BRAND_CODES[tokenBrand];
  if (brandCodeMap) {
    const bare = upT.replace(new RegExp(`^${escapeRegExp(tokenBrand.toUpperCase())}\\s+`), "").trim();
    if (brandCodeMap[bare]) {
      return [tokenBrand, `${tokenBrand} ${brandCodeMap[bare]}`, bare, tokenBrand];
    }
    const codeDashMatch = bare.match(/^([A-Z]{1,4}[-]?\d+[A-Z0-9-]*)\s*[-–]\s*(.+)$/);
    if (codeDashMatch) {
      const mCode = codeDashMatch[1].trim();
      const mRest = codeDashMatch[2].trim();
      if (brandCodeMap[mCode]) {
        return [tokenBrand, `${tokenBrand} ${brandCodeMap[mCode]}`, mCode, tokenBrand];
      }
      if (tokenBrand === "Sony" && /^[CEFG]\d{4}$/i.test(mCode)) {
        const cleanRest = smartTitleTokens(mRest);
        const fullSony = cleanRest.toUpperCase().startsWith("XPERIA") ? cleanRest : `Xperia ${cleanRest}`;
        return ["Sony", `Sony ${fullSony}`, mCode, "Sony"];
      }
    }
  }

  if (tokenBrand === "Apple") {
    if (upT.startsWith("I WATCH") || upT.startsWith("IWATCH") || (upT.includes("GEN ") && seriesCtx.toUpperCase().includes("WATCH"))) {
      let sOut = t.replace(/^(?:I\s*WATCH|IWATCH)\s*/i, "").trim();
      sOut = sOut.replace(/\bGEN\s*(\d+)/gi, "Series $1");
      return ["Apple", `Apple Watch ${smartTitleTokens(sOut)}`.trim(), "", "Apple Watch"];
    }
    if (upT.startsWith("IPAD")) {
      const rest = t.replace(/^IPAD\s*/i, "").trim();
      const upR = rest.toUpperCase();
      const newCtx = upR.includes("MINI") ? "iPad Mini" : upR.includes("AIR") ? "iPad Air" : upR.includes("PRO") ? "iPad Pro" : "iPad";
      return ["Apple", `Apple iPad ${smartTitleTokens(rest)}`.trim(), "", newCtx];
    }
    if (upT.startsWith("IPHONE") || upT.startsWith("IP ")) {
      let rest = t.replace(/^(?:IPHONE|IP)\s*/i, "").trim();
      rest = rest.replace(/\b([678])[Gg]\b/g, "$1").replace(/(\d+)(PLUS|PRO|MAX|MINI)\b/gi, "$1 $2");
      return ["Apple", `Apple iPhone ${smartTitleTokens(rest)}`.trim(), "", "iPhone"];
    }
    if (seriesCtx.startsWith("iPad") && /^[0-9A-Z]/.test(upT)) {
      if (/^\d+$/.test(upT) && ["iPad Mini", "iPad Air", "iPad Pro"].includes(seriesCtx)) {
        return ["Apple", `Apple ${seriesCtx} ${upT}`, "", seriesCtx];
      }
      return ["Apple", `Apple iPad ${smartTitleTokens(t)}`, "", seriesCtx];
    }
    let rest = t.replace(/\b([678])[Gg]\b/g, "$1");
    rest = rest.replace(/(\d+)(PLUS|PRO|MAX|MINI)\b/gi, "$1 $2");
    return ["Apple", `Apple iPhone ${smartTitleTokens(rest)}`.trim(), "", "iPhone"];
  }

  if (tokenBrand === "POCO") {
    const rest = t.replace(/^(?:XIAOMI\s+)?(?:POCOPHONE|POCO)\s*/i, "").trim();
    return ["POCO", `POCO ${smartTitleTokens(rest)}`.trim(), "", "POCO"];
  }

  if (tokenBrand === "Xiaomi") {
    if (upT.startsWith("XIAOMI ")) {
      const rest = t.slice(7).trim();
      const upR = rest.toUpperCase();
      const newCtx = upR.includes("REDMI NOTE") ? "Redmi Note" : upR.includes("REDMI") ? "Redmi" : upR.startsWith("MI ") ? "Mi" : "";
      return ["Xiaomi", `Xiaomi ${smartTitleTokens(rest)}`, "", newCtx];
    }
    if (upT.startsWith("REDMI NOTE")) {
      const rest = t.slice(10).trim();
      return ["Xiaomi", `Xiaomi Redmi Note ${smartTitleTokens(rest)}`.trim(), "", "Redmi Note"];
    }
    if (upT.startsWith("REDMI")) {
      const rest = t.slice(5).trim();
      return ["Xiaomi", `Xiaomi Redmi ${smartTitleTokens(rest)}`.trim(), "", "Redmi"];
    }
    if (upT.startsWith("NOTE ") && seriesCtx === "Redmi Note") {
      return ["Xiaomi", `Xiaomi Redmi ${smartTitleTokens(t)}`, "", "Redmi Note"];
    }
    if (upT.startsWith("MI ")) {
      return ["Xiaomi", `Xiaomi ${smartTitleTokens(t)}`, "", "Mi"];
    }
    if ((seriesCtx === "Redmi" || seriesCtx === "Redmi Note") && /^\d/.test(upT)) {
      return ["Xiaomi", `Xiaomi ${seriesCtx} ${smartTitleTokens(t)}`, "", seriesCtx];
    }
    return ["Xiaomi", `Xiaomi ${smartTitleTokens(t)}`, "", seriesCtx];
  }

  if (tokenBrand === "Honor") {
    const rest = t.replace(/^(?:HUAWEI\s+)?HONOR\s*/i, "").trim();
    return ["Honor", `Honor ${smartTitleTokens(rest)}`.trim(), "", "Honor"];
  }

  if (tokenBrand === "Huawei") {
    let rest = t.replace(/^HUAWEI\s*/i, "").trim();
    if (rest.toUpperCase().startsWith("MEDIA PAD")) {
      rest = "MediaPad " + rest.slice(9).trim();
    }
    return ["Huawei", `Huawei ${smartTitleTokens(rest)}`.trim(), "", ""];
  }

  if (tokenBrand === "Realme") {
    const rest = t.replace(/^REALME\s*/i, "").trim();
    if (rest.toUpperCase().startsWith("NARZO")) {
      return ["Realme", `Realme ${smartTitleTokens(rest)}`, "", "Realme Narzo"];
    }
    if (seriesCtx === "Realme Narzo" && /^\d/.test(upT)) {
      return ["Realme", `Realme Narzo ${smartTitleTokens(rest)}`, "", "Realme Narzo"];
    }
    return ["Realme", `Realme ${smartTitleTokens(rest)}`.trim(), "", "Realme"];
  }

  if (tokenBrand === "OPPO") {
    const rest = t.replace(/^OPPO\s*/i, "").trim();
    return ["OPPO", `OPPO ${smartTitleTokens(rest)}`.trim(), "", "OPPO"];
  }

  if (tokenBrand === "OnePlus") {
    const rest = t.replace(/^(?:ONE\s*PLUS|1\+)\s*/i, "").trim();
    return ["OnePlus", `OnePlus ${smartTitleTokens(rest)}`.trim(), "", "OnePlus"];
  }

  if (tokenBrand === "Google") {
    let rest = t.replace(/^GOOGLE\s*/i, "").trim();
    if (!rest.toUpperCase().startsWith("PIXEL")) rest = "Pixel " + rest;
    return ["Google", `Google ${smartTitleTokens(rest)}`.trim(), "", "Pixel"];
  }

  if (tokenBrand === "Nokia") {
    const rest = t.replace(/^(?:NOKIA|NK)\s*/i, "").trim();
    return ["Nokia", `Nokia ${smartTitleTokens(rest)}`.trim(), "", "Nokia"];
  }

  if (tokenBrand === "Vivo") {
    const rest = t.replace(/^VIVO\s*/i, "").trim();
    return ["Vivo", `Vivo ${smartTitleTokens(rest)}`.trim(), "", "Vivo"];
  }

  const rest = t.replace(new RegExp(`^${escapeRegExp(tokenBrand)}\\s+`, "i"), "").trim();
  return [tokenBrand, `${tokenBrand} ${smartTitleTokens(rest)}`.trim(), "", tokenBrand];
}

function expandModelsForRow(modelExpr, sectionBrand, samsungDict) {
  let expr = modelExpr.trim().replace(/\/+/g, "/").replace(/^\/+|\/+$/g, "");
  if (!expr) return [];

  if (sectionBrand === "Samsung" && expr.includes("-")) {
    const m = expr.match(/^([A-Z0-9/() ]+?)\s*-\s*(.+)$/i);
    if (m) {
      const leftPart = m[1].trim();
      const rightPart = m[2].trim();
      const leftTokens = splitOutsideParens(leftPart, "/");
      if (leftTokens.length && leftTokens.every(lt => /^[A-Z]\d{2,4}[A-Z0-9]*$/.test(lt.trim().toUpperCase()))) {
        const rightTokens = splitOutsideParens(rightPart, "/");
        if (leftTokens.length === rightTokens.length) {
          return leftTokens.map((code, idx) => {
            const cUp = code.trim().toUpperCase();
            let normName = normalizeSamsungNameOnly(rightTokens[idx]);
            if (!normName && samsungDict[cUp]) normName = samsungDict[cUp];
            return {
              brand: "Samsung",
              full_model: normName ? `Samsung ${normName}` : `Samsung ${cUp}`,
              model_code: cUp
            };
          });
        }
        const joinedCodes = leftTokens.map(lt => lt.trim().toUpperCase()).join("/");
        if (rightTokens.length >= 1 && !rightTokens.every(rt => /^[A-Z]\d{2,4}/.test(rt.trim().toUpperCase()))) {
          return rightTokens.map((rname, idx) => {
            const normName = normalizeSamsungNameOnly(rname);
            let code = idx < leftTokens.length ? leftTokens[idx].trim().toUpperCase() : joinedCodes;
            if (rightTokens.length === 1) code = joinedCodes;
            return {
              brand: "Samsung",
              full_model: normName ? `Samsung ${normName}` : `Samsung ${code}`,
              model_code: code
            };
          });
        }
        if (rightTokens.length === 1) {
          const normName = normalizeSamsungNameOnly(rightPart);
          return [{
            brand: "Samsung",
            full_model: normName ? `Samsung ${normName}` : `Samsung ${joinedCodes}`,
            model_code: joinedCodes
          }];
        }
      }
    }
  }

  expr = expr.replace(/\)(?=[A-Z])/g, ")/");
  const tokens = splitOutsideParens(expr, "/");
  if (!tokens.length) return [];

  const results = [];
  let currentBrandCtx = sectionBrand;
  let seriesCtx = "";

  const OPPO_SERIES_RE = /^(?:A\d|AX\d|F\d|R\d|RENO|FIND|K\d)/i;
  const REALME_SERIES_RE = /^(?:C\d|V\d|NARZO|GT|XT|X\d|Q\d|1\d[A-Z]?$|\d+I$|\d+S$|\d+\s*PRO)/i;
  const seen = new Set();

  for (const tok of tokens) {
    const tokClean = tok.replace(/^[\s-]+/, "").trim();
    if (!tokClean) continue;
    let tokBrand = detectTokenBrand(tokClean, currentBrandCtx);

    // Prevent bare OPPO A15/Reno tokens from drifting into Realme after a Realme sibling
    if (tokBrand === "Realme" && currentBrandCtx === "Realme" && sectionBrand === "OPPO") {
      if (OPPO_SERIES_RE.test(tokClean) && !REALME_SERIES_RE.test(tokClean)) {
        tokBrand = "OPPO";
      }
    } else if (tokBrand === "OPPO" && currentBrandCtx === "OPPO" && sectionBrand === "Realme") {
      if (REALME_SERIES_RE.test(tokClean)) {
        tokBrand = "Realme";
      }
    }

    const [normBrand, fullModel, modelCode, newSeriesCtx] = normalizeSingleToken(
      tokClean,
      tokBrand,
      seriesCtx,
      samsungDict
    );
    currentBrandCtx = normBrand;
    if (newSeriesCtx) seriesCtx = newSeriesCtx;

    if (!fullModel) continue;
    const dedupKey = `${normBrand}||${fullModel}`;
    if (!seen.has(dedupKey)) {
      seen.add(dedupKey);
      results.push({ brand: normBrand, full_model: fullModel, model_code: modelCode });
    }
  }
  return results;
}

function expandColour(rawColour) {
  const c = (rawColour || "").trim();
  if (!c) return "";
  const parts = c.split("/").map(p => p.trim()).filter(Boolean);
  const mapped = parts.map(p => COLOUR_MAP[p.toUpperCase()] || smartTitleTokens(p));
  return mapped.join(" / ");
}

export function stripWarranty(text) {
  return String(text ?? "")
    .replace(/\(\s*1\s*(?:Y|YEAR)\s*(?:WARRANTY)?\s*\)/gi, "")
    .replace(/\b1\s*(?:Y|YEAR)\s*WARRANTY\b/gi, "")
    .replace(/\b1Y\b/gi, "")
    .replace(/\(\s*\)/g, "")
    .replace(/\s{2,}/g, " ")
    .replace(/\s+\)/g, ")")
    .trim();
}

function dedupPreserve(seq) {
  const seen = new Set();
  const out = [];
  for (const item of seq) {
    if (!seen.has(item)) {
      seen.add(item);
      out.push(item);
    }
  }
  return out;
}

function naturalModelKey(brand, model) {
  const bRank = BRAND_RANK[brand] ?? 999;
  const up = model.toUpperCase();
  if (brand === "Apple" && up.includes("IPHONE")) {
    let genNum = 99.0;
    if (/\bIPHONE\s+(?:2G|3G|3GS|4|4S)\b/.test(up)) genNum = 4.0;
    else if (/\bIPHONE\s+5[CS]?\b/.test(up)) genNum = 5.0;
    else if (/\bIPHONE\s+SE\s*\(?2016/.test(up)) genNum = 5.5;
    else if (/\bIPHONE\s+6/.test(up)) genNum = 6.0;
    else if (/\bIPHONE\s+7/.test(up)) genNum = 7.0;
    else if (/\bIPHONE\s+8/.test(up)) genNum = 8.0;
    else if (/\bIPHONE\s+SE\b/.test(up)) genNum = up.includes("2020") ? 8.5 : up.includes("2022") ? 13.5 : 5.6;
    else if (/\bIPHONE\s+X\b/.test(up)) genNum = 10.0;
    else if (/\bIPHONE\s+XR\b/.test(up)) genNum = 10.1;
    else if (/\bIPHONE\s+XS\b/.test(up)) genNum = 10.2;
    else {
      const m = up.match(/\bIPHONE\s+(\d+)/);
      if (m) genNum = parseFloat(m[1]);
    }
    const tier = up.includes("MINI")
      ? 0
      : (!up.includes("PRO MAX") && !up.includes("PRO") && !up.includes("PLUS"))
        ? 1
        : up.includes("PLUS")
          ? 2
          : (up.includes("PRO") && !up.includes("MAX"))
            ? 3
            : 4;
    return [bRank, brand, 0, genNum, tier, up];
  }
  const tokens = up.split(/(\d+)/).filter(Boolean);
  const safeParts = tokens.map(p => (/^\d+$/.test(p) ? `0:${p.padStart(8, "0")}` : `1:${p}`));
  return [bRank, brand, up.includes("IPAD") ? 1 : 2, safeParts.join("|"), 0, up];
}

function compareNatKeys(a, b) {
  for (let i = 0; i < a.length; i++) {
    if (a[i] < b[i]) return -1;
    if (a[i] > b[i]) return 1;
  }
  return 0;
}

function cleanPriceNumber(v) {
  const rounded = Math.round(Number(v) * 100) / 100;
  return Number.isInteger(rounded) ? rounded : rounded;
}

export function applyDiscount(basePrice, discountType = "none", discountValue = 0) {
  const base = cleanPriceNumber(basePrice);
  const val = Number(discountValue) || 0;
  if (discountType === "pct" && val > 0) {
    const pct = Math.min(95, Math.max(0, val));
    return Math.max(0, Math.round(base * (1 - pct / 100)));
  }
  if (discountType === "rm" && val > 0) {
    const off = Math.max(0, val);
    return cleanPriceNumber(Math.max(0, base - off));
  }
  return base;
}

export function detectSuspiciousModelNames(modelsList, brands) {
  const seen = new Set();
  const out = [];
  const CODE_RE = /^(?:SM-|CPH|RMX|V\d{4}|PD\d|M\d{4}|2[1-6]\d{2}|TA-|BL-?\d|BN\d|X6\d{2,3}|[A-Z]\d{3,4}[A-Z0-9]?$|[A-Z]{2,4}-\w+)/i;
  for (const [bIdx, fullModel, code] of modelsList) {
    const b = brands[bIdx] || "";
    const shortName = fullModel.replace(new RegExp(`^${escapeRegExp(b)}\\s+`, "i"), "").trim();
    // Skip official consumer series that naturally use Letter + 2-3 digits (Vivo Y200/Y300/X200i, Huawei Y336/Y541)
    if (b === "Vivo" && /^(?:Y\d{2,3}[A-Z]?|X[12389]\d{1,2}[A-Z]?|V\d{1,2}[A-Z]?)$/i.test(shortName)) continue;
    if (b === "Huawei" && /^Y\d{3}$/i.test(shortName)) continue;
    const isCodeLike = CODE_RE.test(shortName);
    const hasNoise = /[^\x20-\x7E]|[=]|\b\d{4}mah\b/i.test(fullModel);
    if ((isCodeLike || hasNoise) && !seen.has(fullModel)) {
      seen.add(fullModel);
      out.push({ rawName: fullModel, brand: b, code: code || "" });
    }
  }
  return out;
}

function buildFirestoreDocsFromExpanded(
  items,
  info,
  catCountsMap,
  markup,
  serviceFee,
  discountType = "none",
  discountValue = 0
) {
  const mVal = Number(markup);
  const sVal = Number(serviceFee);
  if (!Number.isFinite(mVal) || mVal < 0 || !Number.isFinite(sVal) || sVal < 0) {
    throw new Error("Invalid pricing formula values.");
  }

  const keyed = items.map(x => ({ x, k: naturalModelKey(x.brand, x.full_model) }));
  keyed.sort((a, b) => {
    const cmp = compareNatKeys(a.k, b.k);
    if (cmp !== 0) return cmp;
    if (a.x.category !== b.x.category) return a.x.category < b.x.category ? -1 : 1;
    if (a.x.sub_category !== b.x.sub_category) return a.x.sub_category < b.x.sub_category ? -1 : 1;
    return a.x.price - b.x.price;
  });
  const sortedItems = keyed.map(k => k.x);

  const brandSet = new Set(sortedItems.map(x => x.brand));
  const brands = Array.from(brandSet).sort((a, b) => (BRAND_RANK[a] ?? 999) - (BRAND_RANK[b] ?? 999));

  const cats = Object.entries(catCountsMap)
    .sort((a, b) => b[1] - a[1])
    .map(([k]) => k);
  const subs = Array.from(new Set(sortedItems.map(x => x.sub_category))).sort();

  const rawBuckets = Array.from(new Set(sortedItems.map(x => x.grade_bucket))).sort();
  const rawLabels = Array.from(new Set(sortedItems.map(x => x.grade_label))).sort();
  const pubBuckets = Array.from(new Set(sortedItems.map(x => stripWarranty(x.grade_bucket)))).sort();
  const pubLabels = Array.from(new Set(sortedItems.map(x => stripWarranty(x.grade_label)))).sort();

  const bIdx = Object.fromEntries(brands.map((v, i) => [v, i]));
  const cIdx = Object.fromEntries(cats.map((v, i) => [v, i]));
  const sIdx = Object.fromEntries(subs.map((v, i) => [v, i]));
  const rawGbIdx = Object.fromEntries(rawBuckets.map((v, i) => [v, i]));
  const rawGlIdx = Object.fromEntries(rawLabels.map((v, i) => [v, i]));
  const pubGbIdx = Object.fromEntries(pubBuckets.map((v, i) => [v, i]));
  const pubGlIdx = Object.fromEntries(pubLabels.map((v, i) => [v, i]));

  const modelsMap = new Map();
  const modelsList = [];
  for (const x of sortedItems) {
    const key = `${x.brand}||${x.full_model}`;
    if (!modelsMap.has(key)) {
      modelsMap.set(key, modelsList.length);
      modelsList.push([bIdx[x.brand], x.full_model, x.model_code]);
    } else if (x.model_code) {
      const idx = modelsMap.get(key);
      if (!modelsList[idx][2]) modelsList[idx][2] = x.model_code;
    }
  }

  const pubItems = [];
  const privDetails = [];
  for (const x of sortedItems) {
    const mid = modelsMap.get(`${x.brand}||${x.full_model}`);
    const costP = cleanPriceNumber(x.price);
    const baseSell = cleanPriceNumber(costP * mVal + sVal);
    const finalSell = applyDiscount(baseSell, discountType, discountValue);
    const pubGb = stripWarranty(x.grade_bucket);
    const pubGl = stripWarranty(x.grade_label);

    const rowTuple = [
      mid,
      cIdx[x.category],
      sIdx[x.sub_category],
      pubGbIdx[pubGb],
      pubGlIdx[pubGl],
      finalSell,
      x.part_code,
      x.colour,
      x.specs,
      x.compatible_with,
      x.is_frame ? 1 : 0
    ];
    if (finalSell < baseSell) {
      rowTuple.push(baseSell);
    }
    pubItems.push(rowTuple);

    privDetails.push([
      costP,
      x.warranty ? 1 : 0,
      rawGbIdx[x.grade_bucket],
      rawGlIdx[x.grade_label]
    ]);
  }

  const chunkCount = Math.ceil(pubItems.length / CHUNK_SIZE);
  const publicDocs = {
    meta: {
      effective_date: info.effective_date,
      effective_date_display: info.effective_date_display,
      brands,
      cats,
      subs,
      buckets: pubBuckets,
      labels: pubLabels,
      screenOrder: dedupPreserve(SCREEN_GRADE_ORDER.map(stripWarranty)),
      batteryOrder: dedupPreserve(BATTERY_GRADE_ORDER.map(stripWarranty)),
      modelsJson: JSON.stringify(modelsList),
      chunkCount,
      totalItems: pubItems.length,
      markup: mVal,
      serviceFee: sVal
    }
  };

  const privateDocs = {
    meta: {
      company: info.company,
      effective_date: info.effective_date,
      effective_date_display: info.effective_date_display,
      helplines: info.helplines,
      rawBuckets,
      rawLabels,
      markup: mVal,
      serviceFee: sVal,
      chunkCount,
      totalItems: privDetails.length
    }
  };

  for (let i = 0; i < chunkCount; i++) {
    const start = i * CHUNK_SIZE;
    const end = start + CHUNK_SIZE;
    publicDocs[`chunk_${i}`] = {
      index: i,
      itemsJson: JSON.stringify(pubItems.slice(start, end))
    };
    privateDocs[`chunk_${i}`] = {
      index: i,
      detailsJson: JSON.stringify(privDetails.slice(start, end))
    };
  }

  const suspiciousModels = detectSuspiciousModelNames(modelsList, brands);
  return { publicDocs, privateDocs, uniqueModels: modelsList.length, suspiciousModels };
}

/**
 * Parse a workbook's 2D sheet row arrays into summary + Firestore document maps.
 * @param {Record<string, any[][]>} sheetsRowsMap Map of sheet name -> 2D cell array
 * @param {string} fileName Original workbook file name for fallback effective date
 * @param {number} markup Default markup multiplier
 * @param {number} serviceFee Default service fee (RM)
 * @param {{ customAliases?: Record<string, string>, discountType?: string, discountValue?: number }} options
 */
export function parseMarsWorkbookRows(
  sheetsRowsMap,
  fileName = "",
  markup = DEFAULT_MARKUP,
  serviceFee = DEFAULT_SERVICE_FEE,
  options = {}
) {
  const ogsRows = getSheet(sheetsRowsMap, "OGS");
  if (!ogsRows || !ogsRows.length) {
    throw new Error('Could not find required "OGS" sheet in this workbook.');
  }

  let companyName = "MARS MOBILE DISTRIBUTION SDN BHD";
  const r0Val = cellToStr((ogsRows[0] || [])[1]);
  if (r0Val && r0Val.toUpperCase().includes("MARS")) {
    companyName = r0Val;
  }

  const dtInfo = extractEffectiveDate(ogsRows, fileName);
  const helplines = [];
  for (let r = 2; r < Math.min(12, ogsRows.length); r++) {
    const row = ogsRows[r] || [];
    const p1 = cellToStr(row[1]);
    const b1 = cellToStr(row[2]);
    const p2 = cellToStr(row[4]);
    const b2 = cellToStr(row[5]);
    if (b1 && p1) helplines.push({ branch: b1, phone: p1 });
    if (b2 && p2) helplines.push({ branch: b2, phone: p2 });
  }

  const info = {
    company: companyName,
    effective_date: dtInfo.effective_date,
    effective_date_display: dtInfo.effective_date_display,
    helplines
  };

  const rawRows = [];
  const addRow = (sheet, side, row_idx, category, sub_category, section_brand, price, raw_text, raw_colour = "", default_grade = null) => {
    rawRows.push({
      sheet,
      side,
      row_idx,
      category,
      sub_category,
      section_brand,
      price: Number(price),
      raw_text,
      raw_colour,
      default_grade
    });
  };

  const parsedSheets = [];
  for (const [sname, sides] of Object.entries(LAYOUTS)) {
    const rows = getSheet(sheetsRowsMap, sname);
    if (!rows) continue;
    parsedSheets.push(sname);

    for (const [side, pcol, mcol, ccol, initCat, initSub] of sides) {
      let curCat = initCat;
      let curSub = initSub;
      let curBrand = "Unknown";
      let curDefaultGrade = null;
      const startR = sname === "OGS" ? 14 : 0;

      for (let r = startR; r < rows.length; r++) {
        const row = rows[r] || [];
        const pv = row[pcol];
        const mv = cellToStr(row[mcol]);
        const cv = ccol !== null ? cellToStr(row[ccol]) : "";

        const pvNum = parseNumericPrice(pv);
        if (pvNum !== null) {
          if (mv) {
            addRow(sname, side, r, curCat, curSub, curBrand, pvNum, mv, cv, curDefaultGrade);
          }
          continue;
        }

        const pvStr = cellToStr(pv).toUpperCase();
        if (pvStr === "PRICE" || pvStr === "DEALER") {
          if (mv) {
            const [b, embSub, dgrade] = cleanBrandHeader(mv);
            curBrand = b;
            curDefaultGrade = dgrade;
            if (embSub && SUBCAT_NORMALIZE[embSub]) {
              [curCat, curSub] = SUBCAT_NORMALIZE[embSub];
            }
          }
        } else if (!pvStr && mv) {
          const up = mv.toUpperCase().replace(/\s+/g, " ").trim();
          if (SUBCAT_NORMALIZE[up]) {
            [curCat, curSub] = SUBCAT_NORMALIZE[up];
          } else if (up === "SPEAKER" && sname === "BUZZER,SPEAKER") {
            curCat = "Buzzer & Speaker";
            curSub = "Speaker";
          } else if (up.includes("S PEN") && sname === "GLASS,VIBRATOR,S-PEN") {
            curCat = "Glass & Others";
            curSub = "S-Pen";
            curDefaultGrade = up.includes("ORI") ? "ORI" : null;
          }
        }
      }
    }
  }

  const camRows = getSheet(sheetsRowsMap, "CAMERA");
  if (camRows) {
    parsedSheets.push("CAMERA");
    for (const [side, bkCol, frCol, mcol] of [["LEFT", 0, 1, 2], ["RIGHT", 5, 6, 7]]) {
      let curBrand = "Unknown";
      let curDefaultGrade = "ORI";
      for (let r = 0; r < camRows.length; r++) {
        const row = camRows[r] || [];
        const bk = row[bkCol];
        const fr = row[frCol];
        const mv = cellToStr(row[mcol]);
        const bkNum = parseNumericPrice(bk);
        const frNum = parseNumericPrice(fr);

        if (bkNum !== null || frNum !== null) {
          if (!mv) continue;
          if (bkNum !== null) {
            addRow("CAMERA", side, r, "Camera", "Camera (Back)", curBrand, bkNum, mv, "", curDefaultGrade);
          }
          if (frNum !== null) {
            addRow("CAMERA", side, r, "Camera", "Camera (Front)", curBrand, frNum, mv, "", curDefaultGrade);
          }
        } else {
          const bkStr = cellToStr(bk).toUpperCase();
          if ((bkStr === "PRICE" || bkStr === "DEALER") && mv) {
            const [b, , dgrade] = cleanBrandHeader(mv);
            curBrand = b;
            curDefaultGrade = dgrade || "ORI";
          }
        }
      }
    }
  }

  if (!rawRows.length) {
    throw new Error("No priced spare part rows found in this workbook.");
  }

  const rawAliasObj = options?.customAliases || {};
  const aliasMap = new Map();
  for (const [k, v] of Object.entries(rawAliasObj)) {
    const nk = String(k || "").trim().toUpperCase();
    const nv = String(v || "").trim();
    if (nk && nv) aliasMap.set(nk, nv);
  }
  const resolveAlias = name => aliasMap.get(String(name || "").trim().toUpperCase()) || name;

  const samsungDict = buildSamsungCodeDict(rawRows);
  const expandedItems = [];
  const catCounts = {};

  for (let rawId = 0; rawId < rawRows.length; rawId++) {
    const row = rawRows[rawId];
    const meta = extractGradeAndMeta(row.raw_text, row.category, row.sub_category, row.default_grade);
    const models = expandModelsForRow(meta.model_expr, row.section_brand, samsungDict);
    if (!models.length) continue;

    const allNames = models.map(m => resolveAlias(m.full_model));
    const colourExpanded = expandColour(row.raw_colour);

    for (const m of models) {
      const resolvedModel = resolveAlias(m.full_model);
      const others = allNames.filter(n => n !== resolvedModel);
      catCounts[row.category] = (catCounts[row.category] || 0) + 1;
      expandedItems.push({
        raw_id: rawId,
        brand: m.brand,
        full_model: resolvedModel,
        model_code: m.model_code,
        category: row.category,
        sub_category: row.sub_category,
        grade_bucket: meta.grade_bucket,
        grade_label: meta.grade_label,
        warranty: meta.warranty,
        part_code: meta.part_code,
        specs: meta.specs,
        is_frame: meta.is_frame,
        price: row.price,
        colour: colourExpanded,
        compatible_with: Array.from(new Set(others)).join(", ")
      });
    }
  }

  const discountType = options?.discountType || "none";
  const discountValue = Number(options?.discountValue) || 0;
  const { publicDocs, privateDocs, uniqueModels, suspiciousModels } = buildFirestoreDocsFromExpanded(
    expandedItems,
    info,
    catCounts,
    markup,
    serviceFee,
    discountType,
    discountValue
  );

  return {
    summary: {
      company: info.company,
      effective_date: info.effective_date,
      effective_date_display: info.effective_date_display,
      parsed_sheets: parsedSheets,
      raw_priced_rows: rawRows.length,
      expanded_items: expandedItems.length,
      unique_models: uniqueModels,
      unique_brands: publicDocs.meta.brands.length,
      helplines_count: helplines.length,
      chunk_count: publicDocs.meta.chunkCount,
      markup: publicDocs.meta.markup,
      service_fee: publicDocs.meta.serviceFee,
      discount_type: discountType,
      discount_value: discountValue,
      suspicious_models: suspiciousModels
    },
    publicDocs,
    privateDocs
  };
}

/**
 * Rebuild public_catalog docs & shop_private/meta from already-loaded in-memory
 * catalog data when Admin saves a new default formula (markup * cost + serviceFee)
 * or storewide promo discount.
 */
export function rebuildPublicDocsFromFormula(dataState, markup, serviceFee, options = {}) {
  if (!dataState?.loaded || !dataState?.shopPrivate?.details?.length) {
    throw new Error("Shop mode private cost data must be loaded to recalculate selling prices.");
  }
  const mVal = Number(markup);
  const sVal = Number(serviceFee);
  if (!Number.isFinite(mVal) || mVal < 0 || !Number.isFinite(sVal) || sVal < 0) {
    throw new Error("Invalid markup or service fee.");
  }
  const discountType = options?.discountType || "none";
  const discountValue = Number(options?.discountValue) || 0;

  const pubItems = dataState.items.map((it, idx) => {
    const cost = dataState.shopPrivate.details[idx][0];
    const baseSell = cleanPriceNumber(cost * mVal + sVal);
    const finalSell = applyDiscount(baseSell, discountType, discountValue);
    const copy = it.slice(0, 11);
    copy[5] = finalSell;
    if (finalSell < baseSell) copy[11] = baseSell;
    return copy;
  });

  const chunkCount = Math.ceil(pubItems.length / CHUNK_SIZE);
  const publicDocs = {
    meta: {
      effective_date: dataState.info.effective_date || "",
      effective_date_display: dataState.info.effective_date_display || "Latest",
      brands: dataState.brands,
      cats: dataState.cats,
      subs: dataState.subs,
      buckets: dataState.buckets,
      labels: dataState.labels,
      screenOrder: dataState.screenOrder,
      batteryOrder: dataState.batteryOrder,
      modelsJson: JSON.stringify(dataState.models),
      chunkCount,
      totalItems: pubItems.length,
      markup: mVal,
      serviceFee: sVal
    }
  };

  for (let i = 0; i < chunkCount; i++) {
    const start = i * CHUNK_SIZE;
    publicDocs[`chunk_${i}`] = {
      index: i,
      itemsJson: JSON.stringify(pubItems.slice(start, start + CHUNK_SIZE))
    };
  }

  const privateMeta = {
    company: dataState.shopPrivate.company || "MARS MOBILE DISTRIBUTION SDN BHD",
    effective_date: dataState.info.effective_date || "",
    effective_date_display: dataState.info.effective_date_display || "Latest",
    helplines: dataState.shopPrivate.helplines || [],
    rawBuckets: dataState.shopPrivate.rawBuckets || [],
    rawLabels: dataState.shopPrivate.rawLabels || [],
    markup: mVal,
    serviceFee: sVal,
    chunkCount,
    totalItems: dataState.shopPrivate.details.length
  };

  return { publicDocs, privateMeta };
}
