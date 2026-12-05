import React, { useState, useRef, useEffect, useCallback, ChangeEvent, useMemo } from "react";
import { 
  FileSpreadsheet, 
  Upload, 
  Clipboard, 
  Trash2, 
  Search, 
  CheckCircle2, 
  Copy, 
  ChevronDown,
  Database,
  Plus,
  RefreshCw,
  AlertCircle,
  Brain,
  Clock,
  Sparkles,
  Zap,
  Eye,
  EyeOff,
  X,
  XCircle,
  BarChart3,
  Download
} from "lucide-react";
import * as XLSX from "xlsx";
import { motion, AnimatePresence } from "motion/react";
import Fuse from "fuse.js";
import { cn } from "@/src/lib/utils";
import { DbItem, OrderItem, SpItemSnapshot, SpStatRecord } from "@/src/types";

const NOISE_WORDS = new Set([
  "fls", "flks", "btl", "btls", "box", "dus", "pcs", "bks", "pkt", "strip", "sch", "sachet", "amp", "ampul", "vial", "pot", "tube", "gr", "mg", "ml", "mcg", "iu", "unit", "x",
  "berdasar", "sesuai", "dengan", "nomor", "no", "tgl", "tanggal"
]);

const toTitleCase = (str: string): string => {
  if (!str) return "";
  return str
    .toLowerCase()
    .split(/\s+/)
    .map((word) => {
      if (word.length === 0) return "";
      return word.charAt(0).toUpperCase() + word.slice(1);
    })
    .join(" ");
};

const stripParentheses = (str: string): string => {
  if (!str) return "";
  let cleaned = str;
  while (/\([^()]*\)/.test(cleaned)) {
    cleaned = cleaned.replace(/\([^()]*\)/g, "");
  }
  return cleaned.replace(/\s+/g, " ").trim();
};

const parseNumericQty = (qtyStr: string): number => {
  if (!qtyStr) return 0;
  const cleaned = String(qtyStr).trim().replace(/,/g, ".");
  if (cleaned.includes("+")) {
    return cleaned
      .split("+")
      .reduce((sum, part) => sum + parseNumericQty(part), 0);
  }
  if (cleaned.includes("/")) {
    const [num, den] = cleaned.split("/").map(Number);
    if (!isNaN(num) && !isNaN(den) && den !== 0) {
      return num / den;
    }
  }
  const val = parseFloat(cleaned);
  return isNaN(val) ? 0 : val;
};

const parseNumericPrice = (harga?: number | string): number => {
  if (harga === undefined || harga === null || harga === "") return 0;
  if (typeof harga === "number") return isNaN(harga) ? 0 : harga;
  let str = String(harga).replace(/rp/gi, "").trim();
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(str)) {
    str = str.replace(/\./g, "").replace(",", ".");
  } else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(str)) {
    str = str.replace(/,/g, "");
  } else {
    str = str.replace(/[^\d.,]/g, "").replace(",", ".");
  }
  const val = parseFloat(str);
  return isNaN(val) ? 0 : val;
};

const formatQtyValue = (val: number): string => {
  return val.toLocaleString("id-ID", { maximumFractionDigits: 2 });
};

const formatRupiah = (val: number): string => {
  return `Rp ${Math.round(val).toLocaleString("id-ID")}`;
};

const getRomanMonth = (month: number): string => {
  const roman = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii"];
  return roman[month] || "i";
};

const getFormattedSpNumber = (num: number): string => {
  const now = new Date();
  const padNum = String(num).padStart(4, "0");
  const monthRoman = getRomanMonth(now.getMonth());
  const yearTwoDigits = String(now.getFullYear()).slice(-2);
  return `${padNum}/${monthRoman}/${yearTwoDigits}`;
};

const PHARMA_MAP: Record<string, string> = {
  // Common Abbreviations & Mappings
  "amox": "amoxicillin",
  "amoxi": "amoxicillin",
  "pct": "paracetamol",
  "pc": "paracetamol",
  "antalgin": "metampiron",
  "asme": "asam mefenamat",
  "asamef": "asam mefenamat",
  "mefenamic": "asam mefenamat",
  "mefenamat": "asam mefenamat",
  "paracet": "paracetamol",
  "ctm": "chlorpheniramine",
  "chlorphen": "chlorpheniramine",
  "gg": "glyceryl guaiacolate",
  "glyceryl": "glyceryl guaiacolate",
  "guaia": "glyceryl guaiacolate",
  "isdn": "isosorbide dinitrate",
  "hct": "hydrochlorothiazide",
  "kcl": "kalium klorida",
  "vct": "vitamin c",
  "vitc": "vitamin c",
  "c": "vitamin c",
  "dexa": "dexamethasone",
  "metfor": "metformin",
  "glic": "gliclazide",
  "glim": "glimepiride",
  "simva": "simvastatin",
  "allo": "allopurinol",
  "kalk": "kalsium laktat",
  "thp": "trihexyphenidyl",
  "clop": "clopidogrel",
  "aml": "amlodipine",
  "amlo": "amlodipine",
  "cand": "candesartan",
  "irbe": "irbesartan",
  "vals": "valsartan",
  "bisop": "bisoprolol",
  "spiro": "spironolactone",
  "furo": "furosemide",
  "loper": "loperamide",
  "dompe": "domperidone",
  "ome": "omeprazole",
  "lans": "lansoprazole",
  "pant": "pantoprazole",
  "meto": "metoclopramide",
  "hyos": "hyoscine",
  "scopo": "scopolamine",
  "salbu": "salbutamol",
  "ambro": "ambroxol",
  "cotri": "cotrimoxazole",
  "cipro": "ciprofloxacin",
  "eryth": "erythromycin",
  "tetra": "tetracycline",
  "mp": "methylprednisolone",
  "lp": "lp",

  // Brand to Generic (Extended AI Knowledge)
  "panadol": "paracetamol",
  "sanmol": "paracetamol",
  "tempra": "paracetamol",
  "biogesic": "paracetamol",
  "sumagesic": "paracetamol",
  "bodrex": "paracetamol",
  "ponstan": "asam mefenamat",
  "mefinal": "asam mefenamat",
  "mefinter": "asam mefenamat",
  "amoxil": "amoxicillin",
  "amoxisan": "amoxicillin",
  "kalmoxillin": "amoxicillin",
  "opimox": "amoxicillin",
  "voltaren": "diclofenac",
  "cataflam": "diclofenac",
  "laflanac": "diclofenac",
  "lipitor": "atorvastatin",
  "truvaz": "atorvastatin",
  "cholastin": "atorvastatin",
  "crestor": "rosuvastatin",
  "glucophage": "metformin",
  "gludepatic": "metformin",
  "neurobion": "vitamin b",
  "becom": "becom-c",
  "enervon": "multivitamin",
  "imboost": "echinacea",
  "interhistin": "mebhydrolin",
  "incidal": "cetirizine",
  "lerzin": "cetirizine",
  "ryvel": "cetirizine",
  "histrine": "cetirizine",
  "mucera": "ambroxol",
  "mucopect": "ambroxol",
  "ambril": "ambroxol",
  "v-bloc": "carvedilol",
  "micardis": "telmisartan",
  "blopress": "candesartan",
  "herbeser": "diltiazem",
  "lapraz": "lansoprazole",
  "prosogan": "lansoprazole",
  "nexium": "esomeprazole",
  "pumpitor": "omeprazole",
  "omeprol": "omeprazole",
  "inpepsa": "sucralfate",
  "sucralfat": "sucralfate",
  "ulsafat": "sucralfate",
  "fg": "fradiomycin gramicidin",
  "super tetra": "tetracycline",

  // Form variations
  "tab": "tablet",
  "tabl": "tablet",
  "tabs": "tablet",
  "cap": "capsule",
  "caps": "capsule",
  "kaps": "capsule",
  "kapsul": "capsule",
  "syr": "syrup",
  "sirup": "syrup",
  "susp": "suspensi",
  "cr": "cream",
  "crm": "cream",
  "krim": "cream",
  "ed": "eye drop",
  "eo": "eye ointment",
  "puyer": "pulvis",
  "supp": "suppositoria"
};

const normalizeToken = (t: string) => {
  // 1. Direct Mapping
  let normalized = PHARMA_MAP[t] || t;

  // 2. Suffix Normalization (Indonesian to International spelling)
  if (normalized.length > 4) {
    if (normalized.endsWith("id") && !normalized.endsWith("pird") && !normalized.endsWith("acid")) {
      normalized = normalized + "e";
    }
  }
  return normalized;
};

const levenshtein = (a: string, b: string): number => {
  const tmp = [];
  for (let i = 0; i <= a.length; i++) tmp[i] = [i];
  for (let j = 0; j <= b.length; j++) tmp[0][j] = j;
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      tmp[i][j] = Math.min(
        tmp[i - 1][j] + 1,
        tmp[i][j - 1] + 1,
        tmp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
      );
    }
  }
  return tmp[a.length][b.length];
};

const tokenize = (s: string) => s.toLowerCase()
  .replace(/(\d+)([a-z]+)/gi, "$1 $2")
  .replace(/([a-z]+)(\d+)/gi, "$1 $2")
  .replace(/(\d+)[.,](\d+)/g, "$1_$2") // Preserve decimals
  .replace(/(\d+)\s*\/\s*(\d+)/g, "$1_$2") // Preserve fractions in dosages (e.g. 1/2)
  .split(/[^a-z0-9_]+/)
  .map(t => t.replace("_", "."))
  .filter(t => t.length > 0);

const charSimilarity = (s1: string, s2: string): number => {
  if (s1 === s2) return 1.0;
  if (s1.length < 2 || s2.length < 2) return s1 === s2 ? 1.0 : 0;

  const getBigrams = (s: string) => {
    const bigrams = new Set();
    for (let i = 0; i < s.length - 1; i++) bigrams.add(s.substring(i, i + 2));
    return bigrams;
  };

  const b1 = getBigrams(s1);
  const b2 = getBigrams(s2);
  let intersect = 0;
  b1.forEach(bg => { if (b2.has(bg)) intersect++; });
  return (2.0 * intersect) / (b1.size + b2.size);
};

const preprocessText = (s: string): string => {
  if (!s) return "";
  let processed = s.toLowerCase();

  // 1. Consider and standardize dosage variations (e.g., '500mg' -> '500 mg', '500mcg' -> '500 mcg')
  // Match digits (decimals, fractions, integers) followed by common units and place a space in between
  processed = processed
    .replace(/(\d+(?:[.,/]\d+)?)\s*(mg|g|ml|mcg|iu|gr|ug|tablet|cap|kapsul|amp|vial|pcs|strip|box|dus|btl|botol|sachet|sch|puyer|supp)\b/gi, "$1 $2")
    .replace(/(\d+)\s*x\s*/gi, "$1 x ");

  // 2. Leverage PHARMA_MAP for abbreviations before spelling similarity is calculated.
  // Split by word/non-word boundaries, translate known abbreviations and brands to generics, and rebuild.
  const tokens = processed.split(/([^a-z0-9_]+)/i);
  const mappedTokens = tokens.map(token => {
    const lowerToken = token.toLowerCase();
    if (/^[a-z]+$/i.test(lowerToken) && PHARMA_MAP[lowerToken]) {
      return PHARMA_MAP[lowerToken];
    }
    return token;
  });

  return mappedTokens.join("").replace(/\s+/g, " ").trim();
};

export default function App() {
  const [db, setDb] = useState<DbItem[]>([]);
  const [apotekName, setApotekName] = useState("");
  const [spNumber, setSpNumber] = useState<number>(21);
  const [pastedOrder, setPastedOrder] = useState("");
  const [items, setItems] = useState<OrderItem[]>([]);
  const [outputText, setOutputText] = useState("");
  const [isCopied, setIsCopied] = useState(false);
  const [lastSaved, setLastSaved] = useState<Date | null>(null);
  const [isSaving, setIsSaving] = useState(false);
  const [isAiProcessing, setIsAiProcessing] = useState(false);
  const [processingProgress, setProcessingProgress] = useState(0);
  const [aiError, setAiError] = useState<string | null>(null);
  const [geminiApiKey, setGeminiApiKey] = useState("");
  const [showApiKey, setShowApiKey] = useState(false);
  const [matchingMode, setMatchingMode] = useState<"ai" | "offline">("ai");
  const [learnedMatches, setLearnedMatches] = useState<Record<string, string>>({});
  const [activeTab, setActiveTab] = useState<"order" | "statistik">("order");
  const [spStats, setSpStats] = useState<SpStatRecord[]>([]);
  const [spStatsSearch, setSpStatsSearch] = useState("");
  const [expandedSpId, setExpandedSpId] = useState<string | null>(null);
  const [lastGeneratedStatId, setLastGeneratedStatId] = useState<string | null>(null);
  const [showAllRankings, setShowAllRankings] = useState(false);
  const [toast, setToast] = useState<{ message: string; type: "success" | "error" | "info" } | null>(null);
  const toastTimeoutRef = useRef<NodeJS.Timeout | null>(null);

  const showToast = useCallback((message: string, type: "success" | "error" | "info" = "info") => {
    if (toastTimeoutRef.current) {
      clearTimeout(toastTimeoutRef.current);
    }
    setToast({ message, type });
    toastTimeoutRef.current = setTimeout(() => {
      setToast(null);
    }, 4000);
  }, []);

  const parseOrderLine = useCallback((text: string): { qty: string; unit: string; name: string } => {
    const rawText = text.trim();
    const UNITS = "tablet|kapsul|sachet|lusin|botol|ampul|kotak|strip|vial|caps|unit|pack|flks|tube|pck|sch|fls|tub|btl|lsn|pcs|box|tab|cap|bx|tb";
    const QTY_PATTERN = "(\\d+(?:\\s*[+]\\s*\\d+)*(?:[.,/]\\d+)?)";
    const DOSAGE_LOOKAHEAD = "(?!\\s*(?:mg|g|ml|mcg|gr|ug|%|iu|pct)\\b)";

    let name = rawText;
    let qty = "1";
    let unit = "";

    const startRegex = new RegExp(`^${QTY_PATTERN}${DOSAGE_LOOKAHEAD}\\s*(${UNITS})?\\b\\s*(.*)$`, "i");
    const startMatch = rawText.match(startRegex);

    if (startMatch) {
      qty = startMatch[1].trim();
      unit = startMatch[2] || "";
      name = startMatch[3].trim();
    } else {
      const endRegex = new RegExp(`^(.*?)\\s+${QTY_PATTERN}${DOSAGE_LOOKAHEAD}\\s*(${UNITS})?\\b$`, "i");
      const endMatch = rawText.match(endRegex);
      if (endMatch) {
        name = endMatch[1].trim();
        qty = endMatch[2].trim();
        unit = endMatch[3] || "";
      }
    }

    name = name.replace(/^\s*[x*]\s*/i, "").replace(/\s*[x*]\s*$/i, "").trim();
    return { qty, unit, name };
  }, []);

  // Pre-compiled maps for learned matches to enable O(1) matching speed
  const learnedLookup = useMemo(() => {
    const rawMap = new Map<string, string>();
    const lowerMap = new Map<string, string>();
    const parsedMap = new Map<string, string>();

    Object.entries(learnedMatches).forEach(([key, val]) => {
      const trimmedKey = key.trim();
      const lowerKey = trimmedKey.toLowerCase();
      const valStr = String(val);
      rawMap.set(key, valStr);
      lowerMap.set(lowerKey, valStr);

      // Extract and cache the parsed name
      const parsed = parseOrderLine(key);
      const parsedKeyName = parsed.name.trim().toLowerCase();
      parsedMap.set(parsedKeyName, valStr);
    });

    return { rawMap, lowerMap, parsedMap };
  }, [learnedMatches, parseOrderLine]);

  // A fast cache for queries resolved to a learned match name during a match session
  const resolvedLearnedCache = useMemo(() => {
    return new Map<string, string | null>();
  }, [learnedMatches]);

  const getLearnedMatchName = useCallback((text: string): string | null => {
    if (!text) return null;
    if (resolvedLearnedCache.has(text)) {
      return resolvedLearnedCache.get(text) ?? null;
    }

    let result: string | null = null;
    
    if (learnedLookup.rawMap.has(text)) {
      result = learnedLookup.rawMap.get(text) || null;
    } else {
      const lowerText = text.trim().toLowerCase();
      if (learnedLookup.lowerMap.has(lowerText)) {
        result = learnedLookup.lowerMap.get(lowerText) || null;
      } else {
        const parsedTextName = parseOrderLine(text).name.trim().toLowerCase();
        if (learnedLookup.parsedMap.has(parsedTextName)) {
          result = learnedLookup.parsedMap.get(parsedTextName) || null;
        } else if (learnedLookup.parsedMap.has(lowerText)) {
          result = learnedLookup.parsedMap.get(lowerText) || null;
        }
      }
    }

    resolvedLearnedCache.set(text, result);
    return result;
  }, [learnedLookup, parseOrderLine, resolvedLearnedCache]);

  const isLearnedMatch = useCallback((text: string, matchedName: string): boolean => {
    return getLearnedMatchName(text) === matchedName;
  }, [getLearnedMatchName]);

  // Fast O(1) lookup map of database items by lowercase name
  const dbByNameMap = useMemo(() => {
    const map = new Map<string, DbItem>();
    db.forEach(item => {
      if (item.nama) {
        map.set(item.nama.toLowerCase().trim(), item);
      }
    });
    return map;
  }, [db]);

  // Intelligent Term Weighting (TF-IDF Lite)
  // Calculates how "unique" a word is across your database
  const termFreqMap = useMemo(() => {
    const map = new Map<string, number>();
    if (db.length === 0) return map;
    
    db.forEach(item => {
      const tokens = new Set(tokenize(item.nama).map(normalizeToken));
      tokens.forEach(t => {
        map.set(t, (map.get(t) || 0) + 1);
      });
    });
    return map;
  }, [db]);

  const calculateMatchScore = useCallback((query: string, item: DbItem): number => {
    // 0. Learned Memory (Top Priority)
    if (isLearnedMatch(query, item.nama)) return 10000;

    const queryLower = preprocessText(query);
    const itemLower = preprocessText(item.nama);
    
    // Normalize for similarity check
    const qNorm = queryLower.replace(/[^a-z0-9]/g, "");
    const iNorm = itemLower.replace(/[^a-z0-9]/g, "");

    // 1. Character similarity (Dice's Coefficient)
    const baseSim = charSimilarity(qNorm, iNorm);
    let score = baseSim * 1200; // Boost base similarity importance

    // Raw token match bonus (to prioritize original brand names if multiple map to the same generic brand)
    const rawQueryTokens = tokenize(query.toLowerCase()).filter(t => !NOISE_WORDS.has(t));
    const rawItemTokens = tokenize(item.nama.toLowerCase()).filter(t => !NOISE_WORDS.has(t));
    
    let rawMatchBonus = 0;
    const matchedItemIndices = new Set<number>();
    
    for (const qT of rawQueryTokens) {
      let bestBonusForToken = 0;
      let matchedIdx = -1;
      
      for (let i = 0; i < rawItemTokens.length; i++) {
        if (matchedItemIndices.has(i)) continue;
        const itT = rawItemTokens[i];
        
        let tokenBonus = 0;
        if (qT === itT) {
          tokenBonus = 800;
        } else if (qT.startsWith(itT) || itT.startsWith(qT)) {
          tokenBonus = 400;
        } else if (qT.length > 3 && itT.length > 3 && charSimilarity(qT, itT) > 0.7) {
          tokenBonus = 300;
        }
        
        if (tokenBonus > bestBonusForToken) {
          bestBonusForToken = tokenBonus;
          matchedIdx = i;
        }
      }
      
      if (matchedIdx !== -1) {
        rawMatchBonus += bestBonusForToken;
        matchedItemIndices.add(matchedIdx);
      }
    }
    score += rawMatchBonus;

    // Tokens for deeper analysis
    const queryTokensRaw = tokenize(queryLower);
    const itemTokensRaw = tokenize(itemLower);
    const itemTokens = itemTokensRaw.map(normalizeToken);
    
    const forms = ["syrup", "tablet", "capsule", "suspensi", "cream", "gel", "salep", "pulvis", "infus", "injeksi", "drop", "supp", "amp", "vial", "suppos", "sirup", "kaplet", "kapsul"];
    
    const dosageQuery = queryTokensRaw.filter(t => /^\d+\.?\d*$/.test(t));
    const queryAlpha = queryTokensRaw.map(normalizeToken).filter(t => !/^\d+\.?\d*$/.test(t) && !NOISE_WORDS.has(t));
    const queryForms = queryAlpha.filter(t => forms.includes(t));
    const coreQuery = queryAlpha.filter(t => !forms.includes(t));

    // Weighting function (TF-IDF Lite)
    const getWeight = (token: string) => {
      const freq = termFreqMap.get(token) || 1;
      // Much higher importance for rare words/brands
      return Math.max(20, 600 - (Math.log2(freq) * 70));
    };

    // 2. Intelligent Core Word Matching (Fuzzy per Token)
    let matchedCoreCount = 0;
    for (const qT of coreQuery) {
      const weight = getWeight(qT);
      let bestTokenMatch = 0;
      
      for (let i = 0; i < itemTokens.length; i++) {
        const itT = itemTokens[i];
        let currentMatch = 0;
        
        if (itT === qT) {
          currentMatch = weight * (i === 0 ? 1.8 : 1.2);
        } else if (itT.startsWith(qT) || qT.startsWith(itT)) {
          currentMatch = weight * 0.7;
        } else if (itT.length > 3 && qT.length > 3 && charSimilarity(itT, qT) > 0.7) {
          currentMatch = weight * 0.5;
        }
        
        if (currentMatch > bestTokenMatch) bestTokenMatch = currentMatch;
      }
      
      if (bestTokenMatch > 0) {
        score += bestTokenMatch;
        matchedCoreCount++;
      } else {
        score -= (weight * 0.5); // Penalty for missing core items
      }
    }

    // Comprehensive Coverage Bonus
    if (matchedCoreCount === coreQuery.length && coreQuery.length > 0) {
      score += 500;
    }

    // 3. Sequential Advantage
    if (itemLower.startsWith(queryLower.substring(0, 5))) {
      score += 300;
    }

    // 4. Strong Constraint: Dosage (Strictness like AI)
    if (dosageQuery.length > 0) {
      const itemDosages = itemTokensRaw.filter(t => /^\d+\.?\d*$/.test(t));
      let dosageMatch = false;
      for (const qD of dosageQuery) {
        if (itemDosages.includes(qD)) {
          score += 600;
          dosageMatch = true;
        }
      }
      if (!dosageMatch && itemDosages.length > 0) {
        score -= 800; // Heavily penalize wrong dosage
      }
    }

    // 5. Strong Constraint: Form (Category/Sediaan)
    if (queryForms.length > 0) {
      const formMatch = queryForms.some(f => itemTokens.includes(f));
      if (formMatch) {
         score += 400;
      } else {
         const itemForms = itemTokens.filter(t => forms.includes(t));
         if (itemForms.length > 0) score -= 1000; // Heavily penalize wrong form
      }
    }

    return score;
  }, [isLearnedMatch, termFreqMap]);


  // Persistence: Load session from local storage on mount
  useEffect(() => {
    const savedName = localStorage.getItem("apotek_name");
    const savedOrder = localStorage.getItem("pasted_order");
    const savedItems = localStorage.getItem("order_items");
    const savedDb = localStorage.getItem("apotek_db");
    const savedApiKey = localStorage.getItem("gemini_api_key");
    const savedMode = localStorage.getItem("matching_mode");
    const savedLearned = localStorage.getItem("learned_matches");
    const savedSpNumber = localStorage.getItem("sp_number");
    const savedSpStats = localStorage.getItem("sp_statistics");

    if (savedName) setApotekName(savedName);
    if (savedSpNumber) setSpNumber(parseInt(savedSpNumber, 10));
    if (savedOrder) setPastedOrder(savedOrder);
    if (savedApiKey) setGeminiApiKey(savedApiKey);
    if (savedMode === "ai" || savedMode === "offline") setMatchingMode(savedMode);
    if (savedLearned) {
      try {
        setLearnedMatches(JSON.parse(savedLearned));
      } catch (e) {
        console.error("Failed to load learned matches", e);
      }
    }
    if (savedSpStats) {
      try {
        const parsedStats = JSON.parse(savedSpStats);
        if (Array.isArray(parsedStats)) {
          setSpStats(parsedStats);
        }
      } catch (e) {
        console.error("Failed to load SP statistics", e);
      }
    }
    if (savedItems) {
      try {
        setItems(JSON.parse(savedItems));
      } catch (e) {
        console.error("Failed to load order items", e);
      }
    }
    if (savedDb) {
      try {
        setDb(JSON.parse(savedDb));
      } catch (e) {
        console.error("Failed to load DB", e);
      }
    }
  }, []);

  // Persistence: Save session to local storage (Debounced)
  useEffect(() => {
    const save = () => {
      setIsSaving(true);
      localStorage.setItem("apotek_name", apotekName);
      localStorage.setItem("pasted_order", pastedOrder);
      localStorage.setItem("order_items", JSON.stringify(items));
      localStorage.setItem("gemini_api_key", geminiApiKey);
      localStorage.setItem("matching_mode", matchingMode);
      localStorage.setItem("learned_matches", JSON.stringify(learnedMatches));
      localStorage.setItem("sp_number", String(spNumber));
      localStorage.setItem("sp_statistics", JSON.stringify(spStats));
      setLastSaved(new Date());
      
      // Artificial delay for UI feedback
      setTimeout(() => setIsSaving(false), 800);
    };

    const timer = setTimeout(save, 2000); // Save after 2 seconds of inactivity

    return () => clearTimeout(timer);
  }, [apotekName, pastedOrder, items, geminiApiKey, matchingMode, learnedMatches, spNumber, spStats]);

  // Periodic Backup: Every 30 seconds
  useEffect(() => {
    const interval = setInterval(() => {
      localStorage.setItem("apotek_name", apotekName);
      localStorage.setItem("pasted_order", pastedOrder);
      localStorage.setItem("order_items", JSON.stringify(items));
      localStorage.setItem("gemini_api_key", geminiApiKey);
      localStorage.setItem("matching_mode", matchingMode);
      localStorage.setItem("learned_matches", JSON.stringify(learnedMatches));
      localStorage.setItem("sp_number", String(spNumber));
      localStorage.setItem("sp_statistics", JSON.stringify(spStats));
      setLastSaved(new Date());
    }, 30000);

    return () => clearInterval(interval);
  }, [apotekName, pastedOrder, items, geminiApiKey, matchingMode, learnedMatches, spNumber, spStats]);

  // Persistence: Fuse setup
  const fuse = useMemo(() => {
    return new Fuse(db, {
      keys: [
        { name: "nama", weight: 0.9 },
        { name: "kategori", weight: 0.3 },
      ],
      threshold: 0.3, // Pre-calculation for better precision
      distance: 50,
      includeScore: true,
      shouldSort: true,
      minMatchCharLength: 2,
      ignoreLocation: true,
      useExtendedSearch: true
    });
  }, [db]);

  const getCandidates = useCallback((text: string, limit: number = 20) => {
    if (!text || db.length === 0) return [];

    // 1. Primary: Fuse Fuzzy Search
    let fuseResults = fuse.search(text).map(r => r.item);
    
    // 2. Secondary: Deep Heuristic with categories and abbreviations
    const deeperMatches = db
      .filter(it => !fuseResults.some(f => f.nama === it.nama))
      .map(item => ({ item, score: calculateMatchScore(text, item) }))
      .filter(c => c.score >= 300)
      .sort((a, b) => b.score - a.score)
      .slice(0, 30)
      .map(c => c.item);
        
    fuseResults = [...fuseResults, ...deeperMatches];
    
    // Ensure uniqueness by name
    const seen = new Set();
    return fuseResults.filter(it => {
      const isUnique = !seen.has(it.nama);
      seen.add(it.nama);
      return isUnique;
    }).slice(0, limit);
  }, [db, fuse]);

  const handleLocalMatch = (id: string, text: string) => {
    const { qty, unit, name } = parseOrderLine(text);
    const match = autoMatchHeuristic(name);
    if (match) {
      updateItem(id, { matchedItem: match, unit: unit || match.satuan || "", quantity: qty });
      showToast(`Cocok: ${match.nama} (Jumlah: ${qty} ${unit || match.satuan || ""})`, "success");
    } else {
      // If direct heuristic fails, try a slightly deeper search similar to getCandidates
      const candidates = getCandidates(name, 1);
      if (candidates.length > 0) {
        const bestCandidate = candidates[0];
        updateItem(id, { matchedItem: bestCandidate, unit: unit || bestCandidate.satuan || "", quantity: qty });
        showToast(`Cocok fuzzy: ${bestCandidate.nama} (Jumlah: ${qty} ${unit || bestCandidate.satuan || ""})`, "success");
      } else {
        showToast("Tidak ditemukan produk yang cocok untuk: " + name, "error");
      }
    }
  };

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = event.target?.result;
      if (!data) return;

      let items: DbItem[] = [];

      if (file.name.endsWith(".csv")) {
        const text = data as string;
        items = text.split("\n")
          .map(line => {
            const parts = line.split(",");
            return {
              nama: parts[0]?.trim() || "",
              satuan: parts[1]?.trim() || "",
              harga: parts[2]?.trim() || "",
              kategori: parts[3]?.trim() || ""
            };
          })
          .filter(item => item.nama);
      } else {
        const workbook = XLSX.read(data, { type: "binary" });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json<any>(sheet);
 
        items = json.map(row => {
          const keys = Object.keys(row);
          const nameKey = keys.find(k => k.toLowerCase().includes("nama") || k.toLowerCase().includes("item") || k.toLowerCase().includes("produk")) || keys[0];
          const unitKey = keys.find(k => k.toLowerCase().includes("satuan") || k.toLowerCase().includes("unit") || k.toLowerCase().includes("sat")) || keys[1];
          const kategoriKey = keys.find(k => k.toLowerCase().includes("kategori") || k.toLowerCase().includes("kelompok") || k.toLowerCase().includes("golongan") || k.toLowerCase().includes("category"));
          // Prioritize Column C (index 2) as requested for Price, with fallbacks for safety
          const priceKey = keys[2] || keys.find(k => k.toLowerCase().includes("harga") || k.toLowerCase().includes("price") || k.toLowerCase().includes("hpt") || k.toLowerCase().includes("het"));
          
          return {
            nama: String(row[nameKey] || "").trim(),
            satuan: String(row[unitKey] || "").trim(),
            harga: priceKey ? row[priceKey] : "",
            kategori: kategoriKey ? String(row[kategoriKey] || "").trim() : ""
          };
        }).filter(item => item.nama);
      }

      setDb(items);
      localStorage.setItem("apotek_db", JSON.stringify(items));
    };

    if (file.name.endsWith(".csv")) {
      reader.readAsText(file);
    } else {
      reader.readAsBinaryString(file);
    }
  };

  const autoMatchHeuristic = useCallback((text: string): DbItem | null => {
    if (!text || db.length === 0) return null;
    
    const cleanText = text.trim();
    const lowerText = cleanText.toLowerCase();

    // 1. Check learned memory first (absolute priority)
    const learnedName = getLearnedMatchName(cleanText);
    if (learnedName) {
      const match = dbByNameMap.get(learnedName.toLowerCase().trim()) || db.find(it => it.nama === learnedName);
      if (match) return match;
    }

    // 2. Check exact name match in database (O(1) lookup!)
    if (dbByNameMap.has(lowerText)) {
      return dbByNameMap.get(lowerText) || null;
    }

    // 3. Check exact match for parsed name
    const { name: parsedName } = parseOrderLine(cleanText);
    const lowerParsedName = parsedName.toLowerCase().trim();
    if (dbByNameMap.has(lowerParsedName)) {
      return dbByNameMap.get(lowerParsedName) || null;
    }

    // 4. Fuzzy heuristics scoring (fallback when exact match isn't present)
    let bestMatch: DbItem | null = null;
    let maxScore = -Infinity;

    for (const item of db) {
      const score = calculateMatchScore(cleanText, item);
      if (score > maxScore) {
        maxScore = score;
        bestMatch = item;
      }
    }

    // Match threshold set to 300 (representing 30% of the base 1000-point scale)
    return (maxScore >= 300) ? bestMatch : null;
  }, [db, calculateMatchScore, getLearnedMatchName, dbByNameMap, parseOrderLine]);

  const runOfflineMatching = async (lines: string[]) => {
    setProcessingProgress(0);
    const fallbackItems: OrderItem[] = [];
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      const text = line.trim();
      const { qty, unit, name } = parseOrderLine(text);
      const matchHeuristic = autoMatchHeuristic(name);

      fallbackItems.push({
        id: Math.random().toString(36).substr(2, 9),
        originalText: text,
        matchedItem: matchHeuristic,
        quantity: qty,
        unit: unit || matchHeuristic?.satuan || ""
      });

      const progress = Math.round(((i + 1) / lines.length) * 100);
      setProcessingProgress(progress);
      
      // Yield to show smooth UI/progress bar increments, but only every 25 items to run at maximum native speed
      if (i % 25 === 0) {
        await new Promise(resolve => setTimeout(resolve, 0));
      }
    }
    setItems(fallbackItems);
  };

  const processOrder = async () => {
    if (!pastedOrder.trim()) return;
    setIsAiProcessing(true);
    setAiError(null);
    setProcessingProgress(0);

    const lines = pastedOrder.split("\n").filter(l => l.trim());
    
    // Explicit selection of heuristic matching if mode is offline
    if (matchingMode === "offline") {
      await runOfflineMatching(lines);
      setIsAiProcessing(false);
      return;
    }

    let progressInterval: NodeJS.Timeout | null = null;

    try {
      // Simulate AI progress smoothly
      progressInterval = setInterval(() => {
        setProcessingProgress(prev => {
          if (prev >= 95) {
            if (progressInterval) clearInterval(progressInterval);
            return 95;
          }
          const increment = prev < 40 ? 10 : prev < 70 ? 5 : prev < 90 ? 2 : 1;
          return Math.min(95, prev + increment);
        });
      }, 150);

      // Send a representative subset of the database to save on tokens
      // But for small databases (e.g. < 1000), we can send just the names and IDs
      const databaseSubset = db.map(item => ({ nama: item.nama, satuan: item.satuan }));

      const response = await fetch("/api/ai/match", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ 
          orderLines: lines, 
          databaseSubset,
          apiKey: geminiApiKey.trim() || undefined
        }),
      });

      if (!response.ok) {
        const errorData = await response.json();
        throw new Error(errorData.error || "AI processing failed");
      }

      const aiResults = await response.json();

      if (progressInterval) {
        clearInterval(progressInterval);
        progressInterval = null;
      }
      setProcessingProgress(100);
      await new Promise(resolve => setTimeout(resolve, 200));

      const learningBatch: Record<string, string> = {};
      const newItems: OrderItem[] = aiResults.map((res: any) => {
        const matchedItem = db.find(it => it.nama === res.matchedItemName) || null;
        if (matchedItem && res.originalLine) {
          learningBatch[res.originalLine] = matchedItem.nama;
        }
        return {
          id: Math.random().toString(36).substr(2, 9),
          originalText: res.originalLine,
          matchedItem,
          quantity: res.quantity,
          unit: res.unit || matchedItem?.satuan || ""
        };
      });

      if (Object.keys(learningBatch).length > 0) {
        setLearnedMatches(prev => ({ ...prev, ...learningBatch }));
      }
      setItems(newItems);
    } catch (err: any) {
      if (progressInterval) {
        clearInterval(progressInterval);
      }
      console.error("AI Matching Error:", err);
      setAiError(err.message);
      await runOfflineMatching(lines);
    } finally {
      setIsAiProcessing(false);
    }
  };

  const generateOutput = () => {
    const titleCasedApotek = toTitleCase(apotekName);
    const formattedSp = getFormattedSpNumber(spNumber);
    let text = `${titleCasedApotek}\nNomor SP : ${formattedSp}\n\n`;

    const unitBreakdown: Record<string, number> = {};
    const categoryBreakdown: Record<string, number> = {};
    const itemSnapshots: SpItemSnapshot[] = [];
    let matchedCount = 0;
    let totalQty = 0;
    let estimatedTotal = 0;
    let pricedItemsCount = 0;

    items.forEach((item) => {
      const rawName = item.matchedItem?.nama || item.originalText;
      const name = toTitleCase(stripParentheses(rawName));
      const qtyStr = item.quantity ? String(item.quantity).trim() : "";
      const unitStr = item.unit ? toTitleCase(stripParentheses(String(item.unit).trim())) : "";
      const prefix = [qtyStr, unitStr].filter(Boolean).join(" ");
      text += `${prefix ? prefix + " => " : ""}${name}\n`;

      const isMatched = Boolean(item.matchedItem);
      if (isMatched) matchedCount++;

      const numericQty = parseNumericQty(qtyStr || "1");
      totalQty += numericQty;

      const unitKey = unitStr || "Lainnya";
      unitBreakdown[unitKey] = (unitBreakdown[unitKey] || 0) + numericQty;

      const kategori = item.matchedItem?.kategori?.trim();
      if (kategori) {
        const cleanKategori = toTitleCase(kategori);
        categoryBreakdown[cleanKategori] = (categoryBreakdown[cleanKategori] || 0) + 1;
      }

      const unitPrice = parseNumericPrice(item.matchedItem?.harga);
      const subtotal = unitPrice > 0 ? unitPrice * numericQty : 0;
      if (unitPrice > 0) {
        pricedItemsCount++;
        estimatedTotal += subtotal;
      }

      itemSnapshots.push({
        name,
        originalText: item.originalText,
        quantity: qtyStr || "1",
        numericQty,
        unit: unitStr || "-",
        matched: isMatched,
        kategori: kategori ? toTitleCase(kategori) : undefined,
        harga: unitPrice > 0 ? unitPrice : undefined,
        subtotal: subtotal > 0 ? subtotal : undefined,
      });
    });

    const totalItems = items.length;
    const unmatchedCount = totalItems - matchedCount;
    const matchRate = totalItems > 0 ? Math.round((matchedCount / totalItems) * 100) : 0;
    const newStatId = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;

    const newStatRecord: SpStatRecord = {
      id: newStatId,
      spNumber,
      formattedSp,
      apotekName: titleCasedApotek || "Tanpa Nama Apotek",
      generatedAt: new Date().toISOString(),
      matchingMode,
      totalItems,
      matchedCount,
      unmatchedCount,
      matchRate,
      totalQty,
      unitBreakdown,
      categoryBreakdown,
      estimatedTotal,
      pricedItemsCount,
      outputText: text,
      items: itemSnapshots,
    };

    setOutputText(text);
    setLastGeneratedStatId(newStatId);
    setExpandedSpId(newStatId);
    setSpStats((prev) => {
      const updated = [newStatRecord, ...prev];
      localStorage.setItem("sp_statistics", JSON.stringify(updated));
      return updated;
    });

    // Auto-increment SP number automatically for the next generation
    setSpNumber(prev => {
      const nextNum = prev + 1;
      localStorage.setItem("sp_number", String(nextNum));
      return nextNum;
    });

    showToast(`Berhasil generate hasil akhir, SP ${formattedSp}!`, "success");
  };

  const currentSpStat = useMemo(() => {
    if (!lastGeneratedStatId) return null;
    return spStats.find((s) => s.id === lastGeneratedStatId) || null;
  }, [spStats, lastGeneratedStatId]);

  const filteredSpStats = useMemo(() => {
    const q = spStatsSearch.trim().toLowerCase();
    if (!q) return spStats;
    return spStats.filter(
      (s) =>
        s.formattedSp.toLowerCase().includes(q) ||
        s.apotekName.toLowerCase().includes(q) ||
        s.items.some((it) => it.name.toLowerCase().includes(q))
    );
  }, [spStats, spStatsSearch]);

  const aggregateSpStats = useMemo(() => {
    const totalSp = spStats.length;
    const totalItems = spStats.reduce((sum, s) => sum + s.totalItems, 0);
    const totalMatched = spStats.reduce((sum, s) => sum + s.matchedCount, 0);
    const totalQty = spStats.reduce((sum, s) => sum + s.totalQty, 0);
    const totalEstimated = spStats.reduce((sum, s) => sum + s.estimatedTotal, 0);
    const avgMatchRate =
      totalItems > 0 ? Math.round((totalMatched / totalItems) * 100) : 0;

    const unitTotals: Record<string, number> = {};
    spStats.forEach((s) => {
      Object.entries(s.unitBreakdown).forEach(([unit, qty]) => {
        unitTotals[unit] = (unitTotals[unit] || 0) + Number(qty);
      });
    });

    const topUnits = Object.entries(unitTotals)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 3);

    return {
      totalSp,
      totalItems,
      totalMatched,
      totalQty,
      totalEstimated,
      avgMatchRate,
      topUnits,
    };
  }, [spStats]);

  const itemRankings = useMemo(() => {
    const map = new Map<
      string,
      {
        key: string;
        name: string;
        totalQty: number;
        spIds: Set<string>;
        occurrences: number;
        units: Record<string, number>;
        totalEstimated: number;
        matched: boolean;
      }
    >();

    spStats.forEach((stat) => {
      stat.items.forEach((it) => {
        const cleanName = (it.name || it.originalText || "").trim();
        if (!cleanName) return;
        const key = cleanName.toLowerCase();
        const qty = Number(it.numericQty) || 0;
        const unitLabel = (it.unit || "Unit").trim() || "Unit";

        let entry = map.get(key);
        if (!entry) {
          entry = {
            key,
            name: cleanName,
            totalQty: 0,
            spIds: new Set<string>(),
            occurrences: 0,
            units: {},
            totalEstimated: 0,
            matched: it.matched,
          };
          map.set(key, entry);
        }

        entry.totalQty += qty;
        entry.spIds.add(stat.id);
        entry.occurrences += 1;
        entry.units[unitLabel] = (entry.units[unitLabel] || 0) + qty;
        entry.totalEstimated += Number(it.subtotal) || 0;
        if (it.matched) entry.matched = true;
      });
    });

    const rows = Array.from(map.values()).map((entry) => {
      const unitSummary = Object.entries(entry.units)
        .sort((a, b) => Number(b[1]) - Number(a[1]))
        .map(([u, q]) => `${formatQtyValue(Number(q))} ${u}`)
        .join(" · ");

      const spCount = entry.spIds.size;
      const spShare = spStats.length > 0 ? Math.round((spCount / spStats.length) * 100) : 0;

      return {
        key: entry.key,
        name: entry.name,
        totalQty: entry.totalQty,
        spCount,
        occurrences: entry.occurrences,
        spShare,
        unitSummary,
        totalEstimated: entry.totalEstimated,
        matched: entry.matched,
      };
    });

    const byQty = [...rows].sort(
      (a, b) => b.totalQty - a.totalQty || b.spCount - a.spCount || a.name.localeCompare(b.name)
    );

    const byFreq = [...rows].sort(
      (a, b) => b.spCount - a.spCount || b.totalQty - a.totalQty || a.name.localeCompare(b.name)
    );

    return {
      totalUniqueItems: rows.length,
      byQty,
      byFreq,
    };
  }, [spStats]);

  const deleteSpStat = (id: string) => {
    setSpStats((prev) => {
      const updated = prev.filter((s) => s.id !== id);
      localStorage.setItem("sp_statistics", JSON.stringify(updated));
      return updated;
    });
    if (expandedSpId === id) setExpandedSpId(null);
    if (lastGeneratedStatId === id) setLastGeneratedStatId(null);
    showToast("Data statistik SP dihapus", "info");
  };

  const clearAllSpStats = () => {
    if (confirm("Hapus seluruh riwayat statistik SP?")) {
      setSpStats([]);
      setExpandedSpId(null);
      setLastGeneratedStatId(null);
      localStorage.removeItem("sp_statistics");
      showToast("Seluruh statistik SP telah direset", "info");
    }
  };

  const exportSpStatsToExcel = () => {
    if (spStats.length === 0) return;

    const summaryRows = spStats.map((s) => ({
      "Nomor SP": s.formattedSp,
      "Apotek / Client": s.apotekName,
      "Waktu Generate": new Date(s.generatedAt).toLocaleString("id-ID"),
      "Mode Matching": s.matchingMode === "ai" ? "AI Online" : "Sistem Offline",
      "Total Jenis Item": s.totalItems,
      "Cocok DB": s.matchedCount,
      "Manual / Teks Asli": s.unmatchedCount,
      "Akurasi DB (%)": s.matchRate,
      "Total Kuantitas": s.totalQty,
      "Rincian Satuan": Object.entries(s.unitBreakdown)
        .map(([u, q]) => `${formatQtyValue(Number(q))} ${u}`)
        .join(", "),
      "Estimasi Nilai (Rp)": s.pricedItemsCount > 0 ? Math.round(s.estimatedTotal) : 0,
    }));

    const detailRows: Record<string, any>[] = [];
    spStats.forEach((s) => {
      s.items.forEach((it, idx) => {
        detailRows.push({
          "Nomor SP": s.formattedSp,
          "Apotek / Client": s.apotekName,
          "No": idx + 1,
          "Nama Produk Akhir": it.name,
          "Order Asli": it.originalText,
          "Qty": it.quantity,
          "Qty Numerik": it.numericQty,
          "Satuan": it.unit,
          "Sumber": it.matched ? "Database" : "Teks Asli",
          "Kategori": it.kategori || "-",
          "Harga Satuan (Rp)": it.harga ? Math.round(it.harga) : 0,
          "Subtotal (Rp)": it.subtotal ? Math.round(it.subtotal) : 0,
        });
      });
    });

    const rankingRows = itemRankings.byQty.map((item, idx) => ({
      "Rank Kuantitas": idx + 1,
      "Nama Produk": item.name,
      "Total Kuantitas": item.totalQty,
      "Rincian Satuan": item.unitSummary || "-",
      "Frekuensi (Jumlah SP)": item.spCount,
      "Persentase SP (%)": item.spShare,
      "Estimasi Nilai (Rp)": item.totalEstimated > 0 ? Math.round(item.totalEstimated) : 0,
    }));

    const wb = XLSX.utils.book_new();
    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
    const wsDetail = XLSX.utils.json_to_sheet(detailRows);
    const wsRanking = XLSX.utils.json_to_sheet(rankingRows);
    XLSX.utils.book_append_sheet(wb, wsSummary, "Ringkasan SP");
    XLSX.utils.book_append_sheet(wb, wsDetail, "Detail Item SP");
    XLSX.utils.book_append_sheet(wb, wsRanking, "Ranking Item");
    const dateStamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Statistik_SP_${dateStamp}.xlsx`);
    showToast("Laporan statistik SP berhasil diunduh!", "success");
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(outputText);
    setIsCopied(true);
    showToast("Hasil order telah disalin ke clipboard!", "success");
    setTimeout(() => setIsCopied(false), 2000);
  };

  const updateItem = (id: string, updates: Partial<OrderItem>) => {
    setItems(prev => {
      const updated = prev.map(item => item.id === id ? { ...item, ...updates } : item);
      
      // Learning: If a matchedItem was manually updated or cleared, update the association
      if (updates.hasOwnProperty("matchedItem")) {
        const item = prev.find(it => it.id === id);
        if (item && item.originalText) {
          setLearnedMatches(curr => {
            const nextMatches = { ...curr };
            if (updates.matchedItem) {
              nextMatches[item.originalText] = updates.matchedItem.nama;
            } else {
              delete nextMatches[item.originalText];
            }
            return nextMatches;
          });
        }
      }
      
      return updated;
    });
  };

  const removeItem = (id: string) => {
    setItems(prev => prev.filter(item => item.id !== id));
  };

  return (
    <div className="min-h-screen bg-slate-50/50 pb-20">
      {/* Header */}
      <header className="bg-white border-b sticky top-0 z-40 bg-opacity-90 backdrop-blur-md px-4 sm:px-6">
        <div className="max-w-6xl mx-auto h-16 flex items-center justify-between gap-4 sm:gap-8">
          <div className="flex items-center gap-3 shrink-0">
            <div className="w-10 h-10 bg-brand rounded-xl flex items-center justify-center text-white shadow-lg shadow-brand/20">
              <FileSpreadsheet size={22} />
            </div>
            <div>
              <h1 className="text-xs font-bold tracking-tight text-slate-900 leading-none whitespace-nowrap">Order Apotek Pro</h1>
              <div className="hidden sm:flex items-center gap-2 mt-1">
                <p className="text-[8px] text-slate-400 font-bold uppercase tracking-wider">Ultimate Control Panel</p>
                {lastSaved && (
                  <span className="flex items-center gap-1 text-[7px] text-emerald-500 font-bold uppercase tracking-tighter">
                    <span className={cn("w-1 h-1 rounded-full bg-emerald-500", isSaving && "animate-ping")} />
                    {isSaving ? "Saving..." : `Saved ${lastSaved.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`}
                  </span>
                )}
              </div>
            </div>
          </div>

          {/* Primary Tab Navigation */}
          <nav aria-label="Navigasi utama" className="flex items-center h-full gap-4 sm:gap-6">
            <button
              type="button"
              onClick={() => {
                setActiveTab("order");
                window.scrollTo({ top: 0 });
              }}
              className={cn(
                "h-full inline-flex items-center gap-2 px-1 border-b-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0",
                activeTab === "order"
                  ? "border-brand text-slate-900"
                  : "border-transparent text-slate-500 hover:text-slate-900"
              )}
            >
              <Clipboard size={14} className={cn(activeTab === "order" ? "text-brand" : "text-slate-400")} />
              <span>Proses Order</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setActiveTab("statistik");
                window.scrollTo({ top: 0 });
              }}
              className={cn(
                "h-full inline-flex items-center gap-2 px-1 border-b-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0",
                activeTab === "statistik"
                  ? "border-brand text-slate-900"
                  : "border-transparent text-slate-500 hover:text-slate-900"
              )}
            >
              <BarChart3 size={14} className={cn(activeTab === "statistik" ? "text-brand" : "text-slate-400")} />
              <span>Statistik SP</span>
              {spStats.length > 0 && (
                <span className="font-mono tabular-nums text-[11px] text-slate-400">
                  ({spStats.length})
                </span>
              )}
            </button>
          </nav>

          <div className="hidden md:flex items-center gap-2 text-slate-500 text-xs font-medium tabular-nums shrink-0 whitespace-nowrap">
            <Database size={13} className="text-brand" />
            <span>{db.length} Master Items</span>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 sm:px-6 py-6 sm:py-8">
        {activeTab === "order" ? (
          <div className="space-y-6">

        {/* Top Cards */}
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="lg:col-span-1 space-y-6">
            {/* Database Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-[10px]">
                  <Database size={14} className="text-brand" />
                  <span>Database Master</span>
                </div>
                {db.length > 0 && (
                  <button 
                    onClick={() => {if(confirm("Hapus database?")) {setDb([]); localStorage.removeItem("apotek_db");}}}
                    className="text-slate-300 hover:text-red-500 transition-colors"
                  >
                    <Trash2 size={14} />
                  </button>
                )}
              </div>
              
              <label className="flex flex-col items-center justify-center w-full h-20 border-2 border-dashed border-slate-100 rounded-xl cursor-pointer hover:border-brand hover:bg-slate-50 transition-all group relative overflow-hidden">
                <div className="flex flex-col items-center justify-center text-center px-4">
                  <Upload size={16} className="text-slate-400 group-hover:text-brand mb-1 transition-colors" />
                  <p className="text-[9px] text-slate-500 font-bold uppercase tracking-tight">Upload Excel/CSV</p>
                </div>
                <input type="file" className="hidden" accept=".csv, .xlsx, .xls" onChange={handleFileUpload} />
              </label>
              
              {db.length > 0 && (
                <div className="mt-4 p-3 bg-emerald-50 border border-emerald-100 rounded-xl flex items-center gap-3">
                  <div className="w-8 h-8 rounded-full bg-emerald-500 flex items-center justify-center text-white shrink-0">
                    <CheckCircle2 size={16} />
                  </div>
                  <div>
                    <p className="text-[9px] font-bold text-emerald-800 leading-none">Database Siap</p>
                    <p className="text-[7px] text-emerald-600 mt-1 uppercase font-semibold">{db.length} Produk Terdata</p>
                  </div>
                </div>
              )}
            </div>

            {/* Matching Engine Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-[10px]">
                  <RefreshCw size={14} className="text-brand" />
                  <span>Matching Engine</span>
                </div>
                {Object.keys(learnedMatches).length > 0 && (
                  <div className="flex items-center gap-1 bg-purple-50 px-2 py-1 rounded-full text-[8px] font-bold text-purple-600 border border-purple-100">
                    <Brain size={10} />
                    <span>{Object.keys(learnedMatches).length} Learned</span>
                  </div>
                )}
              </div>
              <div className="flex bg-slate-50 p-1 rounded-xl gap-1">
                <button 
                  onClick={() => setMatchingMode("ai")}
                  className={cn(
                    "flex-1 flex items-center justify-center gap-2 py-2 rounded-lg text-[9px] font-bold transition-all",
                    matchingMode === "ai" 
                      ? "bg-white text-slate-900 shadow-sm border border-slate-100" 
                      : "text-slate-400 hover:text-slate-600"
                  )}
                >
                  <Zap size={12} className={cn(matchingMode === "ai" ? "text-amber-500 fill-amber-500" : "text-slate-300")} />
                  AI Online
                </button>
                <button 
                  onClick={() => setMatchingMode("offline")}
                  className={cn(
                    "flex-1 flex items-center justify-center gap-2 py-2 rounded-lg text-[9px] font-bold transition-all",
                    matchingMode === "offline" 
                      ? "bg-white text-slate-900 shadow-sm border border-slate-100" 
                      : "text-slate-400 hover:text-slate-600"
                  )}
                >
                  <Database size={12} className={cn(matchingMode === "offline" ? "text-brand" : "text-slate-300")} />
                  Sistem Offline
                </button>
              </div>
              
              {Object.keys(learnedMatches).length > 0 && (
                <button 
                  onClick={() => {
                    if (confirm("Reset ingatan sistem? Semua pola yang dipelajari akan dihapus.")) {
                      setLearnedMatches({});
                    }
                  }}
                  className="mt-3 w-full py-1.5 text-[8px] font-bold text-slate-400 hover:text-red-500 bg-slate-50 rounded-lg hover:bg-red-50 transition-colors border border-transparent hover:border-red-100"
                >
                  Reset Memori 🧠
                </button>
              )}

              <p className="text-[7.5px] text-slate-400 font-medium mt-2 leading-tight">
                {matchingMode === "ai" 
                   ? "Menggunakan kecerdasan buatan untuk hasil yang lebih akurat dan fleksibel." 
                   : "Menggunakan algoritma internal + pola yang telah dipelajari."}
              </p>
            </div>

            {/* AI Settings Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-[10px]">
                  <Zap size={14} className="text-amber-500 fill-amber-500" />
                  <span>AI Configuration</span>
                </div>
              </div>
              <div className="space-y-2">
                <div className="relative">
                  <input 
                    type={showApiKey ? "text" : "password"}
                    placeholder="AI API Key (Gemini/OpenAI)..."
                    value={geminiApiKey}
                    onChange={e => setGeminiApiKey(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-100 rounded-lg focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-bold text-[9px]"
                  />
                  <button 
                    onClick={() => setShowApiKey(!showApiKey)}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-300 hover:text-slate-500 transition-colors"
                  >
                    {showApiKey ? <EyeOff size={12} /> : <Eye size={12} />}
                  </button>
                </div>
                <p className="text-[7px] text-slate-400 font-medium leading-tight">
                  Biarkan kosong untuk menggunakan kunci default sistem jika tersedia.
                </p>
              </div>
            </div>

            {/* Stats Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-[10px] mb-3">
                  <AlertCircle size={14} className="text-brand" />
                  <span>Status Order</span>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div className="p-2.5 bg-slate-50 rounded-xl border border-slate-100">
                    <p className="text-[7.5px] text-slate-400 font-bold uppercase">Total</p>
                    <p className="text-base font-bold text-slate-800">{items.length}</p>
                  </div>
                  <div className="p-2.5 bg-slate-50 rounded-xl border border-slate-100">
                    <p className="text-[7.5px] text-slate-400 font-bold uppercase">Match</p>
                    <p className="text-base font-bold text-emerald-600">
                      {items.filter(it => it.matchedItem).length}
                    </p>
                  </div>
                </div>
            </div>
          </div>

          {/* Input Section */}
          <div className="lg:col-span-2 bg-white p-5 rounded-2xl shadow-sm border border-slate-200">
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2 text-slate-800 font-bold text-[10px]">
                <Clipboard size={14} className="text-brand" />
                <span>Input Order Manual</span>
              </div>
            </div>
            <div className="space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div className="sm:col-span-2">
                  <span className="block text-[8px] font-bold text-slate-400 uppercase tracking-widest mb-1 ml-1">Nama Apotek / Client</span>
                  <input 
                    type="text" 
                    placeholder="Nama Apotek / Client..."
                    value={apotekName}
                    onChange={e => setApotekName(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-100 rounded-xl focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-bold text-[10px]"
                  />
                </div>
                <div className="sm:col-span-1">
                  <span className="block text-[8px] font-bold text-slate-400 uppercase tracking-widest mb-1 ml-1">Nomor SP</span>
                  <div className="flex items-center justify-between bg-slate-50 border border-slate-100 rounded-xl px-2 py-2 select-none h-[34px]">
                    <span className="text-[8px] font-black text-slate-400 uppercase tracking-tight ml-1">No:</span>
                    <div className="flex items-center gap-1.5 mr-1">
                      <button
                        type="button"
                        onClick={() => setSpNumber(prev => Math.max(1, prev - 1))}
                        className="w-4 h-4 rounded-full bg-white border border-slate-200 text-slate-600 hover:bg-slate-100 active:scale-95 flex items-center justify-center font-bold text-[8px] shadow-sm transition-all"
                        title="Kurangi nomor SP"
                      >
                        -
                      </button>
                      <input 
                        type="number" 
                        min="1"
                        value={spNumber}
                        onChange={e => setSpNumber(Math.max(1, parseInt(e.target.value, 10) || 1))}
                        className="w-10 bg-transparent border-none outline-none font-black text-slate-800 text-[10px] text-center p-0 [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none"
                      />
                      <button
                        type="button"
                        onClick={() => setSpNumber(prev => prev + 1)}
                        className="w-4 h-4 rounded-full bg-white border border-slate-200 text-slate-600 hover:bg-slate-100 active:scale-95 flex items-center justify-center font-bold text-[8px] shadow-sm transition-all"
                        title="Tambah nomor SP"
                      >
                        +
                      </button>
                    </div>
                  </div>
                </div>
              </div>
              
              <div className="text-[7.5px] font-bold text-slate-400 flex items-center justify-between px-1">
                <span>Pratinjau Format SP: <span className="font-mono text-slate-600">{getFormattedSpNumber(spNumber)}</span></span>
              </div>

              <div className="relative">
                <textarea 
                  rows={4}
                  placeholder="Tempel teks pesanan...&#10;Contoh:&#10;Paracetamol 500mg 10&#10;Amoxicillin 5"
                  value={pastedOrder}
                  onChange={e => setPastedOrder(e.target.value)}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-100 rounded-xl focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-medium text-[10px] resize-none"
                />
                <div className="absolute bottom-2 right-3 text-[8px] font-bold text-slate-300 uppercase">
                  {pastedOrder.split("\n").filter(l => l.trim()).length} Baris
                </div>
              </div>
              <button 
                onClick={processOrder}
                disabled={!pastedOrder.trim() || isAiProcessing}
                className={cn(
                  "w-full font-bold py-2.5 rounded-xl shadow-xl active:scale-[0.99] transition-all flex items-center justify-center gap-2 group text-xs",
                  isAiProcessing 
                    ? "bg-slate-100 text-slate-400 cursor-not-allowed border border-slate-200 shadow-none" 
                    : matchingMode === "ai"
                      ? "bg-slate-900 hover:bg-slate-800 text-white shadow-slate-200"
                      : "bg-brand hover:bg-brand/90 text-white shadow-brand/20"
                )}
              >
                {isAiProcessing ? (
                  <>
                    <div className="w-4 h-4 border-2 border-slate-300 border-t-slate-500 rounded-full animate-spin" />
                    <span>Memproses dengan {matchingMode === "ai" ? "AI" : "Sistem"} ({processingProgress}%)</span>
                  </>
                ) : (
                  <>
                    {matchingMode === "ai" ? "Match Data with AI" : "Match Data Offline"}
                    {matchingMode === "ai" ? (
                      <Zap size={14} className="text-amber-400 fill-amber-400 animate-pulse" />
                    ) : (
                      <Database size={14} className="text-white" />
                    )}
                  </>
                )}
              </button>

              {isAiProcessing && (
                <div className="bg-slate-50/50 border border-slate-100 rounded-xl p-3 space-y-2">
                  <div className="flex items-center justify-between text-[8px] font-bold text-slate-500 uppercase tracking-widest">
                    <span className="flex items-center gap-1">
                      <RefreshCw size={8} className="animate-spin text-brand" />
                      Progres Pencocokan ({matchingMode === "ai" ? "AI" : "Offline"})
                    </span>
                    <span className="font-mono text-slate-700 bg-slate-100 px-1.5 py-0.5 rounded text-[9px]">{processingProgress}%</span>
                  </div>
                  <div className="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden border border-slate-200/50">
                    <motion.div 
                      className="h-full bg-brand rounded-full"
                      initial={{ width: "0%" }}
                      animate={{ width: `${processingProgress}%` }}
                      transition={{ duration: 0.1 }}
                    />
                  </div>
                </div>
              )}

              {aiError && (
                <div className="bg-red-50 border border-red-100 text-red-600 text-[9px] p-2 rounded-lg font-medium">
                  AI Match failed: {aiError}. Used local heuristic fallback.
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Processing Section */}
        <AnimatePresence>
          {items.length > 0 && (
            <motion.section 
              initial={{ opacity: 0, y: 30 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-4"
            >
              <div className="flex items-center justify-between px-2">
                <h2 className="text-[9px] font-bold text-slate-700 uppercase tracking-widest flex items-center gap-2">
                  <RefreshCw size={10} />
                  Verifikasi Data
                </h2>
                <div className="flex items-center gap-2">
                  <button 
                    onClick={() => {
                      setItems(prev => prev.map(item => {
                        const { qty, unit, name } = parseOrderLine(item.originalText);
                        const match = autoMatchHeuristic(name);
                        if (match) {
                          return { 
                            ...item, 
                            matchedItem: match, 
                            unit: unit || match.satuan || "", 
                            quantity: qty 
                          };
                        }
                        return { 
                          ...item, 
                          quantity: qty, 
                          unit: unit || item.unit 
                        };
                      }));
                    }}
                    className="flex items-center gap-2 px-2.5 py-1 rounded-full text-[8px] font-bold bg-brand text-white hover:bg-brand-hover shadow-md shadow-brand/20 active:scale-95 transition-all"
                  >
                    <RefreshCw size={10} />
                    Auto Match (DB Only)
                  </button>
                  <button 
                    onClick={() => {if(confirm("Hapus semua list?")) setItems([])}}
                    className="p-1 text-slate-400 hover:text-red-500 bg-white border border-slate-200 rounded-full transition-colors shadow-sm"
                  >
                    <Trash2 size={10} />
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-100">
                        <th className="px-2 py-2 text-[7px] font-black uppercase tracking-widest text-slate-400 w-[22%]">Order Asli</th>
                        <th className="px-2 py-2 text-[7px] font-black uppercase tracking-widest text-slate-400">Pilih Produk</th>
                        <th className="px-2 py-2 text-[7px] font-black uppercase tracking-widest text-slate-400 w-12 text-center">Qty</th>
                        <th className="px-2 py-2 text-[7px] font-black uppercase tracking-widest text-slate-400 w-12 text-center">Sat</th>
                        <th className="px-2 py-2 text-[7px] font-black uppercase tracking-widest text-slate-400 w-16"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {items.map((item) => (
                        <tr key={item.id} className="group hover:bg-slate-50/30 transition-colors">
                          <td className="px-2 py-2">
                            <p className="text-[8px] font-bold text-slate-600 leading-relaxed bg-slate-50 px-1.5 py-0.5 rounded-md border border-slate-100 whitespace-normal break-words">
                              {item.originalText}
                            </p>
                          </td>
                          <td className="px-2 py-2">
                            <div className="relative group/selector">
                              <ItemSelector 
                                db={db}
                                fuse={fuse}
                                originalText={item.originalText}
                                onAutoMatch={() => handleLocalMatch(item.id, item.originalText)}
                                selectedItem={item.matchedItem}
                                onSelect={(dbItem) => {
                                  updateItem(item.id, { matchedItem: dbItem, unit: dbItem ? dbItem.satuan : (item.unit || "") });
                                  if (dbItem) {
                                    setTimeout(() => {
                                      document.getElementById(`qty-${item.id}`)?.focus();
                                    }, 10);
                                  }
                                }}
                              />
                              {item.matchedItem && isLearnedMatch(item.originalText, item.matchedItem.nama) && (
                                <div className="absolute -top-2 -right-1 bg-purple-500 text-white rounded-full p-0.5 shadow-sm border border-white z-10 animate-bounce cursor-help" title="Diproses menggunakan pola yang telah dipelajari">
                                  <Brain size={8} strokeWidth={3} />
                                </div>
                              )}
                            </div>
                          </td>
                          <td className="px-2 py-2">
                            <input 
                              id={`qty-${item.id}`}
                              type="text" 
                              value={item.quantity}
                              onChange={e => updateItem(item.id, { quantity: e.target.value })}
                              className="w-full text-center py-1 bg-white border border-slate-100 rounded-lg font-black text-slate-800 transition-all focus:border-brand outline-none text-[9px]"
                            />
                          </td>
                          <td className="px-2 py-2 text-center">
                             <input 
                              type="text" 
                              value={item.unit}
                              onChange={e => updateItem(item.id, { unit: e.target.value })}
                              className="w-full text-center py-1 bg-white border border-slate-100 rounded-lg font-bold text-slate-500 transition-all focus:border-brand outline-none text-[7px] uppercase tracking-wider"
                            />
                          </td>
                          <td className="px-2 py-2">
                             <div className="flex items-center justify-end gap-2">
                                <button 
                                  onClick={() => handleLocalMatch(item.id, item.originalText)}
                                  className="flex items-center gap-1 px-1.5 py-1 rounded-lg transition-all text-[7.5px] font-black uppercase tracking-tight border border-brand/10 bg-brand/5 text-brand hover:bg-brand/10 hover:border-brand/20 active:scale-90 shadow-sm whitespace-nowrap"
                                  title="Smart Auto Match"
                                >
                                  <Sparkles size={10} />
                                  <span>Smart Match</span>
                                </button>
                                <button 
                                  onClick={() => removeItem(item.id)}
                                  className="p-1 text-slate-200 hover:text-red-500 transition-colors"
                                >
                                  <Trash2 size={10} />
                                </button>
                             </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="p-4 bg-slate-50/50 border-t flex flex-col sm:flex-row items-center justify-between gap-4">
                  <div className="flex items-center gap-2 text-[8px] font-bold text-slate-400 uppercase tracking-widest">
                    <Clock size={10} />
                    Ready to Generate Final Output
                  </div>
                  <button 
                    onClick={generateOutput}
                    className="w-full sm:w-auto bg-slate-900 hover:bg-black text-white px-6 py-2.5 rounded-xl font-bold shadow-xl shadow-slate-300 transform active:scale-95 transition-all text-xs"
                  >
                    Generate Final Result
                  </button>
                </div>
              </div>
            </motion.section>
          )}
        </AnimatePresence>

        {/* Final Output View */}
        <AnimatePresence>
          {outputText && (
            <motion.section 
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              className="bg-slate-900 rounded-[2rem] p-6 sm:p-10 shadow-3xl relative overflow-hidden text-white"
            >
              <div className="absolute top-0 right-0 p-20 bg-brand/10 blur-[100px] rounded-full -translate-y-1/2 translate-x-1/2"></div>
              
              <div className="relative z-10 space-y-6">
                <div className="flex flex-col sm:flex-row items-center justify-between gap-4">
                  <div>
                    <h3 className="text-sm font-black tracking-tight flex items-center gap-2">
                      <div className="w-5 h-5 bg-brand rounded-lg flex items-center justify-center">
                        <CheckCircle2 size={12} />
                      </div>
                      Final Result
                    </h3>
                    <p className="text-slate-500 text-[8px] font-bold uppercase mt-1 tracking-widest">Format Siap Kirim</p>
                  </div>
                  <button 
                    onClick={copyToClipboard}
                    className={cn(
                      "flex items-center gap-2 px-4 py-2 rounded-lg font-black transition-all transform active:scale-95 text-[10px]",
                      isCopied ? "bg-emerald-500 text-white" : "bg-brand text-white hover:bg-brand-hover shadow-xl shadow-brand/20"
                    )}
                  >
                    {isCopied ? (
                      <>
                        <CheckCircle2 size={12} />
                        Disalin!
                      </>
                    ) : (
                      <>
                        <Copy size={12} />
                        Copy Clipboard
                      </>
                    )}
                  </button>
                </div>

                <div className="bg-slate-800/80 backdrop-blur-md p-4 rounded-xl border border-slate-700/50 shadow-inner">
                  <textarea 
                    value={outputText}
                    onChange={(e) => setOutputText(e.target.value)}
                    className="w-full h-[250px] bg-transparent border-none outline-none font-mono text-[9px] text-slate-200 whitespace-pre-wrap leading-relaxed resize-none scrollbar-thin scrollbar-thumb-slate-700"
                    placeholder="Hasil generate akan muncul di sini..."
                  />
                </div>

                <div className="flex flex-wrap items-center justify-between gap-3 text-[11px] font-medium text-slate-400">
                  <div className="flex items-center gap-3">
                    <span className="tabular-nums">{items.length} Item</span>
                    <span aria-hidden="true">·</span>
                    <span className="tabular-nums">{new Date().toLocaleDateString("id-ID")}</span>
                  </div>
                  {currentSpStat && (
                    <button
                      type="button"
                      onClick={() => {
                        setActiveTab("statistik");
                        window.scrollTo({ top: 0 });
                      }}
                      className="inline-flex items-center gap-1.5 text-emerald-400 hover:text-emerald-300 font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <BarChart3 size={13} />
                      <span>Lihat di Tab Statistik ({currentSpStat.formattedSp})</span>
                    </button>
                  )}
                </div>
              </div>
            </motion.section>
          )}
        </AnimatePresence>
          </div>
        ) : (
          /* Dedicated Statistik SP Tab */
          <div className="space-y-6">
            <section className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
              <div className="p-5 sm:p-6 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-4">
                <div className="space-y-1">
                  <div className="flex items-center gap-2.5">
                    <BarChart3 size={18} className="text-brand shrink-0" />
                    <h2 className="text-base font-bold text-slate-900 tracking-tight">
                      Statistik Per SP
                    </h2>
                  </div>
                  <p className="text-xs text-slate-500 flex flex-wrap items-center gap-x-2 gap-y-0.5 tabular-nums">
                    <span>{aggregateSpStats.totalSp} SP tercatat</span>
                    <span aria-hidden="true">·</span>
                    <span>{aggregateSpStats.totalItems} total baris item</span>
                    <span aria-hidden="true">·</span>
                    <span>{itemRankings.totalUniqueItems} produk unik</span>
                    {aggregateSpStats.totalEstimated > 0 && (
                      <>
                        <span aria-hidden="true">·</span>
                        <span>Estimasi {formatRupiah(aggregateSpStats.totalEstimated)}</span>
                      </>
                    )}
                  </p>
                </div>

                {spStats.length > 0 && (
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={exportSpStatsToExcel}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <Download size={13} />
                      <span>Export Excel</span>
                    </button>
                    <button
                      type="button"
                      onClick={clearAllSpStats}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-rose-50 text-slate-600 hover:text-rose-600 border border-slate-200 hover:border-rose-200 rounded-lg text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <Trash2 size={13} />
                      <span>Reset</span>
                    </button>
                  </div>
                )}
              </div>

              {spStats.length === 0 ? (
                <div className="py-16 px-6 text-center space-y-3">
                  <BarChart3 size={32} className="mx-auto text-slate-300" />
                  <div className="space-y-1">
                    <h3 className="text-sm font-semibold text-slate-800">Belum Ada Statistik SP</h3>
                    <p className="text-xs text-slate-500 max-w-md mx-auto leading-relaxed">
                      Setiap kali Anda menekan tombol Generate Final Result di tab Proses Order, statistik lengkap dan ranking item akan tersimpan otomatis di sini.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setActiveTab("order")}
                    className="inline-flex items-center gap-1.5 px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
                  >
                    <Clipboard size={13} />
                    <span>Buka Proses Order</span>
                  </button>
                </div>
              ) : (
                <div>
                  {/* Latest Generated SP Banner */}
                  {currentSpStat && (
                    <div className="px-5 sm:px-6 py-3.5 bg-emerald-50/70 border-b border-emerald-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div className="text-xs text-emerald-900">
                        <span className="font-semibold">SP Terbaru: </span>
                        <span className="font-mono font-bold tabular-nums">{currentSpStat.formattedSp}</span>
                        <span aria-hidden="true" className="mx-1.5 text-emerald-400">·</span>
                        <span className="font-medium">{currentSpStat.apotekName}</span>
                      </div>
                      <div className="flex flex-wrap items-center gap-x-5 gap-y-1 text-xs font-mono tabular-nums text-emerald-950">
                        <span>
                          <span className="font-sans text-emerald-700 mr-1">Cocok DB:</span>
                          <strong>{currentSpStat.matchedCount}/{currentSpStat.totalItems} ({currentSpStat.matchRate}%)</strong>
                        </span>
                        <span>
                          <span className="font-sans text-emerald-700 mr-1">Qty:</span>
                          <strong>{formatQtyValue(currentSpStat.totalQty)} unit</strong>
                        </span>
                        {currentSpStat.pricedItemsCount > 0 && (
                          <span>
                            <span className="font-sans text-emerald-700 mr-1">Estimasi:</span>
                            <strong>{formatRupiah(currentSpStat.estimatedTotal)}</strong>
                          </span>
                        )}
                      </div>
                    </div>
                  )}

                  {/* Summary Metrics Strip */}
                  <div className="grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-100 bg-slate-50/40">
                    <div className="p-4 sm:px-6">
                      <p className="text-xs font-medium text-slate-500">Total SP Dibuat</p>
                      <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                        {aggregateSpStats.totalSp}
                      </p>
                      <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                        SP terakhir: {spStats[0]?.formattedSp}
                      </p>
                    </div>
                    <div className="p-4 sm:px-6">
                      <p className="text-xs font-medium text-slate-500">Total Jenis Item</p>
                      <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                        {aggregateSpStats.totalItems}
                      </p>
                      <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                        {aggregateSpStats.totalMatched} cocok DB · {aggregateSpStats.totalItems - aggregateSpStats.totalMatched} teks asli
                      </p>
                    </div>
                    <div className="p-4 sm:px-6">
                      <p className="text-xs font-medium text-slate-500">Total Kuantitas</p>
                      <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                        {formatQtyValue(aggregateSpStats.totalQty)}
                      </p>
                      <p className="text-[11px] text-slate-500 mt-0.5 truncate tabular-nums">
                        {aggregateSpStats.topUnits.length > 0
                          ? aggregateSpStats.topUnits.map(([u, q]) => `${formatQtyValue(q)} ${u}`).join(" · ")
                          : "-"}
                      </p>
                    </div>
                    <div className="p-4 sm:px-6">
                      <p className="text-xs font-medium text-slate-500">
                        {aggregateSpStats.totalEstimated > 0 ? "Total Estimasi Nilai" : "Rata-rata Akurasi DB"}
                      </p>
                      <p className="text-xl font-bold font-mono tabular-nums text-emerald-700 mt-1">
                        {aggregateSpStats.totalEstimated > 0
                          ? formatRupiah(aggregateSpStats.totalEstimated)
                          : `${aggregateSpStats.avgMatchRate}%`}
                      </p>
                      <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                        Akurasi rata-rata: {aggregateSpStats.avgMatchRate}%
                      </p>
                    </div>
                  </div>
                </div>
              )}
            </section>

            {/* Item Rankings Section (Most Ordered by Qty & Most Frequently Ordered) */}
            {spStats.length > 0 && itemRankings.totalUniqueItems > 0 && (
              <section className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="px-5 sm:px-6 py-4 border-b border-slate-100 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900 tracking-tight">
                      Ranking Item Order
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                      Akumulasi dari {aggregateSpStats.totalSp} SP · {itemRankings.totalUniqueItems} produk tercatat
                    </p>
                  </div>
                  {itemRankings.totalUniqueItems > 5 && (
                    <button
                      type="button"
                      onClick={() => setShowAllRankings((prev) => !prev)}
                      className="px-3 py-1.5 text-xs font-semibold text-slate-700 hover:text-slate-900 bg-slate-50 hover:bg-slate-100 border border-slate-200 rounded-lg transition-colors whitespace-nowrap shrink-0"
                    >
                      {showAllRankings
                        ? "Tampilkan 5 teratas"
                        : `Lihat semua (${itemRankings.totalUniqueItems})`}
                    </button>
                  )}
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-2 divide-y lg:divide-y-0 lg:divide-x divide-slate-100">
                  {/* Column 1: Most Ordered by Quantity */}
                  <div className="min-w-0">
                    <div className="px-5 sm:px-6 py-3 bg-slate-50/60 border-b border-slate-100 flex items-baseline justify-between gap-2">
                      <h4 className="text-xs font-bold text-slate-800">
                        Item Paling Banyak Dipesan
                      </h4>
                      <span className="text-[11px] text-slate-500 shrink-0">
                        Berdasarkan total kuantitas
                      </span>
                    </div>
                    <div className="divide-y divide-slate-100">
                      {(showAllRankings ? itemRankings.byQty : itemRankings.byQty.slice(0, 5)).map((item, idx) => {
                        const maxQty = itemRankings.byQty[0]?.totalQty || 1;
                        const pct = maxQty > 0 ? Math.max(4, Math.round((item.totalQty / maxQty) * 100)) : 0;

                        return (
                          <div key={item.key} className="px-5 sm:px-6 py-3 hover:bg-slate-50/50 transition-colors">
                            <div className="flex items-start justify-between gap-3">
                              <div className="flex items-baseline gap-2.5 min-w-0">
                                <span
                                  className={cn(
                                    "font-mono tabular-nums text-xs font-bold w-5 shrink-0",
                                    idx === 0 ? "text-brand" : "text-slate-400"
                                  )}
                                >
                                  #{idx + 1}
                                </span>
                                <div className="min-w-0">
                                  <div className="text-xs font-semibold text-slate-900 truncate" title={item.name}>
                                    {item.name}
                                  </div>
                                  <div className="text-[11px] text-slate-500 mt-0.5 truncate tabular-nums">
                                    <span>{item.unitSummary || "-"}</span>
                                    <span aria-hidden="true" className="mx-1.5">·</span>
                                    <span>{item.spCount} SP</span>
                                    {item.totalEstimated > 0 && (
                                      <>
                                        <span aria-hidden="true" className="mx-1.5">·</span>
                                        <span>{formatRupiah(item.totalEstimated)}</span>
                                      </>
                                    )}
                                  </div>
                                </div>
                              </div>
                              <div className="text-right shrink-0">
                                <div className="font-mono font-bold tabular-nums text-xs text-slate-900">
                                  {formatQtyValue(item.totalQty)}
                                </div>
                                <div className="text-[10px] text-slate-400">total qty</div>
                              </div>
                            </div>
                            <div className="mt-2 pl-7">
                              <div className="h-1.5 w-full bg-slate-100 rounded-full overflow-hidden">
                                <div
                                  className={cn(
                                    "h-full rounded-full",
                                    idx === 0 ? "bg-brand" : "bg-slate-400"
                                  )}
                                  style={{ width: `${pct}%` }}
                                />
                              </div>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>

                  {/* Column 2: Most Frequently Ordered (by SP Count) */}
                  <div className="min-w-0">
                    <div className="px-5 sm:px-6 py-3 bg-slate-50/60 border-b border-slate-100 flex items-baseline justify-between gap-2">
                      <h4 className="text-xs font-bold text-slate-800">
                        Item Paling Sering Dipesan
                      </h4>
                      <span className="text-[11px] text-slate-500 shrink-0">
                        Berdasarkan frekuensi SP
                      </span>
                    </div>
                    <div className="divide-y divide-slate-100">
                      {(showAllRankings ? itemRankings.byFreq : itemRankings.byFreq.slice(0, 5)).map((item, idx) => {
                        const maxSp = itemRankings.byFreq[0]?.spCount || 1;
                        const pct = maxSp > 0 ? Math.max(4, Math.round((item.spCount / maxSp) * 100)) : 0;

                        return (
                          <div key={item.key} className="px-5 sm:px-6 py-3 hover:bg-slate-50/50 transition-colors">
                            <div className="flex items-start justify-between gap-3">
                              <div className="flex items-baseline gap-2.5 min-w-0">
                                <span
                                  className={cn(
                                    "font-mono tabular-nums text-xs font-bold w-5 shrink-0",
                                    idx === 0 ? "text-emerald-700" : "text-slate-400"
                                  )}
                                >
                                  #{idx + 1}
                                </span>
                                <div className="min-w-0">
                                  <div className="text-xs font-semibold text-slate-900 truncate" title={item.name}>
                                    {item.name}
                                  </div>
                                  <div className="text-[11px] text-slate-500 mt-0.5 truncate tabular-nums">
                                    <span>{item.spShare}% dari total SP</span>
                                    <span aria-hidden="true" className="mx-1.5">·</span>
                                    <span>Total {formatQtyValue(item.totalQty)} ({item.unitSummary || "-"})</span>
                                  </div>
                                </div>
                              </div>
                              <div className="text-right shrink-0">
                                <div className="font-mono font-bold tabular-nums text-xs text-emerald-700">
                                  {item.spCount} SP
                                </div>
                                <div className="text-[10px] text-slate-400 tabular-nums">
                                  {item.occurrences}x baris
                                </div>
                              </div>
                            </div>
                            <div className="mt-2 pl-7">
                              <div className="h-1.5 w-full bg-slate-100 rounded-full overflow-hidden">
                                <div
                                  className={cn(
                                    "h-full rounded-full",
                                    idx === 0 ? "bg-emerald-600" : "bg-emerald-500/60"
                                  )}
                                  style={{ width: `${pct}%` }}
                                />
                              </div>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                </div>
              </section>
            )}

            {/* Full-Width Per-SP History Table */}
            {spStats.length > 0 && (
              <section className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="px-5 sm:px-6 py-4 border-b border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900 tracking-tight">
                      Riwayat & Rincian Per SP
                    </h3>
                    <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                      Menampilkan {filteredSpStats.length} dari {spStats.length} SP
                    </p>
                  </div>
                  <div className="relative">
                    <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                    <input
                      type="text"
                      value={spStatsSearch}
                      onChange={(e) => setSpStatsSearch(e.target.value)}
                      placeholder="Cari No. SP, apotek, atau produk..."
                      className="w-full sm:w-64 pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs text-slate-800 placeholder:text-slate-400 focus:border-brand focus:ring-2 focus:ring-brand/10 outline-none transition-colors"
                    />
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b border-slate-100 bg-slate-50/70 text-[11px] font-semibold text-slate-500">
                        <th className="py-3 px-4 sm:px-6">Nomor SP</th>
                        <th className="py-3 px-4">Apotek / Client</th>
                        <th className="py-3 px-4 text-right">Item</th>
                        <th className="py-3 px-4 text-right">Total Qty</th>
                        <th className="py-3 px-4">Satuan</th>
                        <th className="py-3 px-4">Akurasi DB</th>
                        <th className="py-3 px-4 text-right">Estimasi</th>
                        <th className="py-3 px-4 sm:px-6 text-right">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {filteredSpStats.length === 0 ? (
                        <tr>
                          <td colSpan={8} className="py-10 px-6 text-center text-slate-500">
                            Tidak ada SP yang cocok dengan pencarian "{spStatsSearch}".
                          </td>
                        </tr>
                      ) : (
                        filteredSpStats.map((stat) => {
                          const isExpanded = expandedSpId === stat.id;
                          const isLatest = lastGeneratedStatId === stat.id;
                          const unitSummary = Object.entries(stat.unitBreakdown)
                            .sort((a, b) => Number(b[1]) - Number(a[1]))
                            .map(([u, q]) => `${formatQtyValue(Number(q))} ${u}`)
                            .join(" · ");
                          const generatedDate = new Date(stat.generatedAt);

                          return (
                            <React.Fragment key={stat.id}>
                              <tr
                                className={cn(
                                  "hover:bg-slate-50/70 transition-colors",
                                  isExpanded ? "bg-slate-50/80" : isLatest && "bg-emerald-50/20"
                                )}
                              >
                                <td className="py-3 px-4 sm:px-6 align-top">
                                  <div className="flex items-baseline gap-2">
                                    <span className="font-mono font-bold tabular-nums text-slate-900">
                                      {stat.formattedSp}
                                    </span>
                                    {isLatest && (
                                      <span className="text-[10px] font-semibold text-emerald-700">
                                        Terbaru
                                      </span>
                                    )}
                                  </div>
                                  <div className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                                    {generatedDate.toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })}
                                    {" · "}
                                    {generatedDate.toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" })}
                                    {" · "}
                                    {stat.matchingMode === "ai" ? "AI" : "Offline"}
                                  </div>
                                </td>
                                <td className="py-3 px-4 align-top font-semibold text-slate-800 max-w-[200px]">
                                  <div className="truncate">{stat.apotekName}</div>
                                </td>
                                <td className="py-3 px-4 align-top text-right font-mono tabular-nums text-slate-800">
                                  <div className="font-semibold">{stat.totalItems}</div>
                                  <div className="text-[11px] text-slate-500">
                                    {stat.matchedCount} DB / {stat.unmatchedCount} asli
                                  </div>
                                </td>
                                <td className="py-3 px-4 align-top text-right font-mono font-bold tabular-nums text-slate-900">
                                  {formatQtyValue(stat.totalQty)}
                                </td>
                                <td className="py-3 px-4 align-top text-slate-600 max-w-[220px]">
                                  <div className="truncate text-[11px] tabular-nums" title={unitSummary}>
                                    {unitSummary || "-"}
                                  </div>
                                </td>
                                <td className="py-3 px-4 align-top min-w-[120px]">
                                  <div className="flex items-center gap-2">
                                    <div className="flex-1 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                                      <div
                                        className={cn(
                                          "h-full rounded-full",
                                          stat.matchRate >= 80
                                            ? "bg-emerald-600"
                                            : stat.matchRate >= 50
                                              ? "bg-amber-500"
                                              : "bg-rose-500"
                                        )}
                                        style={{ width: `${stat.matchRate}%` }}
                                      />
                                    </div>
                                    <span className="font-mono font-semibold tabular-nums text-slate-700 w-9 text-right">
                                      {stat.matchRate}%
                                    </span>
                                  </div>
                                </td>
                                <td className="py-3 px-4 align-top text-right font-mono tabular-nums text-slate-800 whitespace-nowrap">
                                  {stat.pricedItemsCount > 0 ? formatRupiah(stat.estimatedTotal) : "—"}
                                </td>
                                <td className="py-3 px-4 sm:px-6 align-top text-right">
                                  <div className="inline-flex items-center justify-end gap-1.5">
                                    <button
                                      type="button"
                                      onClick={() => setExpandedSpId(isExpanded ? null : stat.id)}
                                      className="px-2.5 py-1 text-[11px] font-semibold text-slate-700 hover:text-slate-900 bg-white border border-slate-200 hover:border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1"
                                    >
                                      <span>{isExpanded ? "Tutup" : "Detail"}</span>
                                      <ChevronDown
                                        size={12}
                                        className={cn("transition-transform duration-150", isExpanded && "rotate-180")}
                                      />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => {
                                        navigator.clipboard.writeText(stat.outputText);
                                        showToast(`Teks SP ${stat.formattedSp} disalin!`, "success");
                                      }}
                                      className="p-1.5 text-slate-500 hover:text-brand bg-white border border-slate-200 hover:border-brand/30 rounded-md transition-colors"
                                      title="Salin teks SP ini"
                                    >
                                      <Copy size={12} />
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => deleteSpStat(stat.id)}
                                      className="p-1.5 text-slate-400 hover:text-rose-600 bg-white border border-slate-200 hover:border-rose-200 rounded-md transition-colors"
                                      title="Hapus statistik SP ini"
                                    >
                                      <Trash2 size={12} />
                                    </button>
                                  </div>
                                </td>
                              </tr>

                              {isExpanded && (
                                <tr className="bg-slate-50/60">
                                  <td colSpan={8} className="px-4 sm:px-6 py-4 border-t border-slate-100">
                                    <div className="space-y-4">
                                      <div className="flex flex-wrap items-center gap-x-6 gap-y-2 text-xs text-slate-600 pb-3 border-b border-slate-200/70">
                                        <div>
                                          <span className="font-semibold text-slate-800">Rincian Satuan: </span>
                                          <span className="tabular-nums">{unitSummary || "-"}</span>
                                        </div>
                                        {Object.keys(stat.categoryBreakdown).length > 0 && (
                                          <div>
                                            <span className="font-semibold text-slate-800">Kategori DB: </span>
                                            <span className="tabular-nums">
                                              {Object.entries(stat.categoryBreakdown)
                                                .sort((a, b) => Number(b[1]) - Number(a[1]))
                                                .map(([cat, count]) => `${cat} (${count})`)
                                                .join(" · ")}
                                            </span>
                                          </div>
                                        )}
                                        {stat.pricedItemsCount > 0 && (
                                          <div>
                                            <span className="font-semibold text-slate-800">Item Terharga: </span>
                                            <span className="tabular-nums">
                                              {stat.pricedItemsCount}/{stat.totalItems} item
                                            </span>
                                          </div>
                                        )}
                                      </div>

                                      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4 items-start">
                                        <div className="lg:col-span-2 overflow-x-auto border border-slate-200 rounded-lg bg-white">
                                          <table className="w-full text-left border-collapse text-[11px]">
                                            <thead>
                                              <tr className="bg-slate-50 border-b border-slate-100 text-slate-500 font-semibold">
                                                <th className="py-2 px-3 w-8 text-center">#</th>
                                                <th className="py-2 px-3">Produk (Hasil Akhir)</th>
                                                <th className="py-2 px-3 text-right">Qty</th>
                                                <th className="py-2 px-3">Satuan</th>
                                                <th className="py-2 px-3">Sumber</th>
                                                <th className="py-2 px-3 text-right">Subtotal</th>
                                              </tr>
                                            </thead>
                                            <tbody className="divide-y divide-slate-100">
                                              {stat.items.map((it, idx) => (
                                                <tr key={idx}>
                                                  <td className="py-2 px-3 text-center font-mono tabular-nums text-slate-400">
                                                    {idx + 1}
                                                  </td>
                                                  <td className="py-2 px-3">
                                                    <div className="font-semibold text-slate-800">{it.name}</div>
                                                    {it.originalText !== it.name && (
                                                      <div className="text-[10px] text-slate-400 truncate max-w-[260px]">
                                                        Asli: {it.originalText}
                                                      </div>
                                                    )}
                                                  </td>
                                                  <td className="py-2 px-3 text-right font-mono font-semibold tabular-nums text-slate-800">
                                                    {it.quantity}
                                                  </td>
                                                  <td className="py-2 px-3 text-slate-600">{it.unit}</td>
                                                  <td className="py-2 px-3">
                                                    <span
                                                      className={cn(
                                                        "font-medium",
                                                        it.matched ? "text-emerald-700" : "text-amber-700"
                                                      )}
                                                    >
                                                      {it.matched ? "Database" : "Teks Asli"}
                                                    </span>
                                                  </td>
                                                  <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700 whitespace-nowrap">
                                                    {it.subtotal ? formatRupiah(it.subtotal) : "—"}
                                                  </td>
                                                </tr>
                                              ))}
                                            </tbody>
                                          </table>
                                        </div>

                                        <div className="bg-slate-900 text-slate-200 rounded-lg p-3.5 border border-slate-800">
                                          <div className="flex items-center justify-between mb-2">
                                            <span className="text-[11px] font-semibold text-slate-300">
                                              Teks Hasil SP
                                            </span>
                                            <button
                                              type="button"
                                              onClick={() => {
                                                navigator.clipboard.writeText(stat.outputText);
                                                showToast(`Teks SP ${stat.formattedSp} disalin!`, "success");
                                              }}
                                              className="inline-flex items-center gap-1 px-2 py-1 bg-slate-800 hover:bg-slate-700 text-white rounded text-[10px] font-semibold transition-colors whitespace-nowrap shrink-0"
                                            >
                                              <Copy size={11} />
                                              <span>Salin</span>
                                            </button>
                                          </div>
                                          <pre className="font-mono text-[10px] leading-relaxed whitespace-pre-wrap text-slate-300 max-h-56 overflow-y-auto">
                                            {stat.outputText}
                                          </pre>
                                        </div>
                                      </div>
                                    </div>
                                  </td>
                                </tr>
                              )}
                            </React.Fragment>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </section>
            )}
          </div>
        )}
      </main>

      {/* Floating Action Menu for Help/Info */}
      <div className="fixed bottom-6 right-6">
        <button 
          onClick={() => window.scrollTo({top: 0, behavior: 'smooth'})}
          className="w-12 h-12 bg-white text-slate-900 border border-slate-200 rounded-full shadow-lg flex items-center justify-center active:scale-95 transition-all hover:bg-slate-50"
        >
          <Plus size={24} className="rotate-45" />
        </button>
      </div>

      {/* Floating Toast Notification */}
      <AnimatePresence>
        {toast && (
          <motion.div 
            initial={{ opacity: 0, y: 50, scale: 0.9 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: 20, scale: 0.9 }}
            className={cn(
              "fixed bottom-24 right-6 z-50 flex items-center gap-2 px-3 py-2.5 rounded-xl shadow-2xl border text-[9px] font-bold uppercase tracking-wider backdrop-blur-md",
              toast.type === "success" 
                ? "bg-emerald-500/95 text-white border-emerald-400" 
                : toast.type === "error" 
                  ? "bg-rose-500/95 text-white border-rose-400" 
                  : "bg-slate-950/95 text-white border-slate-800"
            )}
          >
            {toast.type === "success" && <CheckCircle2 size={12} className="text-white animate-pulse" />}
            {toast.type === "error" && <AlertCircle size={12} className="text-white animate-bounce" />}
            {toast.type === "info" && <Sparkles size={12} className="text-white animate-spin" />}
            <span>{toast.message}</span>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

function ItemSelector({ 
  db, 
  fuse, 
  selectedItem, 
  onSelect,
  originalText,
  onAutoMatch
}: { 
  db: DbItem[], 
  fuse: Fuse<DbItem>, 
  selectedItem: DbItem | null, 
  onSelect: (item: DbItem | null) => void,
  originalText?: string,
  onAutoMatch?: () => void
}) {
  const [isOpen, setIsOpen] = useState(false);
  const [search, setSearch] = useState("");
  const [debouncedSearch, setDebouncedSearch] = useState("");
  const dropdownRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const timer = setTimeout(() => {
      setDebouncedSearch(search);
    }, 300);
    return () => clearTimeout(timer);
  }, [search]);

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener("mousedown", handleClickOutside);
    return () => document.removeEventListener("mousedown", handleClickOutside);
  }, []);

  const results = useMemo(() => {
    if (!debouncedSearch) return db.slice(0, 50);
    return fuse.search(debouncedSearch).map(r => r.item).slice(0, 50);
  }, [db, fuse, debouncedSearch]);

  const handleAutoSearchClick = () => {
    if (onAutoMatch) {
      onAutoMatch();
      setIsOpen(false);
    }
  };

  return (
    <div className="relative w-full" ref={dropdownRef}>
      <button 
        type="button"
        onClick={() => setIsOpen(!isOpen)}
        className={cn(
          "w-full flex items-center justify-between pl-3 pr-12 py-2.5 bg-white border rounded-xl text-[10px] text-left transition-all duration-200",
          selectedItem 
            ? "border-emerald-200 bg-emerald-50/30 text-slate-900 shadow-sm" 
            : "border-slate-200 text-slate-400 hover:border-slate-300 bg-slate-50/30",
          isOpen && "ring-4 ring-brand/10 border-brand shadow-md"
        )}
      >
        <div className="truncate flex items-center gap-2.5 min-w-0">
          {selectedItem ? (
            <>
              <div className="w-1.5 h-1.5 rounded-full bg-emerald-500 shadow-[0_0_8px_rgba(16,185,129,0.6)] shrink-0 animate-pulse"></div>
              <div className="flex flex-col min-w-0">
                <span className="font-bold text-slate-900 truncate leading-tight">{selectedItem.nama}</span>
                {selectedItem.harga && (
                  <span className="text-[7px] text-brand font-black uppercase tracking-widest mt-0.5">
                    Rp {typeof selectedItem.harga === 'number' ? selectedItem.harga.toLocaleString('id-ID') : selectedItem.harga}
                  </span>
                )}
              </div>
            </>
          ) : (
            <div className="flex items-center gap-2">
              <div className="w-1.5 h-1.5 rounded-full bg-slate-400 shrink-0"></div>
              <span className="font-semibold text-slate-500 tracking-tight italic">Gunakan Teks Asli (Klik pautkan)</span>
            </div>
          )}
        </div>
      </button>

      <div className="absolute right-2 top-1/2 -translate-y-1/2 flex items-center gap-1 z-10 pointer-events-auto">
        {selectedItem && (
          <button
            type="button"
            onClick={(e) => {
              e.preventDefault();
              e.stopPropagation();
              onSelect(null);
            }}
            className="p-1 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-md transition-colors"
            title="Batal pilih / Jangan pilih barang"
          >
            <X size={10} />
          </button>
        )}
        <button
          type="button"
          onClick={() => setIsOpen(!isOpen)}
          className="p-1 text-slate-400 hover:text-slate-600 rounded-md transition-colors"
        >
          <ChevronDown size={10} className={cn("transition-transform duration-300", isOpen && "rotate-180")} />
        </button>
      </div>

      <AnimatePresence>
        {isOpen && (
          <motion.div 
            initial={{ opacity: 0, scale: 0.95, y: 4 }}
            animate={{ opacity: 1, scale: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.95, y: 4 }}
            transition={{ duration: 0.15, ease: "easeOut" }}
            className="absolute z-[60] left-0 right-0 mt-2 bg-white rounded-2xl shadow-2xl border border-slate-100 overflow-hidden min-w-[340px]"
          >
            <div className="p-3 bg-slate-50/80 backdrop-blur-sm border-b border-slate-100 flex flex-col gap-2">
              <div className="relative">
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14} />
                <input 
                  autoFocus
                  type="text" 
                  placeholder="Ketik nama obat atau kategori..."
                  value={search}
                  onChange={e => setSearch(e.target.value)}
                  className="w-full pl-9 pr-8 py-2 bg-white border border-slate-200 focus:ring-4 focus:ring-brand/5 focus:border-brand text-[11px] font-bold rounded-xl outline-none transition-all placeholder:text-slate-300"
                />
                <div className="absolute right-9 top-1/2 -translate-y-1/2 flex items-center">
                  {search !== debouncedSearch && (
                    <RefreshCw size={10} className="text-brand animate-spin" />
                  )}
                </div>
                {search && (
                  <button 
                    onClick={() => setSearch("")}
                    className="absolute right-2 top-1/2 -translate-y-1/2 p-1 text-slate-300 hover:text-slate-500 transition-colors"
                  >
                    <Plus size={14} className="rotate-45" />
                  </button>
                )}
              </div>

              {originalText && !search && (
                 <button 
                  onClick={handleAutoSearchClick}
                  className="flex items-center gap-2 px-3 py-2 bg-brand/5 border border-brand/10 rounded-xl text-brand text-[10px] font-black uppercase tracking-wider hover:bg-brand/10 transition-all group"
                 >
                   <Sparkles size={12} className="group-hover:scale-110 transition-transform" />
                   <span>Smart Auto Match untuk: <span className="text-slate-900 border-b border-brand/20 italic ml-1">{originalText}</span></span>
                 </button>
              )}
            </div>
            
            <div className="max-h-[280px] overflow-auto scrollbar-thin scrollbar-thumb-slate-200">
              {/* Option to Not Match / Reset Matching */}
              <button 
                type="button"
                onClick={() => { onSelect(null); setIsOpen(false); setSearch(""); }}
                className="w-full text-left px-4 py-2 bg-rose-50/60 hover:bg-rose-50 border-b border-rose-100 flex items-center justify-between text-rose-600 transition-colors group shrink-0"
                title="Gunakan teks asli dan lewati pencarian produk ini"
              >
                <div className="flex items-center gap-2">
                  <XCircle size={12} className="shrink-0 text-rose-500" />
                  <div className="flex flex-col">
                    <span className="text-[10px] font-black uppercase tracking-wider leading-none">Jangan Pilih / Gunakan Teks Asli</span>
                    <span className="text-[8px] text-slate-400 font-semibold normal-case mt-1 max-w-[200px] truncate">
                      Gunakan: "{originalText || "teks asli"}"
                    </span>
                  </div>
                </div>
                <span className="text-[7px] font-extrabold px-1.5 py-0.5 rounded bg-rose-100 text-rose-700 uppercase tracking-widest shrink-0">Lewati</span>
              </button>

              {results.length > 0 ? (
                <div className="py-2">
                  {results.slice(0, 30).map((it, i) => (
                    <button 
                      key={i}
                      onClick={() => { onSelect(it); setIsOpen(false); setSearch(""); }}
                      className="w-full text-left px-4 py-2.5 hover:bg-slate-50 flex items-center justify-between transition-colors group relative"
                    >
                      <div className="flex flex-col min-w-0 pr-4">
                        <div className="flex items-center gap-1.5 min-w-0">
                          <span className="text-[11px] font-bold text-slate-800 group-hover:text-brand transition-colors truncate">{it.nama}</span>
                          {it.kategori && (
                            <span className="text-[7px] text-slate-400 font-bold bg-slate-100/50 px-1 py-0.5 rounded border border-slate-100 shrink-0">
                              {it.kategori}
                            </span>
                          )}
                        </div>
                        <div className="flex items-center gap-2 mt-1">
                           <span className="text-[7px] text-slate-400 font-black uppercase tracking-widest bg-slate-100 px-1.5 py-0.5 rounded-sm shrink-0">
                              {it.satuan || "N/A"}
                           </span>
                        </div>
                      </div>
                      {it.harga && (
                        <div className="text-right shrink-0">
                          <span className="text-[10px] font-black text-slate-900 group-hover:text-brand transition-colors bg-slate-100 group-hover:bg-brand/5 px-2 py-1 rounded-lg">
                            Rp {typeof it.harga === 'number' ? it.harga.toLocaleString('id-ID') : it.harga}
                          </span>
                        </div>
                      )}
                      
                      {selectedItem?.nama === it.nama && (
                        <div className="absolute left-0 top-0 bottom-0 w-1 bg-brand"></div>
                      )}
                    </button>
                  ))}
                  {results.length > 30 && (
                     <div className="px-4 py-2 text-[8px] text-slate-400 font-bold uppercase tracking-widest text-center border-t border-slate-50 mt-2">
                        + {results.length - 30} Item Lainnya...
                     </div>
                  )}
                </div>
              ) : (
                <div className="py-12 px-6 text-center">
                  <div className="relative inline-block mb-4">
                     <Database size={40} className="text-slate-100" />
                     <div className="absolute inset-0 flex items-center justify-center">
                        <Search size={16} className="text-slate-300" />
                     </div>
                  </div>
                  <h4 className="text-[10px] font-black text-slate-800 uppercase tracking-widest mb-1">Tidak Ditemukan</h4>
                  <p className="text-[9px] text-slate-400 font-medium mb-6 leading-relaxed max-w-[200px] mx-auto">
                    Ketik kata kunci yang berbeda atau periksa master produk Anda.
                  </p>
                  
                  {search.length > 0 && (
                    <div className="flex flex-col gap-2 items-center">
                       <button 
                          onClick={() => setSearch("")}
                          className="text-[9px] font-bold text-brand hover:underline"
                       >
                          Reset Pencarian
                       </button>
                    </div>
                  )}
                </div>
              )}
            </div>
            
            {db.length === 0 && (
              <div className="p-4 bg-orange-50 border-t border-orange-100 flex items-center gap-3">
                 <AlertCircle size={16} className="text-orange-500 shrink-0" />
                 <p className="text-[9px] font-bold text-orange-700 leading-tight">
                    Database kosong! Silakan upload file Master Produk terlebih dahulu.
                 </p>
              </div>
            )}
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

