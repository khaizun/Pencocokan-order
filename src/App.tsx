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
  EyeOff
} from "lucide-react";
import * as XLSX from "xlsx";
import { motion, AnimatePresence } from "motion/react";
import Fuse from "fuse.js";
import { cn } from "@/src/lib/utils";
import { DbItem, OrderItem } from "@/src/types";

const NOISE_WORDS = new Set([
  "fls", "flks", "btl", "btls", "box", "dus", "pcs", "bks", "pkt", "strip", "sch", "sachet", "amp", "ampul", "vial", "pot", "tube", "gr", "mg", "ml", "mcg", "iu", "unit", "x",
  "berdasar", "sesuai", "dengan", "nomor", "no", "tgl", "tanggal"
]);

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

export default function App() {
  const [db, setDb] = useState<DbItem[]>([]);
  const [apotekName, setApotekName] = useState("");
  const [pastedOrder, setPastedOrder] = useState("");
  const [items, setItems] = useState<OrderItem[]>([]);
  const [outputText, setOutputText] = useState("");
  const [isCopied, setIsCopied] = useState(false);
  const [lastSaved, setLastSaved] = useState<Date | null>(null);
  const [isSaving, setIsSaving] = useState(false);
  const [isAiProcessing, setIsAiProcessing] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [geminiApiKey, setGeminiApiKey] = useState("");
  const [showApiKey, setShowApiKey] = useState(false);
  const [matchingMode, setMatchingMode] = useState<"ai" | "offline">("ai");
  const [learnedMatches, setLearnedMatches] = useState<Record<string, string>>({});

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
    if (learnedMatches[query] === item.nama) return 10000;

    const queryLower = query.toLowerCase();
    const itemLower = item.nama.toLowerCase();
    
    // Normalize for similarity check
    const qNorm = queryLower.replace(/[^a-z0-9]/g, "");
    const iNorm = itemLower.replace(/[^a-z0-9]/g, "");

    // 1. Character similarity (Dice's Coefficient)
    const baseSim = charSimilarity(qNorm, iNorm);
    let score = baseSim * 1200; // Boost base similarity importance

    // Tokens for deeper analysis
    const queryTokensRaw = tokenize(query);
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
  }, [learnedMatches, termFreqMap]);


  // Persistence: Load session from local storage on mount
  useEffect(() => {
    const savedName = localStorage.getItem("apotek_name");
    const savedOrder = localStorage.getItem("pasted_order");
    const savedItems = localStorage.getItem("order_items");
    const savedDb = localStorage.getItem("apotek_db");
    const savedApiKey = localStorage.getItem("gemini_api_key");
    const savedMode = localStorage.getItem("matching_mode");
    const savedLearned = localStorage.getItem("learned_matches");

    if (savedName) setApotekName(savedName);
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
      setLastSaved(new Date());
      
      // Artificial delay for UI feedback
      setTimeout(() => setIsSaving(false), 800);
    };

    const timer = setTimeout(save, 2000); // Save after 2 seconds of inactivity

    return () => clearTimeout(timer);
  }, [apotekName, pastedOrder, items, geminiApiKey, matchingMode, learnedMatches]);

  // Periodic Backup: Every 30 seconds
  useEffect(() => {
    const interval = setInterval(() => {
      localStorage.setItem("apotek_name", apotekName);
      localStorage.setItem("pasted_order", pastedOrder);
      localStorage.setItem("order_items", JSON.stringify(items));
      localStorage.setItem("gemini_api_key", geminiApiKey);
      localStorage.setItem("matching_mode", matchingMode);
      localStorage.setItem("learned_matches", JSON.stringify(learnedMatches));
      setLastSaved(new Date());
    }, 30000);

    return () => clearInterval(interval);
  }, [apotekName, pastedOrder, items, geminiApiKey, matchingMode, learnedMatches]);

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
    const match = autoMatchHeuristic(text);
    if (match) {
      updateItem(id, { matchedItem: match, unit: match.satuan });
    } else {
      // If direct heuristic fails, try a slightly deeper search similar to getCandidates
      const candidates = getCandidates(text, 1);
      if (candidates.length > 0) {
        const bestCandidate = candidates[0];
        updateItem(id, { matchedItem: bestCandidate, unit: bestCandidate.satuan });
      } else {
        alert("Tidak ditemukan produk yang cocok untuk: " + text);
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
    
    let bestMatch: DbItem | null = null;
    let maxScore = -Infinity;

    for (const item of db) {
      const score = calculateMatchScore(text, item);
      if (score > maxScore) {
        maxScore = score;
        bestMatch = item;
      }
    }

    // Match threshold set to 300 (representing 30% of the base 1000-point scale)
    return (maxScore >= 300) ? bestMatch : null;
  }, [db, calculateMatchScore]);

  const processOrder = async () => {
    if (!pastedOrder.trim()) return;
    setIsAiProcessing(true);
    setAiError(null);

    const lines = pastedOrder.split("\n").filter(l => l.trim());
    
    // Explicit selection of heuristic matching if mode is offline
    if (matchingMode === "offline") {
      runOfflineMatching(lines);
      setIsAiProcessing(false);
      return;
    }

    try {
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
      console.error("AI Matching Error:", err);
      setAiError(err.message);
      runOfflineMatching(lines);
    } finally {
      setIsAiProcessing(false);
    }
  };

  const runOfflineMatching = (lines: string[]) => {
    const fallbackItems: OrderItem[] = lines.map(line => {
      const text = line.trim();
      const UNITS = "box|kotak|lsn|lusin|btl|botol|strip|tab|tablet|caps|kapsul|pcs|unit|tube|vial|ampul|fls|flks|sachet|sch|pck|pack";
      const QTY_PATTERN = "(\\d+(?:[.,/]\\d+)?)";

      let name = text;
      let qty = "1";
      let unit = "";

      const startRegex = new RegExp(`^${QTY_PATTERN}\\s*(${UNITS})?\\s+(.*)$`, "i");
      const startMatch = text.match(startRegex);

      if (startMatch) {
        qty = startMatch[1];
        unit = startMatch[2] || "";
        name = startMatch[3].trim();
      } else {
        const endRegex = new RegExp(`^(.*?)\\s+${QTY_PATTERN}\\s*(${UNITS})?$`, "i");
        const endMatch = text.match(endRegex);
        if (endMatch) {
          name = endMatch[1].trim();
          qty = endMatch[2];
          unit = endMatch[3] || "";
        }
      }

      name = name.replace(/\s+x\s*$/i, "").trim();
      const matchHeuristic = autoMatchHeuristic(name);

      return {
        id: Math.random().toString(36).substr(2, 9),
        originalText: text,
        matchedItem: matchHeuristic,
        quantity: qty,
        unit: unit || matchHeuristic?.satuan || ""
      };
    });
    setItems(fallbackItems);
  };

  const generateOutput = () => {
    let text = `${apotekName}\n\n`;
    items.forEach((item, index) => {
      const name = item.matchedItem?.nama || item.originalText;
      const qtyStr = item.quantity ? String(item.quantity).trim() : "";
      const unitStr = item.unit ? String(item.unit).trim() : "";
      const prefix = [qtyStr, unitStr].filter(Boolean).join(" ");
      text += `${index + 1}. ${prefix ? prefix + " " : ""}${name}\n`;
    });
    setOutputText(text);
  };

  const copyToClipboard = () => {
    navigator.clipboard.writeText(outputText);
    setIsCopied(true);
    setTimeout(() => setIsCopied(false), 2000);
  };

  const updateItem = (id: string, updates: Partial<OrderItem>) => {
    setItems(prev => {
      const updated = prev.map(item => item.id === id ? { ...item, ...updates } : item);
      
      // Learning: If a matchedItem was manually updated, learn the association
      if (updates.matchedItem) {
        const item = prev.find(it => it.id === id);
        if (item && item.originalText) {
          setLearnedMatches(curr => ({
            ...curr,
            [item.originalText]: updates.matchedItem?.nama || ""
          }));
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
      <header className="bg-white border-b sticky top-0 z-40 bg-opacity-80 backdrop-blur-md px-4">
        <div className="max-w-6xl mx-auto h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-brand rounded-xl flex items-center justify-center text-white shadow-lg shadow-brand/20">
              <FileSpreadsheet size={22} />
            </div>
            <div>
              <h1 className="text-base font-bold tracking-tight text-slate-900 leading-none">Order Apotek Pro</h1>
              <div className="flex items-center gap-2 mt-1">
                <p className="text-[9px] text-slate-400 font-bold uppercase tracking-wider">Ultimate Control Panel</p>
                {lastSaved && (
                  <span className="flex items-center gap-1 text-[8px] text-emerald-500 font-bold uppercase tracking-tighter">
                    <span className={cn("w-1 h-1 rounded-full bg-emerald-500", isSaving && "animate-ping")} />
                    {isSaving ? "Saving..." : `Saved ${lastSaved.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`}
                  </span>
                )}
              </div>
            </div>
          </div>
          <div className="flex items-center gap-4">
             <div className="hidden sm:flex items-center gap-2 px-2 py-1 bg-slate-100 rounded-full text-slate-500 text-[9px] font-bold uppercase tracking-wider">
                <Database size={10} className="text-brand" />
                {db.length} Master Items
             </div>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 py-8 space-y-6">
        
        {/* Top Cards */}
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div className="lg:col-span-1 space-y-6">
            {/* Database Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-xs">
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
                  <p className="text-[10px] text-slate-500 font-bold uppercase tracking-tight">Upload Excel/CSV</p>
                </div>
                <input type="file" className="hidden" accept=".csv, .xlsx, .xls" onChange={handleFileUpload} />
              </label>
              
              {db.length > 0 && (
                <div className="mt-4 p-3 bg-emerald-50 border border-emerald-100 rounded-xl flex items-center gap-3">
                  <div className="w-8 h-8 rounded-full bg-emerald-500 flex items-center justify-center text-white shrink-0">
                    <CheckCircle2 size={16} />
                  </div>
                  <div>
                    <p className="text-[10px] font-bold text-emerald-800 leading-none">Database Siap</p>
                    <p className="text-[8px] text-emerald-600 mt-1 uppercase font-semibold">{db.length} Produk Terdata</p>
                  </div>
                </div>
              )}
            </div>

            {/* Matching Engine Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-xs">
                  <RefreshCw size={14} className="text-brand" />
                  <span>Matching Engine</span>
                </div>
                {Object.keys(learnedMatches).length > 0 && (
                  <div className="flex items-center gap-1 bg-purple-50 px-2 py-1 rounded-full text-[9px] font-bold text-purple-600 border border-purple-100">
                    <Brain size={10} />
                    <span>{Object.keys(learnedMatches).length} Learned</span>
                  </div>
                )}
              </div>
              <div className="flex bg-slate-50 p-1 rounded-xl gap-1">
                <button 
                  onClick={() => setMatchingMode("ai")}
                  className={cn(
                    "flex-1 flex items-center justify-center gap-2 py-2 rounded-lg text-[10px] font-bold transition-all",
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
                    "flex-1 flex items-center justify-center gap-2 py-2 rounded-lg text-[10px] font-bold transition-all",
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
                  className="mt-3 w-full py-1.5 text-[9px] font-bold text-slate-400 hover:text-red-500 bg-slate-50 rounded-lg hover:bg-red-50 transition-colors border border-transparent hover:border-red-100"
                >
                  Reset Memori 🧠
                </button>
              )}

              <p className="text-[8px] text-slate-400 font-medium mt-2 leading-tight">
                {matchingMode === "ai" 
                  ? "Menggunakan kecerdasan buatan untuk hasil yang lebih akurat dan fleksibel." 
                  : "Menggunakan algoritma internal + pola yang telah dipelajari."}
              </p>
            </div>

            {/* AI Settings Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-xs">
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
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-100 rounded-lg focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-bold text-[10px]"
                  />
                  <button 
                    onClick={() => setShowApiKey(!showApiKey)}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-300 hover:text-slate-500 transition-colors"
                  >
                    {showApiKey ? <EyeOff size={12} /> : <Eye size={12} />}
                  </button>
                </div>
                <p className="text-[8px] text-slate-400 font-medium leading-tight">
                  Biarkan kosong untuk menggunakan kunci default sistem jika tersedia.
                </p>
              </div>
            </div>

            {/* Stats Card */}
            <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-200">
                <div className="flex items-center gap-2 text-slate-800 font-bold text-xs mb-3">
                  <AlertCircle size={14} className="text-brand" />
                  <span>Status Order</span>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div className="p-2.5 bg-slate-50 rounded-xl border border-slate-100">
                    <p className="text-[8px] text-slate-400 font-bold uppercase">Total</p>
                    <p className="text-lg font-bold text-slate-800">{items.length}</p>
                  </div>
                  <div className="p-2.5 bg-slate-50 rounded-xl border border-slate-100">
                    <p className="text-[8px] text-slate-400 font-bold uppercase">Match</p>
                    <p className="text-lg font-bold text-emerald-600">
                      {items.filter(it => it.matchedItem).length}
                    </p>
                  </div>
                </div>
            </div>
          </div>

          {/* Input Section */}
          <div className="lg:col-span-2 bg-white p-5 rounded-2xl shadow-sm border border-slate-200">
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2 text-slate-800 font-bold text-xs">
                <Clipboard size={14} className="text-brand" />
                <span>Input Order Manual</span>
              </div>
            </div>
            <div className="space-y-3">
              <input 
                type="text" 
                placeholder="Nama Apotek / Client..."
                value={apotekName}
                onChange={e => setApotekName(e.target.value)}
                className="w-full px-3 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-bold text-xs"
              />
              <div className="relative">
                <textarea 
                  rows={4}
                  placeholder="Tempel teks pesanan...&#10;Contoh:&#10;Paracetamol 500mg 10&#10;Amoxicillin 5"
                  value={pastedOrder}
                  onChange={e => setPastedOrder(e.target.value)}
                  className="w-full px-3 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:ring-4 focus:ring-brand/5 focus:border-brand outline-none transition-all placeholder:text-slate-300 font-medium text-xs resize-none"
                />
                <div className="absolute bottom-2 right-3 text-[9px] font-bold text-slate-300 uppercase">
                  {pastedOrder.split("\n").filter(l => l.trim()).length} Baris
                </div>
              </div>
              <button 
                onClick={processOrder}
                disabled={!pastedOrder.trim() || isAiProcessing}
                className={cn(
                  "w-full font-bold py-3 rounded-xl shadow-xl active:scale-[0.99] transition-all flex items-center justify-center gap-2 group text-sm",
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
                    <span>Processing with {matchingMode === "ai" ? "AI" : "System"}...</span>
                  </>
                ) : (
                  <>
                    {matchingMode === "ai" ? "Match Data with AI" : "Match Data Offline"}
                    {matchingMode === "ai" ? (
                      <Zap size={16} className="text-amber-400 fill-amber-400 animate-pulse" />
                    ) : (
                      <Database size={16} className="text-white" />
                    )}
                  </>
                )}
              </button>
              {aiError && (
                <div className="bg-red-50 border border-red-100 text-red-600 text-[10px] p-2 rounded-lg font-medium">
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
                <h2 className="text-[11px] font-bold text-slate-700 uppercase tracking-widest flex items-center gap-2">
                  <RefreshCw size={12} />
                  Verifikasi Data
                </h2>
                <div className="flex items-center gap-2">
                  <button 
                    onClick={() => {
                      setItems(prev => prev.map(item => {
                        if (item.matchedItem) return item;
                        const match = autoMatchHeuristic(item.originalText);
                        if (match) {
                          return { ...item, matchedItem: match, unit: match.satuan };
                        }
                        return item;
                      }));
                    }}
                    className="flex items-center gap-2 px-3 py-1.5 rounded-full text-[9px] font-bold bg-brand text-white hover:bg-brand-hover shadow-md shadow-brand/20 active:scale-95 transition-all"
                  >
                    <RefreshCw size={12} />
                    Auto Match (DB Only)
                  </button>
                  <button 
                    onClick={() => {if(confirm("Hapus semua list?")) setItems([])}}
                    className="p-1.5 text-slate-400 hover:text-red-500 bg-white border border-slate-200 rounded-full transition-colors shadow-sm"
                  >
                    <Trash2 size={12} />
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-3xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-100">
                        <th className="px-2 py-2 text-[8px] font-black uppercase tracking-widest text-slate-400 w-[22%]">Order Asli</th>
                        <th className="px-2 py-2 text-[8px] font-black uppercase tracking-widest text-slate-400">Pilih Produk</th>
                        <th className="px-2 py-2 text-[8px] font-black uppercase tracking-widest text-slate-400 w-12 text-center">Qty</th>
                        <th className="px-2 py-2 text-[8px] font-black uppercase tracking-widest text-slate-400 w-12 text-center">Sat</th>
                        <th className="px-2 py-2 text-[8px] font-black uppercase tracking-widest text-slate-400 w-16"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {items.map((item) => (
                        <tr key={item.id} className="group hover:bg-slate-50/30 transition-colors">
                          <td className="px-2 py-2">
                            <p className="text-[9px] font-bold text-slate-600 leading-relaxed bg-slate-50 px-1.5 py-1 rounded-md border border-slate-100 whitespace-normal break-words">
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
                                  updateItem(item.id, { matchedItem: dbItem, unit: dbItem.satuan });
                                  setTimeout(() => {
                                    document.getElementById(`qty-${item.id}`)?.focus();
                                  }, 10);
                                }}
                              />
                              {item.matchedItem && learnedMatches[item.originalText] === item.matchedItem.nama && (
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
                              className="w-full text-center py-1 bg-white border border-slate-100 rounded-lg font-black text-slate-800 transition-all focus:border-brand outline-none text-[10px]"
                            />
                          </td>
                          <td className="px-2 py-2 text-center">
                             <input 
                              type="text" 
                              value={item.unit}
                              onChange={e => updateItem(item.id, { unit: e.target.value })}
                              className="w-full text-center py-1 bg-white border border-slate-100 rounded-lg font-bold text-slate-500 transition-all focus:border-brand outline-none text-[8px] uppercase tracking-wider"
                            />
                          </td>
                          <td className="px-2 py-2">
                             <div className="flex items-center justify-end gap-2">
                                <button 
                                  onClick={() => handleLocalMatch(item.id, item.originalText)}
                                  className="flex items-center gap-1.5 px-2 py-1.5 rounded-lg transition-all text-[9px] font-black uppercase tracking-tight border border-brand/10 bg-brand/5 text-brand hover:bg-brand/10 hover:border-brand/20 active:scale-90 shadow-sm whitespace-nowrap"
                                  title="Smart Auto Match"
                                >
                                  <Sparkles size={12} />
                                  <span>Smart Match</span>
                                </button>
                                <button 
                                  onClick={() => removeItem(item.id)}
                                  className="p-1.5 text-slate-200 hover:text-red-500 transition-colors"
                                >
                                  <Trash2 size={12} />
                                </button>
                             </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div className="p-6 bg-slate-50/50 border-t flex flex-col sm:flex-row items-center justify-between gap-4">
                  <div className="flex items-center gap-2 text-[10px] font-bold text-slate-400 uppercase tracking-widest">
                    <Clock size={12} />
                    Ready to Generate Final Output
                  </div>
                  <button 
                    onClick={generateOutput}
                    className="w-full sm:w-auto bg-slate-900 hover:bg-black text-white px-10 py-4 rounded-2xl font-bold shadow-2xl shadow-slate-300 transform active:scale-95 transition-all text-sm"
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
                    <h3 className="text-lg font-black tracking-tight flex items-center gap-2">
                      <div className="w-6 h-6 bg-brand rounded-lg flex items-center justify-center">
                        <CheckCircle2 size={14} />
                      </div>
                      Final Result
                    </h3>
                    <p className="text-slate-500 text-[9px] font-bold uppercase mt-1 tracking-widest">Format Siap Kirim</p>
                  </div>
                  <button 
                    onClick={copyToClipboard}
                    className={cn(
                      "flex items-center gap-2 px-6 py-3 rounded-xl font-black transition-all transform active:scale-95 text-xs",
                      isCopied ? "bg-emerald-500 text-white" : "bg-brand text-white hover:bg-brand-hover shadow-xl shadow-brand/20"
                    )}
                  >
                    {isCopied ? (
                      <>
                        <CheckCircle2 size={14} />
                        Disalin!
                      </>
                    ) : (
                      <>
                        <Copy size={14} />
                        Copy Clipboard
                      </>
                    )}
                  </button>
                </div>

                <div className="bg-slate-800/80 backdrop-blur-md p-6 rounded-2xl border border-slate-700/50 shadow-inner">
                  <textarea 
                    value={outputText}
                    onChange={(e) => setOutputText(e.target.value)}
                    className="w-full h-[300px] bg-transparent border-none outline-none font-mono text-[10px] text-slate-200 whitespace-pre-wrap leading-relaxed resize-none scrollbar-thin scrollbar-thumb-slate-700"
                    placeholder="Hasil generate akan muncul di sini..."
                  />
                </div>

                <div className="flex items-center justify-center gap-6 text-[8px] font-bold text-slate-500 uppercase tracking-[0.2em]">
                  <span>{items.length} Items</span>
                  <span>•</span>
                  <span>{new Date().toLocaleDateString()}</span>
                  <span>•</span>
                  <span>Generated by AI Pro</span>
                </div>
              </div>
            </motion.section>
          )}
        </AnimatePresence>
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
  onSelect: (item: DbItem) => void,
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
        onClick={() => setIsOpen(!isOpen)}
        className={cn(
          "w-full flex items-center justify-between px-3 py-2.5 bg-white border rounded-xl text-[10px] text-left transition-all duration-200",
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
              <Search size={10} className="text-slate-300" />
              <span className="font-medium tracking-tight">Cari Produk...</span>
            </div>
          )}
        </div>
        <ChevronDown size={12} className={cn("ml-2 transition-transform duration-300 shrink-0 text-slate-400", isOpen && "rotate-180")} />
      </button>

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

