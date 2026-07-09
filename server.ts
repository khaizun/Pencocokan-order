import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import dotenv from "dotenv";
import { GoogleGenAI, Type } from "@google/genai";
import OpenAI from "openai";

dotenv.config();

const app = express();
const PORT = 3000;

app.use(express.json({ limit: "20mb" }));

// Initialize Gemini default instance
const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY || "",
  httpOptions: {
    headers: {
      "User-Agent": "aistudio-build",
    },
  },
});

function safeParseJsonArray(text: string): any[] {
  try {
    let cleaned = text.trim();
    if (cleaned.startsWith("```")) {
      cleaned = cleaned.replace(/^```(?:json)?|```$/g, "").trim();
    }
    const parsed = JSON.parse(cleaned);
    if (Array.isArray(parsed)) {
      return parsed;
    }
    if (parsed && typeof parsed === "object") {
      const possibleArray = parsed.orderLines || parsed.results || Object.values(parsed).find(v => Array.isArray(v));
      if (Array.isArray(possibleArray)) {
        return possibleArray;
      }
      return [parsed];
    }
    return [];
  } catch (e) {
    console.error("Failed to parse JSON array from text:", text, e);
    return [];
  }
}

// AI Matching Endpoint
app.post("/api/ai/match", async (req, res) => {
  try {
    const { orderLines, databaseSubset, apiKey } = req.body;

    const finalApiKey = apiKey || process.env.GEMINI_API_KEY || process.env.OPENAI_API_KEY;

    if (!finalApiKey) {
      return res.status(401).json({ error: "API key is not configured. Please provide it in the UI or environment." });
    }

    const isOpenAI = finalApiKey.startsWith("sk-");
    let results: any[] = [];

    const systemInstruction = `
      You are a pharmacy assistant specializing in matching order lines to a database of drug products.
      For each order line, identify the best match from the provided database subset.
      
      CRITICAL INSTRUCTIONS FOR QUANTITY AND UNIT EXTRACTION:
      - Extract the actual order count as 'quantity'. For example, in "3 amlodipine 50mg hj", the quantity is "3" (dosage is "50mg" and belongs to the medicine name, NOT the strength/quantity).
      - NEVER confuse a medicine strength/dosage (like '500mg', '5mcg', '2.5', '125mg/5ml') with the order quantity. The quantity is the number of boxes, strips, or tablets being ordered.
      - The quantity is usually placed at the very beginning of the line (e.g. "3 amlodipine 50mg") or at the very end of the line (e.g. "amlodipine 50mg 3" or "paracetamol 10 tab").
      - Supported quantity formats include:
        - Pure numbers: "3", "30", "1.5", "1/2"
        - Numbers with unit suffixes, either attached or separated: "3 box", "3bx", "3 tub", "3 fls", "3fls", "3tub", "3tb", "3fls", "3flks", "3btl", "10 tab"
        - Addition formulas representing compound quantities: "12+1", "12 + 1"
      - Ensure 'quantity' captures the exact parsed numeric/formula format (like "3", "12+1", "1.5"), and the 'unit' captures any parsed unit (like "box", "bx", "tub", "tb", "fls"). Do not omit the addition formula (keep "12+1" as the quantity!).
      - If no explicit quantity is found, default to "1".
      - For 'matchedItemName', pick the best 'nama' matching the drug from the database subset. Remainder of the line should be analyzed to identify dosage and find the correct strength.
      
      Output format:
      ${isOpenAI 
        ? "Return a JSON object containing a 'results' key which is an array of objects representing the matched elements." 
        : "Return a JSON array of objects, one for each order line."}
      Each object must have:
      - originalLine: The exact text from the order line
      - matchedItemName: The 'nama' of the matching item from the database, or null if no good match is found
      - quantity: The numerical quantity or formula extracted from the line (e.g., "3", "12+1")
      - unit: The unit extracted from the line (e.g. "box", "fls", "")
    `;

    const prompt = `
      DATABASE SUBSET (Available items):
      ${JSON.stringify(databaseSubset)}

      ORDER LINES:
      ${orderLines.join("\n")}
    `;

    if (isOpenAI) {
      const openai = new OpenAI({ apiKey: finalApiKey });
      const response = await openai.chat.completions.create({
        model: "gpt-4o-mini", // Use gpt-4o-mini for cost efficiency or gpt-4o
        messages: [
          { role: "system", content: systemInstruction },
          { role: "user", content: prompt }
        ],
        response_format: { type: "json_object" }
      });
      
      const content = response.choices[0].message.content;
      if (content) {
        results = safeParseJsonArray(content);
      }
    } else {
      // Use requested API key if provided, otherwise fallback to global instance
      const activeAi = apiKey ? new GoogleGenAI({
        apiKey: finalApiKey,
        httpOptions: {
          headers: {
            "User-Agent": "aistudio-build",
          },
        },
      }) : ai;

      const response = await activeAi.models.generateContent({
        model: "gemini-3.5-flash",
        contents: prompt,
        config: {
          systemInstruction,
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                originalLine: { type: Type.STRING },
                matchedItemName: { type: Type.STRING },
                quantity: { type: Type.STRING },
                unit: { type: Type.STRING },
              },
              required: ["originalLine", "matchedItemName", "quantity", "unit"],
            },
          },
        },
      });
      results = safeParseJsonArray(response.text || "[]");
    }

    res.json(results);
  } catch (error: any) {
    console.error("AI Matching Error:", error);
    res.status(500).json({ error: error.message || "Failed to process with AI" });
  }
});

async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running at http://0.0.0.0:${PORT}`);
  });
}

startServer();
