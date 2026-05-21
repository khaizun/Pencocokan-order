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

// AI Matching Endpoint
app.post("/api/ai/match", async (req, res) => {
  try {
    const { orderLines, databaseSubset, apiKey } = req.body;

    const finalApiKey = apiKey || process.env.GEMINI_API_KEY;

    if (!finalApiKey) {
      return res.status(401).json({ error: "API key is not configured. Please provide it in the UI or environment." });
    }

    const isOpenAI = finalApiKey.startsWith("sk-");
    let results: any[] = [];

    const systemInstruction = `
      You are a pharmacy assistant specializing in matching order lines to a database of drug products.
      For each order line, identify the best match from the provided database subset.
      
      Output format:
      Return a JSON array of objects, one for each order line.
      Each object must have:
      - originalLine: The exact text from the order line
      - matchedItemName: The 'nama' of the matching item from the database, or null if no good match is found
      - quantity: The numerical quantity extracted from the line
      - unit: The unit extracted from the line
      
      Consistency is key. If a line mentions "Amox 500", match it with "Amoxicillin 500mg" if available.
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
        const parsed = JSON.parse(content);
        // OpenAI might return an object with the array inside, let's normalize it
        results = Array.isArray(parsed) ? parsed : (parsed.orderLines || parsed.results || Object.values(parsed)[0]);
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
        model: "gemini-3-flash-preview",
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
      results = JSON.parse(response.text);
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
