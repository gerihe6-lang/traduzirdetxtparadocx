import express from "express";
import path from "path";
import { fileURLToPath } from "url";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI } from "@google/genai";
import { Document, Packer, Paragraph, TextRun } from "docx";

// Determine filename and directory in ESM
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

async function startServer() {
  const app = express();
  const PORT = 3000;

  // Crucial: Set body limits to support up to 10MB text uploads safely
  app.use(express.json({ limit: "50mb" }));
  app.use(express.urlencoded({ limit: "50mb", extended: true }));

  // Initialize Gemini client on the server
  // This uses process.env.GEMINI_API_KEY, which is safe on the backend.
  const ai = new GoogleGenAI({
    apiKey: process.env.GEMINI_API_KEY,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build",
      },
    },
  });

  // Translation API Endpoint
  app.post("/api/translate-and-format", async (req, res) => {
    try {
      const { text, sourceLang, targetLang, fontFamily } = req.body;

      if (!text) {
        return res.status(400).json({ error: "O texto para tradução é obrigatório." });
      }

      const srcLang = sourceLang || "auto";
      const destLang = targetLang || "Portuguese";
      const selectedFont = fontFamily === "Arial" ? "Arial" : "Calibri";

      // 1. Paragraph Reconstruction / Line Joining Logic
      // Split by consecutive newlines to identify separate paragraphs
      const rawBlocks = text.split(/\n\s*\n/);
      const paragraphs: string[] = [];

      for (const block of rawBlocks) {
        const trimmedBlock = block.trim();
        if (!trimmedBlock) continue;

        // Replace single newlines inside paragraph with spaces to join lines
        const joinedLines = trimmedBlock
          .split("\n")
          .map((line: string) => line.trim())
          .filter((line: string) => line.length > 0)
          .join(" ");

        if (joinedLines) {
          paragraphs.push(joinedLines);
        }
      }

      if (paragraphs.length === 0) {
        return res.status(400).json({ error: "Não foi possível extrair nenhum parágrafo do texto fornecido." });
      }

      // 2. Chunk Paragraphs for Gemini API to avoid token output limits
      // We package several paragraphs into ~3000 character chunks.
      const chunks: string[][] = [];
      let currentChunk: string[] = [];
      let currentLength = 0;

      for (const para of paragraphs) {
        if (currentLength + para.length > 3000 && currentChunk.length > 0) {
          chunks.push(currentChunk);
          currentChunk = [];
          currentLength = 0;
        }
        currentChunk.push(para);
        currentLength += para.length;
      }
      if (currentChunk.length > 0) {
        chunks.push(currentChunk);
      }

      // 3. Translate Chunks with gemini-3.5-flash
      const translatedParagraphs: string[] = [];

      for (let i = 0; i < chunks.length; i++) {
        const chunk = chunks[i];
        const chunkText = chunk.join("\n\n");

        const prompt = `You are a professional document translator. Translate the following text blocks from the source language "${srcLang === "auto" ? "automatically detected" : srcLang}" to the target language "${destLang}".

Instructions:
- Translate the text accurately and professionally, maintaining the original meaning, style, and tone.
- Keep the exact block/paragraph separation. Output exactly ${chunk.length} paragraphs.
- Do not add any introductory or concluding comments, notes, or Markdown elements.
- Return ONLY the raw translated paragraphs separated by double newlines (\n\n).

Text to translate:
${chunkText}`;

        try {
          const geminiResponse = await ai.models.generateContent({
            model: "gemini-3.5-flash",
            contents: prompt,
          });

          const responseText = geminiResponse.text || "";
          // Split returned text into paragraphs
          const returnedParas = responseText
            .split(/\n\s*\n/)
            .map(p => p.trim())
            .filter(p => p.length > 0);

          // Fallback if paragraph count doesn't match perfectly, or append returned ones
          if (returnedParas.length > 0) {
            translatedParagraphs.push(...returnedParas);
          } else {
            // Fallback: use original paragraphs if translation failed empty
            translatedParagraphs.push(...chunk);
          }
        } catch (error: any) {
          console.error(`Error translating chunk ${i}:`, error);
          // Fallback to original text for this chunk if API fails
          translatedParagraphs.push(...chunk);
        }
      }

      // 4. Generate Microsoft Word (.docx) document using the `docx` library
      // Configure top, bottom, left, right margins to 1 inch (1440 dxa)
      const doc = new Document({
        sections: [
          {
            properties: {
              page: {
                margin: {
                  top: 1440, // 1 inch
                  bottom: 1440,
                  left: 1440,
                  right: 1440,
                },
              },
            },
            children: translatedParagraphs.map((paraText) => {
              return new Paragraph({
                spacing: {
                  line: 360, // 1.5 line spacing (240 * 1.5 = 360)
                  after: 200, // Space after paragraph (~10pt)
                },
                children: [
                  new TextRun({
                    text: paraText,
                    font: selectedFont,
                    size: 24, // 12pt (measured in half-points: 12 * 2 = 24)
                  }),
                ],
              });
            }),
          },
        ],
      });

      // Packer creates a Buffer
      const docBuffer = await Packer.toBuffer(doc);

      // Return the translated text and the binary Word document
      res.setHeader("Content-Type", "application/json");
      res.json({
        translatedText: translatedParagraphs.join("\n\n"),
        originalParagraphCount: paragraphs.length,
        translatedParagraphCount: translatedParagraphs.length,
        docxBase64: docBuffer.toString("base64"),
      });
    } catch (error: any) {
      console.error("General translation/formatting error:", error);
      res.status(500).json({ error: "Erro interno ao processar e formatar o documento." });
    }
  });

  // Serve static application assets
  if (process.env.NODE_ENV !== "production") {
    console.log("Starting server in development mode with Vite middleware...");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    console.log("Starting server in production mode...");
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running at http://localhost:${PORT}`);
  });
}

startServer();
