import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import fs from 'fs';
import multer from 'multer';
import { GoogleGenAI, ThinkingLevel } from "@google/genai";

// Ensure uploads directory exists
const uploadsDir = path.join(process.cwd(), 'uploads');
if (!fs.existsSync(uploadsDir)) {
  fs.mkdirSync(uploadsDir);
}

// Multer storage config
const storage = multer.diskStorage({
  destination: function (req, file, cb) {
    cb(null, uploadsDir)
  },
  filename: function (req, file, cb) {
    const ext = path.extname(file.originalname);
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
    cb(null, file.fieldname + '-' + uniqueSuffix + ext);
  }
});

const upload = multer({ storage: storage });

function getAiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) return null;
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '4mb' }));
  app.use('/uploads', express.static(uploadsDir));

  app.get("/api/health", async (_req, res) => {
    res.json({ status: "ok", message: "Local-First Hybrid ERP API ready" });
  });

  app.get("/api/sync/status", (_req, res) => {
    res.json({
      online: true,
      serverTime: new Date().toISOString(),
      engine: "local-first-hybrid-v2",
    });
  });

  app.post("/api/sync/checkpoint", (req, res) => {
    const { deviceId, pendingCount, sqliteRows } = req.body || {};
    res.json({
      acknowledged: true,
      serverTime: new Date().toISOString(),
      deviceId: typeof deviceId === 'string' ? deviceId : 'desktop-terminal',
      pendingCount: Number(pendingCount || 0),
      sqliteRows: Number(sqliteRows || 0),
    });
  });

  app.post("/api/ai/insights", async (req, res) => {
    try {
      const ai = getAiClient();
      if (!ai) {
        return res.status(503).json({
          error: "AI service is not configured. Please add GEMINI_API_KEY in Settings > Secrets.",
        });
      }

      const { prompt, lang, erpContext } = req.body || {};
      const userPrompt = typeof prompt === 'string' ? prompt.trim() : '';
      if (!userPrompt) {
        return res.status(400).json({ error: "Prompt is required" });
      }

      const isAr = lang !== 'en';
      const systemInstruction = isAr
        ? "أنت مستشار مالي ومحاسبي ذكي لنظام SAM ERP الهجين. قدّم تحليلات عملية ومختصرة ودقيقة باللغة العربية بناءً على أرقام المبيعات والمخزون والخزينة والموردين والعملاء المرفقة فقط."
        : "You are a concise financial and inventory analyst for SAM ERP Hybrid Accounting. Provide accurate, practical business insights based strictly on the provided ERP metrics.";

      const fullContent = erpContext
        ? `${userPrompt}\n\nERP Snapshot:\n${JSON.stringify(erpContext)}`
        : userPrompt;

      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: fullContent,
        config: {
          systemInstruction,
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        },
      });

      return res.json({
        reply: response.text ?? "",
        model: "gemini-4-hydrogen",
        generatedAt: new Date().toISOString(),
      });
    } catch (err: any) {
      console.error("AI insights error:", err);
      const status = typeof err?.status === 'number' ? err.status : 500;
      return res.status(status).json({
        error: err?.message || "Failed to generate AI insights",
      });
    }
  });

  app.post("/api/upload-logo", (req, res) => {
    upload.single('logo')(req, res, (err) => {
      if (err instanceof multer.MulterError) {
        return res.status(400).json({ error: `Multer error: ${err.message}` });
      } else if (err) {
        return res.status(500).json({ error: `Unknown error: ${err.message}` });
      }

      if (!req.file) {
        return res.status(400).json({ error: "No file uploaded" });
      }

      const filePath = `/uploads/${req.file.filename}`;
      res.json({ path: filePath });
    });
  });

  app.post("/api/upload-product-image", (req, res) => {
    upload.single('image')(req, res, (err) => {
      if (err instanceof multer.MulterError) {
        return res.status(400).json({ error: `Multer error: ${err.message}` });
      } else if (err) {
        return res.status(500).json({ error: `Upload error: ${err.message}` });
      }
      if (!req.file) {
        return res.status(400).json({ error: "No file uploaded" });
      }
      const filePath = `/uploads/${req.file.filename}`;
      return res.json({ path: filePath });
    });
  });

  app.post("/api/upload-category-image", (req, res) => {
    upload.single('image')(req, res, (err) => {
      if (err instanceof multer.MulterError) {
        return res.status(400).json({ error: `Multer error: ${err.message}` });
      } else if (err) {
        return res.status(500).json({ error: `Upload error: ${err.message}` });
      }
      if (!req.file) {
        return res.status(400).json({ error: "No file uploaded" });
      }
      const filePath = `/uploads/${req.file.filename}`;
      return res.json({ path: filePath });
    });
  });

  app.use("/api", (_req, res) => {
    res.status(404).json({ error: "API route not found" });
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const isHmrDisabled = process.env.DISABLE_HMR === "true";
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        allowedHosts: true,
        ...(isHmrDisabled ? { ws: false } : {}),
      },
      appType: "spa",
    });

    if (isHmrDisabled) {
      app.get("/@vite/client", async (req, res, next) => {
        try {
          const result = await vite.transformRequest("/@vite/client");
          if (!result) return next();
          const patched = result.code
            .replace(
              /transport\.connect\(createHMRHandler\(handleMessage\)\);?/,
              "/* HMR disabled: WebSocket transport disabled */"
            )
            .replace(
              /send\(payload\)\s*\{\s*this\.transport\.send\(payload\)\.catch\(\(err\)\s*=>\s*\{\s*this\.logger\.error\(err\);\s*\}\);\s*\}/,
              "send() { /* HMR disabled */ }"
            )
            .replace(
              /throw new Error\("send was called before connect"\);/,
              "return;"
            )
            .replace(
              /send\(data\)\s*\{\s*wsTransport\.send\(data\);\s*\}/,
              "send() {}"
            );
          res
            .status(200)
            .set({ "Content-Type": "application/javascript; charset=utf-8" })
            .send(patched);
        } catch (err) {
          next(err);
        }
      });
    }

    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
