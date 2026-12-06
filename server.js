import express from "express";
import multer from "multer";
import { SarvamAIClient } from "sarvamai";
import { mkdir, readdir, access } from "node:fs/promises";
import path from "node:path";

try {
  process.loadEnvFile();
} catch {
  // .env is optional in production (e.g., Render injects env vars directly)
}
import {
  transcribeAudio,
  generateNotesFromJson,
  getDocxFromNotion,
  calculateCost,
  readUsage,
  recordUsage,
  setStartingCredits,
  summarizeUsage,
} from "./lib/notetaker.js";

const apiKey = process.env.SARVAM_API_KEY;
if (!apiKey) {
  throw new Error("SARVAM_API_KEY is missing from environment.");
}

const rawVoiceDir = path.resolve("./Raw Voice");
const meetingsDir = path.resolve("./meetings");
await mkdir(rawVoiceDir, { recursive: true });
await mkdir(meetingsDir, { recursive: true });

const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, rawVoiceDir),
  filename: (_req, file, cb) => cb(null, `${Date.now()}-${file.originalname.replace(/[^a-zA-Z0-9._-]/g, "_")}`),
});
const upload = multer({ storage });

const app = express();
app.use(express.json());
app.use(express.static(path.resolve("./public")));

app.get("/api/usage", async (_req, res) => {
  try {
    const usage = await readUsage();
    res.json(summarizeUsage(usage));
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/usage/credits", async (req, res) => {
  try {
    const amount = Number(req.body?.startingCreditsInr);
    if (!Number.isFinite(amount) || amount < 0) {
      return res.status(400).json({ error: "Invalid credit amount" });
    }
    res.json(await setStartingCredits(amount));
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get("/api/meetings", async (_req, res) => {
  try {
    const files = await readdir(meetingsDir);
    const docxFiles = files.filter((f) => f.endsWith(".docx"));
    res.json({ files: docxFiles });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get("/api/meetings/:file", async (req, res) => {
  const safeName = path.basename(req.params.file);
  const localPath = path.join(meetingsDir, safeName);
  try {
    await access(localPath);
    return res.download(localPath);
  } catch {
    try {
      const buffer = await getDocxFromNotion(safeName);
      if (!buffer) return res.status(404).json({ error: "Meeting notes not found." });
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      res.setHeader("Content-Disposition", `attachment; filename="${safeName}"`);
      return res.send(buffer);
    } catch (err) {
      return res.status(500).json({ error: err.message });
    }
  }
});

app.post("/api/transcribe", upload.single("audio"), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: "No audio file uploaded." });
    }

    const languageCode = req.body.languageCode || "ta-IN";
    const mode = req.body.mode || "codemix";
    const withDiarization = req.body.withDiarization !== "false";

    const client = new SarvamAIClient({ apiSubscriptionKey: apiKey });
    const { jobId, jsonPath } = await transcribeAudio(client, req.file.path, {
      languageCode,
      mode,
      withDiarization,
    });

    const result = await generateNotesFromJson(client, jsonPath);
    const cost = calculateCost({
      durationSeconds: result.durationSeconds,
      withDiarization,
      promptTokens: result.chatUsage.promptTokens,
      completionTokens: result.chatUsage.completionTokens,
    });

    const usageSummary = await recordUsage(
      {
        id: jobId,
        fileName: req.file.originalname,
        docxFile: result.docxFile,
        languageCode,
        withDiarization,
        durationSeconds: Math.round(result.durationSeconds),
        ...cost,
        createdAt: new Date().toISOString(),
      },
      { notes: result.notes, speakerLines: result.speakerLines }
    );

    res.json({
      notes: result.notes,
      docxFile: result.docxFile,
      downloadUrl: `/api/meetings/${encodeURIComponent(result.docxFile)}`,
      speakerLines: result.speakerLines,
      cost,
      usage: usageSummary,
    });
  } catch (err) {
    console.error("Transcription error:", err);
    res.status(500).json({ error: err.message || "Transcription failed" });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Sarvam Meeting Notetaker running at http://localhost:${PORT}`);
});
