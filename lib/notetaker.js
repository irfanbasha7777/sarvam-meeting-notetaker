import { Document, Packer, Paragraph, TextRun, HeadingLevel } from "docx";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";

export const PRICING = {
  sttPerMinStandard: 0.49,     // ₹0.49/min (₹30/hr, billed per second)
  sttPerMinDiarized: 0.59,     // ₹0.59/min (Batch + Diarization)
  chatInputPerMillion: 15.0,   // ₹15 / 1M input tokens (sarvam-105b)
  chatOutputPerMillion: 60.0,  // ₹60 / 1M output tokens (sarvam-105b)
  defaultStartingCredits: 100.0,
};

const USAGE_FILE = path.resolve("./usage-log.json");

export function formatTime(sec) {
  const m = Math.floor((sec || 0) / 60);
  const s = Math.floor((sec || 0) % 60);
  return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

export function estimateDurationSeconds(data) {
  const entries = data.diarized_transcript?.entries;
  if (Array.isArray(entries) && entries.length > 0) {
    return entries[entries.length - 1].end_time_seconds || 0;
  }
  const timestamps = data.timestamps?.end_time_seconds;
  if (Array.isArray(timestamps) && timestamps.length > 0) {
    return timestamps[timestamps.length - 1] || 0;
  }
  return 0;
}

export function calculateCost({ durationSeconds = 0, withDiarization = true, promptTokens = 0, completionTokens = 0 }) {
  const minutes = durationSeconds / 60;
  const sttRate = withDiarization ? PRICING.sttPerMinDiarized : PRICING.sttPerMinStandard;
  const sttCost = minutes * sttRate;
  const chatCost =
    (promptTokens / 1_000_000) * PRICING.chatInputPerMillion +
    (completionTokens / 1_000_000) * PRICING.chatOutputPerMillion;
  return {
    minutes: Number(minutes.toFixed(2)),
    sttCost: Number(sttCost.toFixed(2)),
    chatCost: Number(chatCost.toFixed(2)),
    totalCost: Number((sttCost + chatCost).toFixed(2)),
  };
}

export async function readUsage() {
  try {
    const raw = await readFile(USAGE_FILE, "utf8");
    return JSON.parse(raw);
  } catch {
    // Seed with the initial irfan.mp3.mpeg job if its output exists
    const initial = {
      startingCreditsInr: PRICING.defaultStartingCredits,
      jobs: [],
    };
    try {
      const irfanJson = JSON.parse(await readFile(path.resolve("./meetings/irfan.mp3.mpeg.json"), "utf8"));
      const durationSeconds = estimateDurationSeconds(irfanJson);
      const cost = calculateCost({ durationSeconds, withDiarization: true, promptTokens: 8000, completionTokens: 1500 });
      initial.jobs.push({
        id: "seed-irfan",
        fileName: "irfan.mp3.mpeg",
        docxFile: "irfan-meeting-notes.docx",
        languageCode: "ta-IN",
        withDiarization: true,
        durationSeconds: Math.round(durationSeconds),
        ...cost,
        createdAt: "2026-12-06T17:29:00+05:30",
      });
    } catch {
      // No seed file present
    }
    await writeFile(USAGE_FILE, JSON.stringify(initial, null, 2));
    return initial;
  }
}

export async function recordUsage(jobEntry) {
  const usage = await readUsage();
  usage.jobs.unshift(jobEntry);
  await writeFile(USAGE_FILE, JSON.stringify(usage, null, 2));
  return summarizeUsage(usage);
}

export async function setStartingCredits(amount) {
  const usage = await readUsage();
  usage.startingCreditsInr = Number(amount);
  await writeFile(USAGE_FILE, JSON.stringify(usage, null, 2));
  return summarizeUsage(usage);
}

export function summarizeUsage(usage) {
  const totalSpent = usage.jobs.reduce((sum, j) => sum + (j.totalCost || 0), 0);
  const remaining = Math.max(0, Number((usage.startingCreditsInr - totalSpent).toFixed(2)));
  const estMinutesDiarized = Math.floor(remaining / PRICING.sttPerMinDiarized);
  const estMinutesStandard = Math.floor(remaining / PRICING.sttPerMinStandard);
  return {
    startingCreditsInr: usage.startingCreditsInr,
    totalSpentInr: Number(totalSpent.toFixed(2)),
    remainingCreditsInr: remaining,
    estMinutesRemaining: {
      withDiarization: estMinutesDiarized,
      withoutDiarization: estMinutesStandard,
    },
    pricing: PRICING,
    jobs: usage.jobs,
  };
}

export async function transcribeAudio(client, filePath, { languageCode = "ta-IN", mode = "codemix", withDiarization = true } = {}) {
  const outputDir = path.resolve("./meetings");
  await mkdir(outputDir, { recursive: true });

  const job = await client.speechToTextJob.createJob({
    model: "saaras:v4",
    languageCode,
    mode,
    withDiarization,
  });

  await job.uploadFiles([filePath]);
  await job.start();
  const status = await job.waitUntilComplete(5, 600);
  if (status.job_state !== "Completed") {
    throw new Error(`Transcription job ended with state: ${status.job_state}`);
  }

  const results = await job.getFileResults();
  if (results.failed.length > 0) {
    throw new Error(`Transcription failed: ${results.failed[0].error_message || "Unknown error"}`);
  }

  await job.downloadOutputs(outputDir);
  const audioName = path.basename(filePath);
  const expectedPath = path.join(outputDir, `${audioName}.json`);
  const fallbackPath = results.successful[0]?.output_file
    ? path.join(outputDir, results.successful[0].output_file)
    : expectedPath;

  let jsonPath = expectedPath;
  try {
    await readFile(expectedPath, "utf8");
  } catch {
    jsonPath = fallbackPath;
  }

  return { jobId: job.jobId, jsonPath };
}

export async function generateNotesFromJson(client, inputJsonPath) {
  const baseName = path.basename(inputJsonPath).replace(/\.[^.]+(\.[^.]+)*\.json$/i, "").replace(/\.json$/i, "");
  const outputDocxPath = path.join(path.dirname(inputJsonPath), `${baseName}-meeting-notes.docx`);

  const data = JSON.parse(await readFile(inputJsonPath, "utf8"));
  const entries = data.diarized_transcript?.entries || [];

  const speakerLines =
    entries.length > 0
      ? entries.map((e) => `Speaker ${e.speaker_id} [${formatTime(e.start_time_seconds)}]: ${e.transcript}`)
      : [data.transcript || ""];

  const completion = await client.chat.completions({
    model: "sarvam-105b",
    max_tokens: 8192,
    temperature: 0.2,
    messages: [
      {
        role: "system",
        content:
          "You are an expert executive meeting notetaker. The user will give you a meeting transcript (often Tamil + English / Tanglish or another Indian language) with speaker labels. Analyze the full conversation and return ONLY valid JSON (no markdown fences) with these exact keys:\n" +
          '{\n  "title": "Short descriptive meeting title in English",\n  "summary": "3-5 sentence executive summary in clear English",\n  "key_points": ["point 1", "point 2"],\n  "decisions": ["decision 1"],\n  "action_items": ["Owner/Role: task description"],\n  "follow_ups": ["open question or next step"]\n}',
      },
      {
        role: "user",
        content: `Create structured English meeting notes from this transcript:\n\n${speakerLines.join("\n")}`,
      },
    ],
  });

  const rawContent = completion.choices?.[0]?.message?.content || "";
  if (!rawContent.trim()) {
    throw new Error(`Model returned empty content (finish_reason: ${completion.choices?.[0]?.finish_reason})`);
  }

  let notes;
  try {
    const cleaned = rawContent.replace(/^```json\s*/i, "").replace(/```\s*$/i, "").trim();
    notes = JSON.parse(cleaned);
  } catch {
    notes = {
      title: `${baseName} — Meeting Notes`,
      summary: rawContent,
      key_points: [],
      decisions: [],
      action_items: [],
      follow_ups: [],
    };
  }

  const docChildren = [
    new Paragraph({ text: notes.title || `${baseName} — Meeting Notes`, heading: HeadingLevel.HEADING_1, spacing: { after: 120 } }),
    new Paragraph({
      children: [
        new TextRun({
          text: `Source: ${path.basename(inputJsonPath).replace(/\.json$/i, "")}  |  Generated: ${new Date().toISOString().slice(0, 10)}`,
          color: "666666",
          size: 20,
        }),
      ],
      spacing: { after: 240 },
    }),
    new Paragraph({ text: "Executive Summary", heading: HeadingLevel.HEADING_2, spacing: { before: 120, after: 120 } }),
    new Paragraph({ text: notes.summary || "", spacing: { after: 180 } }),
  ];

  const addSection = (heading, items) => {
    if (!items || items.length === 0) return;
    docChildren.push(new Paragraph({ text: heading, heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 } }));
    for (const item of items) {
      docChildren.push(new Paragraph({ text: String(item), bullet: { level: 0 }, spacing: { after: 60 } }));
    }
  };

  addSection("Key Discussion Points", notes.key_points);
  addSection("Decisions Made", notes.decisions);
  addSection("Action Items", notes.action_items);
  addSection("Open Questions & Follow-Ups", notes.follow_ups);

  docChildren.push(new Paragraph({ text: "Full Speaker-Labeled Transcript", heading: HeadingLevel.HEADING_2, spacing: { before: 300, after: 120 } }));
  for (const line of speakerLines) {
    const match = line.match(/^(Speaker \S+ \[\d{2}:\d{2}\]:)\s*(.*)$/);
    if (match) {
      docChildren.push(
        new Paragraph({
          children: [new TextRun({ text: `${match[1]} `, bold: true }), new TextRun({ text: match[2] })],
          spacing: { after: 80 },
        })
      );
    } else {
      docChildren.push(new Paragraph({ text: line, spacing: { after: 80 } }));
    }
  }

  const doc = new Document({ sections: [{ children: docChildren }] });
  const buffer = await Packer.toBuffer(doc);
  await writeFile(outputDocxPath, buffer);

  return {
    notes,
    docxFile: path.basename(outputDocxPath),
    outputDocxPath,
    speakerLines,
    durationSeconds: estimateDurationSeconds(data),
    chatUsage: {
      promptTokens: completion.usage?.prompt_tokens || 0,
      completionTokens: completion.usage?.completion_tokens || 0,
    },
  };
}
