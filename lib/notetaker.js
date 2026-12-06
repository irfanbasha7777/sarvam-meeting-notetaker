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
const DEFAULT_NOTION_DB_ID = "42e2f0c8-b9ae-817f-a3c9-dfd6907eb3d1";
const NOTION_VERSION = "2022-06-28";

function getNotionConfig() {
  const token = process.env.NOTION_TOKEN;
  const dbId = process.env.NOTION_DATABASE_ID || DEFAULT_NOTION_DB_ID;
  return token ? { token, dbId } : null;
}

async function notionFetch(endpoint, token, options = {}) {
  const res = await fetch(`https://api.notion.com/v1${endpoint}`, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      "Notion-Version": NOTION_VERSION,
      "Content-Type": "application/json",
      ...(options.headers || {}),
    },
  });
  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`Notion API ${res.status}: ${errText}`);
  }
  return res.json();
}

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

export async function buildDocxBuffer({ title, sourceName, notes, speakerLines = [] }) {
  const docChildren = [
    new Paragraph({ text: title || `${sourceName} — Meeting Notes`, heading: HeadingLevel.HEADING_1, spacing: { after: 120 } }),
    new Paragraph({
      children: [
        new TextRun({
          text: `Source: ${sourceName}  |  Generated: ${new Date().toISOString().slice(0, 10)}`,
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
  return Packer.toBuffer(doc);
}

async function readLocalUsage() {
  try {
    const raw = await readFile(USAGE_FILE, "utf8");
    return JSON.parse(raw);
  } catch {
    const initial = { startingCreditsInr: PRICING.defaultStartingCredits, jobs: [] };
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
    await writeFile(USAGE_FILE, JSON.stringify(initial, null, 2)).catch(() => {});
    return initial;
  }
}

export async function readUsage() {
  const local = await readLocalUsage();
  const notion = getNotionConfig();
  if (!notion) return local;

  try {
    const data = await notionFetch(`/databases/${notion.dbId}/query`, notion.token, {
      method: "POST",
      body: JSON.stringify({
        sorts: [{ timestamp: "created_time", direction: "descending" }],
      }),
    });
    const jobs = (data.results || []).map((page) => {
      const p = page.properties || {};
      return {
        id: page.id,
        fileName: p["File Name"]?.title?.[0]?.plain_text || "Unknown",
        docxFile: p["Docx File"]?.rich_text?.[0]?.plain_text || "",
        languageCode: p["Language"]?.rich_text?.[0]?.plain_text || "ta-IN",
        minutes: p["Duration Min"]?.number || 0,
        totalCost: p["Total Cost"]?.number || 0,
        sttCost: p["STT Cost"]?.number || 0,
        chatCost: p["Chat Cost"]?.number || 0,
        createdAt: page.created_time,
      };
    });
    return { startingCreditsInr: local.startingCreditsInr, jobs };
  } catch (err) {
    console.error("Notion readUsage fallback to local:", err.message);
    return local;
  }
}

export async function recordUsage(jobEntry, payload = null) {
  const local = await readLocalUsage();
  local.jobs.unshift(jobEntry);
  await writeFile(USAGE_FILE, JSON.stringify(local, null, 2)).catch(() => {});

  const notion = getNotionConfig();
  if (notion) {
    const children = [];
    if (payload) {
      const jsonStr = JSON.stringify(payload);
      const chunks = jsonStr.match(/.{1,1800}/gs) || [];
      for (const chunk of chunks.slice(0, 90)) {
        children.push({
          object: "block",
          type: "code",
          code: {
            language: "json",
            rich_text: [{ type: "text", text: { content: chunk } }],
          },
        });
      }
    }

    await notionFetch("/pages", notion.token, {
      method: "POST",
      body: JSON.stringify({
        parent: { database_id: notion.dbId },
        properties: {
          "File Name": { title: [{ text: { content: String(jobEntry.fileName).slice(0, 200) } }] },
          "Docx File": { rich_text: [{ text: { content: String(jobEntry.docxFile).slice(0, 200) } }] },
          "Language": { rich_text: [{ text: { content: String(jobEntry.languageCode || "ta-IN") } }] },
          "Duration Min": { number: Number(jobEntry.minutes || 0) },
          "Total Cost": { number: Number(jobEntry.totalCost || 0) },
          "STT Cost": { number: Number(jobEntry.sttCost || 0) },
          "Chat Cost": { number: Number(jobEntry.chatCost || 0) },
        },
        ...(children.length > 0 ? { children } : {}),
      }),
    });
  }

  return summarizeUsage(await readUsage());
}

export async function getDocxFromNotion(docxFile) {
  const notion = getNotionConfig();
  if (!notion) return null;

  const query = await notionFetch(`/databases/${notion.dbId}/query`, notion.token, {
    method: "POST",
    body: JSON.stringify({
      filter: { property: "Docx File", rich_text: { equals: docxFile } },
      page_size: 1,
    }),
  });

  const page = query.results?.[0];
  if (!page) return null;

  const blocks = await notionFetch(`/blocks/${page.id}/children?page_size=100`, notion.token, { method: "GET" });
  const rawJson = (blocks.results || [])
    .filter((b) => b.type === "code")
    .map((b) => (b.code?.rich_text || []).map((t) => t.plain_text).join(""))
    .join("");

  if (!rawJson) return null;
  const parsed = JSON.parse(rawJson);
  const fileName = page.properties?.["File Name"]?.title?.[0]?.plain_text || docxFile;
  return buildDocxBuffer({
    title: parsed.notes?.title,
    sourceName: fileName,
    notes: parsed.notes || {},
    speakerLines: parsed.speakerLines || [],
  });
}

export async function setStartingCredits(amount) {
  const local = await readLocalUsage();
  local.startingCreditsInr = Number(amount);
  await writeFile(USAGE_FILE, JSON.stringify(local, null, 2)).catch(() => {});
  return summarizeUsage(await readUsage());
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

  const buffer = await buildDocxBuffer({
    title: notes.title,
    sourceName: path.basename(inputJsonPath).replace(/\.json$/i, ""),
    notes,
    speakerLines,
  });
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
