import { SarvamAIClient } from "sarvamai";
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from "docx";
import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";

const apiKey = process.env.SARVAM_API_KEY;
if (!apiKey) {
  throw new Error("SARVAM_API_KEY is missing from environment.");
}

const inputJsonPath = path.resolve(process.argv[2] || "./meetings/irfan.mp3.mpeg.json");
const baseName = path.basename(inputJsonPath).replace(/\.[^.]+(\.[^.]+)*\.json$/i, "").replace(/\.json$/i, "");
const outputDocxPath = path.join(path.dirname(inputJsonPath), `${baseName}-meeting-notes.docx`);

const data = JSON.parse(await readFile(inputJsonPath, "utf8"));
const entries = data.diarized_transcript?.entries || [];

function formatTime(sec) {
  const m = Math.floor(sec / 60);
  const s = Math.floor(sec % 60);
  return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

const speakerLines = entries.length > 0
  ? entries.map((e) => `Speaker ${e.speaker_id} [${formatTime(e.start_time_seconds)}]: ${e.transcript}`)
  : [data.transcript || ""];

const fullSpeakerText = speakerLines.join("\n");

const client = new SarvamAIClient({ apiSubscriptionKey: apiKey });
console.log("Generating structured meeting notes with sarvam-105b...");

const completion = await client.chat.completions({
  model: "sarvam-105b",
  max_tokens: 8192,
  temperature: 0.2,
  messages: [
    {
      role: "system",
      content:
        "You are an expert executive meeting notetaker. The user will give you a Tanglish (Tamil + English code-mixed) meeting transcript with speaker labels. Analyze the full conversation and return ONLY valid JSON (no markdown fences) with these exact keys:\n" +
        '{\n  "title": "Short descriptive meeting title in English",\n  "summary": "3-5 sentence executive summary in clear English",\n  "key_points": ["point 1", "point 2"],\n  "decisions": ["decision 1"],\n  "action_items": ["Owner/Role: task description"],\n  "follow_ups": ["open question or next step"]\n}',
    },
    {
      role: "user",
      content: `Create structured English meeting notes from this transcript:\n\n${fullSpeakerText}`,
    },
  ],
});

const rawContent = completion.choices?.[0]?.message?.content || "";
if (!rawContent.trim()) {
  throw new Error(`Model returned empty content. Finish reason: ${completion.choices?.[0]?.finish_reason}`);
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

function addSection(children, heading, items) {
  if (!items || items.length === 0) return;
  children.push(new Paragraph({ text: heading, heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 } }));
  for (const item of items) {
    children.push(new Paragraph({ text: String(item), bullet: { level: 0 }, spacing: { after: 60 } }));
  }
}

const docChildren = [
  new Paragraph({ text: notes.title || `${baseName} — Meeting Notes`, heading: HeadingLevel.HEADING_1, spacing: { after: 120 } }),
  new Paragraph({
    children: [new TextRun({ text: `Source: ${path.basename(inputJsonPath).replace(/\.json$/i, "")}  |  Generated: ${new Date().toISOString().slice(0, 10)}`, color: "666666", size: 20 })],
    spacing: { after: 240 },
  }),
  new Paragraph({ text: "Executive Summary", heading: HeadingLevel.HEADING_2, spacing: { before: 120, after: 120 } }),
  new Paragraph({ text: notes.summary || "", spacing: { after: 180 } }),
];

addSection(docChildren, "Key Discussion Points", notes.key_points);
addSection(docChildren, "Decisions Made", notes.decisions);
addSection(docChildren, "Action Items", notes.action_items);
addSection(docChildren, "Open Questions & Follow-Ups", notes.follow_ups);

docChildren.push(new Paragraph({ text: "Full Speaker-Labeled Transcript", heading: HeadingLevel.HEADING_2, spacing: { before: 300, after: 120 } }));
for (const line of speakerLines) {
  const match = line.match(/^(Speaker \S+ \[\d{2}:\d{2}\]:)\s*(.*)$/);
  if (match) {
    docChildren.push(
      new Paragraph({
        children: [
          new TextRun({ text: `${match[1]} `, bold: true }),
          new TextRun({ text: match[2] }),
        ],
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

console.log(`Saved meeting notes to: ${outputDocxPath}`);
console.log("\n--- Summary Preview ---");
console.log(notes.summary);
