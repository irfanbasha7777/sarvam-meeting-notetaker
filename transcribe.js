import { SarvamAIClient } from "sarvamai";
import { readdir, readFile, mkdir } from "node:fs/promises";
import path from "node:path";

const apiKey = process.env.SARVAM_API_KEY;
if (!apiKey) {
  throw new Error("SARVAM_API_KEY is missing from environment.");
}

const rawVoiceDir = path.resolve("./Raw Voice");
const outputDir = path.resolve("./meetings");
await mkdir(outputDir, { recursive: true });

const files = await readdir(rawVoiceDir);
const audioFile = files.find((f) => /\.(mp3|mpeg|wav|m4a|ogg|flac|aac)$/i.test(f));
if (!audioFile) {
  throw new Error(`No audio file found in ${rawVoiceDir}`);
}

const filePath = path.join(rawVoiceDir, audioFile);
console.log(`Transcribing: ${audioFile}`);

const client = new SarvamAIClient({ apiSubscriptionKey: apiKey });

const job = await client.speechToTextJob.createJob({
  model: "saaras:v4",
  languageCode: "ta-IN",
  mode: "codemix",
  withDiarization: true,
});
console.log(`Job created: ${job.jobId}`);

await job.uploadFiles([filePath]);
console.log("Uploaded audio. Starting job...");

await job.start();
const status = await job.waitUntilComplete(5, 600);
console.log(`Job finished with state: ${status.job_state}`);

const results = await job.getFileResults();
if (results.failed.length > 0) {
  console.error("Failed files:", results.failed);
  process.exit(1);
}

await job.downloadOutputs(outputDir);
const downloadedPath = path.join(outputDir, `${audioFile}.json`);
const fallbackPath = results.successful[0]?.output_file
  ? path.join(outputDir, results.successful[0].output_file)
  : null;
const outPath = await readFile(downloadedPath, "utf8")
  .catch(() => (fallbackPath ? readFile(fallbackPath, "utf8") : Promise.reject(new Error("Output file not found"))));
const json = JSON.parse(outPath);
console.log("\n--- Transcript ---");
console.log(json.transcript ?? JSON.stringify(json, null, 2));
