import { execFileSync } from "node:child_process";
import { randomUUID } from "node:crypto";
import { mkdir, writeFile, unlink, appendFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { existsSync, accessSync, constants } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const PLUGIN_NAME = "opencode-docx-auto-converter";
const DIAG_LOG = "/tmp/opencode-docx-converter-diag.log";
const diag = (msg) => appendFile(DIAG_LOG, `[${Date.now()}] ${msg}\n`).catch(() => {});

// MIME types that markitdown can convert but the model API can't handle
const CONVERTIBLE_MIME_TYPES = new Set([
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document", // .docx
  "application/msword", // .doc
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", // .xlsx
  "application/vnd.ms-excel", // .xls
  "application/vnd.openxmlformats-officedocument.presentationml.presentation", // .pptx
  "application/vnd.ms-powerpoint", // .ppt
]);

const MARKITDOWN_CMD = "markitdown";

function isConvertibleFile(part) {
  if (part.type !== "file") return false;
  const mime = part.mime?.toLowerCase() ?? "";
  return CONVERTIBLE_MIME_TYPES.has(mime);
}

function getExtensionForMime(mime) {
  const map = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/msword": ".doc",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-excel": ".xls",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "application/vnd.ms-powerpoint": ".ppt",
  };
  return map[mime.toLowerCase()] ?? ".bin";
}

/**
 * Convert a file to markdown using markitdown CLI.
 * Returns null on failure instead of throwing.
 */
function tryConvertFile(filePath) {
  diag(`tryConvertFile: ${MARKITDOWN_CMD} ${filePath}`);
  try {
    const output = execFileSync(MARKITDOWN_CMD, [filePath], {
      encoding: "utf-8",
      maxBuffer: 50 * 1024 * 1024,
      timeout: 30000,
    });
    diag(`tryConvertFile: success, ${output.length} chars`);
    return output;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    diag(`tryConvertFile FAILED: ${msg}`);
    return null;
  }
}

function parseBase64DataUrl(dataUrl) {
  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return null;
  try {
    return { mime: match[1], data: Buffer.from(match[2], "base64") };
  } catch {
    return null;
  }
}

async function ensureTempDir(baseDir) {
  const dir = join(baseDir, "docx-converter-temp");
  await mkdir(dir, { recursive: true });
  return dir;
}

/**
 * Process all convertible file parts: convert them to markdown text.
 * ALWAYS returns an entry for each part, even if conversion fails
 * (with a fallback message). This ensures file parts are always removed
 * from the message.
 */
async function processParts(convertibleParts, tempDir, log) {
  const results = [];

  for (const part of convertibleParts) {
    const url = part.url;
    const fileName = part.name || part.filename || "file";

    if (!url) {
      results.push({
        id: part.id,
        text: `[Failed to convert ${fileName}: no URL in part]`,
        success: false,
      });
      continue;
    }

    try {
      let filePath;
      let isTemp = false;

      if (url.startsWith("file://")) {
        filePath = fileURLToPath(url);
        if (!existsSync(filePath)) {
          results.push({
            id: part.id,
            text: `[Failed to convert ${fileName}: file not found at ${filePath}]`,
            success: false,
          });
          continue;
        }
      } else if (url.startsWith("data:")) {
        const parsed = parseBase64DataUrl(url);
        if (!parsed) {
          results.push({
            id: part.id,
            text: `[Failed to convert ${fileName}: could not decode base64 data]`,
            success: false,
          });
          continue;
        }
        const ext = getExtensionForMime(parsed.mime);
        filePath = join(tempDir, `${randomUUID()}${ext}`);
        await writeFile(filePath, parsed.data);
        isTemp = true;
      } else if (url.startsWith("http://") || url.startsWith("https://")) {
        results.push({
          id: part.id,
          text: `[Cannot convert ${fileName}: remote URLs not supported]`,
          success: false,
        });
        continue;
      } else {
        results.push({
          id: part.id,
          text: `[Cannot convert ${fileName}: unsupported URL scheme]`,
          success: false,
        });
        continue;
      }

      const markdown = tryConvertFile(filePath);

      if (isTemp) {
        unlink(filePath).catch(() => {});
      }

      if (markdown !== null) {
        const header = `> **Converted from ${fileName}**\n\n`;
        results.push({
          id: part.id,
          text: header + markdown.trim(),
          success: true,
          originalUrl: url,
        });
        log(`Converted: ${fileName}`);
      } else {
        results.push({
          id: part.id,
          text: `[Failed to convert ${fileName} to text - markitdown error. The file was removed to prevent API rejection.]`,
          success: false,
        });
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      log(`Unexpected error converting ${fileName}: ${msg}`);
      results.push({
        id: part.id,
        text: `[Failed to convert ${fileName}: ${msg}]`,
        success: false,
      });
    }
  }

  return results;
}

/**
 * Given original parts and conversion results, produce new parts with:
 * - Converted file parts replaced by text
 * - A summary of what was converted
 * - Failed conversions replaced by error text (so file parts don't reach the API)
 */
function buildConvertedParts(originalParts, convertedEntries, sessionID, messageID) {
  if (convertedEntries.length === 0) return originalParts;

  const convertedIds = new Set(convertedEntries.map((c) => c.id));
  const successful = convertedEntries.filter((c) => c.success);
  const failedOnly = convertedEntries.filter((c) => !c.success);

  // Remove all convertible file parts (both successful and failed)
  const remainingParts = originalParts.filter(
    (part) => !(part.type === "file" && convertedIds.has(part.id))
  );

  // Build report text
  const reportParts = [];

  if (successful.length > 0) {
    const fileNames = successful.map((c) => {
      const firstLine = c.text.split("\n")[0];
      // Extract filename from the "> **Converted from xxx**" header
      return firstLine.replace("> **Converted from ", "").replace("**", "");
    });
    reportParts.push(
      `I've converted the following attached Office file(s) to markdown:\n- ${fileNames.join("\n- ")}\n\n`
    );
    reportParts.push(successful.map((c) => c.text).join("\n\n---\n\n"));
  }

  if (failedOnly.length > 0) {
    reportParts.push(
      "\n\n---\n\nThe following file(s) could not be converted:\n" +
        failedOnly.map((c) => `- ${c.text}`).join("\n")
    );
  }

  const combinedContent = reportParts.join("");

  // Append to existing text part or create new one
  const textPartIndex = remainingParts.findIndex((p) => p.type === "text");
  if (textPartIndex !== -1) {
    remainingParts[textPartIndex] = {
      ...remainingParts[textPartIndex],
      text: remainingParts[textPartIndex].text
        ? remainingParts[textPartIndex].text + "\n\n" + combinedContent
        : combinedContent,
    };
  } else {
    remainingParts.unshift({
      id: `converted-${randomUUID()}`,
      type: "text",
      text: combinedContent,
      synthetic: true,
      sessionID,
      messageID,
    });
  }

  return remainingParts;
}

/**
 * V2 port: the V1 `experimental.chat.messages.transform` safety-net hook is
 * now the primary (and only) hook, registered as ctx.session.hook("context")
 * editing event.messages. The V1 `chat.message` early hook has no documented
 * prompt-hook part shape, and the context hook catches every path before a
 * model request, so the early hook is dropped rather than guessed.
 */
export default {
  id: "opencode-docx-auto-converter",
  setup: async (ctx) => {
    const _proj = ctx.location?.directory;
  const baseDir = (() => {
    try {
      if (!_proj || _proj === "/" || !existsSync(_proj)) return tmpdir();
      accessSync(_proj, constants.W_OK);
      return _proj;
    } catch { return tmpdir(); }
  })();
    const log = (msg) => diag(`[${PLUGIN_NAME}] ${msg}`);

    diag("Plugin initializing (V2)...");
    try {
      const which = execFileSync("which", ["markitdown"], { encoding: "utf-8" }).trim();
      diag(`markitdown found at: ${which}`);
    } catch {
      diag(`markitdown NOT found in PATH! PATH=${process.env.PATH || "(empty)"}`);
    }

    const tempDir = await ensureTempDir(baseDir);
    diag(`Temp directory: ${tempDir}`);

    await ctx.session.hook("context", async (event) => {
      try {
        const messages = event.messages;
        if (!messages || messages.length === 0) return;

        // Find the last user message
        let lastUserIndex = -1;
        for (let i = messages.length - 1; i >= 0; i--) {
          if (messages[i].info?.role === "user") {
            lastUserIndex = i;
            break;
          }
        }
        if (lastUserIndex === -1) return;

        const lastUserMessage = messages[lastUserIndex];
        const convertibleParts = (lastUserMessage.parts ?? []).filter(isConvertibleFile);
        if (convertibleParts.length === 0) return;

        log(`Found ${convertibleParts.length} unconverted Office file(s) in message`);

        const convertedEntries = await processParts(convertibleParts, tempDir, log);
        if (convertedEntries.length === 0) return;

        messages[lastUserIndex] = {
          ...lastUserMessage,
          parts: buildConvertedParts(
            lastUserMessage.parts,
            convertedEntries,
            lastUserMessage.info.sessionID,
            lastUserMessage.info.id
          ),
        };

        const successCount = convertedEntries.filter((c) => c.success).length;
        log(`Replaced ${successCount}/${convertedEntries.length} file(s) with markdown`);
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        log(`ERROR: ${msg}`);
      }
    });
  },
};
