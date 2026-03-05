import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import { ChatGoogleGenerativeAI } from "@langchain/google-genai";
import { HumanMessage, SystemMessage } from "@langchain/core/messages";

dotenv.config();
const geminiModel = process.env.GEMINI_MODEL || "gemini-2.0-flash";

type CopilotAction =
  | {
      type: "write_lines_to_selection";
      lines: string[];
    }
  | {
      type: "create_sheet";
      sheetName: string;
    }
  | {
      type: "write_table";
      sheetName?: string;
      startCell?: string;
      values: (string | number | boolean | null)[][];
      includeHeaderStyle?: boolean;
    }
  | {
      type: "create_report_sheet";
      sheetName: string;
      title: string;
      summary?: string[];
      table?: (string | number | boolean | null)[][];
      themeColor?: string;
    };

type AnalyzeSuccessResponse = {
  analysis: string;
  actions: CopilotAction[];
};

const app = express();
app.use(cors());
app.use(express.json());

const model = new ChatGoogleGenerativeAI({
  apiKey: process.env.GEMINI_API_KEY,
  model: geminiModel,
});

const DEFAULT_SYSTEM_PROMPT = `You are an Excel copilot.
You can ask the client to perform worksheet actions.
If the user asks to write into cells, create sheets, generate a report, build a report with UI/colors, or populate data, include suitable actions.

Return ONLY valid JSON with this exact shape:
{
  "analysis": "short assistant response for chat",
  "actions": [
    {
      "type": "write_lines_to_selection",
      "lines": ["line 1", "line 2"]
    },
    {
      "type": "create_sheet",
      "sheetName": "Report"
    },
    {
      "type": "write_table",
      "sheetName": "Report",
      "startCell": "A1",
      "values": [["Header1","Header2"],["A",10]],
      "includeHeaderStyle": true
    },
    {
      "type": "create_report_sheet",
      "sheetName": "Executive Report",
      "title": "Sales Performance Report",
      "summary": ["Key point 1", "Key point 2"],
      "table": [["Metric","Value"],["Revenue",120000]],
      "themeColor": "#0F5FD6"
    }
  ]
}

Rules:
- If no worksheet change is needed, return "actions": [].
- Keep analysis concise and useful.
- Use only the action types and fields above.
- If the user asks to edit/modify/update existing data, prefer current active sheet and selected range.
- Do not create a new sheet for edit/update requests unless user explicitly asks to create one.
- Do not include markdown fences or extra commentary outside JSON.`;

app.post("/analyze", async (req: any, res: any) => {
  try {
    if (!process.env.GEMINI_API_KEY || process.env.GEMINI_API_KEY === "YOUR_GEMINI_KEY") {
      return res.status(500).json({ error: "GEMINI_API_KEY is not configured in server/.env" });
    }

    const { data, prompt, systemPrompt } = req.body;

    if (!Array.isArray(data)) {
      return res.status(400).json({ error: "Invalid data payload. Expected an array." });
    }

    const formattedData = JSON.stringify(data);

    const finalSystemPrompt =
      typeof systemPrompt === "string" && systemPrompt.trim().length > 0
        ? `${DEFAULT_SYSTEM_PROMPT}\n\nAdditional instructions:\n${systemPrompt.trim()}`
        : DEFAULT_SYSTEM_PROMPT;

    const finalUserPrompt =
      typeof prompt === "string" && prompt.trim().length > 0
        ? prompt.trim()
        : "Analyze this range and provide a concise summary with key patterns and anomalies.";

    const messages = [
      new SystemMessage(finalSystemPrompt),
      new HumanMessage(`${finalUserPrompt}\n\nExcel range values:\n${formattedData}`),
    ];

    const response = await model.invoke(messages);
    const rawContent =
      typeof response.content === "string" ? response.content : JSON.stringify(response.content);

    const parsed = parseModelResponse(rawContent);
    return res.json(parsed);
  } catch (err: any) {
    console.error(err);
    const statusCode = typeof err?.status === "number" ? err.status : 500;
    const upstreamMessage =
      err?.response?.data?.error?.message ||
      err?.error?.message ||
      err?.message ||
      "AI processing failed.";

    if (statusCode === 404 || /requested resource|not found/i.test(String(upstreamMessage))) {
      return res.status(502).json({
        error: `Gemini resource not found for model "${geminiModel}". Set GEMINI_MODEL in server/.env to a valid model for your key.`,
        details: upstreamMessage,
      });
    }

    return res.status(statusCode).json({ error: upstreamMessage });
  }
});

function parseModelResponse(rawContent: string): AnalyzeSuccessResponse {
  const extractedJson = extractJsonPayload(rawContent);
  if (!extractedJson) {
    return { analysis: rawContent.trim(), actions: [] };
  }

  try {
    const parsed = JSON.parse(extractedJson);
    const analysis =
      typeof parsed?.analysis === "string" && parsed.analysis.trim().length > 0
        ? parsed.analysis.trim()
        : "Completed.";

    const actions = sanitizeActions(parsed?.actions);
    return { analysis, actions };
  } catch {
    return { analysis: rawContent.trim(), actions: [] };
  }
}

function extractJsonPayload(rawContent: string): string | null {
  const trimmed = rawContent.trim();
  if (trimmed.startsWith("{") && trimmed.endsWith("}")) {
    return trimmed;
  }

  const fenced = trimmed.match(/```json\s*([\s\S]*?)```/i) || trimmed.match(/```\s*([\s\S]*?)```/i);
  if (fenced?.[1]) {
    return fenced[1].trim();
  }

  const firstBrace = trimmed.indexOf("{");
  const lastBrace = trimmed.lastIndexOf("}");
  if (firstBrace >= 0 && lastBrace > firstBrace) {
    return trimmed.slice(firstBrace, lastBrace + 1);
  }

  return null;
}

function sanitizeActions(value: unknown): CopilotAction[] {
  if (!Array.isArray(value)) {
    return [];
  }

  const actions: CopilotAction[] = [];

  for (const action of value) {
    if (!action || typeof action !== "object") {
      continue;
    }

    const item: any = action;

    if (item.type === "write_lines_to_selection" && Array.isArray(item.lines)) {
      const lines = item.lines
        .map((line: unknown) => String(line ?? "").trim())
        .filter((line: string) => line.length > 0);

      if (lines.length > 0) {
        actions.push({ type: "write_lines_to_selection", lines });
      }
      continue;
    }

    if (item.type === "create_sheet" && typeof item.sheetName === "string" && item.sheetName.trim()) {
      actions.push({ type: "create_sheet", sheetName: item.sheetName.trim().slice(0, 31) });
      continue;
    }

    if (item.type === "write_table" && Array.isArray(item.values) && item.values.length > 0) {
      const values = normalizeTable(item.values);
      if (values.length > 0 && values[0].length > 0) {
        actions.push({
          type: "write_table",
          sheetName: typeof item.sheetName === "string" ? item.sheetName.trim().slice(0, 31) : undefined,
          startCell: typeof item.startCell === "string" ? item.startCell.trim().toUpperCase() : undefined,
          values,
          includeHeaderStyle: Boolean(item.includeHeaderStyle),
        });
      }
      continue;
    }

    if (
      item.type === "create_report_sheet" &&
      typeof item.sheetName === "string" &&
      item.sheetName.trim() &&
      typeof item.title === "string" &&
      item.title.trim()
    ) {
      actions.push({
        type: "create_report_sheet",
        sheetName: item.sheetName.trim().slice(0, 31),
        title: item.title.trim(),
        summary: Array.isArray(item.summary)
          ? item.summary.map((line: unknown) => String(line ?? "").trim()).filter((line: string) => line.length > 0)
          : undefined,
        table: Array.isArray(item.table) ? normalizeTable(item.table) : undefined,
        themeColor: typeof item.themeColor === "string" ? item.themeColor.trim() : undefined,
      });
    }
  }

  return actions;
}

function normalizeTable(rows: unknown[]): (string | number | boolean | null)[][] {
  const normalizedRows = rows
    .filter((row) => Array.isArray(row))
    .map((row) =>
      (row as unknown[]).map((cell) => {
        if (typeof cell === "string" || typeof cell === "number" || typeof cell === "boolean") {
          return cell;
        }

        if (cell === null || cell === undefined) {
          return null;
        }

        return String(cell);
      })
    )
    .filter((row) => row.length > 0);

  if (normalizedRows.length === 0) {
    return [];
  }

  const maxWidth = Math.max(...normalizedRows.map((row) => row.length));
  return normalizedRows.map((row) => {
    const padded = [...row];
    while (padded.length < maxWidth) {
      padded.push(null);
    }
    return padded;
  });
}

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => {
  console.log(`AI server running on port ${PORT} using model ${geminiModel}`);
});
