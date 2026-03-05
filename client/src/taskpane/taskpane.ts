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

type AnalyzeResponse = {
  analysis?: string;
  actions?: CopilotAction[];
  error?: string;
};

type StatusTone = "default" | "busy" | "error";

const SYSTEM_PROMPT =
  "You are an Excel copilot. You can suggest and trigger actions that write into cells, create sheets, and build formatted reports when user asks.";

let chatStream: HTMLElement;
let promptInput: HTMLTextAreaElement;
let sendButton: HTMLButtonElement;
let analyzeSelectionButton: HTMLButtonElement;
let writeToCellsButton: HTMLButtonElement;
let clearChatButton: HTMLButtonElement;
let statusPill: HTMLElement;
let typingIndicator: HTMLElement | null = null;
let latestRangeValues: unknown[][] | null = null;
let latestAssistantResponse = "";

Office.onReady(() => {
  chatStream = getElement<HTMLElement>("chatStream");
  promptInput = getElement<HTMLTextAreaElement>("promptInput");
  sendButton = getElement<HTMLButtonElement>("sendButton");
  analyzeSelectionButton = getElement<HTMLButtonElement>("analyzeSelectionButton");
  writeToCellsButton = getElement<HTMLButtonElement>("writeToCellsButton");
  clearChatButton = getElement<HTMLButtonElement>("clearChatButton");
  statusPill = getElement<HTMLElement>("statusPill");

  getElement<HTMLFormElement>("chatForm").addEventListener("submit", onSubmit);
  analyzeSelectionButton.addEventListener("click", () => void runAnalysis("Analyze this selected range."));
  writeToCellsButton.addEventListener("click", () => void writeLatestResponseToCells());
  clearChatButton.addEventListener("click", clearChat);
  promptInput.addEventListener("keydown", onComposerKeydown);
});

function getElement<T extends HTMLElement>(id: string): T {
  const element = document.getElementById(id);
  if (!element) {
    throw new Error(`Missing required element: ${id}`);
  }
  return element as T;
}

function onComposerKeydown(event: KeyboardEvent): void {
  if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault();
    void onSubmit();
  }
}

async function onSubmit(event?: Event): Promise<void> {
  event?.preventDefault();

  const prompt = promptInput.value.trim();
  if (!prompt) {
    return;
  }

  addMessage("user", prompt);
  promptInput.value = "";

  await runAnalysis(prompt);
}

async function runAnalysis(userPrompt: string): Promise<void> {
  setBusy(true);
  setStatus("Reading selection", "busy");

  try {
    const data = await getSelectedRangeValues();
    latestRangeValues = data;

    showTypingIndicator();
    setStatus("Thinking", "busy");

    const result = await requestAnalysis(data, userPrompt);

    hideTypingIndicator();

    if (result.error) {
      addMessage("error", `Error: ${result.error}`);
      setStatus("Error", "error");
      return;
    }

    const responseText =
      typeof result.analysis === "string" && result.analysis.trim().length > 0
        ? result.analysis.trim()
        : "No analysis was returned. Please try again with a different prompt.";

    addMessage("assistant", responseText);
    latestAssistantResponse = responseText;

    const modelActions = Array.isArray(result.actions) ? result.actions : [];
    let plannedActions = applyActionPolicy(modelActions, userPrompt);
    if (plannedActions.length === 0 && shouldAutoApplyToSheet(userPrompt)) {
      plannedActions = buildFallbackActions(userPrompt, responseText);
      if (plannedActions.length > 0) {
        addMessage("system", "No structured actions returned. Applied smart fallback actions on worksheet.");
      }
    }

    if (plannedActions.length > 0) {
      setStatus("Applying Excel actions", "busy");
      await executeCopilotActions(plannedActions);
    }

    setStatus("Ready", "default");
  } catch (error) {
    hideTypingIndicator();
    const message = error instanceof Error ? error.message : "Something went wrong.";
    addMessage("error", message);
    setStatus("Error", "error");
  } finally {
    setBusy(false);
  }
}

function applyActionPolicy(actions: CopilotAction[], userPrompt: string): CopilotAction[] {
  const isEditIntent = /\b(edit|update|modify|change|fix|correct|replace|rewrite|adjust)\b/i.test(userPrompt);
  const explicitlyRequestsNewSheet =
    /\b(new sheet|create (a )?sheet|another sheet|separate sheet|new tab|report sheet)\b/i.test(userPrompt);

  if (!isEditIntent || explicitlyRequestsNewSheet) {
    return actions;
  }

  const filtered: CopilotAction[] = [];
  let blockedCount = 0;

  for (const action of actions) {
    if (action.type === "create_sheet" || action.type === "create_report_sheet") {
      blockedCount += 1;
      continue;
    }

    if (action.type === "write_table") {
      filtered.push({
        ...action,
        sheetName: undefined,
      });
      continue;
    }

    filtered.push(action);
  }

  if (blockedCount > 0) {
    addMessage(
      "system",
      "Edit mode guardrail: skipped new-sheet actions and applied updates on the current sheet."
    );
  }

  return filtered;
}

function shouldAutoApplyToSheet(userPrompt: string): boolean {
  return /\b(edit|update|modify|change|fix|correct|replace|rewrite|adjust|write|fill|populate|report|table|sheet)\b/i.test(
    userPrompt
  );
}

function buildFallbackActions(userPrompt: string, responseText: string): CopilotAction[] {
  const wantsReport = /\b(report|dashboard|summary sheet)\b/i.test(userPrompt);
  const wantsSheet = /\b(create (a )?sheet|new sheet|new tab)\b/i.test(userPrompt);

  if (wantsReport) {
    return [
      {
        type: "create_report_sheet",
        sheetName: "AI Report",
        title: "AI Generated Report",
        summary: splitLines(responseText, 8),
        themeColor: "#0F5FD6",
      },
    ];
  }

  if (wantsSheet) {
    return [
      { type: "create_sheet", sheetName: "AI Output" },
      {
        type: "write_table",
        sheetName: "AI Output",
        startCell: "A1",
        values: splitLines(responseText, 60).map((line) => [line]),
        includeHeaderStyle: false,
      },
    ];
  }

  return [
    {
      type: "write_lines_to_selection",
      lines: splitLines(responseText, 120),
    },
  ];
}

function splitLines(text: string, maxLines: number): string[] {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);

  if (lines.length > 0) {
    return lines.slice(0, maxLines);
  }

  const single = text.trim();
  return single ? [single] : ["No content returned."];
}

async function getSelectedRangeValues(): Promise<unknown[][]> {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("values,address,rowCount,columnCount");
    await context.sync();

    const values = (range.values ?? []) as unknown[][];
    const hasSomeData = values.some((row) => Array.isArray(row) && row.some((cell) => cell !== null && cell !== ""));
    addMessage(
      "system",
      hasSomeData
        ? `Using range ${range.address} (${range.rowCount}x${range.columnCount})`
        : `Using range ${range.address}. No populated cells detected, action-only requests can still run.`
    );
    return values;
  });
}

async function requestAnalysis(data: unknown[][], userPrompt: string): Promise<AnalyzeResponse> {
  const response = await fetch("/analyze", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      data,
      prompt: userPrompt,
      systemPrompt: SYSTEM_PROMPT,
      hasPreviousSelection: Boolean(latestRangeValues),
    }),
  });

  if (!response.ok) {
    let errorMessage = `Server request failed with status ${response.status} (${response.statusText}) at ${response.url}`;

    try {
      const errorBody = await response.json();
      if (typeof errorBody?.error === "string") {
        errorMessage += `: ${errorBody.error}`;
      }
    } catch {
      try {
        const textBody = await response.text();
        if (textBody) {
          errorMessage += `: ${textBody}`;
        }
      } catch {
        // Keep fallback message when body cannot be read.
      }
    }

    throw new Error(errorMessage);
  }

  return (await response.json()) as AnalyzeResponse;
}

async function executeCopilotActions(actions: CopilotAction[]): Promise<void> {
  if (actions.length === 0) {
    return;
  }

  await Excel.run(async (context) => {
    for (const action of actions) {
      if (action.type === "write_lines_to_selection") {
        await applyWriteLinesToSelection(context, action.lines);
        addMessage("system", `Action completed: wrote ${action.lines.length} line(s) to selected range.`);
        continue;
      }

      if (action.type === "create_sheet") {
        const { worksheet, resolvedName } = await getOrCreateWorksheet(context, action.sheetName);
        worksheet.activate();
        addMessage("system", `Action completed: sheet \"${resolvedName}\" is ready.`);
        continue;
      }

      if (action.type === "write_table") {
        const { worksheet, resolvedName } = await getOrCreateWorksheet(context, action.sheetName);
        await writeTableToWorksheet(context, worksheet, action);
        worksheet.activate();
        addMessage("system", `Action completed: table written to \"${resolvedName}\".`);
        continue;
      }

      if (action.type === "create_report_sheet") {
        const { worksheet, resolvedName } = await getOrCreateWorksheet(context, action.sheetName);
        await buildStyledReport(context, worksheet, action);
        worksheet.activate();
        addMessage("system", `Action completed: styled report created in \"${resolvedName}\".`);
      }
    }

    await context.sync();
  });
}

async function applyWriteLinesToSelection(
  context: Excel.RequestContext,
  lines: string[]
): Promise<void> {
  const selectedRange = context.workbook.getSelectedRange();
  selectedRange.load("address");
  await context.sync();

  const values = lines.map((line) => [line]);
  const anchorCell = selectedRange.getCell(0, 0);
  const targetRange = anchorCell.getResizedRange(values.length - 1, 0);
  targetRange.values = values;
  targetRange.format.autofitColumns();
}

async function getOrCreateWorksheet(
  context: Excel.RequestContext,
  requestedName?: string
): Promise<{ worksheet: Excel.Worksheet; resolvedName: string }> {
  if (!requestedName || !requestedName.trim()) {
    return { worksheet: context.workbook.worksheets.getActiveWorksheet(), resolvedName: "Active Sheet" };
  }

  const safeName = requestedName.trim().slice(0, 31);
  const existing = context.workbook.worksheets.getItemOrNullObject(safeName);
  existing.load("isNullObject,name");
  await context.sync();

  if (!existing.isNullObject) {
    return { worksheet: existing, resolvedName: safeName };
  }

  return { worksheet: context.workbook.worksheets.add(safeName), resolvedName: safeName };
}

async function writeTableToWorksheet(
  context: Excel.RequestContext,
  worksheet: Excel.Worksheet,
  action: Extract<CopilotAction, { type: "write_table" }>
): Promise<void> {
  const rows = action.values.length;
  const cols = Math.max(...action.values.map((row) => row.length));

  if (rows === 0 || cols === 0) {
    return;
  }

  const normalized = action.values.map((row) => {
    const filled = [...row];
    while (filled.length < cols) {
      filled.push(null);
    }
    return filled;
  });

  const startCell = action.startCell && /^[A-Z]+\d+$/i.test(action.startCell) ? action.startCell : "A1";
  const start = worksheet.getRange(startCell.toUpperCase());
  const targetRange = start.getResizedRange(rows - 1, cols - 1);
  targetRange.values = normalized;

  if (action.includeHeaderStyle) {
    const headerRange = start.getResizedRange(0, cols - 1);
    headerRange.format.font.bold = true;
    headerRange.format.fill.color = "#DCE8FF";
  }

  targetRange.format.autofitColumns();
}

async function buildStyledReport(
  context: Excel.RequestContext,
  worksheet: Excel.Worksheet,
  action: Extract<CopilotAction, { type: "create_report_sheet" }>
): Promise<void> {
  const themeColor = normalizeThemeColor(action.themeColor);
  const titleRange = worksheet.getRange("A1:D1");
  titleRange.merge(true);
  titleRange.getCell(0, 0).values = [[action.title]];
  titleRange.format.font.bold = true;
  titleRange.format.font.size = 16;
  titleRange.format.font.color = "#FFFFFF";
  titleRange.format.fill.color = themeColor;
  titleRange.format.horizontalAlignment = "Center";

  const summaryLines = action.summary && action.summary.length > 0 ? action.summary : ["Auto-generated report."];
  const summaryValues = summaryLines.map((line) => [line]);
  const summaryStart = worksheet.getRange("A3");
  const summaryRange = summaryStart.getResizedRange(summaryValues.length - 1, 0);
  summaryRange.values = summaryValues;
  summaryRange.format.font.color = "#1F2A44";

  if (action.table && action.table.length > 0 && action.table[0].length > 0) {
    const rows = action.table.length;
    const cols = Math.max(...action.table.map((row) => row.length));

    const normalized = action.table.map((row) => {
      const filled = [...row];
      while (filled.length < cols) {
        filled.push(null);
      }
      return filled;
    });

    const tableStart = worksheet.getRange("A6");
    const tableRange = tableStart.getResizedRange(rows - 1, cols - 1);
    tableRange.values = normalized;

    const headerRange = tableStart.getResizedRange(0, cols - 1);
    headerRange.format.font.bold = true;
    headerRange.format.font.color = "#FFFFFF";
    headerRange.format.fill.color = themeColor;

    const bodyStart = tableStart.getOffsetRange(1, 0);
    if (rows > 1) {
      const bodyRange = bodyStart.getResizedRange(rows - 2, cols - 1);
      bodyRange.format.fill.color = "#F8FAFF";
    }

    tableRange.format.borders.getItem("EdgeBottom").style = "Continuous";
    tableRange.format.borders.getItem("EdgeTop").style = "Continuous";
    tableRange.format.borders.getItem("EdgeLeft").style = "Continuous";
    tableRange.format.borders.getItem("EdgeRight").style = "Continuous";
    tableRange.format.borders.getItem("InsideHorizontal").style = "Continuous";
    tableRange.format.borders.getItem("InsideVertical").style = "Continuous";
    tableRange.format.autofitColumns();
  }

  worksheet.activate();
}

function normalizeThemeColor(input?: string): string {
  if (!input) {
    return "#0F5FD6";
  }

  const value = input.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(value)) {
    return value.toUpperCase();
  }

  return "#0F5FD6";
}

async function writeLatestResponseToCells(): Promise<void> {
  if (!latestAssistantResponse.trim()) {
    addMessage("system", "No assistant response available yet. Ask a question first.");
    return;
  }

  setBusy(true);
  setStatus("Writing to cells", "busy");

  try {
    await Excel.run(async (context) => {
      const selectedRange = context.workbook.getSelectedRange();
      selectedRange.load("address");
      await context.sync();

      const lines = latestAssistantResponse
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter((line) => line.length > 0);

      const values = (lines.length > 0 ? lines : [latestAssistantResponse]).map((line) => [line]);
      const anchorCell = selectedRange.getCell(0, 0);
      const targetRange = anchorCell.getResizedRange(values.length - 1, 0);
      targetRange.values = values;
      targetRange.format.autofitColumns();
      await context.sync();

      addMessage("system", `Wrote ${values.length} row(s) starting at ${selectedRange.address}.`);
    });

    setStatus("Ready", "default");
  } catch (error) {
    const message = error instanceof Error ? error.message : "Failed to write to cells.";
    addMessage("error", message);
    setStatus("Error", "error");
  } finally {
    setBusy(false);
  }
}

function clearChat(): void {
  chatStream.innerHTML = "";
  latestAssistantResponse = "";
  addMessage("assistant", "Chat cleared. Select a range and ask what you want to learn from the data.");
  setStatus("Ready", "default");
}

function addMessage(kind: "assistant" | "user" | "system" | "error", content: string): void {
  const message = document.createElement("article");
  message.className = `message ${kind}`;

  const paragraph = document.createElement("p");
  paragraph.textContent = content;
  message.appendChild(paragraph);

  chatStream.appendChild(message);
  chatStream.scrollTop = chatStream.scrollHeight;
}

function showTypingIndicator(): void {
  if (typingIndicator) {
    return;
  }

  typingIndicator = document.createElement("div");
  typingIndicator.className = "typing-indicator";
  typingIndicator.textContent = "Copilot is preparing insights...";
  chatStream.appendChild(typingIndicator);
  chatStream.scrollTop = chatStream.scrollHeight;
}

function hideTypingIndicator(): void {
  if (!typingIndicator) {
    return;
  }

  typingIndicator.remove();
  typingIndicator = null;
}

function setBusy(busy: boolean): void {
  promptInput.disabled = busy;
  sendButton.disabled = busy;
  analyzeSelectionButton.disabled = busy;
  writeToCellsButton.disabled = busy;
  clearChatButton.disabled = busy;
}

function setStatus(text: string, tone: StatusTone): void {
  statusPill.textContent = text;
  statusPill.classList.remove("busy", "error");

  if (tone === "busy") {
    statusPill.classList.add("busy");
    return;
  }

  if (tone === "error") {
    statusPill.classList.add("error");
  }
}
