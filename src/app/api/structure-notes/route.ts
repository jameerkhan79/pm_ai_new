/**
 * API route to turn meeting notes into a structured output using OpenAI.
 * - Validates incoming payload
 * - Calls OpenAI with a strict JSON schema instruction
 * - Returns the structured data to the client
 *
 * In a follow-up step, we can persist the project, note, and extracted items
 * into SQLite via Prisma. Right now, this focuses on the LLM call.
 */
import { NextResponse } from "next/server";
import OpenAI from "openai";
import { getDb } from "@/lib/sqlite";

// Force Node.js runtime (needed for better-sqlite3 native module).
export const runtime = "nodejs";
// Always run on demand; no static caching.
export const dynamic = "force-dynamic";

type StructuredItem = {
  title: string;
  type: string;
  description: string;
  owner?: string;
  dueDate?: string;
};

type StructuredOutput = {
  projectName: string;
  summary: string;
  items: StructuredItem[];
};

/**
 * Weekly report shape returned to the frontend.
 * Keeping this as structured JSON lets the UI render professional‑looking
 * sections instead of showing raw LLM text.
 */
type RiskDetail = {
  description: string;
  evidence: string;
  suggestedMitigation: string;
};

type WeeklyReport = {
  executiveSummary: string[];
  progressSinceLastWeek: string[];
  currentRisks: RiskDetail[]; // Changed from string[] to RiskDetail[]
  leadershipAsks: string[];
  // Traffic light status indicators: "red" (In Danger), "yellow" (Some concerns), "green" (Everything looks good)
  statusIndicators: {
    scope: "red" | "yellow" | "green";
    schedule: "red" | "yellow" | "green";
    resource: "red" | "yellow" | "green";
    risk: "red" | "yellow" | "green";
  };
};

type ApiResponseBody = StructuredOutput & {
  // Weekly executive-style report created from the structured items.
  weeklyReport: WeeklyReport;
};

export async function POST(req: Request) {
  const { projectName, meetingNotes } = await req.json();

  if (!projectName || !meetingNotes) {
    return NextResponse.json(
      { message: "projectName and meetingNotes are required." },
      { status: 400 }
    );
  }

  if (!process.env.OPENAI_API_KEY) {
    return NextResponse.json(
      { message: "Missing OPENAI_API_KEY environment variable." },
      { status: 500 }
    );
  }

  const openai = new OpenAI({
    apiKey: process.env.OPENAI_API_KEY,
  });

  // Initialize DB (creates file + tables if missing)
  const db = getDb();

  // System prompt keeps the response consistent and JSON-shaped for easy parsing.
  const systemPrompt = `
    You are an assistant for project managers. Return ONLY JSON matching this shape:
    {
      "projectName": string,
      "summary": string,
      "items": [
        {
          "title": string,
          "type": "Action" | "Risk" | "Decision" | "Note",
          "description": string,
          "owner": string | null,
          "dueDate": string | null
        }
      ]
    }
    Use ISO date strings for dueDate when possible.
  `.trim();

  /**
   * Second system prompt is for the weekly executive report.
   * It takes the structured JSON as input and produces another structured JSON
   * object that is easy to render as a professional-looking dashboard.
   */
  const weeklyReportSystemPrompt = `
    You are a senior project manager writing a weekly executive status report.
    Return ONLY valid JSON in this shape (no extra commentary):
    {
      "executiveSummary": string[],          // exactly 3 bullet points
      "progressSinceLastWeek": string[],     // 1-6 bullet points
      "currentRisks": [                      // 0-3 risk objects
        {
          "description": string,             // Risk description
          "evidence": string,                // Supporting evidence for the risk
          "suggestedMitigation": string      // Suggested mitigation strategy
        }
      ],
      "leadershipAsks": string[],             // 0-5 bullet points
      "statusIndicators": {
        "scope": "red" | "yellow" | "green",
        "schedule": "red" | "yellow" | "green",
        "resource": "red" | "yellow" | "green",
        "risk": "red" | "yellow" | "green"
      }
    }

    Rules:
    - Each string should be a concise, leadership-ready bullet point.
    - Avoid optimism bias and clearly flag uncertainty in the text itself.
    - If there is no information for a section, return a single-item array:
      ["Information not available"].
    - Do not include markdown, numbering, or bullet characters; just sentences.
    - For currentRisks: Each risk must have description, evidence, and suggestedMitigation.
      If no risks are identified, return an empty array [].
    - For statusIndicators:
      * "red" = In Danger (serious issues, likely to miss targets)
      * "yellow" = Some concerns (minor issues or potential problems)
      * "green" = Everything looks good (on track, no major issues)
    - Assess each indicator (scope, schedule, resource, risk) based on the project data provided.
  `.trim();

  const userPrompt = `
    Project: ${projectName}
    Meeting notes:
    ${meetingNotes}
  `.trim();



// const userPrompt = `
//
// Using the information below, generate a one-page weekly project status report.
//
// Include:
// 1. Executive summary (3 bullet points)
// 2. Progress since last week
//
// 3. Current risks (max 3)
// 4. Leadership asks (if any)
//
// Constraints:
// - Maximum 1 page
// - Use bullet points
// - If information is missing, say "Information not available"
//
// Project: ${projectName}
// Meeting notes:
// ${meetingNotes}
//
//
//
// `.trim();

  try {
    const completion = await openai.chat.completions.create({
      model: "gpt-4o-mini",
      temperature: 0.2,
      response_format: { type: "json_object" },
      messages: [
        { role: "system", content: systemPrompt },
        { role: "user", content: userPrompt },
      ],
    });

    const content = completion.choices[0]?.message?.content;
    if (!content) {
      throw new Error("OpenAI returned an empty response.");
    }

    const parsed = JSON.parse(content) as StructuredOutput;

    // Defensive defaults to avoid undefineds on the frontend.
    const safeResult: StructuredOutput = {
      projectName: parsed.projectName ?? projectName,
      summary: parsed.summary ?? "No summary provided.",
      items: Array.isArray(parsed.items) ? parsed.items : [],
    };

    // Persist a minimal trail: project -> meeting_note -> extracted_items.
    // In a real app you'd attach authenticated user_id; here we use a demo user.
    const userStmt = db.prepare(
      `INSERT INTO users (email, name)
       VALUES (@email, @name)
       ON CONFLICT(email) DO UPDATE SET name=excluded.name
       RETURNING id;`
    );
    // better-sqlite3 types the return of get() as unknown by default, so we
    // assert the shape here. In this statement we always return a single row
    // with an 'id' field.
    const userRow = userStmt.get({
      email: "demo@local",
      name: "Demo User",
    }) as { id: number };
    const nowUserId = userRow.id;

    // Projects table has no unique constraint on name; do a manual lookup-or-insert.
    const existingProject = db
      .prepare(
        `SELECT id FROM projects WHERE name = @name AND user_id = @userId LIMIT 1;`
      )
      .get({
        name: safeResult.projectName || projectName,
        userId: nowUserId,
      }) as { id: number } | undefined;

    let projectId: number;
    if (existingProject?.id) {
      projectId = existingProject.id;
      // Optionally refresh description
      db.prepare(
        `UPDATE projects SET description = @desc, updated_at = CURRENT_TIMESTAMP WHERE id = @id;`
      ).run({ desc: "Created via API", id: projectId });
    } else {
      const projectRow = db
        .prepare(
          `INSERT INTO projects (name, description, user_id)
           VALUES (@name, @desc, @userId)
           RETURNING id;`
        )
        .get({
          name: safeResult.projectName || projectName,
          desc: "Created via API",
          userId: nowUserId,
        }) as { id: number };
      projectId = projectRow.id;
    }

    const meetingNoteRow = db
      .prepare(
        `INSERT INTO meeting_notes (project_id, note_text)
         VALUES (@projectId, @noteText)
         RETURNING id;`
      )
      .get({
        projectId,
        noteText: meetingNotes,
      }) as { id: number };
    const meetingNoteId = meetingNoteRow.id;

    const insertItemStmt = db.prepare(
      `INSERT INTO extracted_items
        (meeting_note_id, type, title, description, owner, due_date)
       VALUES
        (@meetingNoteId, @type, @title, @description, @owner, @dueDate);`
    );

    for (const item of safeResult.items) {
      insertItemStmt.run({
        meetingNoteId,
        type: item.type || "Note",
        title: item.title || "Untitled",
        description: item.description || "",
        owner: item.owner ?? null,
        dueDate: item.dueDate ?? null,
      });
    }

    /**
     * SECOND OPENAI CALL
     *
     * Here we take the structured JSON output and ask the model to generate
     * a weekly executive report in bullet form. This keeps the prompt small
     * and predictable for the second step.
     */
    const weeklyReportUserPrompt = `
      Using the structured project data below, fill in the JSON fields described
      in the system message. Do not invent details that strongly contradict the
      data, but you may infer reasonable project-management language.

      Structured data (JSON):
      ${JSON.stringify(safeResult, null, 2)}
    `.trim();

    const weeklyCompletion = await openai.chat.completions.create({
      model: "gpt-4o-mini",
      temperature: 0.3,
      response_format: { type: "json_object" },
      messages: [
        { role: "system", content: weeklyReportSystemPrompt },
        { role: "user", content: weeklyReportUserPrompt },
      ],
    });

    const weeklyContent = weeklyCompletion.choices[0]?.message?.content ?? "";

    // Parse the weekly report JSON in a defensive way so bad model output
    // does not crash the API.
    let weeklyReport: WeeklyReport = {
      executiveSummary: ["Weekly summary not available."],
      progressSinceLastWeek: [],
      currentRisks: [],
      leadershipAsks: [],
      statusIndicators: {
        scope: "yellow",
        schedule: "yellow",
        resource: "yellow",
        risk: "yellow",
      },
    };

    try {
      if (weeklyContent) {
        const parsedWeekly = JSON.parse(weeklyContent) as Partial<WeeklyReport>;
        
        // Handle risks - support both old format (string[]) and new format (RiskDetail[])
        let risks: RiskDetail[] = [];
        if (parsedWeekly.currentRisks) {
          if (Array.isArray(parsedWeekly.currentRisks)) {
            // Check if it's the new format (objects) or old format (strings)
            if (parsedWeekly.currentRisks.length > 0 && typeof parsedWeekly.currentRisks[0] === 'object') {
              // New format: array of RiskDetail objects
              risks = parsedWeekly.currentRisks as RiskDetail[];
            } else if (typeof parsedWeekly.currentRisks[0] === "string") {
              // Old format: array of strings - convert to RiskDetail format
              const legacyRisks = parsedWeekly.currentRisks as unknown as string[];
              risks = legacyRisks.map((risk) => ({
                description: risk,
                evidence: "Information not available",
                suggestedMitigation: "Information not available"
              }));
            }
          }
        }
        
        weeklyReport = {
          executiveSummary:
            parsedWeekly.executiveSummary && parsedWeekly.executiveSummary.length > 0
              ? parsedWeekly.executiveSummary
              : ["Weekly summary not available."],
          progressSinceLastWeek: parsedWeekly.progressSinceLastWeek ?? [],
          currentRisks: risks,
          leadershipAsks: parsedWeekly.leadershipAsks ?? [],
          statusIndicators: {
            scope:
              parsedWeekly.statusIndicators?.scope === "red" ||
              parsedWeekly.statusIndicators?.scope === "yellow" ||
              parsedWeekly.statusIndicators?.scope === "green"
                ? parsedWeekly.statusIndicators.scope
                : "yellow",
            schedule:
              parsedWeekly.statusIndicators?.schedule === "red" ||
              parsedWeekly.statusIndicators?.schedule === "yellow" ||
              parsedWeekly.statusIndicators?.schedule === "green"
                ? parsedWeekly.statusIndicators.schedule
                : "yellow",
            resource:
              parsedWeekly.statusIndicators?.resource === "red" ||
              parsedWeekly.statusIndicators?.resource === "yellow" ||
              parsedWeekly.statusIndicators?.resource === "green"
                ? parsedWeekly.statusIndicators.resource
                : "yellow",
            risk:
              parsedWeekly.statusIndicators?.risk === "red" ||
              parsedWeekly.statusIndicators?.risk === "yellow" ||
              parsedWeekly.statusIndicators?.risk === "green"
                ? parsedWeekly.statusIndicators.risk
                : "yellow",
          },
        };
      }
    } catch (weeklyError) {
      console.warn("Failed to parse weekly report JSON:", weeklyError);
    }

    const responseBody: ApiResponseBody = {
      ...safeResult,
      weeklyReport,
    };

    return NextResponse.json(responseBody);
  } catch (error) {
    console.error("Error generating structured notes:", error);
    return NextResponse.json(
      { message: "Failed to generate structured output." },
      { status: 500 }
    );
  }
}

