/**
 * Home page of the SaaS app for project managers.
 *
 * This page lets a project manager:
 * - Create or select a project
 * - Paste / type meeting notes for that project
 * - Send the notes to the backend to get a structured summary from the LLM
 *
 * For now, this is a client-side only implementation that calls a
 * placeholder API route. In next steps, we will replace that with
 * proper server actions and a Postgres-backed data model.
 */
"use client";

import { FormEvent, useState } from "react";

type StructuredItem = {
  // Title of the extracted item (for example, a decision or action item)
  title: string;
  // Category/type, e.g. "Action", "Risk", "Decision", etc.
  type: string;
  // More detailed description text
  description: string;
  // Optional owner for the item (e.g. person responsible)
  owner?: string;
  // Optional due date stored as a simple string for now
  dueDate?: string;
};

type StructuredOutput = {
  // Name of the project these items belong to
  projectName: string;
  // High‑level summary paragraph of the meeting
  summary: string;
  // List of extracted items based on the LLM prompt
  items: StructuredItem[];
  // Weekly executive-style report generated from the structured items.
  // This is already split into sections so we can render it nicely.
  weeklyReport: {
    executiveSummary: string[];
    progressSinceLastWeek: string[];
    currentRisks: {
      description: string;
      evidence: string;
      suggestedMitigation: string;
    }[];
    leadershipAsks: string[];
    statusIndicators: {
      scope: "red" | "yellow" | "green";
      schedule: "red" | "yellow" | "green";
      resource: "red" | "yellow" | "green";
      risk: "red" | "yellow" | "green";
    };
  };
};

export default function Home() {
  // Local state to store the project name entered by the user
  const [projectName, setProjectName] = useState("");

  // Local state to store the raw meeting notes
  const [meetingNotes, setMeetingNotes] = useState("");

  // Local state to show a loading spinner / text while calling the backend
  const [isLoading, setIsLoading] = useState(false);

  // Local state for any error message coming from the API call
  const [error, setError] = useState<string | null>(null);

  // Local state for the structured result returned by the LLM
  const [result, setResult] = useState<StructuredOutput | null>(null);

  /**
   * Helper function to update structured output items
   */
  const updateStructuredItem = (
    index: number,
    field: keyof StructuredItem,
    value: string
  ) => {
    if (!result) return;
    const updatedItems = [...result.items];
    updatedItems[index] = { ...updatedItems[index], [field]: value };
    setResult({ ...result, items: updatedItems });
  };

  /**
   * Helper function to update weekly report array fields
   */
  const updateWeeklyReportArray = (
    field: "executiveSummary" | "progressSinceLastWeek" | "leadershipAsks",
    index: number,
    value: string
  ) => {
    if (!result) return;
    const updatedArray = [...result.weeklyReport[field]];
    updatedArray[index] = value;
    setResult({
      ...result,
      weeklyReport: { ...result.weeklyReport, [field]: updatedArray },
    });
  };

  /**
   * Helper function to update risk details
   */
  const updateRisk = (
    index: number,
    field: "description" | "evidence" | "suggestedMitigation",
    value: string
  ) => {
    if (!result) return;
    const updatedRisks = [...result.weeklyReport.currentRisks];
    updatedRisks[index] = { ...updatedRisks[index], [field]: value };
    setResult({
      ...result,
      weeklyReport: {
        ...result.weeklyReport,
        currentRisks: updatedRisks,
      },
    });
  };

  /**
   * Handles exporting the weekly report to a Word document.
   * Calls the API route that generates a .docx file and triggers a download.
   */
  const handleExportToWord = async () => {
    if (!result) return;

    try {
      const response = await fetch("/api/export-word", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          projectName: result.projectName,
          weeklyReport: result.weeklyReport,
        }),
      });

      if (!response.ok) {
        throw new Error("Failed to export Word document");
      }

      // Get the blob from the response
      const blob = await response.blob();
      // Create a download link and trigger it
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${result.projectName.replace(/[^a-z0-9]/gi, "_")}_Weekly_Report_${new Date().toISOString().split("T")[0]}.docx`;
      document.body.appendChild(a);
      a.click();
      window.URL.revokeObjectURL(url);
      document.body.removeChild(a);
    } catch (err) {
      console.error("Error exporting to Word:", err);
      setError("Failed to export Word document. Please try again.");
    }
  };

  /**
   * Handles exporting the structured output to a JSON file.
   * This lets a project manager download the raw structured data.
   */
  const handleExportToJson = () => {
    if (!result) return;

    try {
      // Build a simple JSON representation of the structured output
      const json = JSON.stringify(result, null, 2);
      const blob = new Blob([json], { type: "application/json" });
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${result.projectName.replace(
        /[^a-z0-9]/gi,
        "_"
      )}_Structured_Output_${new Date().toISOString().split("T")[0]}.json`;
      document.body.appendChild(a);
      a.click();
      window.URL.revokeObjectURL(url);
      document.body.removeChild(a);
    } catch (err) {
      console.error("Error exporting structured output JSON:", err);
      setError("Failed to export JSON. Please try again.");
    }
  };

  /**
   * Handles form submission:
   * - Prevents the browser default full-page reload
   * - Validates basic user input
   * - Calls the API route that will (later) talk to the LLM
   */
  const handleSubmit = async (event: FormEvent) => {
    event.preventDefault();

    // Basic validation so we do not send empty content to the backend
    if (!projectName.trim() || !meetingNotes.trim()) {
      setError("Please provide both a project name and meeting notes.");
      return;
    }

    // Clear previous result and error state before a new request
    setError(null);
    setResult(null);
    setIsLoading(true);

    try {
      // Call a placeholder API endpoint (to be implemented with LLM logic)
      const response = await fetch("/api/structure-notes", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          projectName,
          meetingNotes,
        }),
      });

      if (!response.ok) {
        // If the HTTP status is not in the 200 range, throw an error
        const errorBody = await response.json().catch(() => null);
        throw new Error(errorBody?.message || "Failed to generate structure");
      }

      const data = (await response.json()) as StructuredOutput;
      setResult(data);
    } catch (err) {
      // Show a friendly message to the user and also log the raw error for debugging
      console.error("Error calling /api/structure-notes", err);
      setError(
        err instanceof Error
          ? err.message
          : "Something went wrong while generating the structured output."
      );
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <main className="mx-auto min-h-screen max-w-7xl px-4 py-10 md:py-16">
        {/* Page title and description */}
        <header className="mb-8">
          <h1 className="mb-2 text-2xl font-semibold tracking-tight md:text-3xl">
            Project Manager Assistant
          </h1>
          <p className="mb-6 text-sm text-slate-600 md:text-base">
            Paste your meeting notes and get a structured summary tailored to
            project managers (decisions, action items, risks, and more).
          </p>
        </header>

        {/* Three equal-width columns on desktop: input, structured output, weekly report */}
        <div className="grid grid-cols-1 gap-6 md:grid-cols-3">
          {/* Column 1: input form */}
          <section className="w-full">
            <h2 className="mb-2 text-sm font-semibold uppercase tracking-wide text-slate-500">
              Input
            </h2>
            <form
              onSubmit={handleSubmit}
              className="flex flex-col gap-4 rounded-xl bg-white p-4 shadow-sm ring-1 ring-slate-200 md:p-6"
            >
            {/* Project name input */}
            <div className="flex flex-col gap-1">
              <label
                htmlFor="projectName"
                className="text-sm font-medium text-slate-800"
              >
                Project name
              </label>
              <input
                id="projectName"
                type="text"
                className="rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-sm outline-none ring-blue-500 focus:bg-white focus:ring-2"
                placeholder="e.g. New Website Redesign"
                value={projectName}
                onChange={(event) => setProjectName(event.target.value)}
              />
              <p className="text-xs text-slate-500">
                This will be attached to the structured output so you can find
                items by project.
              </p>
            </div>

            {/* Meeting notes textarea */}
            <div className="flex flex-col gap-1">
              <label
                htmlFor="meetingNotes"
                className="text-sm font-medium text-slate-800"
              >
                Meeting notes
              </label>
              <textarea
                id="meetingNotes"
                className="h-56 resize-none rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-sm outline-none ring-blue-500 focus:bg-white focus:ring-2"
                placeholder="Paste raw notes from your project meeting here..."
                value={meetingNotes}
                onChange={(event) => setMeetingNotes(event.target.value)}
              />
              <p className="text-xs text-slate-500">
                You can paste bullet points, chat transcripts, or raw notes. The
                LLM will convert them into a consistent structure.
              </p>
            </div>

            {/* Submit button and helper text */}
            <div className="flex items-center justify-between gap-4">
              <button
                type="submit"
                disabled={isLoading}
                className="inline-flex items-center justify-center rounded-md bg-blue-600 px-4 py-2 text-sm font-medium text-white shadow-sm transition hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-400"
              >
                {isLoading ? "Generating..." : "Generate structured output"}
              </button>
              {/* <span className="text-xs text-slate-500">
                Powered by OpenAI (GPT‑4.1 / GPT‑4o‑mini) in the backend.
              </span> */}
</div>
              {/* Error state */}
              {error && (
                <p className="rounded-md bg-red-50 px-3 py-2 text-xs text-red-700">
                  {error}
                </p>
              )}
            </form>
          </section>

          {/* Column 2: structured output preview */}
          <section className="w-full">
            <div className="mb-3 flex items-center justify-between">
              <h2 className="text-lg font-semibold text-slate-900">
                Structured Output
              </h2>
              {result && (
                <button
                  onClick={handleExportToJson}
                  className="inline-flex items-center justify-center rounded-md bg-slate-900 px-3 py-1.5 text-xs font-medium text-white shadow-sm ring-1 ring-slate-300 transition hover:bg-slate-800"
                >
                  Export To JSON
                </button>
              )}
            </div>

            <div className="flex min-h-[260px] flex-col gap-3 rounded-xl bg-slate-900 p-4 text-slate-50 shadow-sm md:p-5">
              {/* If we have a result from the API, render it. Otherwise show a placeholder. */}
              {result ? (
                <>
                  <div className="flex items-center justify-between gap-2">
                    <div>
                      <p className="text-xs uppercase tracking-wide text-slate-400">
                        Project
                      </p>
                      <p className="text-sm font-medium">
                        {result.projectName || "Untitled project"}
                      </p>
                    </div>
                  </div>

                  <div>
                    <p className="mb-1 text-xs uppercase tracking-wide text-slate-400">
                      Summary
                    </p>
                    <textarea
                      value={result.summary}
                      onChange={(e) =>
                        setResult({ ...result, summary: e.target.value })
                      }
                      className="w-full resize-none rounded-md border border-slate-700 bg-slate-800/60 px-3 py-2 text-sm leading-relaxed text-slate-100 outline-none ring-blue-500 focus:bg-slate-800 focus:ring-2"
                      rows={3}
                    />
                  </div>

                  <div className="mt-2 space-y-2">
                    <p className="text-xs uppercase tracking-wide text-slate-400">
                      Extracted items
                    </p>

                    {result.items.length === 0 && (
                      <p className="text-xs text-slate-400">
                        No items generated. Try adding more detail to your
                        meeting notes.
                      </p>
                    )}

                    <ul className="space-y-2">
                      {result.items.map((item, index) => (
                        <li
                          key={`${item.title}-${index}`}
                          className="rounded-md border border-slate-700 bg-slate-800/60 p-3 text-xs"
                        >
                          <div className="mb-2 flex items-center justify-between gap-2">
                            <input
                              type="text"
                              value={item.title}
                              onChange={(e) =>
                                updateStructuredItem(index, "title", e.target.value)
                              }
                              className="w-full rounded-md border border-slate-600 bg-slate-700/50 px-2 py-1 text-xs font-semibold text-slate-50 outline-none ring-blue-500 focus:bg-slate-700 focus:ring-2"
                              placeholder="Item title"
                            />
                          </div>
                          <textarea
                            value={item.description}
                            onChange={(e) =>
                              updateStructuredItem(
                                index,
                                "description",
                                e.target.value
                              )
                            }
                            className="mb-2 w-full resize-none rounded-md border border-slate-600 bg-slate-700/50 px-2 py-1 text-xs text-slate-200 outline-none ring-blue-500 focus:bg-slate-700 focus:ring-2"
                            rows={2}
                            placeholder="Description"
                          />
                          <div className="mt-1 flex flex-wrap items-center gap-2">
                            <input
                              type="text"
                              value={item.owner || ""}
                              onChange={(e) =>
                                updateStructuredItem(index, "owner", e.target.value)
                              }
                              className="rounded-full border border-slate-600 bg-slate-700/50 px-2 py-1 text-[11px] text-slate-300 outline-none ring-blue-500 focus:bg-slate-700 focus:ring-2"
                              placeholder="Owner"
                            />
                            <input
                              type="text"
                              value={item.dueDate || ""}
                              onChange={(e) =>
                                updateStructuredItem(
                                  index,
                                  "dueDate",
                                  e.target.value
                                )
                              }
                              className="rounded-full border border-slate-600 bg-slate-700/50 px-2 py-1 text-[11px] text-slate-300 outline-none ring-blue-500 focus:bg-slate-700 focus:ring-2"
                              placeholder="Due date"
                            />
                            <input
                              type="text"
                              value={item.type}
                              onChange={(e) =>
                                updateStructuredItem(index, "type", e.target.value)
                              }
                              className="rounded-full border border-slate-600 bg-slate-700/50 px-2 py-1 text-[11px] uppercase tracking-wide text-slate-200 outline-none ring-blue-500 focus:bg-slate-700 focus:ring-2"
                              placeholder="Type (e.g. Action, Risk, Decision)"
                            />
                          </div>
                        </li>
                      ))}
                    </ul>
                  </div>
                </>
              ) : (
                // Placeholder UI shown before any LLM call has been made
                <div className="flex h-full flex-col justify-center gap-3 text-sm text-slate-200">
                  <p className="font-medium">Waiting for meeting notes…</p>
                  <p className="text-slate-300">
                    Once you submit notes on the left, a structured summary will
                    appear here, including decisions, action items, and risks.
                  </p>
                  <ul className="space-y-1 text-xs text-slate-400">
                    <li>• Project name and high‑level summary</li>
                    <li>• Categorised items (Action, Risk, Decision, etc.)</li>
                    <li>• Owners and due dates where applicable</li>
                  </ul>
                </div>
              )}
            </div>
          </section>

          {/* Column 3: weekly executive report from the second LLM call */}
          <section className="w-full">
            <div className="mb-3 flex items-center justify-between">
              <h2 className="text-lg font-semibold text-slate-900">
                Weekly Executive Report
              </h2>
              {result && (
                <button
                  onClick={handleExportToWord}
                  className="inline-flex items-center justify-center rounded-md bg-green-600 px-3 py-1.5 text-xs font-medium text-white shadow-sm transition hover:bg-green-700"
                >
                  Export To Word
                </button>
              )}
            </div>

            <div className="min-h-[180px] rounded-xl bg-white p-4 text-sm text-slate-800 shadow-sm ring-1 ring-slate-200 md:p-5">
              {result ? (
                <div className="space-y-4 text-xs leading-relaxed text-slate-800">
                  {/* Header with project name, date, and traffic light status */}
                  <div className="mb-4 flex items-start justify-between border-b border-slate-200 pb-3">
                    <div>
                      <h3 className="text-sm font-bold text-slate-900">
                        {result.projectName}
                      </h3>
                      <p className="mt-1 text-[11px] text-slate-500">
                        {new Date().toLocaleDateString("en-US", {
                          weekday: "long",
                          year: "numeric",
                          month: "long",
                          day: "numeric",
                        })}
                      </p>
                    </div>
                    {/* Traffic light status indicators - horizontal layout */}
                    <div className="flex flex-row gap-3">
                      {(["scope", "schedule", "resource", "risk"] as const).map(
                        (key) => {
                          const status = result.weeklyReport.statusIndicators[key];
                          const statusColors = {
                            red: "bg-red-500",
                            yellow: "bg-yellow-500",
                            green: "bg-green-500",
                          };
                          const statusLabels = {
                            red: "In Danger",
                            yellow: "Some concerns",
                            green: "Everything looks good",
                          };
                          const labelMap: Record<
                            typeof key,
                            string
                          > = {
                            scope: "Scope",
                            schedule: "Schedule",
                            resource: "Resource",
                            risk: "Risk",
                          };
                          return (
                            <div
                              key={key}
                              className="flex flex-col items-center gap-1"
                              title={statusLabels[status]}
                            >
                              <div className="flex items-center gap-1.5">
                                <span className="text-[10px] font-medium text-slate-600">
                                  {labelMap[key]}
                                </span>
                                <div
                                  className={`h-3 w-3 rounded-full ${statusColors[status]}`}
                                />
                              </div>
                              <span className="text-[9px] text-slate-500 text-center">
                                {statusLabels[status]}
                              </span>
                            </div>
                          );
                        }
                      )}
                    </div>
                  </div>

                  {/* Executive summary section */}
                  <section>
                    <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">
                      Executive Summary
                    </h3>
                    <div className="space-y-2">
                      {result.weeklyReport.executiveSummary.map((item, index) => (
                        <textarea
                          key={`exec-${index}`}
                          value={item}
                          onChange={(e) =>
                            updateWeeklyReportArray(
                              "executiveSummary",
                              index,
                              e.target.value
                            )
                          }
                          className="w-full resize-none rounded-md border border-slate-200 bg-slate-50 px-2 py-1.5 text-[11px] text-slate-800 outline-none ring-blue-500 focus:bg-white focus:ring-2"
                          rows={2}
                          placeholder="Executive summary point"
                        />
                      ))}
                    </div>
                  </section>

                  {/* Progress since last week */}
                  <section>
                    <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">
                      Progress Since Last Week
                    </h3>
                    {result.weeklyReport.progressSinceLastWeek.length > 0 ? (
                      <div className="space-y-2">
                        {result.weeklyReport.progressSinceLastWeek.map(
                          (item, index) => (
                            <textarea
                              key={`progress-${index}`}
                              value={item}
                              onChange={(e) =>
                                updateWeeklyReportArray(
                                  "progressSinceLastWeek",
                                  index,
                                  e.target.value
                                )
                              }
                              className="w-full resize-none rounded-md border border-slate-200 bg-slate-50 px-2 py-1.5 text-[11px] text-slate-800 outline-none ring-blue-500 focus:bg-white focus:ring-2"
                              rows={2}
                              placeholder="Progress point"
                            />
                          )
                        )}
                      </div>
                    ) : (
                      <p className="text-[11px] text-slate-500">
                        Information not available
                      </p>
                    )}
                  </section>

                  {/* Current risks */}
                  <section>
                    <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">
                      Current Risks
                    </h3>
                    {result.weeklyReport.currentRisks.length > 0 ? (
                      <div className="space-y-3">
                        {result.weeklyReport.currentRisks.map((risk, index) => (
                          <div
                            key={`risk-${index}`}
                            className="rounded-md border border-slate-200 bg-slate-50 p-2.5"
                          >
                            <div className="mb-2">
                              <span className="text-[10px] font-semibold text-slate-700">
                                Risk Description:
                              </span>
                              <textarea
                                value={risk.description}
                                onChange={(e) =>
                                  updateRisk(index, "description", e.target.value)
                                }
                                className="mt-0.5 w-full resize-none rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-800 outline-none ring-blue-500 focus:ring-2"
                                rows={2}
                                placeholder="Risk description"
                              />
                            </div>
                            <div className="mb-1.5 pl-3">
                              <span className="text-[10px] font-semibold text-slate-700">
                                a. Evidence:
                              </span>
                              <textarea
                                value={risk.evidence}
                                onChange={(e) =>
                                  updateRisk(index, "evidence", e.target.value)
                                }
                                className="mt-0.5 w-full resize-none rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-800 outline-none ring-blue-500 focus:ring-2"
                                rows={2}
                                placeholder="Evidence"
                              />
                            </div>
                            <div className="pl-3">
                              <span className="text-[10px] font-semibold text-slate-700">
                                b. Mitigation:
                              </span>
                              <textarea
                                value={risk.suggestedMitigation}
                                onChange={(e) =>
                                  updateRisk(
                                    index,
                                    "suggestedMitigation",
                                    e.target.value
                                  )
                                }
                                className="mt-0.5 w-full resize-none rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-800 outline-none ring-blue-500 focus:ring-2"
                                rows={2}
                                placeholder="Mitigation"
                              />
                            </div>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <p className="text-[11px] text-slate-500">
                        Information not available
                      </p>
                    )}
                  </section>

                  {/* Leadership asks */}
                  <section>
                    <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-slate-500">
                      Leadership Asks
                    </h3>
                    {result.weeklyReport.leadershipAsks.length > 0 ? (
                      <div className="space-y-2">
                        {result.weeklyReport.leadershipAsks.map(
                          (item, index) => (
                            <textarea
                              key={`ask-${index}`}
                              value={item}
                              onChange={(e) =>
                                updateWeeklyReportArray(
                                  "leadershipAsks",
                                  index,
                                  e.target.value
                                )
                              }
                              className="w-full resize-none rounded-md border border-slate-200 bg-slate-50 px-2 py-1.5 text-[11px] text-slate-800 outline-none ring-blue-500 focus:bg-white focus:ring-2"
                              rows={2}
                              placeholder="Leadership ask"
                            />
                          )
                        )}
                      </div>
                    ) : (
                      <p className="text-[11px] text-slate-500">
                        Information not available
                      </p>
                    )}
                  </section>
                </div>
              ) : (
                <p className="text-xs text-slate-500">
                  After the structured output is generated, an executive-style
                  weekly report will appear here with:
                  <br />
                  - Executive summary (3 bullet points)
                  <br />
                  - Progress since last week
                  <br />
                  - Current risks (max 3)
                  <br />
                  - Leadership asks (if any)
                </p>
              )}
            </div>
          </section>
        </div>
      </main>
    </div>
  );
}
