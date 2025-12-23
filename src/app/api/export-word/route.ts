/**
 * API route to export the weekly executive report to a Word document (.docx).
 *
 * This endpoint:
 * - Receives the project name and weekly report data
 * - Uses the 'docx' library to create a professional Word document
 * - Returns the document as a blob for download
 */
import { NextResponse } from "next/server";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from "docx";

// Force Node.js runtime (needed for docx library).
export const runtime = "nodejs";
// Always run on demand; no static caching.
export const dynamic = "force-dynamic";

type RiskDetail = {
  description: string;
  evidence: string;
  suggestedMitigation: string;
};

type WeeklyReportData = {
  executiveSummary: string[];
  progressSinceLastWeek: string[];
  currentRisks: RiskDetail[]; // Changed from string[] to RiskDetail[]
  leadershipAsks: string[];
  statusIndicators: {
    scope: "red" | "yellow" | "green";
    schedule: "red" | "yellow" | "green";
    resource: "red" | "yellow" | "green";
    risk: "red" | "yellow" | "green";
  };
};

export async function POST(req: Request) {
  try {
    const { projectName, weeklyReport } = await req.json();

    if (!projectName || !weeklyReport) {
      return NextResponse.json(
        { message: "projectName and weeklyReport are required." },
        { status: 400 }
      );
    }

    // Handle both old format (string[]) and new format (RiskDetail[])
    let report: WeeklyReportData;
    if (Array.isArray(weeklyReport.currentRisks) && weeklyReport.currentRisks.length > 0) {
      // Check if it's old format (strings) or new format (objects)
      if (typeof weeklyReport.currentRisks[0] === "string") {
        // Convert old format (string[]) to new format (RiskDetail[]).
        // We go through 'unknown' first to satisfy TypeScript's type checker.
        const legacyRisks = weeklyReport.currentRisks as unknown as string[];
        report = {
          ...weeklyReport,
          currentRisks: legacyRisks.map((risk) => ({
            description: risk,
            evidence: "Information not available",
            suggestedMitigation: "Information not available",
          })),
        } as WeeklyReportData;
      } else {
        report = weeklyReport as WeeklyReportData;
      }
    } else {
      report = weeklyReport as WeeklyReportData;
    }

    // Helper function to get status label from color code
    const getStatusLabel = (status: "red" | "yellow" | "green"): string => {
      switch (status) {
        case "red":
          return "In Danger";
        case "yellow":
          return "Some concerns";
        case "green":
          return "Everything looks good";
        default:
          return "Unknown";
      }
    };

    // Helper function to create bullet point paragraphs
    const createBulletPoints = (items: string[]): Paragraph[] => {
      if (items.length === 0) {
        return [
          new Paragraph({
            text: "Information not available",
            spacing: { after: 200 },
          }),
        ];
      }
      return items.map(
        (item) =>
          new Paragraph({
            text: item,
            bullet: {
              level: 0,
            },
            spacing: { after: 200 },
          })
      );
    };

    // Helper function to create risk detail paragraphs
    const createRiskParagraphs = (risks: RiskDetail[]): Paragraph[] => {
      if (risks.length === 0) {
        return [
          new Paragraph({
            text: "Information not available",
            spacing: { after: 200 },
          }),
        ];
      }
      const paragraphs: Paragraph[] = [];
      risks.forEach((risk, index) => {
        paragraphs.push(
          new Paragraph({
            text: `Risk ${index + 1}:`,
            heading: HeadingLevel.HEADING_3,
            spacing: { before: index > 0 ? 300 : 0, after: 200 },
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: "Risk Description: ",
                bold: true,
              }),
              new TextRun({
                text: risk.description,
              }),
            ],
            spacing: { after: 150 },
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: "a. Evidence: ",
                bold: true,
              }),
              new TextRun({
                text: risk.evidence,
              }),
            ],
            indent: { left: 400 },
            spacing: { after: 150 },
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: "b. Mitigation: ",
                bold: true,
              }),
              new TextRun({
                text: risk.suggestedMitigation,
              }),
            ],
            indent: { left: 400 },
            spacing: { after: 200 },
          })
        );
      });
      return paragraphs;
    };

    // Build the Word document structure
    const doc = new Document({
      sections: [
        {
          properties: {},
          children: [
            // Title: Project Name
            new Paragraph({
              text: projectName,
              heading: HeadingLevel.TITLE,
              alignment: AlignmentType.LEFT,
              spacing: { after: 400 },
            }),

            // Date
            new Paragraph({
              text: new Date().toLocaleDateString("en-US", {
                weekday: "long",
                year: "numeric",
                month: "long",
                day: "numeric",
              }),
              spacing: { after: 600 },
            }),

            // Status Indicators Section
            new Paragraph({
              text: "Status Indicators",
              heading: HeadingLevel.HEADING_2,
              spacing: { before: 400, after: 200 },
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: "Scope: ",
                  bold: true,
                }),
                new TextRun({
                  text: getStatusLabel(report.statusIndicators.scope),
                }),
              ],
              spacing: { after: 100 },
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: "Schedule: ",
                  bold: true,
                }),
                new TextRun({
                  text: getStatusLabel(report.statusIndicators.schedule),
                }),
              ],
              spacing: { after: 100 },
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: "Resource: ",
                  bold: true,
                }),
                new TextRun({
                  text: getStatusLabel(report.statusIndicators.resource),
                }),
              ],
              spacing: { after: 100 },
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: "Risk: ",
                  bold: true,
                }),
                new TextRun({
                  text: getStatusLabel(report.statusIndicators.risk),
                }),
              ],
              spacing: { after: 400 },
            }),

            // Executive Summary Section
            new Paragraph({
              text: "Executive Summary",
              heading: HeadingLevel.HEADING_2,
              spacing: { before: 400, after: 200 },
            }),
            ...createBulletPoints(report.executiveSummary),

            // Progress Since Last Week Section
            new Paragraph({
              text: "Progress Since Last Week",
              heading: HeadingLevel.HEADING_2,
              spacing: { before: 400, after: 200 },
            }),
            ...createBulletPoints(report.progressSinceLastWeek),

            // Current Risks Section
            new Paragraph({
              text: "Current Risks",
              heading: HeadingLevel.HEADING_2,
              spacing: { before: 400, after: 200 },
            }),
            ...createRiskParagraphs(report.currentRisks),

            // Leadership Asks Section
            new Paragraph({
              text: "Leadership Asks",
              heading: HeadingLevel.HEADING_2,
              spacing: { before: 400, after: 200 },
            }),
            ...createBulletPoints(report.leadershipAsks),
          ],
        },
      ],
    });

    // Generate the Word document as a buffer
    const buffer = await Packer.toBuffer(doc);

    // Next.js Response/NextResponse expects a BodyInit type. In Node, Buffer is
    // not part of that union in TypeScript, so we convert it to a Uint8Array,
    // which is accepted at runtime and keeps the binary data intact.
    const body = new Uint8Array(buffer);

    // Return the document as a binary response with appropriate headers
    return new NextResponse(body, {
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Disposition": `attachment; filename="${projectName.replace(/[^a-z0-9]/gi, "_")}_Weekly_Report_${new Date().toISOString().split("T")[0]}.docx"`,
      },
    });
  } catch (error) {
    console.error("Error generating Word document:", error);
    return NextResponse.json(
      { message: "Failed to generate Word document." },
      { status: 500 }
    );
  }
}

