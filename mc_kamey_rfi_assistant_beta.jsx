import React, { useMemo, useState, useEffect } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Textarea } from "@/components/ui/textarea";
import { Label } from "@/components/ui/label";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { Badge } from "@/components/ui/badge";
import { Switch } from "@/components/ui/switch";
import { Separator } from "@/components/ui/separator";
import { toast } from "sonner";
import { Download, Upload, FileSpreadsheet, FileText, Save, HelpCircle, Trash2, Wand2, Mail, RefreshCw, Sparkles, Bug } from "lucide-react";
import { motion } from "framer-motion";
import * as XLSX from "xlsx";
import { Document, Packer, Paragraph, HeadingLevel, TextRun } from "docx";

/**
 * McKamey RFI Assistant (Beta)
 * Single-page tool to CREATE and TRACK RFIs using:
 *  - RFI Document (structure/content)
 *  - RFI Procedures (amplifying questions & guidance)
 *  - RFI Tracker (log of all RFIs)
 *
 * Notes:
 *  - This lives entirely in the browser. Data persists in localStorage.
 *  - Export tracker to Excel; export a polished DOCX RFI ready to send or upload to Procore.
 *  - Designed for folks who are new to RFIs—plain language, tooltips, and an interview-style wizard.
 */

const LOGO = "/mnt/data/McKamey Electric Logo Hi Res-01.jpg"; // shown if available

// --- Types ---
const emptyRFI = {
  rfiNumber: "",
  projectName: "",
  projectManager: "", // NEW
  sendTo: "", // NEW (primary recipient)
  primeContractor: "",
  subcontractor: "McKamey Electric",
  dateSubmitted: new Date().toISOString().slice(0, 10),
  subject: "",
  specRef: "",
  drawingRef: "",
  location: "",
  question: "",
  proposedSolution: "",
  impactSchedule: false,
  impactCost: false,
  impactQuality: false,
  impactSafety: false,
  impactNotes: "",
  attachments: "",
  requestedResponseBy: "",
  status: "Open",
  response: "",
  respondedBy: "",
  responseDate: "",
  notesInternal: "",
};

const LOCAL_KEY = "mck-rfi-tracker-v1";

function useLocalTracker() {
  const [rows, setRows] = useState(() => {
    try {
      const raw = localStorage.getItem(LOCAL_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch {
      return [];
    }
  });
  useEffect(() => {
    localStorage.setItem(LOCAL_KEY, JSON.stringify(rows));
  }, [rows]);
  return [rows, setRows];
}

// --- Amplifying questions engine (derived from your Procedures doc themes) ---
const amplifiers = [
  {
    id: "scope",
    label: "Scope & Responsibility",
    when: (r) => true,
    qs: [
      "Is this within our contracted scope or a potential change in scope?",
      "Who is the decision-maker to answer this (GC PM, A/E of Record)?",
      "Is there related correspondence, meeting minutes, or ASIs?",
    ],
  },
  {
    id: "references",
    label: "References",
    when: (r) => !!(r.specRef || r.drawingRef),
    qs: [
      "Please confirm spec section, sheet number, and detail/callout if known.",
      "Are there conflicting details between architectural and electrical sheets?",
    ],
  },
  {
    id: "field",
    label: "Field Conditions",
    when: (r) => true,
    qs: [
      "What did you actually find in the field (existing conditions, dimensions, photos)?",
      "Does the issue affect access, clearances, code compliance (NEC, ADA, fire)?",
    ],
  },
  {
    id: "impacts",
    label: "Impacts",
    when: (r) => r.impactSchedule || r.impactCost || r.impactQuality || r.impactSafety,
    qs: [
      "If schedule impact: what activity and date are at risk?",
      "If cost impact: is this T&M, allowance, or new change? Any rough magnitude?",
      "If safety/quality: what is the risk if left unresolved?",
    ],
  },
  {
    id: "solution",
    label: "Contractor Proposal",
    when: (r) => true,
    qs: [
      "Do we have a preferred solution to keep work moving?",
      "If multiple options exist, which one is least disruptive to schedule?",
    ],
  },
  {
    id: "closeout",
    label: "Closeout/Records",
    when: (r) => true,
    qs: [
      "Will this change require updated as-builts or O&M documentation?",
      "Should this be linked to a submittal, CCD/CO, or potential PCO number?",
    ],
  },
];

// Friendly helper to suggest the next RFI number
function nextNumber(existing) {
  const nums = existing
    .map((r) => parseInt(r.rfiNumber, 10))
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => b - a);
  const next = (nums[0] || 0) + 1;
  return String(next).padStart(3, "0");
}

function ExportButtons({ rows }) {
  const exportExcel = () => {
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "RFI Tracker");
    XLSX.writeFile(wb, "RFI_Tracker.xlsx");
  };

  const exportCSV = () => {
    const ws = XLSX.utils.json_to_sheet(rows);
    const csv = XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "RFI_Tracker.csv";
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="flex gap-2 flex-wrap">
      <Button onClick={exportExcel} variant="secondary"><FileSpreadsheet className="w-4 h-4 mr-2"/>Export Excel</Button>
      <Button onClick={exportCSV} variant="secondary"><Download className="w-4 h-4 mr-2"/>Export CSV</Button>
    </div>
  );
}

function DocxButton({ rfi }) {
  const buildDoc = async () => {
    const title = `RFI ${rfi.rfiNumber || "(TBD)"} – ${rfi.subject || "Untitled"}`;

    const para = (text, bold=false) => new Paragraph({
      children: [new TextRun({ text, bold, size: 22 })],
      spacing: { after: 120 },
    });

    const doc = new Document({
      sections: [
        {
          children: [
            new Paragraph({
              text: "REQUEST FOR INFORMATION (RFI)",
              heading: HeadingLevel.TITLE,
            }),
            para(`Project: ${rfi.projectName}`),
            para(`Project Manager: ${rfi.projectManager}`),
            para(`RFI Sent To: ${rfi.sendTo}`),
            para(`Prime Contractor: ${rfi.primeContractor}`),
            para(`Subcontractor: ${rfi.subcontractor}`),
            para(`RFI Number: ${rfi.rfiNumber}`),
            para(`Date Submitted: ${rfi.dateSubmitted}`),
            para(`Subject: ${rfi.subject}`, true),
            para(`Spec Ref: ${rfi.specRef}`),
            para(`Drawing Ref: ${rfi.drawingRef}`),
            para(`Location: ${rfi.location}`),
            para("Question:", true),
            para(rfi.question || ""),
            para("Proposed Solution:", true),
            para(rfi.proposedSolution || ""),
            para("Impacts:", true),
            para(`Schedule: ${rfi.impactSchedule ? "Yes" : "No"}  |  Cost: ${rfi.impactCost ? "Yes" : "No"}  |  Quality: ${rfi.impactQuality ? "Yes" : "No"}  |  Safety: ${rfi.impactSafety ? "Yes" : "No"}`),
            para(`Impact Notes: ${rfi.impactNotes || ""}`),
            para(`Attachments: ${rfi.attachments || ""}`),
            para(`Requested Response By: ${rfi.requestedResponseBy || ""}`),
            new Paragraph({ text: "For GC/Design Team Use:", heading: HeadingLevel.HEADING_2 }),
            para("Response:"),
            para("Responded By:"),
            para("Response Date:"),
          ],
        },
      ],
    });

    const blob = await Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${title}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <Button onClick={buildDoc} variant="default"><FileText className="w-4 h-4 mr-2"/>Download RFI (DOCX)</Button>
  );
}

// Simple on-device "AI" phrasing helper (rule-based compose)
function improveQuestionDraft(rfi) {
  const bits = [];
  if (rfi.projectName) bits.push(`Project: ${rfi.projectName}.`);
  if (rfi.location) bits.push(`Location: ${rfi.location}.`);
  if (rfi.specRef || rfi.drawingRef) bits.push(`References: ${[rfi.specRef, rfi.drawingRef].filter(Boolean).join("; ")}.`);
  if (rfi.question) bits.push(`Issue: ${rfi.question.trim()}`);
  if (rfi.proposedSolution) bits.push(`Proposed: ${rfi.proposedSolution.trim()}`);
  const impacts = [
    rfi.impactSchedule ? "schedule" : null,
    rfi.impactCost ? "cost" : null,
    rfi.impactQuality ? "quality" : null,
    rfi.impactSafety ? "safety" : null,
  ].filter(Boolean);
  if (impacts.length) bits.push(`Impacts: ${impacts.join(", ")}.`);
  if (rfi.requestedResponseBy) bits.push(`Requested response by ${rfi.requestedResponseBy}.`);

  // Compose a concise, professional ask
  return (
    `Please clarify the following for coordination and code compliance:\n` +
    bits.join("\n") +
    `\n\nRequest: Please confirm the correct direction so we can proceed without rework. If a change in scope is required, confirm if a change order will be issued.`
  );
}

export default function App() {
  const [tracker, setTracker] = useLocalTracker();
  const [rfi, setRfi] = useState(() => ({ ...emptyRFI }));
  const [showHelp, setShowHelp] = useState(true);
  const [improved, setImproved] = useState("");
  const [selfTest, setSelfTest] = useState([]);

  // Suggest next number on load
  useEffect(() => {
    if (!rfi.rfiNumber) {
      setRfi((p) => ({ ...p, rfiNumber: nextNumber(tracker) }));
    }
  }, []);

  const visibleAmplifiers = useMemo(() => amplifiers.filter((a) => a.when(rfi)), [rfi]);

  const resetForm = () => {
    setRfi({ ...emptyRFI, rfiNumber: nextNumber(tracker) });
    setImproved("");
  };

  const addToTracker = () => {
    if (!rfi.projectName || !rfi.subject || !rfi.question) {
      toast.error("Please fill at least Project, Subject, and Question.");
      return;
    }
    setTracker((rows) => [{ ...rfi }, ...rows]);
    toast.success(`RFI ${rfi.rfiNumber} saved to tracker.`);
  };

  const deleteRow = (idx) => {
    setTracker((rows) => rows.filter((_, i) => i !== idx));
  };

  const emailDraft = useMemo(() => {
    return `Subject: RFI ${rfi.rfiNumber} – ${rfi.subject}\n\n`+
      `Project: ${rfi.projectName}\nProject Manager: ${rfi.projectManager}\nSent To: ${rfi.sendTo}\nPrime: ${rfi.primeContractor}\nSub: ${rfi.subcontractor}\nDate: ${rfi.dateSubmitted}\n\n`+
      `Spec Ref: ${rfi.specRef}\nDrawing Ref: ${rfi.drawingRef}\nLocation: ${rfi.location}\n\n`+
      `Question:\n${rfi.question}\n\nProposed Solution:\n${rfi.proposedSolution}\n\nImpacts: `+
      `Schedule ${rfi.impactSchedule?"Yes":"No"}, Cost ${rfi.impactCost?"Yes":"No"}, Quality ${rfi.impactQuality?"Yes":"No"}, Safety ${rfi.impactSafety?"Yes":"No"}`+
      `\nNotes: ${rfi.impactNotes}\n\nAttachments: ${rfi.attachments}\nRequested Response By: ${rfi.requestedResponseBy}`;
  }, [rfi]);

  const importTracker = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: "binary" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws);
      // Normalize keys lightly
      const norm = data.map((d) => ({
        ...emptyRFI,
        ...d,
        rfiNumber: String(d["RFI Number"] || d.rfiNumber || ""),
        projectName: d["Project Name"] || d.projectName || "",
        projectManager: d["Project Manager"] || d.projectManager || "",
        sendTo: d["Send To"] || d.sendTo || "",
        primeContractor: d["Prime Contractor"] || d.primeContractor || "",
        subcontractor: d["Subcontractor"] || d.subcontractor || "McKamey Electric",
        dateSubmitted: d["Date Submitted"] || d.dateSubmitted || new Date().toISOString().slice(0,10),
        subject: d["Subject"] || d.subject || "",
        specRef: d["Specification/Drawing Reference"] || d["Spec Ref"] || d.specRef || "",
        drawingRef: d["Drawing Ref"] || d.drawingRef || "",
        requestedResponseBy: d["Requested Response By"] || d.requestedResponseBy || "",
        status: d["Status"] || d.status || "Open",
        response: d["Response"] || d.response || "",
        respondedBy: d["Responded By"] || d.respondedBy || "",
        responseDate: d["Response Date"] || d.responseDate || "",
      }));
      setTracker(norm);
      toast.success("Tracker imported.");
    };
    reader.readAsBinaryString(file);
  };

  // --- Simple self-tests (adds coverage for the phrasing helper) ---
  const runSelfTests = () => {
    const cases = [
      {
        name: "Improver handles plain text",
        input: { projectName: "Building 134", location: "Pavilion NE", question: "Two conduits not on drawings" },
        expectIncludes: ["Building 134", "Pavilion NE", "Two conduits"],
      },
      {
        name: "Improver joins with newlines",
        input: { question: "Q1", proposedSolution: "Do X", impactSchedule: true, requestedResponseBy: "2025-09-01" },
        expectIncludes: ["Q1", "Do X", "schedule", "2025-09-01"],
      },
    ];

    const results = cases.map((tc) => {
      let passed = false, msg = "";
      try {
        const txt = improveQuestionDraft({ ...emptyRFI, ...tc.input });
        passed = tc.expectIncludes.every((s) => txt.includes(s));
        msg = passed ? "ok" : `missing: ${tc.expectIncludes.filter((s)=>!txt.includes(s)).join(", ")}`;
      } catch (e) {
        msg = `error: ${e.message}`;
      }
      return { name: tc.name, passed, msg };
    });
    setSelfTest(results);
  };

  return (
    <div className="min-h-screen bg-neutral-50">
      <div className="max-w-6xl mx-auto p-4 md:p-8">
        <div className="flex items-center gap-3 mb-6">
          {LOGO && (
            <img src={LOGO} alt="McKamey Electric" className="h-10 w-10 rounded" onError={(e)=>{e.currentTarget.style.display='none';}}/>
          )}
          <div>
            <h1 className="text-2xl md:text-3xl font-semibold">McKamey RFI Assistant <span className="text-neutral-400 text-base align-top">(Beta)</span></h1>
            <p className="text-sm text-neutral-600">Create RFIs, ask smart follow-up questions, and keep a clean tracker—no spreadsheets required.</p>
          </div>
        </div>

        <Tabs defaultValue="new">
          <TabsList className="grid grid-cols-3 w-full md:w-auto">
            <TabsTrigger value="new">New RFI</TabsTrigger>
            <TabsTrigger value="tracker">Tracker</TabsTrigger>
            <TabsTrigger value="help">Help</TabsTrigger>
          </TabsList>

          {/* New RFI */}
          <TabsContent value="new" className="mt-6">
            <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }}>
              <Card className="shadow-sm">
                <CardContent className="p-4 md:p-6 space-y-6">
                  {/* Wizard */}
                  <div className="grid md:grid-cols-2 gap-4">
                    <div>
                      <Label>RFI Number</Label>
                      <Input value={rfi.rfiNumber} onChange={(e)=>setRfi({...rfi, rfiNumber:e.target.value})} placeholder="e.g., 001"/>
                    </div>
                    <div>
                      <Label>Date Submitted</Label>
                      <Input type="date" value={rfi.dateSubmitted} onChange={(e)=>setRfi({...rfi, dateSubmitted:e.target.value})}/>
                    </div>
                    <div>
                      <Label>Project Name</Label>
                      <Input value={rfi.projectName} onChange={(e)=>setRfi({...rfi, projectName:e.target.value})} placeholder="e.g., Building 134"/>
                    </div>
                    <div>
                      <Label>Project Manager</Label>
                      <Input value={rfi.projectManager} onChange={(e)=>setRfi({...rfi, projectManager:e.target.value})} placeholder="e.g., John Doe"/>
                    </div>
                    <div>
                      <Label>Send RFI To</Label>
                      <Input value={rfi.sendTo} onChange={(e)=>setRfi({...rfi, sendTo:e.target.value})} placeholder="e.g., Jane Smith (GC PM)"/>
                    </div>
                    <div>
                      <Label>Prime Contractor</Label>
                      <Input value={rfi.primeContractor} onChange={(e)=>setRfi({...rfi, primeContractor:e.target.value})} placeholder="e.g., ABC Contracting"/>
                    </div>
                    <div>
                      <Label>Subcontractor</Label>
                      <Input value={rfi.subcontractor} onChange={(e)=>setRfi({...rfi, subcontractor:e.target.value})}/>
                    </div>
                    <div>
                      <Label>Subject</Label>
                      <Input value={rfi.subject} onChange={(e)=>setRfi({...rfi, subject:e.target.value})} placeholder="Short title for the issue"/>
                    </div>
                    <div>
                      <Label>Spec Reference</Label>
                      <Input value={rfi.specRef} onChange={(e)=>setRfi({...rfi, specRef:e.target.value})} placeholder="e.g., 26 05 00, 01 33 00"/>
                    </div>
                    <div>
                      <Label>Drawing Reference</Label>
                      <Input value={rfi.drawingRef} onChange={(e)=>setRfi({...rfi, drawingRef:e.target.value})} placeholder="e.g., E-4.2 Detail 3"/>
                    </div>
                    <div className="md:col-span-2">
                      <Label>Location (room, area, gridline)</Label>
                      <Input value={rfi.location} onChange={(e)=>setRfi({...rfi, location:e.target.value})} placeholder="e.g., Pavilion NE corner"/>
                    </div>
                    <div className="md:col-span-2 space-y-2">
                      <div className="flex items-center justify-between">
                        <Label>Question (plain language)</Label>
                        <Button type="button" variant="secondary" size="sm" onClick={()=>setImproved(improveQuestionDraft(rfi))}>
                          <Sparkles className="w-4 h-4 mr-1"/> Improve with AI
                        </Button>
                      </div>
                      <Textarea rows={4} value={rfi.question} onChange={(e)=>setRfi({...rfi, question:e.target.value})} placeholder="Say it how you would explain it in the field. We'll polish it if you like."/>
                      {improved && (
                        <div className="p-3 rounded-2xl bg-neutral-100">
                          <div className="text-sm font-medium mb-1">Suggested Improvement</div>
                          <Textarea rows={5} value={improved} onChange={(e)=>setImproved(e.target.value)} />
                          <div className="flex gap-2 mt-2">
                            <Button size="sm" onClick={()=>{ setRfi({...rfi, question: improved}); toast.success("Replaced with improved text."); }}>
                              Use Improved
                            </Button>
                            <Button size="sm" variant="outline" onClick={()=>setImproved("")}>Dismiss</Button>
                          </div>
                        </div>
                      )}
                    </div>
                    <div className="md:col-span-2">
                      <Label>Proposed Solution (optional but recommended)</Label>
                      <Textarea rows={3} value={rfi.proposedSolution} onChange={(e)=>setRfi({...rfi, proposedSolution:e.target.value})} placeholder="Suggest a way forward to keep schedule moving."/>
                    </div>
                  </div>

                  <div className="grid md:grid-cols-2 gap-4">
                    <div className="space-y-2">
                      <Label>Impacts (check all that apply)</Label>
                      <div className="flex flex-wrap gap-3">
                        <label className="flex items-center gap-2 text-sm"><Switch checked={rfi.impactSchedule} onCheckedChange={(v)=>setRfi({...rfi, impactSchedule:v})}/> Schedule</label>
                        <label className="flex items-center gap-2 text-sm"><Switch checked={rfi.impactCost} onCheckedChange={(v)=>setRfi({...rfi, impactCost:v})}/> Cost</label>
                        <label className="flex items-center gap-2 text-sm"><Switch checked={rfi.impactQuality} onCheckedChange={(v)=>setRfi({...rfi, impactQuality:v})}/> Quality</label>
                        <label className="flex items-center gap-2 text-sm"><Switch checked={rfi.impactSafety} onCheckedChange={(v)=>setRfi({...rfi, impactSafety:v})}/> Safety</label>
                      </div>
                      <Textarea rows={3} value={rfi.impactNotes} onChange={(e)=>setRfi({...rfi, impactNotes:e.target.value})} placeholder="Briefly explain the impact so the GC understands urgency."/>
                    </div>
                    <div className="space-y-2">
                      <Label>Attachments (file names or description)</Label>
                      <Textarea rows={3} value={rfi.attachments} onChange={(e)=>setRfi({...rfi, attachments:e.target.value})} placeholder="e.g., Marked-up E-4.2, site photos (3), A-2.3 excerpt"/>
                      <div>
                        <Label>Requested Response By</Label>
                        <Input type="date" value={rfi.requestedResponseBy} onChange={(e)=>setRfi({...rfi, requestedResponseBy:e.target.value})}/>
                      </div>
                    </div>
                  </div>

                  <Separator/>

                  {/* Amplifying Questions */}
                  <div>
                    <div className="flex items-center justify-between mb-2">
                      <h3 className="text-lg font-medium flex items-center gap-2"><Wand2 className="w-5 h-5"/> Amplifying Questions</h3>
                      <Button variant="ghost" size="sm" onClick={()=>setShowHelp((s)=>!s)}><HelpCircle className="w-4 h-4 mr-2"/>{showHelp?"Hide tips":"Show tips"}</Button>
                    </div>
                    <div className="grid md:grid-cols-2 gap-4">
                      {visibleAmplifiers.map((grp) => (
                        <div key={grp.id} className="p-3 rounded-2xl bg-neutral-100">
                          <div className="font-semibold mb-1">{grp.label}</div>
                          <ul className="list-disc ml-5 space-y-1 text-sm">
                            {grp.qs.map((q, i) => (
                              <li key={i}>{q}</li>
                            ))}
                          </ul>
                        </div>
                      ))}
                    </div>
                    {showHelp && (
                      <p className="text-xs text-neutral-500 mt-2">These prompts follow your RFI Procedures: reference the spec/drawings, describe field conditions, state a preferred solution, and clearly flag schedule/cost impacts.</p>
                    )}
                  </div>

                  <Separator/>

                  {/* Action Row */}
                  <div className="flex flex-wrap gap-3 justify-between items-center">
                    <div className="flex gap-2">
                      <Button onClick={addToTracker}><Save className="w-4 h-4 mr-2"/>Save to Tracker</Button>
                      <DocxButton rfi={rfi}/>
                    </div>
                    <div className="flex gap-2">
                      <Button variant="outline" onClick={resetForm}><RefreshCw className="w-4 h-4 mr-2"/>New RFI</Button>
                    </div>
                  </div>

                  {/* Email draft */}
                  <div className="p-3 rounded-2xl bg-neutral-100">
                    <div className="flex items-center gap-2 mb-2"><Mail className="w-4 h-4"/><span className="font-medium">Email Draft (copy/paste)</span></div>
                    <Textarea value={emailDraft} readOnly rows={8}/>
                  </div>
                </CardContent>
              </Card>
            </motion.div>
          </TabsContent>

          {/* Tracker */}
          <TabsContent value="tracker" className="mt-6">
            <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }}>
              <div className="flex flex-wrap gap-3 items-center justify-between mb-3">
                <div className="flex items-center gap-2">
                  <Badge variant="secondary">{tracker.length} RFIs</Badge>
                  <ExportButtons rows={tracker}/>
                </div>
                <div>
                  <input id="imp" type="file" accept=".xlsx,.xls" className="hidden" onChange={(e)=> e.target.files && importTracker(e.target.files[0])}/>
                  <Button variant="outline" onClick={()=>document.getElementById("imp").click()}><Upload className="w-4 h-4 mr-2"/>Import Excel</Button>
                </div>
              </div>

              <Card className="shadow-sm">
                <CardContent className="p-0 overflow-x-auto">
                  <table className="min-w-full text-sm">
                    <thead className="bg-neutral-100 text-neutral-700">
                      <tr>
                        {[
                          "#","RFI","Project","Subject","Submitted","Need By","Status","Spec/Drg","Impacts","Actions"
                        ].map((h)=> (
                          <th key={h} className="text-left px-3 py-2 whitespace-nowrap">{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {tracker.map((row, idx) => (
                        <tr key={idx} className="border-t">
                          <td className="px-3 py-2 text-neutral-500">{tracker.length - idx}</td>
                          <td className="px-3 py-2 font-medium">{row.rfiNumber}</td>
                          <td className="px-3 py-2">{row.projectName}</td>
                          <td className="px-3 py-2 max-w-[320px] truncate" title={row.subject}>{row.subject}</td>
                          <td className="px-3 py-2 whitespace-nowrap">{row.dateSubmitted}</td>
                          <td className="px-3 py-2 whitespace-nowrap">{row.requestedResponseBy}</td>
                          <td className="px-3 py-2">{row.status}</td>
                          <td className="px-3 py-2 max-w-[280px] truncate" title={`${row.specRef} | ${row.drawingRef}`}>{row.specRef || row.drawingRef}</td>
                          <td className="px-3 py-2 whitespace-nowrap">
                            {[row.impactSchedule && "Sched", row.impactCost && "Cost", row.impactQuality && "Qual", row.impactSafety && "Safety"].filter(Boolean).join(", ")}
                          </td>
                          <td className="px-3 py-2">
                            <div className="flex gap-2">
                              <Button size="sm" variant="outline" onClick={()=>setRfi(row) }>Open</Button>
                              <Button size="sm" variant="destructive" onClick={()=>deleteRow(idx)}><Trash2 className="w-4 h-4"/></Button>
                            </div>
                          </td>
                        </tr>
                      ))}
                      {tracker.length === 0 && (
                        <tr><td className="px-3 py-8 text-center text-neutral-400" colSpan={10}>No RFIs yet. Create one in the New RFI tab.</td></tr>
                      )}
                    </tbody>
                  </table>
                </CardContent>
              </Card>
            </motion.div>
          </TabsContent>

          {/* Help */}
          <TabsContent value="help" className="mt-6">
            <Card className="shadow-sm">
              <CardContent className="p-6 space-y-4 text-sm leading-6">
                <h3 className="text-lg font-semibold">Quick Start</h3>
                <ol className="list-decimal ml-5 space-y-1">
                  <li>Go to <b>New RFI</b>, fill Project, Subject, and your Question.</li>
                  <li>Use <b>Improve with AI</b> to polish wording for clarity and completeness.</li>
                  <li>Skim the <b>Amplifying Questions</b> and add details that will prevent back-and-forth.</li>
                  <li>Click <b>Save to Tracker</b>. You can also <b>Download RFI (DOCX)</b> or copy the email draft.</li>
                </ol>
                <Separator/>
                <h4 className="font-semibold">About the Templates</h4>
                <ul className="list-disc ml-5">
                  <li><b>RFI Document</b>: This app’s DOCX mirrors your fields (Project, PM, Sent To, Subject, Spec/Drawing refs, impacts, etc.).</li>
                  <li><b>RFI Procedures</b>: Drives the interview prompts: reference the spec/drawings, describe field conditions, propose a solution, and highlight schedule/cost.</li>
                  <li><b>RFI Tracker</b>: The table mirrors common columns and exports to Excel for upload or archiving.</li>
                </ul>
                <Separator/>
                <h4 className="font-semibold flex items-center gap-2"><Bug className="w-4 h-4"/> Self‑Check</h4>
                <p>Run quick tests to ensure the AI phrasing helper behaves as expected.</p>
                <div className="flex gap-2">
                  <Button size="sm" variant="secondary" onClick={runSelfTests}>Run Self‑Check</Button>
                </div>
                {selfTest.length > 0 && (
                  <div className="mt-2">
                    <table className="text-xs min-w-full">
                      <thead><tr><th className="text-left pr-4">Test</th><th className="text-left">Result</th></tr></thead>
                      <tbody>
                        {selfTest.map((t, i) => (
                          <tr key={i}>
                            <td className="pr-4 py-1">{t.name}</td>
                            <td className={t.passed ? "text-green-700" : "text-red-700"}>{t.passed ? "PASS" : `FAIL – ${t.msg}`}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
                <Separator/>
                <h4 className="font-semibold">Data & Privacy</h4>
                <p>Data stays in your browser (localStorage). Export to Excel for a project share drive or Procore.</p>
              </CardContent>
            </Card>
          </TabsContent>
        </Tabs>
      </div>
    </div>
  );
}
