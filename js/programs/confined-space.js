/**
 * Confined Space Program — 29 CFR 1910.146 / DAFMAN 91-203 Ch 23
 */

import { paragraphs, escapeHtml, lines } from "../wizard.js";
import {
  h1, h2, h3, h4, p, bullets, numbered, citation, table,
  signatureBlock, titleBlock, buildAndPack, paragraphsFrom,
  Paragraph, TextRun, PageBreak
} from "../docx-builder.js";

/* ===== Schema ===== */
export const schema = {
  id: "confined-space",
  title: "Confined Space Program",
  filename: "Confined_Space_Program",
  steps: [
    {
      title: "Identification",
      hint: "Information that appears in the title block, header, and footer.",
      fields: [
        { id: "orgName", type: "text", label: "Organization / Unit Name", required: true, placeholder: "e.g., 728th Air Mobility Squadron" },
        { id: "facilityName", type: "text", label: "Facility / Site", placeholder: "e.g., Incirlik AB Building 1234" },
        { id: "docId", type: "text", label: "Document ID", placeholder: "e.g., 728AMS-SE-CSP-001" },
        { id: "revision", type: "text", label: "Revision", placeholder: "e.g., Rev 0" },
        { id: "effectiveDate", type: "date", label: "Effective Date" },
        { id: "reviewCycle", type: "select", label: "Review Cycle", options: ["Annual", "Biennial", "Triennial"], default: "Annual" },
        { id: "preparedBy", type: "text", label: "Prepared By", placeholder: "Name, title" },
        { id: "framework", type: "select", label: "Primary Regulatory Framework",
          options: [
            { value: "29CFR", label: "29 CFR 1910.146 (Federal OSHA)" },
            { value: "DAFMAN", label: "DAFMAN 91-203 (DAF)" },
            { value: "BOTH", label: "Both 29 CFR and DAFMAN" },
          ], default: "BOTH" },
      ],
    },
    {
      title: "Scope & Purpose",
      hint: "What operations and personnel this program covers.",
      citation: "29 CFR 1910.146(c)(1) — Evaluation of workplace for permit spaces",
      fields: [
        { id: "scopeStatement", type: "textarea", label: "Scope Statement", rows: 5,
          placeholder: "Describe the operations, locations, and personnel covered by this program…",
          default: "This program applies to all personnel who enter, supervise entry into, attend, or perform rescue from permit-required confined spaces under the control of this organization, including contractors performing such work on the controlling employer's premises." },
        { id: "purposeStatement", type: "textarea", label: "Purpose Statement", rows: 4,
          default: "The purpose of this program is to identify confined spaces, evaluate their hazards, control entry through a written permit system, and protect personnel from atmospheric, engulfment, configuration, and other recognized hazards associated with confined space entry." },
        { id: "exclusions", type: "textarea", label: "Exclusions", rows: 3,
          placeholder: "Spaces or operations explicitly excluded (e.g., agricultural manure storage covered elsewhere)…" },
      ],
    },
    {
      title: "Roles & Responsibilities",
      hint: "Assign personnel to each role. Each role becomes a section in the program.",
      citation: "29 CFR 1910.146(d), (h)–(k) | DAFMAN 91-203 §23.4",
      fields: [
        { id: "programAdmin", type: "text", label: "Program Administrator", placeholder: "Name / Position", default: "Safety Manager" },
        { id: "entrySupervisor", type: "text", label: "Entry Supervisor", placeholder: "Position(s) authorized", default: "Qualified supervisor designated in writing" },
        { id: "authorizedEntrant", type: "text", label: "Authorized Entrant", placeholder: "Position(s) authorized", default: "Personnel trained per 1910.146(g)" },
        { id: "attendant", type: "text", label: "Attendant", placeholder: "Position(s) authorized", default: "Personnel trained per 1910.146(g)" },
        { id: "rescueService", type: "select", label: "Rescue Service Type",
          options: [
            { value: "in-house", label: "In-house rescue team" },
            { value: "external", label: "Off-site / external service" },
            { value: "non-entry", label: "Non-entry retrieval only" },
            { value: "combination", label: "Combination" },
          ], default: "external" },
        { id: "rescueContact", type: "text", label: "Rescue Service Contact / Phone", placeholder: "Name and 24-hour phone" },
      ],
    },
    {
      title: "Confined Space Inventory",
      hint: "List each confined space under your control. Each row becomes a row in the program's space inventory table.",
      citation: "29 CFR 1910.146(c)(1) | DAFMAN 91-203 §23.5",
      fields: [
        {
          id: "spaces", type: "repeater", itemLabel: "Space",
          label: "Confined Spaces",
          help: "Add each identified confined space.",
          fields: [
            { id: "spaceId", type: "text", label: "Space ID", placeholder: "e.g., CS-001" },
            { id: "location", type: "text", label: "Location / Description", placeholder: "Building, room, or system" },
            { id: "classification", type: "select", label: "Classification",
              options: ["Permit-Required Confined Space (PRCS)", "Non-Permit Confined Space (NPCS)", "Reclassified PRCS"] },
            { id: "hazards", type: "textarea", label: "Primary Hazards", rows: 2,
              placeholder: "Atmospheric, engulfment, configuration, mechanical, etc." },
          ],
        },
      ],
    },
    {
      title: "Hazard Identification",
      citation: "29 CFR 1910.146(c)(2), (d)(2), (d)(5)",
      fields: [
        { id: "hazardCategories", type: "checkbox-group", label: "Hazard Categories Addressed",
          options: [
            "Oxygen-deficient atmosphere (<19.5%)",
            "Oxygen-enriched atmosphere (>23.5%)",
            "Flammable atmosphere (>10% LEL)",
            "Toxic atmosphere (above PEL)",
            "Engulfment hazards",
            "Configuration / entrapment hazards",
            "Mechanical hazards",
            "Electrical hazards",
            "Thermal hazards",
            "Noise hazards",
            "Falling object hazards",
            "Other recognized serious hazards",
          ],
          default: [
            "Oxygen-deficient atmosphere (<19.5%)",
            "Flammable atmosphere (>10% LEL)",
            "Toxic atmosphere (above PEL)",
            "Engulfment hazards",
            "Configuration / entrapment hazards",
          ],
        },
        { id: "additionalHazards", type: "textarea", label: "Site-Specific Hazards (additional narrative)", rows: 4,
          placeholder: "Describe hazards unique to your operations…" },
      ],
    },
    {
      title: "Atmospheric Testing",
      citation: "29 CFR 1910.146(c)(5)(ii)(C), (d)(5)",
      fields: [
        { id: "testingOrder", type: "textarea", label: "Testing Sequence", rows: 3,
          default: "Atmospheric tests shall be performed in the following order: (1) Oxygen, (2) Combustible gases and vapors, (3) Toxic gases and vapors. Testing shall be performed from outside the space prior to entry and continuously monitored during entry." },
        { id: "acceptableLimits", type: "textarea", label: "Acceptable Atmospheric Limits", rows: 4,
          default: "Oxygen: 19.5%–23.5% by volume.\nFlammable gases/vapors: <10% of the Lower Explosive Limit (LEL).\nToxic substances: at or below applicable OSHA Permissible Exposure Limits (PELs) or ACGIH TLVs, whichever is more stringent." },
        { id: "instrumentRequirements", type: "textarea", label: "Instrument Calibration & Bump-Test", rows: 3,
          default: "Direct-reading instruments shall be calibrated per manufacturer's instructions. A bump test shall be performed before each day's use. Calibration records shall be retained for at least one year." },
      ],
    },
    {
      title: "Entry Permit System",
      citation: "29 CFR 1910.146(e), (f)",
      fields: [
        { id: "permitElements", type: "checkbox-group", label: "Required Permit Elements",
          options: [
            "Space identification", "Purpose of entry", "Date and authorized duration",
            "Authorized entrants", "Attendants", "Entry supervisor",
            "Hazards of the space", "Isolation measures",
            "Acceptable entry conditions", "Atmospheric test results and tester",
            "Rescue and emergency services", "Communication procedures",
            "Equipment required", "Special procedures (e.g., hot work)",
            "Additional permits attached", "Supervisor signature",
          ],
          default: [
            "Space identification", "Purpose of entry", "Date and authorized duration",
            "Authorized entrants", "Attendants", "Entry supervisor",
            "Hazards of the space", "Isolation measures",
            "Acceptable entry conditions", "Atmospheric test results and tester",
            "Rescue and emergency services", "Communication procedures",
            "Equipment required", "Supervisor signature",
          ],
        },
        { id: "permitDuration", type: "text", label: "Maximum Permit Duration", default: "One work shift, not to exceed 12 hours" },
        { id: "permitRetention", type: "text", label: "Permit Retention Period", default: "Minimum 1 year (29 CFR 1910.146(e)(6))" },
      ],
    },
    {
      title: "Training",
      citation: "29 CFR 1910.146(g), (k)(2)",
      fields: [
        { id: "trainingFrequency", type: "select", label: "Refresher Training Frequency",
          options: ["Annual", "Biennial", "As-needed only (per 1910.146(g)(2))"], default: "Annual" },
        { id: "trainingTopics", type: "textarea", label: "Training Topics", rows: 6,
          default: "Training shall include, at minimum: (1) hazards of confined spaces; (2) signs and symptoms of exposure; (3) consequences of exposure; (4) means of detecting hazards; (5) duties of each role (entrant, attendant, supervisor); (6) use of testing and PPE equipment; (7) rescue and emergency procedures; (8) permit system; (9) communications procedures." },
        { id: "trainingRecords", type: "textarea", label: "Training Record Retention", rows: 2,
          default: "Training records shall be retained for the duration of employment plus three years and shall include name, signature of trainer, and date." },
      ],
    },
    {
      title: "Rescue & Emergency Services",
      citation: "29 CFR 1910.146(d)(9), (k)",
      fields: [
        { id: "rescueArrangements", type: "textarea", label: "Rescue Service Arrangements", rows: 4,
          default: "Rescue services shall be evaluated for capability to respond timely (considering hazards identified), proficiency with the equipment, and access to the space. Off-site services shall be notified in advance of entry and confirm availability." },
        { id: "rescueEquipment", type: "textarea", label: "Required Rescue Equipment", rows: 3,
          default: "Retrieval systems shall be used whenever an authorized entrant enters a permit space, unless the equipment would increase the overall risk or not contribute to rescue. Equipment includes a chest or full-body harness, retrieval line attached above the entrant's center of gravity, and a mechanical device for vertical retrieval of more than 5 feet." },
          { id: "drillFrequency", type: "select", label: "Rescue Drill Frequency",
            options: ["Annual", "Semi-annual", "Per entry type as practicable"], default: "Annual" },
      ],
    },
    {
      title: "Contractor Coordination",
      citation: "29 CFR 1910.146(c)(8), (c)(9)",
      fields: [
        { id: "contractorBriefing", type: "textarea", label: "Contractor Briefing Requirements", rows: 5,
          default: "Before contractor entry, the host employer shall: (1) inform the contractor that the workplace contains permit spaces and that entry is allowed only through compliance with a permit program; (2) apprise the contractor of identified hazards and host's experience with the space; (3) apprise the contractor of any precautions or procedures host has implemented; (4) coordinate entry operations when both host and contractor personnel will be working in or near the space; and (5) debrief the contractor at conclusion." },
      ],
    },
    {
      title: "Program Review & Approvals",
      hint: "Program review cadence and approval signatures.",
      citation: "29 CFR 1910.146(d)(13), (d)(14)",
      fields: [
        { id: "reviewStatement", type: "textarea", label: "Program Review Statement", rows: 3,
          default: "This program shall be reviewed annually using canceled permits within one year of each entry, and revised as necessary, to ensure that employees participating in entry operations are protected from permit-space hazards." },
        { id: "approverSafety", type: "text", label: "Safety Manager (Approver)", placeholder: "Name, title" },
        { id: "approverOps", type: "text", label: "Operations Manager (Approver)", placeholder: "Name, title" },
        { id: "approverSenior", type: "text", label: "Senior Leader (Approver)", placeholder: "e.g., Squadron Commander, Plant Manager" },
      ],
    },
  ],
};

/* ===== Helpers ===== */
function frameworkCitation(state) {
  const fw = state.framework || "BOTH";
  if (fw === "29CFR") return "Reference: 29 CFR 1910.146 — Permit-required confined spaces.";
  if (fw === "DAFMAN") return "Reference: DAFMAN 91-203, Chapter 23 — Confined Spaces.";
  return "Reference: 29 CFR 1910.146 (Federal OSHA) and DAFMAN 91-203, Chapter 23 (DAF).";
}

/* ===== Preview renderer ===== */
export function renderPreview(state) {
  const esc = escapeHtml;
  const list = arr => (arr && arr.length)
    ? `<ul>${arr.map(i => `<li>${esc(i)}</li>`).join("")}</ul>`
    : `<p><em>(none specified)</em></p>`;

  const spacesTable = (state.spaces && state.spaces.length)
    ? `<table>
        <thead><tr><th>Space ID</th><th>Location</th><th>Classification</th><th>Primary Hazards</th></tr></thead>
        <tbody>${state.spaces.map(s => `
          <tr>
            <td>${esc(s.spaceId)}</td>
            <td>${esc(s.location)}</td>
            <td>${esc(s.classification)}</td>
            <td>${esc(s.hazards)}</td>
          </tr>`).join("")}
        </tbody>
      </table>`
    : `<p><em>(No spaces added yet — use the inventory step to add confined spaces.)</em></p>`;

  return `
    <div class="doc-title-block">
      <div style="font-weight:bold; font-size:13pt; color:#0f2742;">${esc(state.orgName) || "[Organization]"}</div>
      <h1>Confined Space Program</h1>
      <div class="subtitle">${esc(state.facilityName) || ""}</div>
      <div class="meta">
        ${state.docId ? `Document ID: <strong>${esc(state.docId)}</strong> &nbsp;|&nbsp; ` : ""}
        ${state.revision ? `${esc(state.revision)} &nbsp;|&nbsp; ` : ""}
        ${state.effectiveDate ? `Effective: ${esc(state.effectiveDate)}` : ""}
      </div>
    </div>

    <h2>1. Scope and Purpose</h2>
    <div class="citation-block">${esc(frameworkCitation(state))}</div>
    <h3>1.1 Scope</h3>
    ${paragraphs(state.scopeStatement)}
    <h3>1.2 Purpose</h3>
    ${paragraphs(state.purposeStatement)}
    ${state.exclusions ? `<h3>1.3 Exclusions</h3>${paragraphs(state.exclusions)}` : ""}

    <h2>2. Roles and Responsibilities</h2>
    <div class="citation-block">29 CFR 1910.146(d), (h)–(k) | DAFMAN 91-203 §23.4</div>
    <table>
      <thead><tr><th style="width:30%">Role</th><th>Assignment</th></tr></thead>
      <tbody>
        <tr><td>Program Administrator</td><td>${esc(state.programAdmin)}</td></tr>
        <tr><td>Entry Supervisor</td><td>${esc(state.entrySupervisor)}</td></tr>
        <tr><td>Authorized Entrant</td><td>${esc(state.authorizedEntrant)}</td></tr>
        <tr><td>Attendant</td><td>${esc(state.attendant)}</td></tr>
        <tr><td>Rescue Service</td><td>${esc(state.rescueService)} — ${esc(state.rescueContact)}</td></tr>
      </tbody>
    </table>

    <h2>3. Confined Space Inventory</h2>
    <div class="citation-block">29 CFR 1910.146(c)(1)</div>
    ${spacesTable}

    <h2>4. Hazard Identification</h2>
    <div class="citation-block">29 CFR 1910.146(c)(2), (d)(2)</div>
    <h3>4.1 Hazard Categories</h3>
    ${list(state.hazardCategories)}
    ${state.additionalHazards ? `<h3>4.2 Site-Specific Hazards</h3>${paragraphs(state.additionalHazards)}` : ""}

    <h2>5. Atmospheric Testing</h2>
    <div class="citation-block">29 CFR 1910.146(c)(5)(ii)(C), (d)(5)</div>
    <h3>5.1 Testing Sequence</h3>
    ${paragraphs(state.testingOrder)}
    <h3>5.2 Acceptable Limits</h3>
    ${paragraphs(state.acceptableLimits)}
    <h3>5.3 Instruments</h3>
    ${paragraphs(state.instrumentRequirements)}

    <h2>6. Entry Permit System</h2>
    <div class="citation-block">29 CFR 1910.146(e), (f)</div>
    <h3>6.1 Required Permit Elements</h3>
    ${list(state.permitElements)}
    <p><strong>Maximum Permit Duration:</strong> ${esc(state.permitDuration)}</p>
    <p><strong>Permit Retention:</strong> ${esc(state.permitRetention)}</p>

    <h2>7. Training</h2>
    <div class="citation-block">29 CFR 1910.146(g), (k)(2)</div>
    <p><strong>Refresher Frequency:</strong> ${esc(state.trainingFrequency)}</p>
    ${paragraphs(state.trainingTopics)}
    ${paragraphs(state.trainingRecords)}

    <h2>8. Rescue and Emergency Services</h2>
    <div class="citation-block">29 CFR 1910.146(d)(9), (k)</div>
    ${paragraphs(state.rescueArrangements)}
    ${paragraphs(state.rescueEquipment)}
    <p><strong>Drill Frequency:</strong> ${esc(state.drillFrequency)}</p>

    <h2>9. Contractor Coordination</h2>
    <div class="citation-block">29 CFR 1910.146(c)(8), (c)(9)</div>
    ${paragraphs(state.contractorBriefing)}

    <h2>10. Program Review</h2>
    ${paragraphs(state.reviewStatement)}

    <div class="signature-block">
      <h3>Approvals</h3>
      <p><strong>Safety Manager:</strong> ${esc(state.approverSafety) || "________________________"}</p>
      <p><strong>Operations Manager:</strong> ${esc(state.approverOps) || "________________________"}</p>
      <p><strong>Senior Leader:</strong> ${esc(state.approverSenior) || "________________________"}</p>
    </div>
  `;
}

/* ===== Docx renderer ===== */
export async function buildDocx(state) {
  const children = [];

  // Title block
  children.push(...titleBlock({
    title: "Confined Space Program",
    subtitle: state.facilityName || "",
    orgName: state.orgName,
    docId: state.docId,
    revision: state.revision,
    effectiveDate: state.effectiveDate,
    preparedBy: state.preparedBy,
  }));

  // §1 Scope & Purpose
  children.push(h2("1. Scope and Purpose"));
  children.push(citation(frameworkCitation(state)));
  children.push(h3("1.1 Scope"));
  children.push(...paragraphsFrom(state.scopeStatement));
  children.push(h3("1.2 Purpose"));
  children.push(...paragraphsFrom(state.purposeStatement));
  if (state.exclusions) {
    children.push(h3("1.3 Exclusions"));
    children.push(...paragraphsFrom(state.exclusions));
  }

  // §2 Roles
  children.push(h2("2. Roles and Responsibilities"));
  children.push(citation("29 CFR 1910.146(d), (h)–(k) | DAFMAN 91-203 §23.4"));
  children.push(table([
    ["Role", "Assignment"],
    ["Program Administrator", state.programAdmin || ""],
    ["Entry Supervisor", state.entrySupervisor || ""],
    ["Authorized Entrant", state.authorizedEntrant || ""],
    ["Attendant", state.attendant || ""],
    ["Rescue Service", `${state.rescueService || ""}${state.rescueContact ? " — " + state.rescueContact : ""}`],
  ], [3120, 6240]));

  // §3 Inventory
  children.push(h2("3. Confined Space Inventory"));
  children.push(citation("29 CFR 1910.146(c)(1)"));
  if (state.spaces && state.spaces.length) {
    const rows = [["Space ID", "Location", "Classification", "Primary Hazards"]];
    for (const s of state.spaces) {
      rows.push([s.spaceId || "", s.location || "", s.classification || "", s.hazards || ""]);
    }
    children.push(table(rows, [1500, 2700, 2400, 2760]));
  } else {
    children.push(p("No confined spaces have been catalogued. This section shall be populated prior to program approval."));
  }

  // §4 Hazards
  children.push(h2("4. Hazard Identification"));
  children.push(citation("29 CFR 1910.146(c)(2), (d)(2)"));
  children.push(h3("4.1 Hazard Categories"));
  children.push(...bullets(state.hazardCategories));
  if (state.additionalHazards) {
    children.push(h3("4.2 Site-Specific Hazards"));
    children.push(...paragraphsFrom(state.additionalHazards));
  }

  // §5 Atmospheric Testing
  children.push(h2("5. Atmospheric Testing"));
  children.push(citation("29 CFR 1910.146(c)(5)(ii)(C), (d)(5)"));
  children.push(h3("5.1 Testing Sequence"));
  children.push(...paragraphsFrom(state.testingOrder));
  children.push(h3("5.2 Acceptable Limits"));
  children.push(...paragraphsFrom(state.acceptableLimits));
  children.push(h3("5.3 Instrument Calibration"));
  children.push(...paragraphsFrom(state.instrumentRequirements));

  // §6 Permits
  children.push(h2("6. Entry Permit System"));
  children.push(citation("29 CFR 1910.146(e), (f)"));
  children.push(h3("6.1 Required Permit Elements"));
  children.push(...bullets(state.permitElements));
  children.push(p([{ text: "Maximum Permit Duration: ", bold: true }, state.permitDuration || ""]));
  children.push(p([{ text: "Permit Retention: ", bold: true }, state.permitRetention || ""]));

  // §7 Training
  children.push(h2("7. Training"));
  children.push(citation("29 CFR 1910.146(g), (k)(2)"));
  children.push(p([{ text: "Refresher Frequency: ", bold: true }, state.trainingFrequency || ""]));
  children.push(...paragraphsFrom(state.trainingTopics));
  children.push(...paragraphsFrom(state.trainingRecords));

  // §8 Rescue
  children.push(h2("8. Rescue and Emergency Services"));
  children.push(citation("29 CFR 1910.146(d)(9), (k)"));
  children.push(...paragraphsFrom(state.rescueArrangements));
  children.push(...paragraphsFrom(state.rescueEquipment));
  children.push(p([{ text: "Drill Frequency: ", bold: true }, state.drillFrequency || ""]));

  // §9 Contractors
  children.push(h2("9. Contractor Coordination"));
  children.push(citation("29 CFR 1910.146(c)(8), (c)(9)"));
  children.push(...paragraphsFrom(state.contractorBriefing));

  // §10 Review
  children.push(h2("10. Program Review"));
  children.push(...paragraphsFrom(state.reviewStatement));

  // Signatures
  children.push(...signatureBlock([
    { title: "Safety Manager", name: state.approverSafety },
    { title: "Operations Manager", name: state.approverOps },
    { title: "Senior Leader", name: state.approverSenior },
  ]));

  return await buildAndPack({
    children,
    orgName: state.orgName,
    programTitle: "Confined Space Program",
    docId: state.docId,
  });
}

export function downloadFilename(state) {
  const org = (state.orgName || "Program").replace(/[^A-Za-z0-9_-]+/g, "_").substring(0, 40);
  return `${org}_Confined_Space_Program.docx`;
}
