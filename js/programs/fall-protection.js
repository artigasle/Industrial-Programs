/**
 * Fall Protection Program
 * 29 CFR 1910 Subpart D (walking-working surfaces) / DAFMAN 91-203 Ch 13
 * Reference for construction is 29 CFR 1926 Subpart M; this builder is anchored
 * to general industry but the framework selector exposes either citation set.
 */

import { paragraphs, escapeHtml } from "../wizard.js";
import {
  h1, h2, h3, h4, p, bullets, numbered, citation, table,
  signatureBlock, titleBlock, buildAndPack, paragraphsFrom,
} from "../docx-builder.js";

export const schema = {
  id: "fall-protection",
  title: "Fall Protection Program",
  filename: "Fall_Protection_Program",
  steps: [
    {
      title: "Identification",
      fields: [
        { id: "orgName", type: "text", label: "Organization / Unit", required: true },
        { id: "facilityName", type: "text", label: "Facility / Site" },
        { id: "docId", type: "text", label: "Document ID", placeholder: "e.g., SFM-FP-001" },
        { id: "revision", type: "text", label: "Revision" },
        { id: "effectiveDate", type: "date", label: "Effective Date" },
        { id: "preparedBy", type: "text", label: "Prepared By" },
        { id: "industryScope", type: "select", label: "Industry Scope",
          options: [
            { value: "general", label: "General Industry (29 CFR 1910 Subpart D & I)" },
            { value: "construction", label: "Construction (29 CFR 1926 Subpart M)" },
            { value: "both", label: "Both general industry and construction" },
          ], default: "general" },
        { id: "framework", type: "select", label: "Primary Regulatory Framework",
          options: [
            { value: "29CFR", label: "29 CFR (Federal OSHA)" },
            { value: "DAFMAN", label: "DAFMAN 91-203" },
            { value: "BOTH", label: "Both 29 CFR and DAFMAN" },
          ], default: "BOTH" },
        { id: "triggerHeight", type: "text", label: "Trigger Height", default: "4 feet (general industry) / 6 feet (construction)",
          help: "Heights at or above which fall protection is required." },
      ],
    },
    {
      title: "Scope & Purpose",
      citation: "29 CFR 1910.28 (general industry) | 29 CFR 1926.501 (construction)",
      fields: [
        { id: "scopeStatement", type: "textarea", label: "Scope", rows: 5,
          default: "This program applies to all personnel who work on walking-working surfaces with unprotected sides or edges 4 feet or more above a lower level (general industry), or who work at heights of 6 feet or more above a lower level on construction activities. It covers walking-working surface design, fall protection system selection, equipment use, training, inspection, and rescue planning." },
        { id: "purposeStatement", type: "textarea", label: "Purpose", rows: 4,
          default: "The purpose of this program is to protect employees from falls from elevation by identifying fall hazards, selecting appropriate fall protection systems, providing trained personnel and inspected equipment, and ensuring prompt rescue capability following a fall arrest event." },
      ],
    },
    {
      title: "Roles & Responsibilities",
      citation: "29 CFR 1910.30 | 29 CFR 1926.502, .503",
      fields: [
        { id: "programAdmin", type: "text", label: "Program Administrator", default: "Safety Manager" },
        { id: "competentPerson", type: "textarea", label: "Competent Person — Definition & Authority", rows: 4,
          default: "A Competent Person is one capable of identifying existing and predictable hazards in the surroundings or working conditions which are unsanitary, hazardous, or dangerous to employees, and who has authorization to take prompt corrective measures to eliminate them. The Competent Person is responsible for selecting fall protection systems, supervising installation, conducting equipment inspections, and removing defective equipment from service." },
        { id: "qualifiedPerson", type: "textarea", label: "Qualified Person — Definition", rows: 3,
          default: "A Qualified Person is one who, by possession of a recognized degree, certificate, or professional standing, or who by extensive knowledge, training, and experience, has successfully demonstrated the ability to solve or resolve problems related to the subject matter, the work, or the project. A Qualified Person designs anchorage systems and certifies horizontal lifelines." },
        { id: "authorizedUser", type: "textarea", label: "Authorized User — Definition & Duties", rows: 3,
          default: "An Authorized User is an employee assigned by the employer to perform a specific task or to be at a specific location at the jobsite. Authorized Users shall follow the fall protection plan, properly use and inspect issued equipment before each use, report defects, and not use equipment with which they have not been trained." },
      ],
    },
    {
      title: "Hazard Assessment",
      hint: "Document the locations and tasks where fall hazards exist.",
      citation: "29 CFR 1910.22(d), 1910.28 | 29 CFR 1926.501",
      fields: [
        {
          id: "hazardLocations", type: "repeater", itemLabel: "Hazard Location",
          label: "Identified Fall Hazard Locations",
          fields: [
            { id: "location", type: "text", label: "Location / Task" },
            { id: "height", type: "text", label: "Height of Potential Fall", placeholder: "e.g., 14 ft" },
            { id: "surface", type: "text", label: "Walking-Working Surface", placeholder: "e.g., flat roof, mezzanine edge" },
            { id: "controlMethod", type: "select", label: "Selected Control",
              options: [
                "Guardrail system",
                "Safety net system",
                "Personal fall arrest system (PFAS)",
                "Travel restraint system",
                "Positioning device",
                "Designated area (low-slope roofs)",
                "Warning line system",
                "Hole cover",
                "Elimination (engineering)",
              ] },
            { id: "anchorage", type: "text", label: "Anchorage Reference", placeholder: "e.g., A-12 (5,000 lb certified)" },
          ],
        },
      ],
    },
    {
      title: "System Selection Hierarchy",
      citation: "29 CFR 1910.28(b)(1)(i), 1926.501(b)",
      fields: [
        { id: "hierarchyStatement", type: "textarea", label: "Hierarchy of Controls", rows: 6,
          default: "Fall hazards shall be controlled using the following hierarchy of preference:\n1. Elimination — modify work so the fall hazard does not exist (e.g., ground-level performance).\n2. Passive systems — guardrails, safety net systems, hole covers that do not require user action.\n3. Restraint — systems that prevent the user from reaching the fall hazard.\n4. Fall arrest — systems that arrest a fall after it has begun (last resort).\n5. Administrative controls — designated areas, warning line systems, or work practices (only where higher-order controls are infeasible)." },
        { id: "infeasibilityStatement", type: "textarea", label: "Infeasibility Documentation", rows: 4,
          default: "Where the employer demonstrates that conventional fall protection is infeasible or creates a greater hazard, a written fall protection plan that meets the requirements of 29 CFR 1926.502(k) shall be developed and implemented." },
      ],
    },
    {
      title: "Personal Fall Arrest Systems (PFAS)",
      citation: "29 CFR 1910.140, 1926.502(d)",
      fields: [
        { id: "pfasComponents", type: "checkbox-group", label: "PFAS Required Components",
          options: [
            "Full-body harness (no body belts)",
            "Lanyard or self-retracting lifeline (SRL)",
            "Anchorage capable of 5,000 lb per worker or 2:1 safety factor designed by Qualified Person",
            "Connectors with double-acting self-closing/self-locking keepers",
            "Shock-absorbing element",
            "Deceleration device",
          ],
          default: [
            "Full-body harness (no body belts)",
            "Lanyard or self-retracting lifeline (SRL)",
            "Anchorage capable of 5,000 lb per worker or 2:1 safety factor designed by Qualified Person",
            "Connectors with double-acting self-closing/self-locking keepers",
            "Shock-absorbing element",
          ],
        },
        { id: "pfasRequirements", type: "textarea", label: "PFAS Performance Requirements", rows: 6,
          default: "When stopping a fall, PFAS shall:\n• Limit maximum arresting force on an employee to 1,800 lbf when used with a body harness.\n• Be rigged such that an employee can neither free fall more than 6 feet nor contact any lower level.\n• Bring an employee to a complete stop and limit maximum deceleration distance to 3.5 feet.\n• Have sufficient strength to withstand twice the potential impact energy of an employee free falling a distance of 6 feet, or the free fall distance permitted by the system, whichever is less." },
        { id: "fallClearance", type: "textarea", label: "Fall Clearance Calculation Requirements", rows: 4,
          default: "Fall clearance shall be calculated before each use accounting for: (1) length of lanyard or extended SRL; (2) deceleration distance (typically 3.5 ft for shock-absorbing lanyards); (3) harness stretch (typically 1 ft); (4) D-ring shift (typically 1 ft); (5) worker height; and (6) safety factor (typically 2 ft). Clearance shall be verified greater than the calculated total fall distance." },
      ],
    },
    {
      title: "Inspection & Maintenance",
      citation: "29 CFR 1910.140(c)(18), 1926.502(d)(21)",
      fields: [
        { id: "preuseInspection", type: "textarea", label: "Pre-Use Inspection Requirements", rows: 5,
          default: "Personal fall protection equipment shall be inspected by the user before each use for: webbing wear, cuts, burns, chemical damage; stitching integrity; hardware corrosion, deformation, or cracks; D-ring rotation; lanyard / SRL retraction; shock absorber pack integrity; legibility of identification and load tags. Defective equipment shall be removed from service and tagged 'Do Not Use'." },
        { id: "periodicInspection", type: "textarea", label: "Periodic Competent Person Inspection", rows: 4,
          default: "Annually (or at intervals specified by the manufacturer), all fall protection equipment shall be inspected by a Competent Person other than the user. Inspection records shall be retained for the service life of the equipment and shall include: equipment identifier, date, inspector, condition findings, and disposition." },
        { id: "removalCriteria", type: "textarea", label: "Removal-from-Service Criteria", rows: 4,
          default: "Equipment shall be immediately removed from service if: (1) it has been subjected to a fall arrest event (regardless of visible damage); (2) the shock absorber pack is deployed; (3) any defect identified during inspection cannot be repaired by the manufacturer; (4) the manufacturer's recommended service life has been exceeded; (5) the equipment cannot be positively identified." },
      ],
    },
    {
      title: "Training",
      citation: "29 CFR 1910.30 | 29 CFR 1926.503",
      fields: [
        { id: "trainingContent", type: "textarea", label: "Training Content", rows: 6,
          default: "Each employee exposed to fall hazards shall be trained by a Qualified Person in:\n• Nature of fall hazards in the work area;\n• Procedures for installing, inspecting, operating, maintaining, and disassembling fall protection systems;\n• Use and operation of fall protection systems including PFAS, guardrail systems, safety nets, warning line systems, and other equipment used;\n• Correct procedures for handling and storing equipment and materials;\n• Role of each employee in the fall protection plan;\n• Limitations of the use of mechanical equipment performing overhand bricklaying operations on low-slope roofs (if applicable);\n• Standards contained in 29 CFR 1910 Subpart D and/or 1926 Subpart M." },
        { id: "trainingFrequency", type: "select", label: "Retraining Frequency",
          options: [
            "When required by 1910.30 / 1926.503 (no fixed interval)",
            "Annual",
            "Biennial",
            "Per organizational policy",
          ], default: "Annual" },
        { id: "trainingTriggers", type: "textarea", label: "Retraining Triggers", rows: 4,
          default: "Retraining shall be provided when:\n• Changes in the workplace render previous training obsolete;\n• Changes in fall protection systems or equipment render previous training obsolete;\n• Inadequacies in an affected employee's knowledge or use of fall protection systems or equipment indicate the employee has not retained the requisite understanding or skill." },
        { id: "trainingCert", type: "text", label: "Training Certification Retention",
          default: "Maintained for duration of employment plus 3 years" },
      ],
    },
    {
      title: "Rescue Planning",
      citation: "29 CFR 1910.140(c)(21), 1926.502(d)(20)",
      fields: [
        { id: "rescueRequirement", type: "textarea", label: "Rescue Requirement Statement", rows: 4,
          default: "The employer shall provide for prompt rescue of employees in the event of a fall, or shall ensure that employees are able to rescue themselves. Suspension trauma can become life-threatening within minutes; therefore, rescue capability shall be in place before any fall arrest exposure begins." },
        { id: "rescueMode", type: "select", label: "Primary Rescue Mode",
          options: [
            "Self-rescue (descent device or trauma straps + relief)",
            "Assisted rescue by trained co-workers",
            "Aerial lift retrieval",
            "External emergency services (fire/rescue)",
            "Combination",
          ], default: "Combination" },
        { id: "rescueEquipment", type: "textarea", label: "Rescue Equipment Required at Work Site", rows: 4,
          placeholder: "List rescue kit components, descent devices, trauma straps, ladders, lifting devices, etc." },
        { id: "rescueResponse", type: "text", label: "Maximum Acceptable Time to Reach Suspended Worker",
          default: "6 minutes (industry practice for suspension trauma mitigation)" },
        { id: "rescueDrills", type: "select", label: "Rescue Drill Frequency",
          options: ["Annual", "Semi-annual", "Per project mobilization"], default: "Annual" },
      ],
    },
    {
      title: "Approvals",
      fields: [
        { id: "approverSafety", type: "text", label: "Safety Manager (Approver)" },
        { id: "approverOps", type: "text", label: "Operations Manager (Approver)" },
        { id: "approverSenior", type: "text", label: "Senior Leader (Approver)" },
      ],
    },
  ],
};

function frameworkCitation(state) {
  const fw = state.framework || "BOTH";
  const ind = state.industryScope || "general";
  const cfr = ind === "construction"
    ? "29 CFR 1926 Subpart M — Fall Protection (Construction)"
    : ind === "both"
      ? "29 CFR 1910 Subpart D (general industry) and 29 CFR 1926 Subpart M (construction)"
      : "29 CFR 1910 Subpart D — Walking-Working Surfaces (General Industry)";
  if (fw === "29CFR") return `Reference: ${cfr}.`;
  if (fw === "DAFMAN") return "Reference: DAFMAN 91-203, Chapter 13 — Fall Protection.";
  return `Reference: ${cfr}; and DAFMAN 91-203, Chapter 13 (DAF).`;
}

export function renderPreview(state) {
  const esc = escapeHtml;
  const list = arr => (arr && arr.length)
    ? `<ul>${arr.map(i => `<li>${esc(i)}</li>`).join("")}</ul>`
    : `<p><em>(none specified)</em></p>`;

  const hazards = (state.hazardLocations && state.hazardLocations.length)
    ? `<table>
        <thead><tr><th>Location / Task</th><th>Height</th><th>Surface</th><th>Control</th><th>Anchorage</th></tr></thead>
        <tbody>${state.hazardLocations.map(h => `
          <tr>
            <td>${esc(h.location)}</td>
            <td>${esc(h.height)}</td>
            <td>${esc(h.surface)}</td>
            <td>${esc(h.controlMethod)}</td>
            <td>${esc(h.anchorage)}</td>
          </tr>`).join("")}
        </tbody>
      </table>`
    : `<p><em>(No hazard locations added yet.)</em></p>`;

  return `
    <div class="doc-title-block">
      <div style="font-weight:bold; font-size:13pt; color:#0f2742;">${esc(state.orgName) || "[Organization]"}</div>
      <h1>Fall Protection Program</h1>
      <div class="subtitle">${esc(state.facilityName) || ""}</div>
      <div class="meta">
        ${state.docId ? `Document ID: <strong>${esc(state.docId)}</strong> &nbsp;|&nbsp; ` : ""}
        ${state.revision ? `${esc(state.revision)} &nbsp;|&nbsp; ` : ""}
        ${state.effectiveDate ? `Effective: ${esc(state.effectiveDate)}` : ""}
      </div>
    </div>

    <h2>1. Scope and Purpose</h2>
    <div class="citation-block">${esc(frameworkCitation(state))}</div>
    <p><strong>Trigger Height:</strong> ${esc(state.triggerHeight)}</p>
    <h3>1.1 Scope</h3>
    ${paragraphs(state.scopeStatement)}
    <h3>1.2 Purpose</h3>
    ${paragraphs(state.purposeStatement)}

    <h2>2. Roles and Responsibilities</h2>
    <div class="citation-block">29 CFR 1910.30 | 29 CFR 1926.502, .503</div>
    <p><strong>Program Administrator:</strong> ${esc(state.programAdmin)}</p>
    <h3>2.1 Competent Person</h3>
    ${paragraphs(state.competentPerson)}
    <h3>2.2 Qualified Person</h3>
    ${paragraphs(state.qualifiedPerson)}
    <h3>2.3 Authorized User</h3>
    ${paragraphs(state.authorizedUser)}

    <h2>3. Hazard Assessment</h2>
    <div class="citation-block">29 CFR 1910.22(d), 1910.28 | 29 CFR 1926.501</div>
    ${hazards}

    <h2>4. System Selection Hierarchy</h2>
    <div class="citation-block">29 CFR 1910.28(b)(1)(i), 1926.501(b)</div>
    ${paragraphs(state.hierarchyStatement)}
    <h3>4.1 Infeasibility Documentation</h3>
    ${paragraphs(state.infeasibilityStatement)}

    <h2>5. Personal Fall Arrest Systems</h2>
    <div class="citation-block">29 CFR 1910.140, 1926.502(d)</div>
    <h3>5.1 Required Components</h3>
    ${list(state.pfasComponents)}
    <h3>5.2 Performance Requirements</h3>
    ${paragraphs(state.pfasRequirements)}
    <h3>5.3 Fall Clearance</h3>
    ${paragraphs(state.fallClearance)}

    <h2>6. Inspection and Maintenance</h2>
    <div class="citation-block">29 CFR 1910.140(c)(18), 1926.502(d)(21)</div>
    <h3>6.1 Pre-Use Inspection</h3>
    ${paragraphs(state.preuseInspection)}
    <h3>6.2 Periodic Inspection by Competent Person</h3>
    ${paragraphs(state.periodicInspection)}
    <h3>6.3 Removal-from-Service Criteria</h3>
    ${paragraphs(state.removalCriteria)}

    <h2>7. Training</h2>
    <div class="citation-block">29 CFR 1910.30 | 29 CFR 1926.503</div>
    ${paragraphs(state.trainingContent)}
    <p><strong>Retraining Frequency:</strong> ${esc(state.trainingFrequency)}</p>
    <h3>7.1 Retraining Triggers</h3>
    ${paragraphs(state.trainingTriggers)}
    <p><strong>Training Records:</strong> ${esc(state.trainingCert)}</p>

    <h2>8. Rescue Planning</h2>
    <div class="citation-block">29 CFR 1910.140(c)(21), 1926.502(d)(20)</div>
    ${paragraphs(state.rescueRequirement)}
    <p><strong>Primary Rescue Mode:</strong> ${esc(state.rescueMode)}</p>
    <h3>8.1 Rescue Equipment</h3>
    ${paragraphs(state.rescueEquipment)}
    <p><strong>Max Time to Reach Suspended Worker:</strong> ${esc(state.rescueResponse)}</p>
    <p><strong>Drill Frequency:</strong> ${esc(state.rescueDrills)}</p>

    <div class="signature-block">
      <h3>Approvals</h3>
      <p><strong>Safety Manager:</strong> ${esc(state.approverSafety) || "________________________"}</p>
      <p><strong>Operations Manager:</strong> ${esc(state.approverOps) || "________________________"}</p>
      <p><strong>Senior Leader:</strong> ${esc(state.approverSenior) || "________________________"}</p>
    </div>
  `;
}

export async function buildDocx(state) {
  const children = [];

  children.push(...titleBlock({
    title: "Fall Protection Program",
    subtitle: state.facilityName || "",
    orgName: state.orgName,
    docId: state.docId,
    revision: state.revision,
    effectiveDate: state.effectiveDate,
    preparedBy: state.preparedBy,
  }));

  children.push(h2("1. Scope and Purpose"));
  children.push(citation(frameworkCitation(state)));
  children.push(p([{ text: "Trigger Height: ", bold: true }, state.triggerHeight || ""]));
  children.push(h3("1.1 Scope"));
  children.push(...paragraphsFrom(state.scopeStatement));
  children.push(h3("1.2 Purpose"));
  children.push(...paragraphsFrom(state.purposeStatement));

  children.push(h2("2. Roles and Responsibilities"));
  children.push(citation("29 CFR 1910.30 | 29 CFR 1926.502, .503"));
  children.push(p([{ text: "Program Administrator: ", bold: true }, state.programAdmin || ""]));
  children.push(h3("2.1 Competent Person"));
  children.push(...paragraphsFrom(state.competentPerson));
  children.push(h3("2.2 Qualified Person"));
  children.push(...paragraphsFrom(state.qualifiedPerson));
  children.push(h3("2.3 Authorized User"));
  children.push(...paragraphsFrom(state.authorizedUser));

  children.push(h2("3. Hazard Assessment"));
  children.push(citation("29 CFR 1910.22(d), 1910.28 | 29 CFR 1926.501"));
  if (state.hazardLocations && state.hazardLocations.length) {
    const rows = [["Location / Task", "Height", "Surface", "Control", "Anchorage"]];
    for (const h of state.hazardLocations) {
      rows.push([h.location || "", h.height || "", h.surface || "", h.controlMethod || "", h.anchorage || ""]);
    }
    children.push(table(rows, [2400, 1100, 1900, 2300, 1660]));
  } else {
    children.push(p("No fall hazard locations have been catalogued. A site walk-down shall be performed and this section populated prior to program approval."));
  }

  children.push(h2("4. System Selection Hierarchy"));
  children.push(citation("29 CFR 1910.28(b)(1)(i), 1926.501(b)"));
  children.push(...paragraphsFrom(state.hierarchyStatement));
  children.push(h3("4.1 Infeasibility Documentation"));
  children.push(...paragraphsFrom(state.infeasibilityStatement));

  children.push(h2("5. Personal Fall Arrest Systems"));
  children.push(citation("29 CFR 1910.140, 1926.502(d)"));
  children.push(h3("5.1 Required Components"));
  children.push(...bullets(state.pfasComponents));
  children.push(h3("5.2 Performance Requirements"));
  children.push(...paragraphsFrom(state.pfasRequirements));
  children.push(h3("5.3 Fall Clearance"));
  children.push(...paragraphsFrom(state.fallClearance));

  children.push(h2("6. Inspection and Maintenance"));
  children.push(citation("29 CFR 1910.140(c)(18), 1926.502(d)(21)"));
  children.push(h3("6.1 Pre-Use Inspection"));
  children.push(...paragraphsFrom(state.preuseInspection));
  children.push(h3("6.2 Periodic Inspection by Competent Person"));
  children.push(...paragraphsFrom(state.periodicInspection));
  children.push(h3("6.3 Removal-from-Service Criteria"));
  children.push(...paragraphsFrom(state.removalCriteria));

  children.push(h2("7. Training"));
  children.push(citation("29 CFR 1910.30 | 29 CFR 1926.503"));
  children.push(...paragraphsFrom(state.trainingContent));
  children.push(p([{ text: "Retraining Frequency: ", bold: true }, state.trainingFrequency || ""]));
  children.push(h3("7.1 Retraining Triggers"));
  children.push(...paragraphsFrom(state.trainingTriggers));
  children.push(p([{ text: "Training Records: ", bold: true }, state.trainingCert || ""]));

  children.push(h2("8. Rescue Planning"));
  children.push(citation("29 CFR 1910.140(c)(21), 1926.502(d)(20)"));
  children.push(...paragraphsFrom(state.rescueRequirement));
  children.push(p([{ text: "Primary Rescue Mode: ", bold: true }, state.rescueMode || ""]));
  children.push(h3("8.1 Rescue Equipment"));
  children.push(...paragraphsFrom(state.rescueEquipment));
  children.push(p([{ text: "Max Time to Reach Suspended Worker: ", bold: true }, state.rescueResponse || ""]));
  children.push(p([{ text: "Drill Frequency: ", bold: true }, state.rescueDrills || ""]));

  children.push(...signatureBlock([
    { title: "Safety Manager", name: state.approverSafety },
    { title: "Operations Manager", name: state.approverOps },
    { title: "Senior Leader", name: state.approverSenior },
  ]));

  return await buildAndPack({
    children,
    orgName: state.orgName,
    programTitle: "Fall Protection Program",
    docId: state.docId,
  });
}

export function downloadFilename(state) {
  const org = (state.orgName || "Program").replace(/[^A-Za-z0-9_-]+/g, "_").substring(0, 40);
  return `${org}_Fall_Protection_Program.docx`;
}
