/**
 * Master Entry Plan (MEP) — per-space entry plan
 * Anchored in 29 CFR 1910.146 and DAFMAN 91-203 Ch 23
 */

import { paragraphs, escapeHtml } from "../wizard.js";
import {
  h1, h2, h3, h4, p, bullets, numbered, citation, table,
  signatureBlock, titleBlock, buildAndPack, paragraphsFrom,
} from "../docx-builder.js";

export const schema = {
  id: "master-entry-plan",
  title: "Master Entry Plan",
  filename: "Master_Entry_Plan",
  steps: [
    {
      title: "Identification",
      hint: "Identifies the specific space or asset this MEP covers.",
      fields: [
        { id: "orgName", type: "text", label: "Organization / Unit", required: true },
        { id: "docId", type: "text", label: "Document ID", placeholder: "e.g., 728AMS-SE-MEP-C17" },
        { id: "revision", type: "text", label: "Revision", placeholder: "Rev 0" },
        { id: "effectiveDate", type: "date", label: "Effective Date" },
        { id: "preparedBy", type: "text", label: "Prepared By" },
        { id: "spaceName", type: "text", label: "Space / Asset Name", required: true,
          placeholder: "e.g., C-17 Fuel Cell #2, Boiler Drum BD-101" },
        { id: "spaceLocation", type: "text", label: "Location", placeholder: "Building / area / coordinates" },
        { id: "spaceClass", type: "select", label: "Classification",
          options: ["Permit-Required Confined Space (PRCS)", "Non-Permit Confined Space (NPCS)", "Reclassified PRCS"],
          default: "Permit-Required Confined Space (PRCS)" },
      ],
    },
    {
      title: "Space Description",
      hint: "Physical description of the space.",
      fields: [
        { id: "description", type: "textarea", label: "Physical Description", rows: 5,
          placeholder: "Geometry, internal volume, opening dimensions, internal obstructions, normal contents…" },
        { id: "dimensions", type: "textarea", label: "Dimensions / Access Points", rows: 3,
          placeholder: "e.g., 4 ft x 6 ft x 8 ft. Single 18-in. diameter manway top center." },
        { id: "normalUse", type: "text", label: "Normal Use / Contents", placeholder: "e.g., Jet fuel storage" },
        { id: "typicalEntryPurpose", type: "textarea", label: "Typical Reasons for Entry", rows: 3,
          placeholder: "Inspection, maintenance, cleaning, repair…" },
      ],
    },
    {
      title: "Hazard Assessment",
      citation: "29 CFR 1910.146(c)(2), (d)(2)",
      fields: [
        { id: "atmosphericHazards", type: "textarea", label: "Atmospheric Hazards", rows: 4,
          placeholder: "List all reasonably anticipated atmospheric hazards including residual fuel vapors, oxygen deficiency from displacement, etc." },
        { id: "physicalHazards", type: "textarea", label: "Physical / Mechanical Hazards", rows: 4,
          placeholder: "Engulfment, configuration, sharp edges, moving parts, thermal extremes, noise…" },
        { id: "energyHazards", type: "textarea", label: "Hazardous Energy Sources", rows: 3,
          placeholder: "Electrical, hydraulic, pneumatic, fluid lines requiring isolation…" },
        { id: "externalHazards", type: "textarea", label: "External / Environmental Hazards", rows: 3,
          placeholder: "Hot work nearby, vehicle traffic, weather, falling objects…" },
      ],
    },
    {
      title: "Isolation & Control",
      citation: "29 CFR 1910.146(d)(3), 1910.147",
      fields: [
        { id: "isolationProcedure", type: "textarea", label: "Isolation Procedure", rows: 6,
          placeholder: "List specific LOTO points, blanking/blinding requirements, double block and bleed, etc. Reference the controlling LOTO procedure ID." },
        { id: "ventilationProcedure", type: "textarea", label: "Ventilation / Purging Procedure", rows: 5,
          placeholder: "Method (forced/natural), equipment, air changes, location of supply and exhaust, duration before testing…" },
      ],
    },
    {
      title: "Atmospheric Requirements",
      citation: "29 CFR 1910.146(c)(5)(ii)(C), (d)(5)",
      fields: [
        { id: "testingFrequency", type: "select", label: "Testing Frequency During Entry",
          options: ["Continuous monitoring", "Every 30 minutes", "Every hour", "Per permit"],
          default: "Continuous monitoring" },
        { id: "testParameters", type: "textarea", label: "Test Parameters & Limits", rows: 5,
          default: "Oxygen: 19.5%–23.5% by volume.\nFlammable gases/vapors: <10% of LEL.\nCarbon monoxide: <25 ppm (Cal/OSHA action) or <50 ppm PEL.\nHydrogen sulfide: <10 ppm.\nVOC / fuel vapor (if applicable): per substance-specific PEL." },
        { id: "instrumentList", type: "textarea", label: "Approved Instruments", rows: 3,
          placeholder: "Make/model of acceptable 4-gas monitors, sampling pumps, calibration gas requirements…" },
      ],
    },
    {
      title: "Entry Personnel",
      citation: "29 CFR 1910.146(g), (h), (i), (j)",
      fields: [
        { id: "minimumPersonnel", type: "textarea", label: "Minimum Personnel for Entry", rows: 3,
          default: "1 Entry Supervisor, 1 Authorized Attendant per opening (no other duties), and 1 or more Authorized Entrants. All must be trained and currently qualified." },
        { id: "entrantDuties", type: "textarea", label: "Key Entrant Duties", rows: 4,
          default: "Know hazards; properly use equipment; communicate continuously with attendant; alert attendant of any warning signs; evacuate when ordered or when conditions warrant." },
        { id: "attendantDuties", type: "textarea", label: "Key Attendant Duties", rows: 4,
          default: "Remain outside the space; maintain continuous communication; monitor entrants and surroundings; order evacuation if conditions deteriorate; summon rescue; perform non-entry rescue if possible; remain at post until relieved." },
      ],
    },
    {
      title: "PPE & Equipment",
      fields: [
        { id: "ppeList", type: "checkbox-group", label: "Required PPE",
          options: [
            "Chemical-resistant coveralls", "Cotton coveralls / FR coveralls",
            "Safety glasses", "Face shield", "Hard hat",
            "Hearing protection", "Steel-toe / EH-rated boots",
            "Chemical gloves", "Mechanical gloves",
            "Full-body harness with retrieval line",
            "Supplied air respirator (SAR/SCBA)", "Air-purifying respirator (cartridge)",
            "Communication device (intrinsically safe)",
            "Intrinsically safe lighting", "Knee pads",
          ],
        },
        { id: "equipmentList", type: "textarea", label: "Required Support Equipment", rows: 4,
          placeholder: "Tripod and winch, fall arrest anchor, blower with ducting, lighting, ventilation power source, fire extinguisher, etc." },
      ],
    },
    {
      title: "Communication",
      fields: [
        { id: "commMethod", type: "select", label: "Primary Communication Method",
          options: ["Voice (direct line-of-sight)", "Two-way radio (intrinsically safe)", "Hardwired intercom", "Visual signals (defined protocol)"],
          default: "Two-way radio (intrinsically safe)" },
        { id: "commBackup", type: "text", label: "Backup Communication", placeholder: "e.g., Tugger rope signals" },
        { id: "commProtocol", type: "textarea", label: "Communication Protocol", rows: 4,
          default: "Attendant shall maintain continuous (or check-in every 5 minutes) communication with entrants. Loss of communication for more than 1 minute requires immediate evacuation. Predefined signals: 1 = OK, 2 = trouble, 3 = evacuate." },
      ],
    },
    {
      title: "Rescue Provisions",
      citation: "29 CFR 1910.146(d)(9), (k)",
      fields: [
        { id: "rescueMode", type: "select", label: "Rescue Mode",
          options: ["Non-entry retrieval only", "Entry rescue by in-house team", "Entry rescue by off-site service", "Combination"],
          default: "Combination" },
        { id: "rescueServiceName", type: "text", label: "Rescue Service / Team Name", placeholder: "e.g., Incirlik AB Fire & Emergency Services" },
        { id: "rescuePhone", type: "text", label: "Rescue 24-hour Contact" },
        { id: "rescueResponseTime", type: "text", label: "Expected Response Time", placeholder: "e.g., 4 minutes on-base" },
        { id: "rescuePlan", type: "textarea", label: "Rescue Plan Summary", rows: 5,
          placeholder: "Method of removal, equipment staged, anchor points, decon if applicable, medical handoff, etc." },
      ],
    },
    {
      title: "Special Considerations",
      hint: "Any additional permits, configuration controls, or unique provisions for this space.",
      fields: [
        { id: "hotWork", type: "select", label: "Hot Work Anticipated?",
          options: ["No", "Yes — separate hot work permit required", "Yes — controlled per attached procedure"], default: "No" },
        { id: "additionalPermits", type: "textarea", label: "Additional Permits Required", rows: 3,
          placeholder: "e.g., hot work, energized electrical, high-pressure system access" },
        { id: "configurationControls", type: "textarea", label: "Configuration / Engineering Controls", rows: 3,
          placeholder: "Barriers, signage, exclusion zones, ventilation lockouts…" },
        { id: "weatherLimits", type: "textarea", label: "Weather / Environmental Limits", rows: 2,
          placeholder: "Cease entry above XX°F, lightning within Y nm, etc." },
      ],
    },
    {
      title: "Approvals",
      fields: [
        { id: "approverEntry", type: "text", label: "Entry Supervisor (Approver)" },
        { id: "approverSafety", type: "text", label: "Safety Manager (Approver)" },
        { id: "approverOwner", type: "text", label: "Asset / Space Owner (Approver)" },
      ],
    },
  ],
};

export function renderPreview(state) {
  const esc = escapeHtml;
  const list = arr => (arr && arr.length)
    ? `<ul>${arr.map(i => `<li>${esc(i)}</li>`).join("")}</ul>`
    : `<p><em>(none specified)</em></p>`;

  return `
    <div class="doc-title-block">
      <div style="font-weight:bold; font-size:13pt; color:#0f2742;">${esc(state.orgName) || "[Organization]"}</div>
      <h1>Master Entry Plan</h1>
      <div class="subtitle">${esc(state.spaceName) || "[Space Name]"}</div>
      <div class="meta">
        ${state.docId ? `Document ID: <strong>${esc(state.docId)}</strong> &nbsp;|&nbsp; ` : ""}
        ${state.revision ? `${esc(state.revision)} &nbsp;|&nbsp; ` : ""}
        ${state.effectiveDate ? `Effective: ${esc(state.effectiveDate)}` : ""}
      </div>
    </div>

    <h2>1. Space Identification</h2>
    <table>
      <tbody>
        <tr><th style="width:30%">Space Name</th><td>${esc(state.spaceName)}</td></tr>
        <tr><th>Location</th><td>${esc(state.spaceLocation)}</td></tr>
        <tr><th>Classification</th><td>${esc(state.spaceClass)}</td></tr>
        <tr><th>Normal Use / Contents</th><td>${esc(state.normalUse)}</td></tr>
      </tbody>
    </table>
    <h3>1.1 Physical Description</h3>
    ${paragraphs(state.description)}
    <h3>1.2 Dimensions and Access</h3>
    ${paragraphs(state.dimensions)}
    <h3>1.3 Typical Entry Purpose</h3>
    ${paragraphs(state.typicalEntryPurpose)}

    <h2>2. Hazard Assessment</h2>
    <div class="citation-block">29 CFR 1910.146(c)(2), (d)(2)</div>
    <h3>2.1 Atmospheric Hazards</h3>
    ${paragraphs(state.atmosphericHazards)}
    <h3>2.2 Physical / Mechanical Hazards</h3>
    ${paragraphs(state.physicalHazards)}
    <h3>2.3 Hazardous Energy Sources</h3>
    ${paragraphs(state.energyHazards)}
    <h3>2.4 External / Environmental Hazards</h3>
    ${paragraphs(state.externalHazards)}

    <h2>3. Isolation and Control</h2>
    <div class="citation-block">29 CFR 1910.146(d)(3); 29 CFR 1910.147</div>
    <h3>3.1 Isolation Procedure</h3>
    ${paragraphs(state.isolationProcedure)}
    <h3>3.2 Ventilation / Purging</h3>
    ${paragraphs(state.ventilationProcedure)}

    <h2>4. Atmospheric Requirements</h2>
    <div class="citation-block">29 CFR 1910.146(c)(5)(ii)(C), (d)(5)</div>
    <p><strong>Testing Frequency:</strong> ${esc(state.testingFrequency)}</p>
    <h3>4.1 Test Parameters and Limits</h3>
    ${paragraphs(state.testParameters)}
    <h3>4.2 Approved Instruments</h3>
    ${paragraphs(state.instrumentList)}

    <h2>5. Entry Personnel</h2>
    <div class="citation-block">29 CFR 1910.146(g)–(j)</div>
    <h3>5.1 Minimum Personnel</h3>
    ${paragraphs(state.minimumPersonnel)}
    <h3>5.2 Entrant Duties</h3>
    ${paragraphs(state.entrantDuties)}
    <h3>5.3 Attendant Duties</h3>
    ${paragraphs(state.attendantDuties)}

    <h2>6. PPE and Equipment</h2>
    <h3>6.1 Required PPE</h3>
    ${list(state.ppeList)}
    <h3>6.2 Required Support Equipment</h3>
    ${paragraphs(state.equipmentList)}

    <h2>7. Communication</h2>
    <p><strong>Primary Method:</strong> ${esc(state.commMethod)}</p>
    <p><strong>Backup:</strong> ${esc(state.commBackup)}</p>
    ${paragraphs(state.commProtocol)}

    <h2>8. Rescue Provisions</h2>
    <div class="citation-block">29 CFR 1910.146(d)(9), (k)</div>
    <table>
      <tbody>
        <tr><th style="width:30%">Rescue Mode</th><td>${esc(state.rescueMode)}</td></tr>
        <tr><th>Service / Team</th><td>${esc(state.rescueServiceName)}</td></tr>
        <tr><th>24-hour Contact</th><td>${esc(state.rescuePhone)}</td></tr>
        <tr><th>Expected Response</th><td>${esc(state.rescueResponseTime)}</td></tr>
      </tbody>
    </table>
    <h3>8.1 Rescue Plan</h3>
    ${paragraphs(state.rescuePlan)}

    <h2>9. Special Considerations</h2>
    <p><strong>Hot Work:</strong> ${esc(state.hotWork)}</p>
    <h3>9.1 Additional Permits</h3>
    ${paragraphs(state.additionalPermits)}
    <h3>9.2 Configuration / Engineering Controls</h3>
    ${paragraphs(state.configurationControls)}
    <h3>9.3 Weather / Environmental Limits</h3>
    ${paragraphs(state.weatherLimits)}

    <div class="signature-block">
      <h3>Approvals</h3>
      <p><strong>Entry Supervisor:</strong> ${esc(state.approverEntry) || "________________________"}</p>
      <p><strong>Safety Manager:</strong> ${esc(state.approverSafety) || "________________________"}</p>
      <p><strong>Asset / Space Owner:</strong> ${esc(state.approverOwner) || "________________________"}</p>
    </div>
  `;
}

export async function buildDocx(state) {
  const children = [];

  children.push(...titleBlock({
    title: "Master Entry Plan",
    subtitle: state.spaceName || "",
    orgName: state.orgName,
    docId: state.docId,
    revision: state.revision,
    effectiveDate: state.effectiveDate,
    preparedBy: state.preparedBy,
  }));

  children.push(h2("1. Space Identification"));
  children.push(table([
    ["Field", "Value"],
    ["Space Name", state.spaceName || ""],
    ["Location", state.spaceLocation || ""],
    ["Classification", state.spaceClass || ""],
    ["Normal Use / Contents", state.normalUse || ""],
  ], [3120, 6240]));
  children.push(h3("1.1 Physical Description"));
  children.push(...paragraphsFrom(state.description));
  children.push(h3("1.2 Dimensions and Access"));
  children.push(...paragraphsFrom(state.dimensions));
  children.push(h3("1.3 Typical Entry Purpose"));
  children.push(...paragraphsFrom(state.typicalEntryPurpose));

  children.push(h2("2. Hazard Assessment"));
  children.push(citation("29 CFR 1910.146(c)(2), (d)(2)"));
  children.push(h3("2.1 Atmospheric Hazards"));
  children.push(...paragraphsFrom(state.atmosphericHazards));
  children.push(h3("2.2 Physical / Mechanical Hazards"));
  children.push(...paragraphsFrom(state.physicalHazards));
  children.push(h3("2.3 Hazardous Energy Sources"));
  children.push(...paragraphsFrom(state.energyHazards));
  children.push(h3("2.4 External / Environmental Hazards"));
  children.push(...paragraphsFrom(state.externalHazards));

  children.push(h2("3. Isolation and Control"));
  children.push(citation("29 CFR 1910.146(d)(3); 29 CFR 1910.147"));
  children.push(h3("3.1 Isolation Procedure"));
  children.push(...paragraphsFrom(state.isolationProcedure));
  children.push(h3("3.2 Ventilation / Purging"));
  children.push(...paragraphsFrom(state.ventilationProcedure));

  children.push(h2("4. Atmospheric Requirements"));
  children.push(citation("29 CFR 1910.146(c)(5)(ii)(C), (d)(5)"));
  children.push(p([{ text: "Testing Frequency: ", bold: true }, state.testingFrequency || ""]));
  children.push(h3("4.1 Test Parameters and Limits"));
  children.push(...paragraphsFrom(state.testParameters));
  children.push(h3("4.2 Approved Instruments"));
  children.push(...paragraphsFrom(state.instrumentList));

  children.push(h2("5. Entry Personnel"));
  children.push(citation("29 CFR 1910.146(g)–(j)"));
  children.push(h3("5.1 Minimum Personnel"));
  children.push(...paragraphsFrom(state.minimumPersonnel));
  children.push(h3("5.2 Entrant Duties"));
  children.push(...paragraphsFrom(state.entrantDuties));
  children.push(h3("5.3 Attendant Duties"));
  children.push(...paragraphsFrom(state.attendantDuties));

  children.push(h2("6. PPE and Equipment"));
  children.push(h3("6.1 Required PPE"));
  children.push(...bullets(state.ppeList));
  children.push(h3("6.2 Required Support Equipment"));
  children.push(...paragraphsFrom(state.equipmentList));

  children.push(h2("7. Communication"));
  children.push(p([{ text: "Primary Method: ", bold: true }, state.commMethod || ""]));
  children.push(p([{ text: "Backup: ", bold: true }, state.commBackup || ""]));
  children.push(...paragraphsFrom(state.commProtocol));

  children.push(h2("8. Rescue Provisions"));
  children.push(citation("29 CFR 1910.146(d)(9), (k)"));
  children.push(table([
    ["Field", "Value"],
    ["Rescue Mode", state.rescueMode || ""],
    ["Service / Team", state.rescueServiceName || ""],
    ["24-hour Contact", state.rescuePhone || ""],
    ["Expected Response", state.rescueResponseTime || ""],
  ], [3120, 6240]));
  children.push(h3("8.1 Rescue Plan"));
  children.push(...paragraphsFrom(state.rescuePlan));

  children.push(h2("9. Special Considerations"));
  children.push(p([{ text: "Hot Work: ", bold: true }, state.hotWork || ""]));
  children.push(h3("9.1 Additional Permits"));
  children.push(...paragraphsFrom(state.additionalPermits));
  children.push(h3("9.2 Configuration / Engineering Controls"));
  children.push(...paragraphsFrom(state.configurationControls));
  children.push(h3("9.3 Weather / Environmental Limits"));
  children.push(...paragraphsFrom(state.weatherLimits));

  children.push(...signatureBlock([
    { title: "Entry Supervisor", name: state.approverEntry },
    { title: "Safety Manager", name: state.approverSafety },
    { title: "Asset / Space Owner", name: state.approverOwner },
  ]));

  return await buildAndPack({
    children,
    orgName: state.orgName,
    programTitle: `MEP — ${state.spaceName || ""}`,
    docId: state.docId,
  });
}

export function downloadFilename(state) {
  const space = (state.spaceName || "Space").replace(/[^A-Za-z0-9_-]+/g, "_").substring(0, 40);
  return `MEP_${space}.docx`;
}
