/**
 * Hazardous Energy Control (LOTO) Program
 * 29 CFR 1910.147 / DAFMAN 91-203 Ch 21
 *
 * Includes equipment-specific Energy Control Procedures (ECPs) as a
 * repeater — each becomes its own subsection in the generated document.
 */

import { paragraphs, escapeHtml } from "../wizard.js";
import {
  h1, h2, h3, h4, p, bullets, numbered, citation, table,
  signatureBlock, titleBlock, buildAndPack, paragraphsFrom,
  Paragraph, TextRun, PageBreak,
} from "../docx-builder.js";

export const schema = {
  id: "hazardous-energy",
  title: "Hazardous Energy Control Program",
  filename: "Hazardous_Energy_Control",
  steps: [
    {
      title: "Identification",
      fields: [
        { id: "orgName", type: "text", label: "Organization / Unit", required: true },
        { id: "facilityName", type: "text", label: "Facility / Site" },
        { id: "docId", type: "text", label: "Document ID", placeholder: "e.g., SFM-LOTO-001" },
        { id: "revision", type: "text", label: "Revision", placeholder: "Rev 0" },
        { id: "effectiveDate", type: "date", label: "Effective Date" },
        { id: "preparedBy", type: "text", label: "Prepared By" },
        { id: "framework", type: "select", label: "Primary Regulatory Framework",
          options: [
            { value: "29CFR", label: "29 CFR 1910.147 (Federal OSHA)" },
            { value: "DAFMAN", label: "DAFMAN 91-203 (DAF)" },
            { value: "BOTH", label: "Both 29 CFR and DAFMAN" },
          ], default: "BOTH" },
      ],
    },
    {
      title: "Scope & Purpose",
      citation: "29 CFR 1910.147(a)",
      fields: [
        { id: "scopeStatement", type: "textarea", label: "Scope", rows: 5,
          default: "This program applies to the servicing and maintenance of machines and equipment in which the unexpected energization, startup, or release of stored energy could cause injury to employees. It covers all authorized employees who lock or tag out machines, affected employees who operate or work in the area, and other employees whose work operations are or may be in an area where energy control procedures may be utilized." },
        { id: "purposeStatement", type: "textarea", label: "Purpose", rows: 4,
          default: "The purpose of this program is to ensure that, before any employee performs servicing or maintenance on a machine or equipment where unexpected energization or release of stored energy could occur and cause injury, the machine or equipment shall be isolated from the energy source and rendered inoperative." },
        { id: "exceptions", type: "textarea", label: "Exceptions / Scope Exclusions", rows: 3,
          default: "Minor tool changes and adjustments performed during normal production operations that are routine, repetitive, and integral to the use of the equipment for production, provided alternative measures provide effective protection (per 1910.147(a)(2)(ii))." },
      ],
    },
    {
      title: "Roles & Responsibilities",
      citation: "29 CFR 1910.147(c)(7)",
      fields: [
        { id: "programAdmin", type: "text", label: "Program Administrator", default: "Safety Manager" },
        { id: "authorizedEmployee", type: "textarea", label: "Authorized Employee — Definition & Duties", rows: 4,
          default: "Authorized Employees are those who lock or tag out machines or equipment to perform servicing or maintenance. They are responsible for following the energy control procedure, applying lockout/tagout devices, verifying isolation, and removing devices when work is complete." },
        { id: "affectedEmployee", type: "textarea", label: "Affected Employee — Definition & Duties", rows: 3,
          default: "Affected Employees are those whose job requires them to operate or use a machine or equipment on which servicing is being performed under lockout/tagout, or whose job requires them to work in an area in which such servicing or maintenance is being performed. They must recognize the energy control procedure is in use and refrain from operating equipment so locked." },
        { id: "otherEmployee", type: "textarea", label: "Other Employees — Awareness", rows: 2,
          default: "All other employees who may be in the area shall receive instruction in the purpose and use of the energy control procedure and the prohibition against attempts to restart or reenergize machines or equipment that are locked or tagged out." },
      ],
    },
    {
      title: "Lockout/Tagout Devices",
      citation: "29 CFR 1910.147(c)(5)",
      fields: [
        { id: "deviceStandard", type: "textarea", label: "Device Requirements", rows: 5,
          default: "Lockout and tagout devices shall be the only devices used for controlling energy. They shall be: (1) durable — withstand the environment; (2) standardized — uniform in color, shape, or size; (3) substantial — not removable without excessive force; (4) identifiable — indicate the identity of the employee applying the device(s)." },
        { id: "tagoutLimitation", type: "textarea", label: "Tagout-Only Use", rows: 4,
          default: "Tagout devices alone may be used only when the energy isolating device is not capable of being locked out, or when the employer demonstrates full employee protection equivalent to lockout. When a tag is used in lieu of a lock, an additional safety measure (e.g., removing an isolating circuit element, blocking a controlling switch, opening an extra disconnecting device, or removing a valve handle) shall be employed." },
        { id: "energyTypes", type: "checkbox-group", label: "Hazardous Energy Types Addressed",
          options: ["Electrical", "Mechanical", "Hydraulic", "Pneumatic", "Chemical", "Thermal", "Gravitational", "Stored / residual energy"],
          default: ["Electrical", "Mechanical", "Hydraulic", "Pneumatic", "Stored / residual energy"] },
      ],
    },
    {
      title: "Energy Control Procedure (Generic)",
      citation: "29 CFR 1910.147(c)(4), (d)",
      fields: [
        { id: "shutdownSteps", type: "textarea", label: "Generic Shutdown Sequence", rows: 8,
          default: "1. Notify all affected employees that servicing or maintenance is required and that the equipment will be locked or tagged out.\n2. Identify the type and magnitude of energy that the machine uses; understand the hazards.\n3. Shut down the equipment by the normal stopping procedure (depress stop button, open switch, close valve, etc.).\n4. Operate the energy isolating device(s) to isolate from its energy source(s).\n5. Apply the lockout/tagout device(s) to each energy isolating device by each authorized employee.\n6. Release, restrain, or otherwise render safe stored or residual energy (capacitors, springs, elevated machine members, rotating flywheels, hydraulic/pneumatic systems, gas/steam/water/steam pressure, etc.).\n7. Verify isolation: ensure no personnel are exposed, then operate the normal operating control(s) or other appropriate testing to verify isolation. Return controls to neutral or off position after the test." },
        { id: "restoreSteps", type: "textarea", label: "Generic Restoration Sequence", rows: 6,
          default: "1. Inspect the work area to ensure that nonessential items have been removed and that machine or equipment components are operationally intact.\n2. Verify that all employees are safely positioned or removed from the area.\n3. Verify that controls are in neutral.\n4. Remove the lockout/tagout devices, each by the employee who applied it (with exceptions per 1910.147(e)(3)).\n5. Notify affected employees that the servicing or maintenance is complete and the equipment is ready for use.\n6. Reenergize the equipment." },
      ],
    },
    {
      title: "Equipment-Specific Procedures",
      hint: "Add an Energy Control Procedure (ECP) for each unique machine or system. Each becomes its own subsection.",
      citation: "29 CFR 1910.147(c)(4)(ii) — equipment-specific procedures required",
      fields: [
        {
          id: "procedures", type: "repeater", itemLabel: "ECP",
          label: "Equipment-Specific Energy Control Procedures",
          help: "Each entry will be generated as a standalone ECP subsection in the program document.",
          fields: [
            { id: "equipmentId", type: "text", label: "Equipment ID / Tag", placeholder: "e.g., HVAC-AHU-3" },
            { id: "equipmentName", type: "text", label: "Equipment Name", placeholder: "e.g., Rooftop Air Handler #3" },
            { id: "location", type: "text", label: "Location", placeholder: "Building / room / area" },
            { id: "energyTypes", type: "text", label: "Energy Types Present",
              placeholder: "e.g., Electrical 480V 3ph; pneumatic 90 psi; stored spring energy in damper actuator" },
            { id: "isolationPoints", type: "textarea", label: "Isolation Points", rows: 3,
              placeholder: "List each disconnect/valve with location and identifier (e.g., MCC-2 breaker DP-14; pneumatic ball valve PV-3 at supply header)" },
            { id: "shutdown", type: "textarea", label: "Shutdown Sequence (equipment-specific)", rows: 4,
              placeholder: "Step-by-step shutdown of THIS equipment" },
            { id: "isolation", type: "textarea", label: "Isolation & Lockout Sequence", rows: 4,
              placeholder: "Step-by-step isolation and device application for THIS equipment" },
            { id: "release", type: "textarea", label: "Stored Energy Release / Dissipation", rows: 3,
              placeholder: "How to release residual electrical, pneumatic, hydraulic, mechanical, or thermal energy" },
            { id: "verification", type: "textarea", label: "Verification Method", rows: 3,
              placeholder: "How to verify zero energy state (try-stop, multimeter reading, pressure gauge reading, etc.)" },
            { id: "restore", type: "textarea", label: "Restoration Sequence", rows: 3,
              placeholder: "Step-by-step return-to-service for THIS equipment" },
          ],
        },
      ],
    },
    {
      title: "Periodic Inspection",
      citation: "29 CFR 1910.147(c)(6)",
      fields: [
        { id: "inspectionFrequency", type: "select", label: "Inspection Frequency",
          options: ["Annual", "Semi-annual", "Quarterly"], default: "Annual" },
        { id: "inspectionStatement", type: "textarea", label: "Inspection Statement", rows: 5,
          default: "A periodic inspection of each energy control procedure shall be conducted at least annually to ensure that the procedure and the requirements of this standard are being followed. The inspection shall be performed by an authorized employee other than the one(s) utilizing the procedure being inspected. The inspector shall identify and correct any deviations or inadequacies observed, and shall certify that the inspection has been performed (per 1910.147(c)(6)(ii))." },
        { id: "certificationFields", type: "textarea", label: "Required Certification Contents", rows: 3,
          default: "Certification shall identify: (1) the machine/equipment on which the procedure was used; (2) the date of the inspection; (3) the employees included in the inspection; and (4) the person performing the inspection." },
      ],
    },
    {
      title: "Training & Communication",
      citation: "29 CFR 1910.147(c)(7)",
      fields: [
        { id: "trainingContent", type: "textarea", label: "Training Content", rows: 6,
          default: "Each authorized employee shall receive training in the recognition of applicable hazardous energy sources, the type and magnitude of energy available in the workplace, and the methods and means necessary for energy isolation and control.\n\nEach affected employee shall be instructed in the purpose and use of the energy control procedure.\n\nAll other employees whose work operations are or may be in an area where energy control procedures may be utilized shall be instructed about the procedure and prohibition against attempts to restart or reenergize machines or equipment locked or tagged out." },
        { id: "retraining", type: "textarea", label: "Retraining Requirements", rows: 4,
          default: "Retraining shall be provided whenever there is a change in job assignments, a change in machines, equipment, or processes that present a new hazard, a change in energy control procedures, or whenever a periodic inspection reveals or the employer has reason to believe there are deviations from or inadequacies in the employee's knowledge or use of the energy control procedures." },
        { id: "trainingCertification", type: "text", label: "Training Certification Retention",
          default: "Maintained for the duration of employment plus 3 years" },
      ],
    },
    {
      title: "Group Lockout & Shift Change",
      citation: "29 CFR 1910.147(f)(3), (f)(4)",
      fields: [
        { id: "groupLockout", type: "textarea", label: "Group Lockout Procedure", rows: 5,
          default: "When servicing or maintenance is performed by a crew, craft, department, or other group, they shall use a procedure that affords the employees a level of protection equivalent to that provided by the implementation of a personal lockout/tagout device. The primary authorized employee shall ascertain the exposure status of individual group members; each authorized employee shall affix a personal lockout or tagout device to the group lockout device or comparable mechanism when they begin work, and remove it when stopping work on the machine or equipment." },
        { id: "shiftChange", type: "textarea", label: "Shift / Personnel Change Procedure", rows: 4,
          default: "Specific procedures shall be utilized during shift or personnel changes to ensure the continuity of lockout/tagout protection, including provision for the orderly transfer of lockout or tagout device protection between off-going and oncoming employees to minimize exposure to hazards from the unexpected energization or startup of the machine or equipment, or the release of stored energy." },
        { id: "contractorCoord", type: "textarea", label: "Outside Contractor Coordination", rows: 3,
          default: "Whenever outside servicing personnel are to be engaged in activities covered by the scope and application of this program, the on-site employer and the outside employer shall inform each other of their respective lockout/tagout procedures, and ensure that their employees understand and comply with the restrictions and prohibitions of the energy control procedures." },
      ],
    },
    {
      title: "Approvals",
      fields: [
        { id: "approverSafety", type: "text", label: "Safety Manager (Approver)" },
        { id: "approverMaint", type: "text", label: "Maintenance Manager (Approver)" },
        { id: "approverSenior", type: "text", label: "Senior Leader (Approver)" },
      ],
    },
  ],
};

function frameworkCitation(state) {
  const fw = state.framework || "BOTH";
  if (fw === "29CFR") return "Reference: 29 CFR 1910.147 — The control of hazardous energy (lockout/tagout).";
  if (fw === "DAFMAN") return "Reference: DAFMAN 91-203, Chapter 21 — Hazardous Energy Control.";
  return "Reference: 29 CFR 1910.147 (Federal OSHA) and DAFMAN 91-203, Chapter 21 (DAF).";
}

export function renderPreview(state) {
  const esc = escapeHtml;
  const list = arr => (arr && arr.length)
    ? `<ul>${arr.map(i => `<li>${esc(i)}</li>`).join("")}</ul>`
    : `<p><em>(none specified)</em></p>`;

  const procedures = (state.procedures && state.procedures.length)
    ? state.procedures.map((proc, idx) => `
        <h3>6.${idx + 1} ECP — ${esc(proc.equipmentName) || `Equipment ${idx + 1}`}</h3>
        <table>
          <tbody>
            <tr><th style="width:30%">Equipment ID</th><td>${esc(proc.equipmentId)}</td></tr>
            <tr><th>Equipment Name</th><td>${esc(proc.equipmentName)}</td></tr>
            <tr><th>Location</th><td>${esc(proc.location)}</td></tr>
            <tr><th>Energy Types Present</th><td>${esc(proc.energyTypes)}</td></tr>
          </tbody>
        </table>
        <h4>Isolation Points</h4>
        ${paragraphs(proc.isolationPoints)}
        <h4>Shutdown Sequence</h4>
        ${paragraphs(proc.shutdown)}
        <h4>Isolation &amp; Lockout</h4>
        ${paragraphs(proc.isolation)}
        <h4>Stored Energy Release</h4>
        ${paragraphs(proc.release)}
        <h4>Verification</h4>
        ${paragraphs(proc.verification)}
        <h4>Restoration</h4>
        ${paragraphs(proc.restore)}
      `).join("")
    : `<p><em>(No equipment-specific procedures added yet.)</em></p>`;

  return `
    <div class="doc-title-block">
      <div style="font-weight:bold; font-size:13pt; color:#0f2742;">${esc(state.orgName) || "[Organization]"}</div>
      <h1>Hazardous Energy Control Program</h1>
      <div class="subtitle">Lockout / Tagout</div>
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
    <h3>1.3 Exceptions</h3>
    ${paragraphs(state.exceptions)}

    <h2>2. Roles and Responsibilities</h2>
    <div class="citation-block">29 CFR 1910.147(c)(7)</div>
    <p><strong>Program Administrator:</strong> ${esc(state.programAdmin)}</p>
    <h3>2.1 Authorized Employee</h3>
    ${paragraphs(state.authorizedEmployee)}
    <h3>2.2 Affected Employee</h3>
    ${paragraphs(state.affectedEmployee)}
    <h3>2.3 Other Employees</h3>
    ${paragraphs(state.otherEmployee)}

    <h2>3. Lockout/Tagout Devices</h2>
    <div class="citation-block">29 CFR 1910.147(c)(5)</div>
    <h3>3.1 Device Requirements</h3>
    ${paragraphs(state.deviceStandard)}
    <h3>3.2 Tagout-Only Use</h3>
    ${paragraphs(state.tagoutLimitation)}
    <h3>3.3 Energy Types Addressed</h3>
    ${list(state.energyTypes)}

    <h2>4. Generic Energy Control Procedure</h2>
    <div class="citation-block">29 CFR 1910.147(c)(4), (d)</div>
    <h3>4.1 Shutdown Sequence</h3>
    ${paragraphs(state.shutdownSteps)}
    <h3>4.2 Restoration Sequence</h3>
    ${paragraphs(state.restoreSteps)}

    <h2>5. Periodic Inspection</h2>
    <div class="citation-block">29 CFR 1910.147(c)(6)</div>
    <p><strong>Frequency:</strong> ${esc(state.inspectionFrequency)}</p>
    ${paragraphs(state.inspectionStatement)}
    ${paragraphs(state.certificationFields)}

    <h2>6. Equipment-Specific Energy Control Procedures</h2>
    <div class="citation-block">29 CFR 1910.147(c)(4)(ii)</div>
    ${procedures}

    <h2>7. Training and Communication</h2>
    <div class="citation-block">29 CFR 1910.147(c)(7)</div>
    ${paragraphs(state.trainingContent)}
    <h3>7.1 Retraining</h3>
    ${paragraphs(state.retraining)}
    <p><strong>Training Records:</strong> ${esc(state.trainingCertification)}</p>

    <h2>8. Group Lockout, Shift Change, and Contractors</h2>
    <div class="citation-block">29 CFR 1910.147(f)</div>
    <h3>8.1 Group Lockout</h3>
    ${paragraphs(state.groupLockout)}
    <h3>8.2 Shift / Personnel Change</h3>
    ${paragraphs(state.shiftChange)}
    <h3>8.3 Outside Contractor Coordination</h3>
    ${paragraphs(state.contractorCoord)}

    <div class="signature-block">
      <h3>Approvals</h3>
      <p><strong>Safety Manager:</strong> ${esc(state.approverSafety) || "________________________"}</p>
      <p><strong>Maintenance Manager:</strong> ${esc(state.approverMaint) || "________________________"}</p>
      <p><strong>Senior Leader:</strong> ${esc(state.approverSenior) || "________________________"}</p>
    </div>
  `;
}

export async function buildDocx(state) {
  const children = [];

  children.push(...titleBlock({
    title: "Hazardous Energy Control Program",
    subtitle: "Lockout / Tagout",
    orgName: state.orgName,
    docId: state.docId,
    revision: state.revision,
    effectiveDate: state.effectiveDate,
    preparedBy: state.preparedBy,
  }));

  children.push(h2("1. Scope and Purpose"));
  children.push(citation(frameworkCitation(state)));
  children.push(h3("1.1 Scope"));
  children.push(...paragraphsFrom(state.scopeStatement));
  children.push(h3("1.2 Purpose"));
  children.push(...paragraphsFrom(state.purposeStatement));
  children.push(h3("1.3 Exceptions"));
  children.push(...paragraphsFrom(state.exceptions));

  children.push(h2("2. Roles and Responsibilities"));
  children.push(citation("29 CFR 1910.147(c)(7)"));
  children.push(p([{ text: "Program Administrator: ", bold: true }, state.programAdmin || ""]));
  children.push(h3("2.1 Authorized Employee"));
  children.push(...paragraphsFrom(state.authorizedEmployee));
  children.push(h3("2.2 Affected Employee"));
  children.push(...paragraphsFrom(state.affectedEmployee));
  children.push(h3("2.3 Other Employees"));
  children.push(...paragraphsFrom(state.otherEmployee));

  children.push(h2("3. Lockout/Tagout Devices"));
  children.push(citation("29 CFR 1910.147(c)(5)"));
  children.push(h3("3.1 Device Requirements"));
  children.push(...paragraphsFrom(state.deviceStandard));
  children.push(h3("3.2 Tagout-Only Use"));
  children.push(...paragraphsFrom(state.tagoutLimitation));
  children.push(h3("3.3 Energy Types Addressed"));
  children.push(...bullets(state.energyTypes));

  children.push(h2("4. Generic Energy Control Procedure"));
  children.push(citation("29 CFR 1910.147(c)(4), (d)"));
  children.push(h3("4.1 Shutdown Sequence"));
  children.push(...paragraphsFrom(state.shutdownSteps));
  children.push(h3("4.2 Restoration Sequence"));
  children.push(...paragraphsFrom(state.restoreSteps));

  children.push(h2("5. Periodic Inspection"));
  children.push(citation("29 CFR 1910.147(c)(6)"));
  children.push(p([{ text: "Frequency: ", bold: true }, state.inspectionFrequency || ""]));
  children.push(...paragraphsFrom(state.inspectionStatement));
  children.push(...paragraphsFrom(state.certificationFields));

  // §6 — Equipment-Specific ECPs, each starting on a new page
  children.push(h2("6. Equipment-Specific Energy Control Procedures"));
  children.push(citation("29 CFR 1910.147(c)(4)(ii)"));
  if (state.procedures && state.procedures.length) {
    state.procedures.forEach((proc, idx) => {
      if (idx > 0) children.push(new Paragraph({ children: [new PageBreak()] }));
      children.push(h3(`6.${idx + 1} ECP — ${proc.equipmentName || `Equipment ${idx + 1}`}`));
      children.push(table([
        ["Field", "Value"],
        ["Equipment ID", proc.equipmentId || ""],
        ["Equipment Name", proc.equipmentName || ""],
        ["Location", proc.location || ""],
        ["Energy Types Present", proc.energyTypes || ""],
      ], [3120, 6240]));
      children.push(h4("Isolation Points"));
      children.push(...paragraphsFrom(proc.isolationPoints));
      children.push(h4("Shutdown Sequence"));
      children.push(...paragraphsFrom(proc.shutdown));
      children.push(h4("Isolation & Lockout"));
      children.push(...paragraphsFrom(proc.isolation));
      children.push(h4("Stored Energy Release"));
      children.push(...paragraphsFrom(proc.release));
      children.push(h4("Verification"));
      children.push(...paragraphsFrom(proc.verification));
      children.push(h4("Restoration"));
      children.push(...paragraphsFrom(proc.restore));
    });
  } else {
    children.push(p("No equipment-specific procedures have been entered. Each machine or system requiring lockout/tagout shall have a documented procedure prior to servicing or maintenance."));
  }

  children.push(h2("7. Training and Communication"));
  children.push(citation("29 CFR 1910.147(c)(7)"));
  children.push(...paragraphsFrom(state.trainingContent));
  children.push(h3("7.1 Retraining"));
  children.push(...paragraphsFrom(state.retraining));
  children.push(p([{ text: "Training Records: ", bold: true }, state.trainingCertification || ""]));

  children.push(h2("8. Group Lockout, Shift Change, and Contractors"));
  children.push(citation("29 CFR 1910.147(f)"));
  children.push(h3("8.1 Group Lockout"));
  children.push(...paragraphsFrom(state.groupLockout));
  children.push(h3("8.2 Shift / Personnel Change"));
  children.push(...paragraphsFrom(state.shiftChange));
  children.push(h3("8.3 Outside Contractor Coordination"));
  children.push(...paragraphsFrom(state.contractorCoord));

  children.push(...signatureBlock([
    { title: "Safety Manager", name: state.approverSafety },
    { title: "Maintenance Manager", name: state.approverMaint },
    { title: "Senior Leader", name: state.approverSenior },
  ]));

  return await buildAndPack({
    children,
    orgName: state.orgName,
    programTitle: "Hazardous Energy Control",
    docId: state.docId,
  });
}

export function downloadFilename(state) {
  const org = (state.orgName || "Program").replace(/[^A-Za-z0-9_-]+/g, "_").substring(0, 40);
  return `${org}_Hazardous_Energy_Control.docx`;
}
