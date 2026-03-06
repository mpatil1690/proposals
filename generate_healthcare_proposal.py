#!/usr/bin/env python3
"""
Generate the Healthcare Revenue-Cycle Dashboard technical proposal as a .docx document.
Run from the proposals/ directory: python generate_healthcare_proposal.py
"""

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
import os

def add_heading(doc, text, level=1):
    return doc.add_heading(text, level=level)

def add_para(doc, text):
    return doc.add_paragraph(text)

def add_table(doc, headers, rows):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    for j, h in enumerate(headers):
        t.rows[0].cells[j].text = h
    for i, row in enumerate(rows):
        for j, cell in enumerate(row):
            t.rows[i + 1].cells[j].text = str(cell)
    return t

def generate_proposal(output_path):
    doc = Document()
    doc.add_paragraph()  # spacing

    # Title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Technical Proposal")
    run.bold = True
    run.font.size = Pt(18)
    run = title.add_run("\nHealthcare Revenue-Cycle Centralized Dashboard")
    run.bold = True
    run.font.size = Pt(16)
    doc.add_paragraph()
    doc.add_paragraph("Client: [Client Name – Susan's Consultancy]")
    doc.add_paragraph("Vendor: [Vendor Name]")
    doc.add_paragraph("Date: [Date]")
    doc.add_paragraph()
    doc.add_paragraph("— Confidential —")
    doc.add_paragraph()

    # --- 1. Executive Summary ---
    add_heading(doc, "1. Executive Summary", level=1)
    add_para(doc,
        "Healthcare organizations served by the Client face siloed hospital operations, manual tracking of claim denials and scheduling referrals across multiple Electronic Medical Record (EMR) systems and payer-specific portals, and resulting billing errors and delayed revenue. Physicians focus on patient care and are not always trained in reimbursement rules, leading to financially rejected claims. Operations often run in crisis mode, deprioritizing system improvements.")
    add_para(doc,
        "This proposal recommends a centralized dashboard that integrates denial management and scheduling/referral tracking by connecting to at least two EMRs and multiple payer portals from day one. The solution will provide a single view of claim status, denial reasons, and referral flow, reducing manual spreadsheet-based tracking and enabling timely action on peer-to-peer reviews, appeals, and documentation requests.")
    add_para(doc,
        "Expected outcomes include real-time visibility into claim and referral status across systems, reduced manual data entry and duplicate work, and a reusable blueprint that can be adapted for additional clients with similar EMR and payer combinations. Delivery is estimated at 12 weeks, with fixed-price phases and time-and-materials for subsequent enhancements.")

    # --- 2. Background and Objectives ---
    add_heading(doc, "2. Background and Objectives", level=1)
    add_heading(doc, "2.1 Current State", level=2)
    add_para(doc,
        "Denial management and scheduling/referral tracking are currently manual processes. Staff use spreadsheets to track denials from payers and to monitor referrals into and out of the system. Data resides in diverse EMRs (e.g., Epic, Cerner, Meditech, Meditech Expanse) and in multiple payer-specific portals (e.g., Navanet, Navahealth, MCG). There is no single source of truth or real-time view across these systems.")
    add_heading(doc, "2.2 Key Pain Points", level=2)
    add_para(doc, "Siloed operations and duplicated work; communication breakdowns between billing, clinical, and scheduling; billing errors and delayed revenue due to manual processes; lack of real-time claim status and denial reason visibility; manual tracking of peer-to-peer reviews and appeals; and difficulty tracking referral flow and scheduling efficiency.")
    add_heading(doc, "2.3 Objectives", level=2)
    add_para(doc,
        "Implement a centralized dashboard for denial management and scheduling/referral tracking; integrate with at least two EMRs and multiple payer portals in Phase 1; automate data extraction and cross-reference where APIs or automation are feasible; provide real-time visibility into claim status, denial reasons, and referral trends; establish a foundational blueprint that can be customized per client; and improve operational efficiency and revenue cycle performance.")

    # --- 3. Scope of Work ---
    add_heading(doc, "3. Scope of Work", level=1)
    add_heading(doc, "3.1 In Scope", level=2)
    add_para(doc,
        "Denial management dashboard: front-end and back-end data tracking, claim status visibility, denial reason categorization, and flags for peer-to-peer reviews, appeals, and additional documentation. Scheduling and referral tracking: referral flow into and out of the system, scheduling-related metrics, and integration with EMR scheduling/referral data where access is provided. Integration layer: connectors for at least two EMRs and multiple payer portals; data extraction, normalization, and loading into the dashboard. Centralized dashboard: single UI for claim status, denials, and scheduling/referral metrics; configurable per client within the standard blueprint. Automated checks (where access allows): automated login and status checks for supported payer portals; workflow automation for insurance verification and peer-to-peer tracking.")
    add_heading(doc, "3.2 Out of Scope (Summary)", level=2)
    add_para(doc,
        "Lead generation, cold email campaigns, and AI SDR (Sales Development Representative) tools; custom EMR or payer application development beyond integration; implementation of systems at end-client sites beyond the Client’s own use; and any capability that requires access or credentials not provided by the Client (see Section 15).")
    add_heading(doc, "3.3 Phases / Workstreams", level=2)
    add_para(doc,
        "Phase 1 – Foundation and first integrations: requirements confirmation, access and credential provisioning, architecture and integration design, first EMR and first set of payer portal connections, core dashboard build, and initial denial and scheduling views. Phase 2 – Second EMR and additional portals: second EMR integration, additional payer portals, expanded dashboard views and reporting. Phase 3 – Stabilization and handover: UAT, documentation, training, and go-live support. Enhancements beyond Phase 3 are proposed on a time-and-materials basis.")

    # --- 4. Technical Approach and Architecture ---
    add_heading(doc, "4. Technical Approach and Architecture", level=1)
    add_heading(doc, "4.1 Implementation Approach", level=2)
    add_para(doc,
        "The solution is built around a central dashboard fed by an integration layer. The integration layer connects to EMRs via available APIs (e.g., FHIR where supported) and to payer portals via API where available, or via secure automation (e.g., browser-based with client-provided credentials and agreed MFA handling). Data is extracted, normalized to a standard model, and loaded into a data store that the dashboard queries. The dashboard is web-based and role-appropriate access is enforced.")
    add_heading(doc, "4.2 System Architecture", level=2)
    add_para(doc,
        "Central dashboard (web application); integration/orchestration layer (connectors, schedulers, error handling); EMR connectors (Epic, Cerner, Meditech/Expanse as applicable); payer portal connectors (Navanet, Navahealth, MCG, and others as specified); normalized data store (for claim, denial, and referral/scheduling data); and secure connectivity (VPN or whitelisted access as required by Client and payers).")
    add_heading(doc, "4.3 Data Flow", level=2)
    add_para(doc,
        "EMR and payer systems are polled or triggered on a schedule (e.g., daily or as agreed). Raw data is extracted, mapped to a common schema, and written to the data store. The dashboard reads from the data store and presents views for denial status, claim lifecycle, and referral/scheduling metrics. Alerts and flags (e.g., peer-to-peer due) are derived from business rules applied to the normalized data.")
    add_heading(doc, "4.4 Environments", level=2)
    add_para(doc,
        "Development, test (including UAT), and production environments. Test will use sandbox or de-identified data where available; production will use production credentials and data as approved by the Client.")
    add_heading(doc, "4.5 Security", level=2)
    add_para(doc,
        "All handling of protected health information (PHI) and other sensitive data will comply with HIPAA and Client security requirements. Encryption in transit and at rest; access control and audit logging; Business Associate Agreement (BAA) in place with Vendor; and compliance with Client’s data residency and network security (VPN, whitelisting) as specified in Section 15.")

    # --- 5. Deliverables ---
    add_heading(doc, "5. Deliverables", level=1)
    rows_del = [
        ("Phase 1", "Requirements and access confirmation document", "Signed-off list of requirements and confirmed access/credentials for Phase 1 systems."),
        ("Phase 1", "Architecture and integration design document", "Approved design for dashboard, integration layer, and EMR/payer connectors."),
        ("Phase 1", "First EMR integration (working)", "Claims/denial and/or scheduling data from first EMR available in dashboard."),
        ("Phase 1", "First set of payer portal integrations (working)", "Claim status/denial data from agreed payer portals available in dashboard."),
        ("Phase 1", "Core denial management dashboard", "Dashboard view(s) for claim status, denials, and flags (e.g., peer-to-peer, appeals)."),
        ("Phase 2", "Second EMR integration (working)", "Data from second EMR available in dashboard."),
        ("Phase 2", "Additional payer portal integrations (working)", "Additional portals connected and visible in dashboard."),
        ("Phase 2", "Scheduling/referral views", "Dashboard view(s) for referral and scheduling metrics per design."),
        ("Phase 3", "UAT completion and sign-off", "Client sign-off that acceptance criteria are met."),
        ("Phase 3", "Operational documentation and training", "Documentation and training session(s) for Client staff."),
        ("Phase 3", "Go-live support (defined period)", "Support during go-live as agreed (e.g., 2 weeks)."),
    ]
    add_table(doc, ["Phase", "Deliverable", "Completion definition"], rows_del)

    # --- 6. Project Plan, Timeline, and Milestones ---
    add_heading(doc, "6. Project Plan, Timeline, and Milestones", level=1)
    add_para(doc,
        "The following assumes a 12-week target from kickoff to go-live. Actual start is dependent on completion of access and prerequisite items in Section 15.")
    rows_timeline = [
        ("Weeks 1–2", "Kickoff; requirements and access confirmation", "Client provides access list; Vendor confirms architecture; BAAs and credentials initiated."),
        ("Weeks 2–4", "Design and first integrations", "Integration design approved; first EMR and first payer portals in development."),
        ("Weeks 4–6", "First EMR and payer data in dashboard", "First connectors live; core denial dashboard in test."),
        ("Weeks 6–8", "Second EMR and additional portals", "Second EMR and additional payer portals integrated."),
        ("Weeks 8–10", "Scheduling/referral views; integration testing", "Scheduling/referral views built; end-to-end testing."),
        ("Weeks 10–12", "UAT, documentation, training, go-live", "Client UAT; documentation and training; go-live and initial support."),
    ]
    add_table(doc, ["Weeks", "Milestone", "Dependencies / Notes"], rows_timeline)
    add_para(doc,
        "Critical dependency: EMR and payer portal access and credentials must be provisioned per Section 15. Delays in access may shift the timeline; milestones will be re-baselined if access is delayed beyond the assumed windows (e.g., 2–4 weeks for first set of credentials).")

    # --- 7. Effort Estimation and Hours ---
    add_heading(doc, "7. Effort Estimation and Hours", level=1)
    rows_effort = [
        ("Phase 1", "Requirements and access coordination", "40", "40"),
        ("Phase 1", "Architecture and integration design", "60", "60"),
        ("Phase 1", "First EMR connector development and testing", "80", "80"),
        ("Phase 1", "First payer portal connectors (multiple)", "100", "100"),
        ("Phase 1", "Core dashboard (denial management)", "80", "80"),
        ("Phase 1", "Data normalization and storage", "40", "40"),
        ("Phase 1", "Phase 1 total", "", "400"),
        ("Phase 2", "Second EMR connector", "60", "60"),
        ("Phase 2", "Additional payer portal connectors", "60", "60"),
        ("Phase 2", "Scheduling/referral views and logic", "50", "50"),
        ("Phase 2", "Integration and regression testing", "30", "30"),
        ("Phase 2", "Phase 2 total", "", "200"),
        ("Phase 3", "UAT support and defect resolution", "40", "40"),
        ("Phase 3", "Documentation and training", "24", "24"),
        ("Phase 3", "Go-live support", "24", "24"),
        ("Phase 3", "Phase 3 total", "", "88"),
        ("", "Project management and governance", "60", "60"),
        ("", "Overall total (Phases 1–3 + PM)", "", "748"),
    ]
    add_table(doc, ["Phase or workstream", "Activities", "Estimated hours", "Total hours"], rows_effort)
    add_para(doc,
        "The above totals approximately 748 hours. With one full-time equivalent (FTE) technical lead and one FTE developer (or equivalent blended team), 12 weeks is achievable assuming access is provided per the assumptions in Section 9. Enhancements beyond the phased scope are estimated separately on a time-and-materials basis.")

    # --- 8. Roles and Responsibilities ---
    add_heading(doc, "8. Roles and Responsibilities", level=1)
    rows_roles = [
        ("Access and credentials", "Client", "Provide EMR API credentials, payer portal logins/permissions, and network/VPN access per Section 15; obtain BAAs and payer approvals where required."),
        ("", "Vendor", "Specify required access; use credentials only for the agreed purpose; return or destroy upon termination."),
        ("Requirements and acceptance", "Client", "Designate business owner; participate in UAT; sign off on deliverables per Section 12."),
        ("", "Vendor", "Gather and document requirements; deliver per scope; support UAT and fix defects within scope."),
        ("Build and integration", "Client", "Provide test/sandbox and production environments if hosting on Client side; otherwise approve Vendor hosting approach."),
        ("", "Vendor", "Design and build dashboard and connectors; host in agreed environment; maintain security and compliance."),
        ("Governance", "Client", "Designate single point of contact; participate in change control and escalation per Section 11."),
        ("", "Vendor", "Provide project manager; run status meetings; manage scope changes per Section 11."),
    ]
    add_table(doc, ["Area", "Party", "Responsibility"], rows_roles)

    # --- 9. Assumptions and Constraints ---
    add_heading(doc, "9. Assumptions and Constraints", level=1)
    add_para(doc,
        "Client will provide read (or read-only) API access or agreed automation access to at least two EMRs and to multiple payer portals as required for Phase 1 and Phase 2. Provisioning of EMR API keys and payer portal access is assumed to complete within 2–4 weeks of request for the first set, and within a similar window for the second EMR and additional portals. Where a payer or EMR offers only a web UI (no API), the solution may rely on secure, client-approved automation (e.g., browser automation with Client-provided credentials and MFA handling); such automation is in scope only where Client and Vendor agree and where payer terms allow. FHIR or other API availability is assumed for at least one EMR in Phase 1; if an EMR has no API, alternative access (e.g., file export, limited API) must be agreed and may affect timeline or scope. Client will execute a BAA with Vendor and will obtain any necessary data use agreements. Client will assign a dedicated business owner and provide timely UAT and sign-off. No custom development of EMR or payer applications is in scope; only integration and dashboard build are included. Pricing for Phases 1–3 is fixed as stated in Section 13; scope changes will be handled per Section 11 and may require additional time and cost.")

    # --- 10. Risks and Mitigation Plan ---
    add_heading(doc, "10. Risks and Mitigation Plan", level=1)
    rows_risks = [
        ("Access delayed", "Dependency", "EMR or payer access takes longer than 2–4 weeks.", "Include access milestones in project plan; escalate early; re-baseline timeline; consider starting with one EMR/one portal and expanding."),
        ("API limits or changes", "Technical", "EMR or payer API rate limits, version deprecation, or breaking changes.", "Design for rate limiting and retries; version connectors; monitor release notes; maintain fallback or manual process where documented."),
        ("Payer portal UI-only", "Technical", "No API; automation may be fragile or restricted.", "Document dependency on UI automation and Client credentials; agree MFA approach; scope specific portals explicitly; exclude portal from scope if access or terms do not allow."),
        ("Client resource availability", "Operational", "Delayed UAT or sign-off.", "Agree UAT windows and sign-off owners in advance; build buffer in later phases; define escalation path."),
        ("Scope creep", "Operational", "Requests beyond agreed scope.", "Change process per Section 11; document out-of-scope items; estimate and approve changes before work."),
    ]
    add_table(doc, ["Risk", "Category", "Description", "Mitigation"], rows_risks)

    # --- 11. Change Management and Governance ---
    add_heading(doc, "11. Change Management and Governance", level=1)
    add_para(doc,
        "Scope changes (additions, removals, or material changes to deliverables or integration set) must be requested in writing and approved by both Client and Vendor. Vendor will provide an impact estimate (schedule and cost) for each change request. Approved changes will be documented as amendments to the project plan and, if applicable, to the contract. A single point of contact on each side will be designated for approvals. Escalations will follow: Project Manager (Vendor) and Business Owner (Client) first; then designated senior representatives. Disputes regarding acceptance of deliverables will be resolved per Section 12 and, if unresolved, per the governing contract.")

    # --- 12. Acceptance Criteria ---
    add_heading(doc, "12. Acceptance Criteria", level=1)
    add_para(doc,
        "Each deliverable will be reviewed against the completion definitions in Section 5. For software and integrations: Vendor will demonstrate the deliverable in the test environment and provide test cases/results. Client will perform UAT during the agreed UAT window and either sign off in writing or provide a list of defects. Defects that are within scope and severity (e.g., critical/high) will be remediated by Vendor; acceptance will be deemed complete when critical and high defects are closed or otherwise agreed. For documents: Client will review and provide written approval or requested revisions within the agreed review period. Deliverables that do not meet the agreed completion definition after remediation will be subject to the change and escalation process in Section 11.")

    # --- 13. Pricing Summary ---
    add_heading(doc, "13. Pricing Summary", level=1)
    add_para(doc,
        "Pricing is hybrid: fixed price per phase for Phases 1–3, and time-and-materials for enhancements thereafter.")
    rows_price = [
        ("Phase 1", "400", "[$X per hour or fixed $Y]", "[Phase 1 total $]"),
        ("Phase 2", "200", "[$X per hour or fixed $Y]", "[Phase 2 total $]"),
        ("Phase 3", "88", "[$X per hour or fixed $Y]", "[Phase 3 total $]"),
        ("Project management (included in above)", "60", "(allocated across phases)", "—"),
        ("Total fixed (Phases 1–3)", "748", "", "[Total $]"),
        ("Enhancements (post go-live)", "T&M", "[Rate $/hr]", "As quoted per request"),
    ]
    add_table(doc, ["Phase or item", "Hours", "Rate / basis", "Total"], rows_price)
    add_para(doc,
        "Rates and total amounts are to be inserted per the Vendor’s rate card or agreed fixed fees. Expenses (e.g., travel, third-party licenses) are not included unless otherwise agreed.")

    # --- 14. Out of Scope Items ---
    add_heading(doc, "14. Out of Scope Items", level=1)
    add_para(doc,
        "Lead generation, cold email campaigns, and AI SDR (Sales Development Representative) tools. Custom development of EMR or payer applications (only integration and dashboard are in scope). On-site implementation at the Client’s end-customers (e.g., individual hospitals) beyond the Client’s own use of the dashboard. Any integration or feature that requires EMR or payer access not provided by the Client (see Section 15). Hardware, infrastructure, or software licenses not explicitly agreed (e.g., third-party EMR or payer fees). Ongoing application maintenance and support beyond the defined go-live support period, unless covered by a separate support agreement.")

    # --- 15. Required Access, Credentials, and Prerequisites ---
    add_heading(doc, "15. Required Access, Credentials, and Prerequisites", level=1)
    add_para(doc,
        "The following access and prerequisites are required for the solution to function as described. If any item is not provided or not available, the related capability may be excluded or deferred until access is granted. All such conditional exclusions are noted in the table below and in the disclaimers that follow.")
    add_heading(doc, "15.1 EMR Access", level=2)
    add_para(doc,
        "For each EMR (Epic, Cerner, Meditech, Meditech Expanse, or other) in scope: API credentials (e.g., OAuth2 client credentials, FHIR base URL and client id/secret) with read or read-only scope for claims, denials, and scheduling/referral data as needed; distinction between test/sandbox and production; and confirmation that a BAA or equivalent is in place between the Client (or end-client) and the EMR vendor. Note: EMR API availability varies by vendor and version; provisioning often requires 2–8 weeks and may involve vendor approval or fees.")
    add_heading(doc, "15.2 Payer Portal Access", level=2)
    add_para(doc,
        "For each payer portal (e.g., Navanet, Navahealth, MCG): valid login credentials and permissions sufficient to view claim status and denial information; clarification whether programmatic/API access exists or only web UI (if UI only, automation may require Client-provided credentials and agreed MFA handling); and any IP whitelisting, VPN, or MFA requirements. Many payer portals do not offer public APIs; automation via browser may be restricted by payer terms of use.")
    add_heading(doc, "15.3 Network and Security", level=2)
    add_para(doc,
        "VPN or whitelisted IP access to Client or payer networks if required; firewall rules and any required security review with Client IT/CISO; and agreement on where the dashboard and integration layer will be hosted (Vendor cloud, Client data center, or hybrid) and how PHI will be transmitted and stored.")
    add_heading(doc, "15.4 Data and Legal", level=2)
    add_para(doc,
        "Signed BAA between Client and Vendor; data use agreements or consent where required for data sources; and data residency or geographic restrictions (e.g., data must remain in a specific region).")
    add_heading(doc, "15.5 Conditional Disclaimers by Capability", level=2)
    add_para(doc,
        "The table below states, for each major capability, what access is required and what happens if that access is not provided. These conditions apply in addition to the general scope and assumptions in this proposal.")
    rows_access = [
        ("Real-time claim status from EMR 1", "EMR 1 API credentials (read), BAA", "Claim status from EMR 1 will not be available; dashboard will exclude or show placeholder for this source until access is provided."),
        ("Real-time claim status from EMR 2", "EMR 2 API credentials (read), BAA", "Claim status from EMR 2 will not be available; same as above for EMR 2."),
        ("Claim/denial data from Payer Portal A", "Portal A credentials, permissions, and (if UI-only) agreed MFA/automation approach", "Data from Payer Portal A will not be integrated; related dashboard views will exclude this payer until access is provided or terms allow."),
        ("Claim/denial data from Payer Portal B (and others)", "Same as above per portal", "Same as above per portal; each portal is conditional on its own access."),
        ("Automated daily checks of payer portals", "Credentials and automation approval for each portal; no prohibition on automated access in payer terms", "If access or terms do not allow automation, daily checks for that portal will not be possible; manual export or one-off checks may be proposed as fallback, if in scope."),
        ("Scheduling and referral data from EMRs", "EMR API or export access to scheduling/referral endpoints or files", "Scheduling/referral views will not include data from EMRs that do not provide such access; those EMRs will be excluded from scheduling/referral metrics until access is granted."),
        ("Single centralized dashboard", "At least one EMR and one payer source with valid access", "Dashboard can be delivered with reduced data sources; full value requires access as per Phase 1/2 scope."),
    ]
    add_table(doc, ["Capability", "Required access", "If this access is not provided"], rows_access)
    add_para(doc,
        "Client is responsible for obtaining and maintaining all required access and for ensuring that use of credentials and automation complies with EMR and payer terms. Vendor will use access only for the purposes agreed and in accordance with the BAA and this proposal.")

    # --- 16. Next Steps ---
    add_heading(doc, "16. Next Steps", level=1)
    add_para(doc,
        "Upon acceptance of this proposal: (1) Client and Vendor will sign the proposal or governing agreement and any BAA. (2) Client will provide the list of EMRs and payer portals for Phase 1 and will initiate provisioning of access and credentials per Section 15. (3) Vendor will confirm architecture and integration approach and schedule kickoff. (4) Kickoff meeting will establish the project plan, roles, and first milestones. (5) Work will begin upon confirmation that at least one EMR and one payer portal access path is available or has a committed date. No production PHI will be processed until BAAs and access are in place and approved by Client.")
    doc.add_paragraph()
    doc.add_paragraph("— End of Proposal —")

    doc.save(output_path)
    return output_path


def generate_bitesized_proposal(output_path):
    """
    Generate a customer-facing Engagement Options document: smaller, acceptable
    quick-win versions at lower cost and shorter timeline for clients who cannot
    commit to the full engagement.
    """
    doc = Document()
    doc.add_paragraph()

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Engagement Options — Quick Wins and Full Scope")
    run.bold = True
    run.font.size = Pt(16)
    doc.add_paragraph()
    run = doc.add_paragraph().add_run("Healthcare Revenue-Cycle Centralized Dashboard")
    run.italic = True
    doc.add_paragraph()
    add_para(doc,
        "Not every client has the budget or bandwidth for the full 12-week engagement. "
        "The options below are different acceptable versions we can deliver: smaller, quick-win "
        "versions that still produce a usable solution, and the full scope for those ready to commit. "
        "Each option is a complete engagement with defined deliverables and outcomes."
    )
    doc.add_paragraph()

    # --- Options overview table ---
    add_heading(doc, "1. Options at a Glance", level=1)
    rows_options = [
        ("Option A — Starter", "4–5 weeks", "~150 hrs", "Denial dashboard with manual/upload only; no live EMR or payer integration. One place to see and track denials; add integrations later."),
        ("Option B — Quick Win (1 live source)", "6–7 weeks", "~300 hrs", "Denial dashboard with one live integration (1 EMR or 1 payer portal). Other sources via upload. Immediate value with one automated feed."),
        ("Option C — Standard (denial only)", "8–10 weeks", "~420 hrs", "Denial dashboard with 2 EMRs and multiple payer portals; no scheduling. Full denial visibility across your main systems."),
        ("Option D — Full scope", "12 weeks", "748 hrs", "Full proposal: denial + scheduling, 2+ EMRs, multiple portals, UAT, documentation, go-live. Maximum automation and visibility."),
    ]
    add_table(doc, ["Option", "Typical timeline", "Est. hours", "What you get"], rows_options)
    add_para(doc,
        "Pricing is based on hours and your agreed rate; approximate list prices can be provided once rates are confirmed. Each option is fixed-price for the stated scope; additions are quoted separately.")
    doc.add_paragraph()

    # --- Option A: Starter ---
    add_heading(doc, "2. Option A — Starter (Quick Win, Lowest Commitment)", level=1)
    add_para(doc,
        "For clients who want to stop using spreadsheets and see all denials in one place without committing to API access or multi-system integration yet.")
    add_heading(doc, "Outcome", level=2)
    add_para(doc,
        "A working denial-management dashboard that you feed by uploading exports from your EMR and payer portals (e.g., CSV or Excel). We define the data format and build the dashboard, data model, and views: claim status, denial reasons, and flags for peer-to-peer, appeals, and documentation. No live connections—you export and upload on a schedule (e.g., weekly or daily). Same blueprint we use for the full solution, so adding live integrations later is a natural next step.")
    add_heading(doc, "Scope", level=2)
    add_para(doc,
        "Requirements and data format agreement; dashboard design and build; upload pipeline and validation; one training session; short documentation. No EMR or payer API/automation work.")
    add_heading(doc, "Timeline and effort", level=2)
    add_para(doc,
        "Approximately 4–5 weeks. Estimated 150 hours (requirements, design, dashboard, upload flow, testing, training, PM).")
    add_para(doc,
        "Acceptable when: Budget or time is limited; you want a quick win and one source of truth for denials; you are open to adding live integrations in a follow-on engagement.")
    doc.add_paragraph()

    # --- Option B: Quick Win (1 live source) ---
    add_heading(doc, "3. Option B — Quick Win (One Live Integration)", level=1)
    add_para(doc,
        "For clients who want one system feeding the dashboard automatically (either your main EMR or your highest-volume payer) and are okay feeding the rest via upload for now.")
    add_heading(doc, "Outcome", level=2)
    add_para(doc,
        "Denial dashboard with one live integration: either one EMR (claims/denial data) or one payer portal (claim status/denials). All other sources are manual upload. You get real-time (or daily) data from the chosen system and a single place to track denials across everything.")
    add_heading(doc, "Scope", level=2)
    add_para(doc,
        "Foundation (requirements, architecture); one EMR connector or one payer-portal connector (not both); core denial dashboard and data layer; upload path for other sources; UAT and one training session; go-live support (e.g., 1 week).")
    add_heading(doc, "Timeline and effort", level=2)
    add_para(doc,
        "Approximately 6–7 weeks. Estimated 300 hours. Requires access to the one system you choose for live integration (per the main proposal's Required Access section).")
    add_para(doc,
        "Acceptable when: You want partial automation quickly and can add a second EMR or more payers later; you have access to at least one EMR or one payer portal for API or approved automation.")
    doc.add_paragraph()

    # --- Option C: Standard (denial only) ---
    add_heading(doc, "4. Option C — Standard (Denial Only, Full Integration)", level=1)
    add_para(doc,
        "For clients who want full denial visibility across two EMRs and multiple payer portals but do not need scheduling/referral tracking in this engagement.")
    add_heading(doc, "Outcome", level=2)
    add_para(doc,
        "Centralized denial dashboard with live data from two EMRs and multiple payer portals. Claim status, denial reasons, and flags (peer-to-peer, appeals, documentation) in one place. No scheduling or referral views.")
    add_heading(doc, "Scope", level=2)
    add_para(doc,
        "Full Phase 1 (requirements, architecture, first and second EMR connectors, first set and additional payer portal connectors, core denial dashboard, data normalization) plus Phase 3 (UAT, documentation, training, go-live support). Phase 2 (scheduling/referral views and related integrations) is excluded.")
    add_heading(doc, "Timeline and effort", level=2)
    add_para(doc,
        "Approximately 8–10 weeks. Estimated 420 hours (Phase 1 + Phase 3; no Phase 2). Requires access to two EMRs and the agreed payer portals per the main proposal.")
    add_para(doc,
        "Acceptable when: Denial management is the priority; scheduling can wait for a later phase; you have or can obtain access to 2 EMRs and multiple payer portals.")
    doc.add_paragraph()

    # --- Option D: Full scope ---
    add_heading(doc, "5. Option D — Full Scope (Full Proposal)", level=1)
    add_para(doc,
        "The full engagement as described in the main technical proposal: denial and scheduling/referral tracking, 2+ EMRs, multiple payer portals, UAT, documentation, and go-live support over approximately 12 weeks (748 hours).")
    add_para(doc,
        "Acceptable when: You have the budget and bandwidth for the full solution and want maximum automation and scheduling visibility from day one.")
    doc.add_paragraph()

    # --- How to choose ---
    add_heading(doc, "6. How to Choose", level=1)
    add_para(doc,
        "If the full engagement is more than you can implement right now, we recommend starting with Option A or B to get a working denial dashboard and prove value, then adding live integrations (Option B or C) or scheduling (Option D) in a follow-on. Option C is the right step if you need full denial coverage across 2 EMRs and multiple payers but do not need scheduling in this round. Option D is for clients ready to commit to the full 12-week scope.")
    doc.add_paragraph()
    doc.add_paragraph("— End of Engagement Options —")
    doc.save(output_path)
    return output_path


if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_path = os.path.join(script_dir, "Healthcare_Revenue_Cycle_Dashboard_Technical_Proposal.docx")
    generate_proposal(out_path)
    print(f"Proposal written to: {out_path}")
    options_path = os.path.join(script_dir, "Healthcare_Revenue_Cycle_Dashboard_Engagement_Options.docx")
    generate_bitesized_proposal(options_path)
    print(f"Engagement options (quick wins) written to: {options_path}")
