const {
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    AlignmentType, HeadingLevel, LevelFormat, BorderStyle, WidthType,
    ShadingType, VerticalAlign, PageNumber, PageBreak, Header, Footer,
    TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

// ─── Design Tokens ─────────────────────────────────────────────────────────
const COLOR = {
    primary: "1E3A5F",   // deep navy
    accent: "2E7D32",   // QA green
    accent2: "C62828",   // red for high priority
    accent3: "F57F17",   // amber for medium priority
    accent4: "1565C0",   // blue for low priority
    headerBg: "1E3A5F",
    moduleHdr: "E3F2FD",
    rowAlt: "F8FAFB",
    white: "FFFFFF",
    light: "F5F5F5",
    border: "BBDEFB",
    textDark: "1A1A2E",
    highBg: "FFEBEE",
    medBg: "FFF8E1",
    lowBg: "E8F5E9",
    critBg: "FCE4EC",
};

// ─── Helper: cell border ───────────────────────────────────────────────────
const brd = (color = COLOR.border) => ({ style: BorderStyle.SINGLE, size: 1, color });
const borders = (color = COLOR.border) => ({ top: brd(color), bottom: brd(color), left: brd(color), right: brd(color) });

// ─── Helper: cell margin ──────────────────────────────────────────────────
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };

// ─── Helper: make a paragraph ────────────────────────────────────────────
function p(text, opts = {}) {
    const runs = Array.isArray(text) ? text : [new TextRun({ text: String(text), font: "Arial", size: opts.size || 20, bold: opts.bold || false, color: opts.color || COLOR.textDark, italics: opts.italic || false })];
    return new Paragraph({ alignment: opts.align || AlignmentType.LEFT, spacing: { before: opts.spaceBefore || 0, after: opts.spaceAfter || 40 }, children: Array.isArray(text) ? text : runs });
}

function bold(text, size = 20, color = COLOR.textDark) {
    return new TextRun({ text, font: "Arial", size, bold: true, color });
}
function run(text, size = 20, color = COLOR.textDark, italic = false) {
    return new TextRun({ text, font: "Arial", size, color, italics: italic });
}

// ─── Helper: section header ───────────────────────────────────────────────
function sectionHeading(text) {
    return new Paragraph({
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 360, after: 160 },
        children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: COLOR.primary })],
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: COLOR.primary, space: 4 } }
    });
}

function subHeading(text) {
    return new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 240, after: 120 },
        children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color: COLOR.accent })]
    });
}

// ─── Helper: TC table row ─────────────────────────────────────────────────
// Columns: TC ID | Test Scenario | Pre-conditions | Test Steps | Expected Result | Priority | Type
const COL_WIDTHS = [630, 1300, 1200, 2200, 2200, 700, 730]; // total = 8960 (fits A4 with 1" margins each side)
const TOTAL_W = COL_WIDTHS.reduce((a, b) => a + b, 0); // 8960

function tcHeaderRow() {
    const headers = ["TC ID", "Test Scenario", "Pre-conditions", "Test Steps", "Expected Result", "Priority", "Type"];
    return new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => new TableCell({
            borders: borders(COLOR.primary),
            width: { size: COL_WIDTHS[i], type: WidthType.DXA },
            shading: { fill: COLOR.headerBg, type: ShadingType.CLEAR },
            margins: cellMargins,
            verticalAlign: VerticalAlign.CENTER,
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [bold(h, 18, COLOR.white)] })]
        }))
    });
}

function priorityColor(pri) {
    if (pri === "Critical") return { bg: COLOR.critBg, txt: "C62828" };
    if (pri === "High") return { bg: COLOR.highBg, txt: "C62828" };
    if (pri === "Medium") return { bg: COLOR.medBg, txt: "E65100" };
    return { bg: COLOR.lowBg, txt: "2E7D32" };
}

function tcRow(id, scenario, precond, steps, expected, priority, type, shade = false) {
    const pClr = priorityColor(priority);
    const cells = [
        { text: id, align: AlignmentType.CENTER, bg: shade ? COLOR.rowAlt : COLOR.white, w: 0 },
        { text: scenario, bg: shade ? COLOR.rowAlt : COLOR.white, w: 1 },
        { text: precond, bg: shade ? COLOR.rowAlt : COLOR.white, w: 2 },
        { text: steps, bg: shade ? COLOR.rowAlt : COLOR.white, w: 3 },
        { text: expected, bg: shade ? COLOR.rowAlt : COLOR.white, w: 4 },
        { text: priority, align: AlignmentType.CENTER, bg: pClr.bg, w: 5, color: pClr.txt, bold: true },
        { text: type, align: AlignmentType.CENTER, bg: shade ? COLOR.rowAlt : COLOR.white, w: 6 },
    ];
    return new TableRow({
        children: cells.map((c, i) => new TableCell({
            borders: borders(COLOR.border),
            width: { size: COL_WIDTHS[c.w], type: WidthType.DXA },
            shading: { fill: c.bg, type: ShadingType.CLEAR },
            margins: cellMargins,
            verticalAlign: VerticalAlign.TOP,
            children: [new Paragraph({ alignment: c.align || AlignmentType.LEFT, children: [new TextRun({ text: c.text, font: "Arial", size: 18, color: c.color || COLOR.textDark, bold: c.bold || false })] })]
        }))
    });
}

function tcTable(rows) {
    return new Table({
        width: { size: TOTAL_W, type: WidthType.DXA },
        columnWidths: COL_WIDTHS,
        rows: [tcHeaderRow(), ...rows]
    });
}

// ─── Helper: info table (2-col) ───────────────────────────────────────────
function infoTable(pairs) {
    const W = [2400, 6560];
    return new Table({
        width: { size: TOTAL_W, type: WidthType.DXA },
        columnWidths: W,
        rows: pairs.map(([k, v]) => new TableRow({
            children: [
                new TableCell({ borders: borders(COLOR.border), width: { size: W[0], type: WidthType.DXA }, shading: { fill: COLOR.moduleHdr, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([bold(k, 18)])] }),
                new TableCell({ borders: borders(COLOR.border), width: { size: W[1], type: WidthType.DXA }, shading: { fill: COLOR.white, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([run(v, 18)])] })
            ]
        }))
    });
}

// ─── Page Break ───────────────────────────────────────────────────────────
function pageBreak() {
    return new Paragraph({ children: [new TextRun({ break: 1 })] });
}

// ═══════════════════════════════════════════════════════════════════════════
//  DOCUMENT CONTENT
// ═══════════════════════════════════════════════════════════════════════════
const children = [];

// ─── COVER PAGE ───────────────────────────────────────────────────────────
children.push(
    new Paragraph({ spacing: { before: 2400 }, alignment: AlignmentType.CENTER, children: [bold("COMPREHENSIVE TEST CASE DOCUMENT", 56, COLOR.primary)] }),
    new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [bold("Internship & Job Portal Platform", 40, COLOR.accent)] }),
    new Paragraph({ spacing: { before: 400 }, alignment: AlignmentType.CENTER, children: [run("Student Mobile App  •  Company Portal  •  Admin Portal", 26, COLOR.textDark, true)] }),
    new Paragraph({
        spacing: { before: 600 }, alignment: AlignmentType.CENTER, children: [
            new TextRun({ text: "Prepared by: ", font: "Arial", size: 22, color: "555555" }),
            new TextRun({ text: "QA Engineering Team", font: "Arial", size: 22, bold: true, color: COLOR.primary })
        ]
    }),
    new Paragraph({ spacing: { before: 80 }, alignment: AlignmentType.CENTER, children: [run(`Date: ${new Date().toLocaleDateString('en-IN', { year: 'numeric', month: 'long', day: 'numeric' })}`, 22, "555555")] }),
    new Paragraph({ spacing: { before: 80 }, alignment: AlignmentType.CENTER, children: [run("Version: 1.0  |  Status: Initial Release", 22, "555555")] }),
    pageBreak()
);

// ─── 1. DOCUMENT INFO ─────────────────────────────────────────────────────
children.push(sectionHeading("1. Document Information"));
children.push(infoTable([
    ["Document Title", "Comprehensive Test Case Document – Internship & Job Portal"],
    ["Project", "Internship & Job Portal Platform (Student App + Web Portals)"],
    ["Version", "1.0"],
    ["QA Lead", "QA Engineering Team"],
    ["Review Status", "Pending Review"],
    ["Tech Stack", "NestJS Backend · React.js Web · Flutter/React Native Mobile · PostgreSQL · Redis · Elasticsearch"],
    ["Payment Gateway", "Razorpay"],
    ["Target Platforms", "iOS 14+, Android 10+, Chrome, Firefox, Safari, Edge (latest 2 versions)"],
]));
children.push(p(""));

// ─── 2. QA STRATEGY ───────────────────────────────────────────────────────
children.push(sectionHeading("2. QA Strategy & Testing Approach"));
children.push(p([bold("Objective: ", 20), run("Validate that the platform meets all functional requirements, UI/UX expectations, performance benchmarks, security standards, and compliance rules across all three portals — Admin Web, Company Web, and Student Mobile App.", 20)]));
children.push(p(""));

children.push(subHeading("2.1 Testing Layers"));
children.push(infoTable([
    ["Smoke Testing", "Executed after each build deployment. Verifies core paths are functional before deeper testing begins."],
    ["Functional Testing", "Validates every feature against its acceptance criteria. Covers happy paths and edge cases."],
    ["UI/UX Testing", "Validates visual consistency, responsiveness, branding, and adherence to the design system across all screen sizes."],
    ["Integration Testing", "Ensures correct inter-module communication: auth → profile → job apply → ATS → notifications."],
    ["API Testing", "Validates all REST APIs (via Postman/Newman) for correct status codes, payloads, auth enforcement, and error messages."],
    ["Security Testing", "Covers authentication bypass, IDOR, input injection, privilege escalation, and payment security (PCI-DSS)."],
    ["Performance Testing", "Load/stress/soak testing to confirm <3 second load times, API response < 500ms under normal load."],
    ["Cross-Device/Browser", "Web: Chrome, Firefox, Safari, Edge. Mobile: iOS 14+ and Android 10+ on real and emulated devices."],
    ["Regression Testing", "Full regression run before every major release; targeted regression after bug fixes."],
    ["UAT", "Stakeholder-driven validation in UAT environment against real-world use cases."],
]));
children.push(p(""));

children.push(subHeading("2.2 Priority & Severity Matrix"));
const priTable = new Table({
    width: { size: TOTAL_W, type: WidthType.DXA },
    columnWidths: [2000, 2000, 2480, 2480],
    rows: [
        new TableRow({ tableHeader: true, children: ["Priority", "Severity Level", "Impact", "SLA (Fix Time)"].map(h => new TableCell({ borders: borders(COLOR.primary), shading: { fill: COLOR.headerBg, type: ShadingType.CLEAR }, margins: cellMargins, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [bold(h, 18, COLOR.white)] })] })) }),
        new TableRow({
            children: [
                ["Critical", COLOR.critBg, "CC0000"], ["P1", COLOR.critBg, "CC0000"],
                ["Platform unusable / Payment failure / Data loss / Auth bypass", COLOR.white, COLOR.textDark],
                ["Fix within 4 hours", COLOR.white, COLOR.textDark]
            ].map(([t, bg, col]) => new TableCell({ borders: borders(COLOR.border), shading: { fill: bg, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: t, font: "Arial", size: 18, color: col })])] }))
        }),
        new TableRow({
            children: [
                ["High", COLOR.highBg, "C62828"], ["P2", COLOR.highBg, "C62828"],
                ["Core feature broken, significant user impact", COLOR.white, COLOR.textDark],
                ["Fix within 24 hours", COLOR.white, COLOR.textDark]
            ].map(([t, bg, col]) => new TableCell({ borders: borders(COLOR.border), shading: { fill: bg, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: t, font: "Arial", size: 18, color: col })])] }))
        }),
        new TableRow({
            children: [
                ["Medium", COLOR.medBg, "E65100"], ["P3", COLOR.medBg, "E65100"],
                ["Feature works with workaround, moderate impact", COLOR.rowAlt, COLOR.textDark],
                ["Fix within 3 days", COLOR.rowAlt, COLOR.textDark]
            ].map(([t, bg, col]) => new TableCell({ borders: borders(COLOR.border), shading: { fill: bg, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: t, font: "Arial", size: 18, color: col })])] }))
        }),
        new TableRow({
            children: [
                ["Low", COLOR.lowBg, "2E7D32"], ["P4", COLOR.lowBg, "2E7D32"],
                ["Minor UI issue, typo, cosmetic defect", COLOR.white, COLOR.textDark],
                ["Fix in next sprint", COLOR.white, COLOR.textDark]
            ].map(([t, bg, col]) => new TableCell({ borders: borders(COLOR.border), shading: { fill: bg, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: t, font: "Arial", size: 18, color: col })])] }))
        }),
    ]
});
children.push(priTable);
children.push(p(""));

// ─── 3. SCOPE ─────────────────────────────────────────────────────────────
children.push(sectionHeading("3. Test Scope"));
children.push(infoTable([
    ["In Scope", "Student Mobile App (iOS & Android), Company Web Portal, Admin Web Portal, Payment flows (Razorpay), API endpoints, Push notifications, Messaging, Analytics dashboards, Role-based access control, AI matching display, Resume builder, ATS workflows."],
    ["Out of Scope", "Backend AI/ML model training, Third-party Razorpay internal logic, SMS gateway internals, Infrastructure provisioning scripts (covered by DevOps), App store submission process."],
    ["Test Data Strategy", "Synthetic data for all test environments. Separate test accounts per role (Super Admin, Admin Staff, Company Free, Company Premium, Student). Payment tested with Razorpay sandbox credentials only."],
    ["Entry Criteria", "Feature code merged to staging branch · All unit tests passing · API documentation updated · Build deployed to QA environment"],
    ["Exit Criteria", "0 Critical bugs open · <3 High bugs open · >95% test case execution · Test summary report signed off"],
]));
children.push(p(""));
children.push(pageBreak());

// ═══════════════════════════════════════════════════════════════════════════
//  MODULE 1: STUDENT REGISTRATION & AUTHENTICATION
// ═══════════════════════════════════════════════════════════════════════════
children.push(sectionHeading("4. Test Cases by Module"));
children.push(subHeading("Module 1 — Student Registration & Authentication"));

children.push(tcTable([
    tcRow("TC-001", "Email Registration – Happy Path", "App installed, no existing account", "1. Open app\n2. Tap 'Sign Up'\n3. Enter valid name, email, strong password\n4. Tap 'Register'\n5. Check email for OTP\n6. Enter OTP", "Account created. User lands on Profile Completion Wizard. Welcome email received.", "Critical", "Functional"),
    tcRow("TC-002", "Google OAuth Sign-Up", "Valid Google account, internet access", "1. Tap 'Continue with Google'\n2. Select Google account\n3. Grant required permissions", "Account created with Google profile data pre-filled. OTP skipped for verified Google email.", "High", "Functional", true),
    tcRow("TC-003", "Duplicate Email Registration", "Existing account with same email", "1. Attempt registration with an already-registered email address", "System rejects with error: 'This email is already registered. Please login or reset your password.'", "High", "Functional"),
    tcRow("TC-004", "OTP Expiry Validation", "Registration initiated, OTP received", "1. Wait 10+ minutes past OTP expiry time\n2. Attempt to enter expired OTP", "System rejects expired OTP. 'Resend OTP' option displayed. New OTP sent on request.", "High", "Functional", true),
    tcRow("TC-005", "Invalid OTP Entry", "OTP sent to email", "1. Enter incorrect OTP 3 consecutive times", "After 3rd failure: account temporarily locked or CAPTCHA challenge triggered. Clear error message shown.", "High", "Security"),
    tcRow("TC-006", "Weak Password Enforcement", "Registration form open", "1. Enter password: '123456'\n2. Enter: 'password'\n3. Enter: 'abc'\n4. Enter a strong password", "Steps 1-3 rejected with inline validation: 'Password must be 8+ chars, include uppercase, number, and symbol.' Step 4 accepted.", "High", "Functional", true),
    tcRow("TC-007", "Email Login – Valid Credentials", "Registered account exists", "1. Enter registered email and correct password\n2. Tap 'Login'", "User authenticated. Redirected to home/dashboard. JWT token stored securely.", "Critical", "Functional"),
    tcRow("TC-008", "Login – Incorrect Password", "Registered account exists", "1. Enter correct email + wrong password\n2. Tap 'Login' 5 times", "Each attempt: 'Invalid credentials' message. After 5 attempts: account locked for 15 minutes. Lock message shown.", "Critical", "Security", true),
    tcRow("TC-009", "Biometric Authentication (Mobile)", "Biometric enabled on device, user logged in previously", "1. Log out\n2. Re-open app\n3. Use fingerprint/Face ID", "Biometric auth prompt shown. On success: user logged in without password.", "High", "Functional"),
    tcRow("TC-010", "Password Reset Flow", "Registered email account", "1. Tap 'Forgot Password'\n2. Enter registered email\n3. Open reset email link\n4. Enter new password and confirm", "Reset email sent within 60s. Link valid for 15 mins. Password updated. Old password no longer works.", "Critical", "Functional", true),
    tcRow("TC-011", "Session Timeout", "User logged in", "1. Leave app idle for configured timeout period (e.g. 30 mins)\n2. Attempt any action", "User session expired. Redirect to login screen. Message: 'Session expired, please login again.'", "High", "Security"),
    tcRow("TC-012", "JWT Token Expiry", "Logged in user, expired token", "1. Intercept API call after token expiry\n2. Attempt API call with expired token", "API returns 401 Unauthorized. App silently refreshes token or redirects to login.", "Critical", "Security", true),
    tcRow("TC-013", "Social Login – Revoked Permission", "User registered via Google OAuth", "1. Revoke app permissions from Google account settings\n2. Attempt to log in via Google", "System handles gracefully. User prompted to re-authorize or use email/password.", "Medium", "Functional"),
    tcRow("TC-014", "Mobile Number OTP Verification", "Registration with mobile number", "1. Enter mobile number during registration\n2. Receive SMS OTP\n3. Enter OTP", "OTP received via SMS within 60s. Correct OTP validates mobile. Incorrect OTP shows error.", "High", "Functional", true),
    tcRow("TC-015", "Account Deletion Request", "Logged in student account", "1. Go to Settings → Privacy\n2. Tap 'Delete My Account'\n3. Confirm deletion", "Account and all personal data deleted per GDPR. Confirmation email sent. User cannot log in after deletion.", "High", "Compliance"),
]));
children.push(p(""));

// ─── MODULE 2: STUDENT PROFILE MANAGEMENT ─────────────────────────────────
children.push(subHeading("Module 2 — Student Profile Management & Resume Builder"));
children.push(tcTable([
    tcRow("TC-016", "Profile Completion Wizard Navigation", "New student, first login", "1. Complete each wizard step: Personal Info → Education → Skills → Portfolio → Preferences\n2. Verify progress bar after each step", "Progress tracker updates after each step. Cannot skip mandatory fields. Completion % displayed accurately.", "High", "Functional"),
    tcRow("TC-017", "Resume/CV Upload – PDF Format", "Profile section open", "1. Tap 'Upload Resume'\n2. Select a valid PDF file (under 5MB)\n3. Save", "File uploaded successfully. Preview rendered correctly. File name and upload timestamp shown.", "High", "Functional", true),
    tcRow("TC-018", "Resume Upload – Invalid Format", "Profile section open", "1. Attempt to upload a .docx file\n2. Attempt to upload a .jpg file\n3. Attempt to upload a PDF over 10MB", "System rejects non-PDF files with: 'Only PDF files are accepted.' Oversized file rejected with size limit message.", "High", "Functional"),
    tcRow("TC-019", "LinkedIn Profile Import", "Valid LinkedIn account, API access", "1. Tap 'Import from LinkedIn'\n2. Authorize LinkedIn\n3. Confirm import", "Profile fields (skills, education, experience) pre-populated from LinkedIn data. Duplicates handled gracefully.", "Medium", "Integration", true),
    tcRow("TC-020", "Resume Builder – Template Selection", "Profile complete, Resume Builder open", "1. Open Resume Builder\n2. Select different templates\n3. Verify real-time preview updates", "Each template applies instantly to preview. All profile data reflected correctly in the chosen template.", "Medium", "Functional"),
    tcRow("TC-021", "Resume Export to PDF", "Resume Builder with data filled", "1. Tap 'Export to PDF'\n2. Download and open the file", "PDF generated successfully. Formatting preserved. File downloads within 5 seconds.", "High", "Functional", true),
    tcRow("TC-022", "Profile Privacy – Contact Masking", "Student profile visible to companies (pre-shortlist)", "1. Company views student profile before shortlisting\n2. Check contact details displayed", "Phone number and email address masked (e.g., '+91 98***1234'). Full details only visible post-shortlist.", "Critical", "Security"),
    tcRow("TC-023", "Skills Section – Add/Edit/Delete", "Profile open, Skills section", "1. Add 5 technical skills and 3 soft skills\n2. Edit an existing skill\n3. Delete a skill", "All CRUD operations complete without error. Skills displayed in correct categories. Changes saved and reflected immediately.", "High", "Functional", true),
    tcRow("TC-024", "Portfolio Upload", "Profile → Portfolio section", "1. Upload portfolio files (PDF, images)\n2. Add project title and description\n3. Save", "Portfolio items saved and displayed correctly. Preview renders. File size limits enforced.", "Medium", "Functional"),
    tcRow("TC-025", "Availability Status Toggle", "Student profile open", "1. Set availability to 'Immediately Available'\n2. Change to 'Available in 3 months'\n3. Verify in job search results", "Status updated instantly. Correct availability shown on profile visible to companies. Search filters reflect status.", "Medium", "Functional", true),
]));
children.push(p(""));

// ─── MODULE 3: COMPANY REGISTRATION ───────────────────────────────────────
children.push(subHeading("Module 3 — Company Registration & Verification"));
children.push(tcTable([
    tcRow("TC-026", "Company Registration – Happy Path", "Company portal URL, valid business email", "1. Navigate to company portal\n2. Click 'Register Company'\n3. Enter company email (@companydomain.com)\n4. Fill all mandatory fields\n5. Upload GST certificate and incorporation documents\n6. Submit", "Registration submitted. Confirmation email sent. Account status: 'Pending Admin Approval'.", "Critical", "Functional"),
    tcRow("TC-027", "Company Registration – Personal Email Rejected", "Company portal open", "1. Attempt registration using a Gmail/Yahoo/personal email address", "System rejects: 'Please use your official company email address.' Registration blocked.", "High", "Functional", true),
    tcRow("TC-028", "Admin Approval Workflow", "Company registration submitted, Admin portal logged in", "1. Login as Admin\n2. Navigate to 'Pending Approvals'\n3. Review company documents\n4. Click 'Approve'", "Company account activated. Notification email sent to company. Company can now post jobs.", "Critical", "Functional"),
    tcRow("TC-029", "Admin Rejection with Reason", "Pending company registration", "1. Admin reviews invalid registration\n2. Clicks 'Reject'\n3. Enters rejection reason\n4. Submits", "Company receives rejection email with specific reason. Company can re-submit with corrected documents.", "High", "Functional", true),
    tcRow("TC-030", "Company Profile – Logo Upload", "Approved company account", "1. Login to company portal\n2. Upload company logo (PNG/JPG, <2MB)\n3. Save", "Logo uploaded and displayed on company profile page. Thumbnail shown in search results for posted jobs.", "Medium", "Functional"),
    tcRow("TC-031", "Company – Multiple Office Locations", "Company profile page", "1. Add 3 office locations with different cities\n2. Save\n3. Verify during job posting", "All locations saved. Available as options when creating a job posting.", "Medium", "Functional", true),
    tcRow("TC-032", "Free Plan – 1 Posting Limit Enforcement", "Approved company, Free plan, 1 posting already created", "1. Attempt to create a second job posting in the same month", "System blocks the posting: 'You've reached your free plan limit (1 posting/month). Upgrade to Premium for unlimited postings.'", "Critical", "Functional"),
    tcRow("TC-033", "Premium Plan – Upgrade Flow", "Free plan company account", "1. Click 'Upgrade to Premium'\n2. Complete payment via Razorpay\n3. Return to portal", "Payment processed. Plan upgraded to Premium immediately. Unlimited postings enabled. Invoice sent via email.", "Critical", "Functional", true),
]));
children.push(p(""));
children.push(pageBreak());

// ─── MODULE 4: JOB & INTERNSHIP POSTING ───────────────────────────────────
children.push(subHeading("Module 4 — Job & Internship Posting (Company Portal)"));
children.push(tcTable([
    tcRow("TC-034", "Create Internship Posting – Full Form", "Logged in as Premium company", "1. Click 'Post Internship'\n2. Fill: title, description, skills required, stipend, locations, work mode, deadline, openings\n3. Submit", "Posting submitted for Admin review (if workflow enabled). Posted within expected time. Visible in student search.", "Critical", "Functional"),
    tcRow("TC-035", "Posting – Mandatory Field Validation", "Job posting form open", "1. Submit the form leaving required fields empty (title, description, skills)\n2. Try submitting with invalid stipend (negative number)", "Inline validation errors on all empty mandatory fields. Negative stipend rejected. Form not submitted.", "High", "Functional", true),
    tcRow("TC-036", "Application Deadline – Past Date Rejected", "Job posting form", "1. Set application deadline to yesterday's date\n2. Attempt to submit", "System rejects: 'Deadline must be a future date.' Posting not created.", "High", "Functional"),
    tcRow("TC-037", "Edit Existing Posting", "Live job posting exists", "1. Navigate to existing posting\n2. Change description and add a new location\n3. Save changes", "Changes saved and reflected on the live listing within 60 seconds. Edit history logged.", "Medium", "Functional", true),
    tcRow("TC-038", "Close / Deactivate Posting", "Active job posting", "1. Click 'Close Posting' on an active listing\n2. Confirm closure", "Posting removed from student search results. Applications no longer accepted. Status changed to 'Closed'.", "High", "Functional"),
    tcRow("TC-039", "Admin Feature Placement (Premium)", "Premium company, posting live", "1. Admin marks posting as 'Featured'\n2. Student opens search results", "Featured posting appears at top of relevant search results with a 'Featured' badge.", "Medium", "Functional", true),
    tcRow("TC-040", "Admin Posting on Behalf of Company", "Super Admin logged in", "1. Navigate to Job Management\n2. Create a posting and assign it to a specific company\n3. Save", "Posting created and associated with selected company. Company sees the posting in their dashboard.", "High", "Functional"),
    tcRow("TC-041", "Bulk Import Postings via CSV", "Admin portal, CSV template available", "1. Download CSV template\n2. Fill 5 job records\n3. Upload CSV\n4. Confirm import", "5 postings created successfully. Invalid rows reported with row number and error. Duplicates flagged.", "Medium", "Functional", true),
]));
children.push(p(""));

// ─── MODULE 5: SEARCH & DISCOVERY ─────────────────────────────────────────
children.push(subHeading("Module 5 — Search & Discovery (Student App)"));
children.push(tcTable([
    tcRow("TC-042", "Keyword Job Search", "Student logged in, jobs available", "1. Tap search bar\n2. Type 'Software Developer'\n3. Press search", "Relevant listings returned. Results contain keyword in title or description. Sorted by relevance.", "High", "Functional"),
    tcRow("TC-043", "Filter by Work Mode", "Search results shown", "1. Apply filter: 'Work From Home'\n2. Apply filter: 'Hybrid'\n3. Clear filters", "Only WFH jobs shown after first filter. Only Hybrid jobs after second. All results restored on clear.", "High", "Functional", true),
    tcRow("TC-044", "Filter by Job Type – Full-time vs Part-time", "Search results shown", "1. Apply 'Part-time' filter\n2. Check results\n3. Switch to 'Full-time'", "Results correctly filtered. No full-time jobs shown in part-time results and vice versa.", "High", "Functional"),
    tcRow("TC-045", "Location-Based Search", "Location permissions granted", "1. Enable location\n2. Search 'Marketing Internship'\n3. Apply 50km radius filter", "Results returned within specified radius. Distance from user displayed on listing cards.", "High", "Functional", true),
    tcRow("TC-046", "Save Search & Alert Setup", "Student logged in", "1. Run a search\n2. Tap 'Save this search'\n3. Enable notifications for this search", "Search saved. Push notification and/or email sent when new matching jobs are posted.", "Medium", "Functional"),
    tcRow("TC-047", "Voice Search (Mobile)", "App open, microphone permission granted", "1. Tap mic icon in search bar\n2. Say 'Data Analyst internship in Chennai'\n3. Wait for results", "Voice input transcribed accurately. Relevant search results displayed matching spoken query.", "Medium", "Functional", true),
    tcRow("TC-048", "Zero Results Handling", "Student logged in", "1. Search for a very specific/non-existent role (e.g., 'Quantum Nanotech Intern 2099')", "Zero results page shown with helpful message: 'No matches found. Try adjusting your filters or search terms.' Related suggestions offered.", "Medium", "UX"),
    tcRow("TC-049", "Recently Viewed Jobs", "Student has viewed multiple listings", "1. View 5 different job listings\n2. Navigate to 'Recently Viewed' section", "Last 5-10 viewed jobs displayed with timestamps, sorted most recent first.", "Low", "Functional", true),
    tcRow("TC-050", "Save Job for Later", "Student browsing search results", "1. Tap heart/bookmark icon on a listing\n2. Navigate to 'Saved Jobs'", "Job saved. Visible in Saved Jobs section. Can be removed by tapping icon again.", "Medium", "Functional"),
]));
children.push(p(""));

// ─── MODULE 6: PAYMENT PROCESSING ─────────────────────────────────────────
children.push(subHeading("Module 6 — Payment Processing (Razorpay)"));
children.push(tcTable([
    tcRow("TC-051", "Internship Package Purchase – ₹1,000 for 3 Applications", "Student with no active package, Razorpay sandbox", "1. Tap 'Buy Application Package'\n2. Select ₹1,000 / 3-application package\n3. Complete payment via Razorpay (test card)\n4. Return to app", "Payment confirmed. 3 application credits added to account. Invoice emailed. Credits visible on application screen.", "Critical", "Payment"),
    tcRow("TC-052", "Job Package Purchase – ₹2,500 for 5 Interview Slots", "Student with 0 interview credits", "1. Select job seeker package ₹2,500\n2. Complete payment\n3. Verify credit balance", "5 interview credits added. Balance displayed correctly. Payment record in history.", "Critical", "Payment", true),
    tcRow("TC-053", "Payment Failure Handling", "Razorpay sandbox, use failure test card", "1. Initiate payment\n2. Use Razorpay test card that simulates failure (e.g., declined card)", "Payment fails. Credits NOT added. User sees error: 'Payment unsuccessful. No amount was deducted.' Retry option presented.", "Critical", "Payment"),
    tcRow("TC-054", "Double-Click / Duplicate Payment Prevention", "Payment page open", "1. Click 'Pay Now' button multiple times rapidly", "Only one payment transaction initiated. Button disabled after first click. No double charge.", "Critical", "Payment", true),
    tcRow("TC-055", "Payment History View", "Student, completed at least 2 payments", "1. Navigate to Settings → Payment History", "All past transactions listed with: date, amount, package type, invoice download link, status (success/failed).", "High", "Functional"),
    tcRow("TC-056", "Invoice PDF Generation & Download", "Completed payment exists", "1. Navigate to Payment History\n2. Tap 'Download Invoice' for a transaction", "PDF invoice downloaded with: invoice number, date, amount, GST breakdown, company/student details.", "High", "Functional", true),
    tcRow("TC-057", "Discount Code Application", "Valid discount code available", "1. At checkout, enter a valid discount code\n2. Verify discounted price\n3. Complete payment", "Discount applied correctly. Discounted amount shown before payment. Invoice reflects discount.", "High", "Functional"),
    tcRow("TC-058", "Expired/Invalid Discount Code", "Checkout page open", "1. Enter an expired discount code\n2. Enter a completely invalid code", "Both rejected with appropriate messages: 'This code has expired.' / 'Invalid discount code.'", "Medium", "Functional", true),
    tcRow("TC-059", "Application Credit Deduction on Apply", "Student with 3 credits, applies to internship", "1. Apply to an internship\n2. Check credit balance", "Credit reduced by 1 (from 3 to 2). Balance updated in real-time on UI.", "Critical", "Functional"),
    tcRow("TC-060", "Unused Credit Rollover Policy", "Student with unused credits, near expiry", "1. Check credit expiry date in account\n2. Verify rollover policy display\n3. Test notification before expiry", "Expiry date clearly shown. Notification sent 7 days before expiry. Rollover rules documented in UI.", "Medium", "Functional", true),
]));
children.push(p(""));
children.push(pageBreak());

// ─── MODULE 7: APPLICATION WORKFLOW ───────────────────────────────────────
children.push(subHeading("Module 7 — Application Workflow (Internship & Jobs)"));
children.push(tcTable([
    tcRow("TC-061", "One-Click Application", "Student, active package, completed profile", "1. Open an internship listing\n2. Tap 'Quick Apply'\n3. Confirm application using saved profile", "Application submitted instantly. Confirmation shown: 'Application sent!' Credit deducted. Application appears in tracking dashboard.", "Critical", "Functional"),
    tcRow("TC-062", "Apply with Custom Cover Letter", "Student has active credits", "1. Open listing\n2. Tap 'Apply'\n3. Write custom cover letter (500 chars)\n4. Submit", "Application submitted with cover letter. Company sees cover letter in ATS. Credit deducted.", "High", "Functional", true),
    tcRow("TC-063", "Apply Without Sufficient Credits", "Student has 0 application credits", "1. Attempt to apply to an internship", "Apply button blocked or prompts purchase: 'You have no application credits. Buy a package to apply.'", "Critical", "Functional"),
    tcRow("TC-064", "Application to Expired Listing", "Job listing past deadline", "1. Attempt to apply to a listing past its deadline", "Application blocked. Message: 'This posting has closed. Application deadline was [date].'", "High", "Functional", true),
    tcRow("TC-065", "Withdraw Application", "Active application submitted", "1. Open application tracking dashboard\n2. Select active application\n3. Tap 'Withdraw Application'\n4. Confirm withdrawal", "Application withdrawn. Status changed to 'Withdrawn'. Credit NOT returned. Company notified of withdrawal.", "High", "Functional"),
    tcRow("TC-066", "Application Deadline Warning", "Listing with deadline 24 hours away", "1. Open listing with near-deadline\n2. Check visual indicator", "Deadline warning displayed on listing: 'Closing in 23 hours!' Yellow/red urgency indicator shown.", "Medium", "UX", true),
    tcRow("TC-067", "Application Status Timeline", "Student with applications in various stages", "1. Open application tracking\n2. Select an application in each status", "Status timeline displayed: Applied → Shortlisted → Interview Scheduled → Selected/Rejected. Each milestone shows date/time.", "High", "Functional"),
    tcRow("TC-068", "Company Shortlists Candidate", "Company ATS, application received", "1. Open application inbox\n2. Review candidate profile\n3. Click 'Shortlist'", "Candidate status updated to 'Shortlisted'. Push notification and email sent to student. Messaging unlocked between parties.", "Critical", "Functional", true),
    tcRow("TC-069", "Student Accepts Shortlist Invitation", "Student notified of shortlisting", "1. Open notification\n2. View shortlist invite\n3. Tap 'Accept'", "Acceptance recorded. Company notified. Interview scheduling process initiated.", "High", "Functional"),
    tcRow("TC-070", "Student Rejects Shortlist with Reason", "Shortlist invite received", "1. Tap 'Decline'\n2. Select reason from dropdown\n3. Submit", "Rejection recorded with reason. Company notified. Reason captured for analytics. Respectful UX messaging.", "Medium", "Functional", true),
    tcRow("TC-071", "Interview Scheduling", "Candidate shortlisted and accepted", "1. Company opens candidate profile\n2. Clicks 'Schedule Interview'\n3. Selects date/time slot\n4. Confirms", "Interview created. Calendar invite sent to both parties. Reminder notification set for 24 hours before interview.", "High", "Integration"),
    tcRow("TC-072", "Offer Letter Sending", "Candidate selected post-interview", "1. Company uploads offer letter (PDF)\n2. Clicks 'Send Offer Letter' to candidate", "Offer letter delivered via in-app notification and email. Student can view/download. Acceptance confirmation tracked.", "High", "Functional", true),
    tcRow("TC-073", "Bulk Reject Applications", "Company ATS, multiple applications", "1. Select multiple candidates\n2. Tick 'Select All' for 10 candidates\n3. Click 'Bulk Reject'\n4. Choose: with/without feedback", "All selected candidates rejected simultaneously. Individual notifications sent. Status updated in ATS.", "Medium", "Functional"),
    tcRow("TC-074", "Assignment Sending by Company", "Shortlisted candidate", "1. Company navigates to candidate profile\n2. Clicks 'Send Assignment'\n3. Uploads assignment file\n4. Sets deadline\n5. Submits", "Assignment sent. Candidate notified. Countdown timer shown for deadline. Submission portal opened for candidate.", "High", "Functional", true),
    tcRow("TC-075", "Assignment Submission by Student", "Assignment received with deadline", "1. Open assignment notification\n2. Download assignment\n3. Upload completed work\n4. Submit before deadline", "Submission uploaded. Timestamp recorded. Company notified of submission. Late submission blocked after deadline.", "High", "Functional"),
]));
children.push(p(""));

// ─── MODULE 8: ATS & COMPANY PORTAL ───────────────────────────────────────
children.push(subHeading("Module 8 — Application Tracking System (Company Portal)"));
children.push(tcTable([
    tcRow("TC-076", "ATS Unified Inbox", "Company with 20+ applications", "1. Login to company portal\n2. Navigate to ATS Inbox\n3. Scroll through applications", "All applications listed. Each shows: applicant name, position applied, date, status, quick action buttons.", "High", "Functional"),
    tcRow("TC-077", "ATS Filter by Qualification", "ATS inbox with varied applications", "1. Apply filter: 'B.Tech/B.E.'\n2. Verify results\n3. Apply combined filter: B.Tech + 'Chennai'", "Only candidates matching selected qualification shown. Combined filters work with AND logic.", "High", "Functional", true),
    tcRow("TC-078", "Export Applications to Excel/CSV", "Premium company, ATS with applications", "1. Select all applications for a job posting\n2. Click 'Export'\n3. Choose Excel format\n4. Download file", "Excel/CSV file downloaded. Contains: name, email (masked), skills, education, status, application date.", "High", "Functional"),
    tcRow("TC-079", "Candidate Comparison View", "2+ shortlisted candidates", "1. Select 3 candidates\n2. Click 'Compare'\n3. View side-by-side", "Side-by-side comparison shown for: skills match %, education, location, availability. Highlights differences.", "Medium", "Functional", true),
    tcRow("TC-080", "Notes & Comments on Candidate", "Company, candidate profile open in ATS", "1. Open candidate profile\n2. Add internal notes (not visible to candidate)\n3. Save", "Notes saved and visible only to company team. Candidate does not see notes. Timestamp and author recorded.", "High", "Functional"),
    tcRow("TC-081", "Analytics Dashboard – Application Funnel", "Company with 50+ applications over 30 days", "1. Navigate to Analytics\n2. View Application Funnel chart\n3. Filter by date range: last 30 days", "Funnel shows correct counts for each stage: Applied → Shortlisted → Interview → Hired. Numbers match ATS data.", "Medium", "Functional", true),
    tcRow("TC-082", "Email Template Usage", "Company ATS, candidate selected", "1. Select candidate\n2. Click 'Send Email'\n3. Choose template: 'Interview Invite'\n4. Customize and send", "Template pre-fills correctly. Customizations saved. Email delivered to candidate. Sent log recorded in ATS.", "Medium", "Functional"),
    tcRow("TC-083", "Free Plan – ATS Feature Restriction", "Free plan company", "1. Attempt to use 'Bulk Actions'\n2. Attempt to export to Excel\n3. Attempt collaborative hiring features", "Premium-only features show upgrade prompt. Basic ATS features (view/shortlist/reject) remain accessible.", "High", "Functional", true),
]));
children.push(p(""));
children.push(pageBreak());

// ─── MODULE 9: ADMIN MODULE ───────────────────────────────────────────────
children.push(subHeading("Module 9 — Admin Portal"));
children.push(tcTable([
    tcRow("TC-084", "Super Admin Login & Dashboard", "Super Admin credentials", "1. Navigate to admin portal URL\n2. Login with Super Admin credentials\n3. View dashboard", "Login successful. Dashboard shows: active users, pending approvals, revenue today, platform health indicators.", "Critical", "Functional"),
    tcRow("TC-085", "Admin Staff – Limited Access Verification", "Admin Staff credentials (not Super Admin)", "1. Login as Admin Staff\n2. Attempt to access Financial Reporting\n3. Attempt to modify system configuration", "Financial reporting and system config are inaccessible. RBAC enforced. Access denied message shown.", "Critical", "Security", true),
    tcRow("TC-086", "User Management – Suspend Student", "Super Admin, Student account", "1. Search for student account\n2. Click 'Suspend Account'\n3. Enter reason\n4. Confirm", "Student account suspended. Login blocked. Suspension reason logged. Student receives notification. Reversible by Admin.", "High", "Functional"),
    tcRow("TC-087", "Content Moderation – Flag Inappropriate Job Post", "Admin, live job posting with inappropriate content", "1. Navigate to Content Moderation queue\n2. Review flagged posting\n3. Click 'Remove Posting'\n4. Enter reason", "Posting removed from student search. Company notified with reason. Removal logged in audit trail.", "High", "Functional", true),
    tcRow("TC-088", "Financial Dashboard – Revenue Tracking", "Super Admin, transactions exist", "1. Navigate to Financial Management\n2. View revenue for current month\n3. Filter by payment type (internship/job packages)", "Revenue totals accurate. Breakdown by package type correct. Export to CSV available.", "High", "Functional"),
    tcRow("TC-089", "Refund Processing", "Super Admin, disputed payment exists", "1. Navigate to Payments\n2. Search for specific transaction\n3. Initiate refund via Razorpay\n4. Confirm", "Refund initiated. Razorpay processes reversal. Student notified. Credits removed. Refund logged in financial report.", "Critical", "Functional", true),
    tcRow("TC-090", "Platform Analytics – User Growth Metrics", "Admin dashboard, 30+ days of data", "1. Navigate to Analytics\n2. View user registration chart\n3. Change date range to last 90 days", "Chart updates correctly. Metrics shown: daily registrations, total students, total companies, active users.", "Medium", "Functional"),
    tcRow("TC-091", "Admin Post Job on Behalf of Company", "Super Admin, approved company exists", "1. Navigate to Job Management → Create New\n2. Fill posting details\n3. Assign to Company X\n4. Publish", "Job posting created and associated with Company X. Visible in company's portal and student search.", "High", "Functional", true),
    tcRow("TC-092", "Dispute Resolution Interface", "Admin, user dispute ticket exists", "1. Navigate to Disputes\n2. Review dispute details\n3. Contact both parties via messaging\n4. Resolve and close ticket", "Dispute ticket workflow functions. Both parties can be messaged. Resolution logged. Status changed to 'Resolved'.", "High", "Functional"),
    tcRow("TC-093", "Spam Detection & Removal", "Admin, spam listings flagged by system", "1. Navigate to Flagged Content queue\n2. Review auto-flagged job posts\n3. Confirm removal of spam", "Spam detection queue populated. Admin can bulk-remove confirmed spam. Genuine listings not incorrectly flagged.", "Medium", "Functional", true),
]));
children.push(p(""));

// ─── MODULE 10: MOBILE APP ────────────────────────────────────────────────
children.push(subHeading("Module 10 — Mobile App (iOS & Android)"));
children.push(tcTable([
    tcRow("TC-094", "Push Notification – Application Status Update", "Student with active application, notifications enabled", "1. Company changes application status to 'Shortlisted'\n2. Check student's device", "Push notification received within 60 seconds: 'Great news! [Company X] has shortlisted you for [Role].' Tapping notification opens relevant screen.", "Critical", "Functional"),
    tcRow("TC-095", "Push Notification – Opt Out", "Student logged in, notifications enabled", "1. Go to Settings → Notifications\n2. Disable push notifications\n3. Trigger a status change from company side", "No push notification received. In-app notification/bell icon still updated. Preference respected.", "High", "Functional", true),
    tcRow("TC-096", "Offline Mode – Profile Viewing", "Student previously logged in, go offline", "1. Disable internet on device\n2. Open app\n3. Navigate to own profile", "Cached profile data displayed. Offline indicator shown. Actions requiring network gracefully disabled with 'No connection' message.", "High", "Functional"),
    tcRow("TC-097", "Document Scanning & Upload", "Mobile camera permission granted", "1. Navigate to Profile → Resume\n2. Tap 'Scan Document'\n3. Scan a physical document\n4. Upload", "Camera opens. Scan captured. Document auto-cropped. Quality acceptable. Uploaded as PDF equivalent.", "High", "Functional", true),
    tcRow("TC-098", "In-App Payment (Mobile – Razorpay SDK)", "Student, 0 credits, Razorpay test env", "1. Tap 'Buy Package' from mobile app\n2. Select package\n3. Complete payment via Razorpay mobile SDK (UPI/card)", "Razorpay SDK sheet opens natively. Payment completed. Credits added. App not required to re-launch.", "Critical", "Payment"),
    tcRow("TC-099", "Calendar Integration – Interview Reminder", "Student, interview scheduled", "1. Interview is scheduled by company\n2. Student opens notification\n3. Tap 'Add to Calendar'", "Interview event added to device calendar. Reminder set for 1 hour before interview. Event details populated correctly.", "High", "Integration", true),
    tcRow("TC-100", "Dark Mode Toggle", "Student, any screen", "1. Go to Settings → Appearance\n2. Toggle to Dark Mode\n3. Navigate through 5 screens", "All screens switch to dark theme. No text readability issues. Icons and illustrations appropriate for dark mode. Preference saved.", "Medium", "UI/UX"),
    tcRow("TC-101", "App Performance – Load Time (<3 seconds)", "Fresh app launch, 4G network", "1. Force-close app completely\n2. Re-open app\n3. Time until home screen is fully interactive", "App fully loaded and interactive within 3 seconds on 4G. Splash screen not stuck. No ANR (App Not Responding) dialog.", "High", "Performance", true),
    tcRow("TC-102", "App on 3G Network", "3G network simulation", "1. Throttle connection to 3G speeds\n2. Browse job listings\n3. Apply to a job\n4. Check image loading", "Core functionality works on 3G. Progressive image loading visible. No timeouts. Application submission succeeds.", "High", "Performance"),
    tcRow("TC-103", "Multi-Language Support", "Language settings available", "1. Change app language to regional language\n2. Navigate all main screens", "All UI text, buttons, labels, and error messages translated. No English text visible in localized mode. Layout not broken.", "Medium", "Localization", true),
]));
children.push(p(""));

// ─── MODULE 11: COMMUNICATION & MESSAGING ─────────────────────────────────
children.push(subHeading("Module 11 — Communication Module"));
children.push(tcTable([
    tcRow("TC-104", "In-App Messaging – Post Shortlist Activation", "Student shortlisted by company", "1. Company shortlists student\n2. Both parties open messaging\n3. Exchange messages", "Messaging channel opens only after shortlisting. Real-time message delivery. Read receipts shown.", "High", "Functional"),
    tcRow("TC-105", "Messaging – Pre-Shortlist Blocked", "Student NOT shortlisted, attempts to message", "1. Browse to company profile\n2. Attempt to send a message", "Message option not available or disabled: 'Messaging is enabled after a company shortlists you.'", "High", "Security", true),
    tcRow("TC-106", "Email Notification – Application Received", "Company receives new application", "1. Student applies to company job\n2. Check company email inbox", "Company receives email notification: '[Student Name] has applied for [Role]. View application.' within 2 minutes.", "High", "Functional"),
    tcRow("TC-107", "WhatsApp Notification Integration", "WhatsApp integration configured, student opted in", "1. Student enables WhatsApp notifications in settings\n2. Company shortlists student", "WhatsApp message delivered to student's registered number with shortlist update.", "Medium", "Integration", true),
    tcRow("TC-108", "Feedback & Rating – Student Rates Company", "Internship marked complete", "1. Student opens completed internship\n2. Submits company rating (1-5 stars) + written review", "Rating submitted. Anonymized until internship completion confirmed. Contributes to company public score.", "High", "Functional"),
    tcRow("TC-109", "Feedback – Company Rates Student", "Internship marked complete", "1. Company opens completed intern's profile in ATS\n2. Submits performance rating and feedback", "Rating recorded. Visible on student profile (rating portion). Written feedback shared with student via notification.", "High", "Functional", true),
    tcRow("TC-110", "SMS Alert – Critical Update", "SMS gateway configured, student with active application", "1. Trigger a critical status change (e.g., offer letter sent)\n2. Check student's registered mobile", "SMS received within 60 seconds with concise update and link to app.", "High", "Integration"),
]));
children.push(p(""));
children.push(pageBreak());

// ─── MODULE 12: SECURITY & COMPLIANCE ─────────────────────────────────────
children.push(subHeading("Module 12 — Security, Compliance & Data Protection"));
children.push(tcTable([
    tcRow("TC-111", "IDOR – Student Cannot Access Another Student's Profile Data via API", "Two student accounts", "1. Login as Student A\n2. Intercept API call for Student A's private profile\n3. Modify user ID in request to Student B's ID", "API returns 403 Forbidden. Student B's private data not exposed. RBAC enforced at API level.", "Critical", "Security"),
    tcRow("TC-112", "IDOR – Company Cannot Access Another Company's ATS Data", "Two company accounts", "1. Login as Company A\n2. Intercept ATS API call\n3. Modify company ID to Company B's ID", "403 Forbidden. Company B's applications, notes, and candidate data inaccessible to Company A.", "Critical", "Security", true),
    tcRow("TC-113", "SQL Injection in Search Field", "Search bar accessible", "1. Enter SQL injection payloads in job search field: ' OR 1=1 --\n2. Enter: '; DROP TABLE users; --\n3. Check response", "Input sanitized. No DB errors exposed. Normal empty result or sanitized search term. Application does not crash.", "Critical", "Security"),
    tcRow("TC-114", "XSS in Job Description Field (Company)", "Company posting form", "1. Enter in job description: <script>alert('XSS')</script>\n2. Save and view as student", "Script not executed. Tag rendered as plain text or stripped. No JavaScript alert triggered.", "Critical", "Security", true),
    tcRow("TC-115", "Two-Factor Authentication (2FA) Enrollment", "Admin or company account", "1. Go to Security Settings\n2. Enable 2FA\n3. Scan QR code with authenticator app\n4. Enter TOTP code to confirm", "2FA enabled. Login now requires TOTP code after password. Recovery codes generated and shown.", "High", "Security"),
    tcRow("TC-116", "GDPR – Data Export Request", "Student account with data", "1. Navigate to Privacy Settings\n2. Click 'Download My Data'\n3. Confirm request", "Data export package (JSON/PDF) emailed within 72 hours. Contains all personal data, applications, payment history.", "High", "Compliance", true),
    tcRow("TC-117", "Data Encryption – HTTPS Enforcement", "Any page on web portal", "1. Attempt to load web portal over HTTP (non-HTTPS)\n2. Inspect SSL certificate", "All traffic redirected to HTTPS. SSL certificate valid. TLS 1.2+ enforced. No mixed content warnings.", "Critical", "Security"),
    tcRow("TC-118", "Payment Data – PCI-DSS Compliance", "Payment flow in app", "1. Complete a payment\n2. Inspect API requests and database for card data", "No raw card numbers stored locally or in server logs. All card data handled by Razorpay. PCI-DSS scope reduced.", "Critical", "Compliance", true),
    tcRow("TC-119", "Role-Based Access Control – Privilege Escalation", "Admin Staff account", "1. Login as Admin Staff\n2. Manually navigate to Super Admin URLs\n3. Attempt Super Admin API calls", "All Super Admin routes return 403. No data accessible beyond Admin Staff permissions. Attempt logged.", "Critical", "Security"),
    tcRow("TC-120", "Data Retention – Deleted Account Cleanup", "Student requests account deletion", "1. Submit account deletion request\n2. Wait for processing (per policy, e.g., 30 days)\n3. Attempt to login\n4. Query DB (test environment) for PII", "PII fully purged after retention period. Login returns: 'Account not found.' Analytics data anonymized, not deleted.", "High", "Compliance", true),
]));
children.push(p(""));

// ─── MODULE 13: PERFORMANCE ───────────────────────────────────────────────
children.push(subHeading("Module 13 — Performance & Load Testing"));
children.push(tcTable([
    tcRow("TC-121", "API Response Time – Job Search Endpoint", "100 job listings in DB, single user", "1. Execute GET /jobs/search with common filter\n2. Measure response time", "Response returned within 500ms under normal load. Elasticsearch query optimized.", "High", "Performance"),
    tcRow("TC-122", "Concurrent User Load Test – 500 Users", "Load testing tool configured (e.g., k6/JMeter)", "1. Simulate 500 concurrent users performing: login, job search, apply\n2. Monitor for 10 minutes", "System stable. API response < 2s. Error rate < 1%. No 500 errors. CPU/Memory within acceptable limits.", "High", "Performance", true),
    tcRow("TC-123", "Peak Load – 2000 Simultaneous Applications", "Bulk test scenario", "1. Simulate 2000 students submitting applications simultaneously\n2. Monitor payment and credit deduction accuracy", "All applications processed. No duplicate credit deductions. Payment integrity maintained. Queue processes within SLA.", "High", "Performance"),
    tcRow("TC-124", "Database Query Performance – Large Dataset", "DB populated with 100,000 student profiles", "1. Run candidate search with 5 simultaneous filters\n2. Measure query execution time", "Search results returned within 2 seconds with full dataset. Pagination works correctly. No timeout errors.", "High", "Performance", true),
    tcRow("TC-125", "File Upload Performance", "Resume and portfolio upload", "1. Upload 5MB PDF resume\n2. Upload 3 portfolio images simultaneously\n3. Measure upload completion time", "All files uploaded successfully within 10 seconds on 4G. Progress indicator accurate. No file corruption.", "Medium", "Performance"),
    tcRow("TC-126", "Mobile App Memory & Battery", "Android device with battery monitoring", "1. Run app continuously for 60 minutes: browse jobs, view profiles\n2. Monitor memory usage and battery drain", "Memory usage stays < 150MB. Battery drain not excessive (within 5-8% per hour of active use). No memory leaks.", "High", "Performance", true),
]));
children.push(p(""));

// ─── MODULE 14: UI/UX ─────────────────────────────────────────────────────
children.push(subHeading("Module 14 — UI/UX & Cross-Browser / Cross-Device Testing"));
children.push(tcTable([
    tcRow("TC-127", "Responsive Design – Company Portal (Tablet)", "Tablet browser, company portal", "1. Open company portal on iPad/Android tablet (768px)\n2. Navigate: Dashboard → Post Job → ATS", "Layout adapts correctly. No horizontal scroll. Tables readable. Action buttons accessible without zoom.", "High", "UI/UX"),
    tcRow("TC-128", "Cross-Browser – Chrome, Firefox, Safari, Edge", "Web portals, 4 browsers", "1. Open Admin portal and Company portal in each browser\n2. Test: login, form submission, file upload, table export", "Consistent rendering and functionality across all 4 browsers. No browser-specific JS errors. Layout identical.", "High", "Compatibility", true),
    tcRow("TC-129", "Mobile App – iOS vs Android Visual Parity", "iOS device and Android device", "1. Navigate same screens on both platforms\n2. Compare: fonts, spacing, button sizes, icons, colors", "Visual appearance consistent. Native components used appropriately per platform (iOS HIG / Material Design). No missing assets.", "High", "UI/UX"),
    tcRow("TC-130", "Form Validation UX – Inline Errors", "Any registration/posting form", "1. Submit form with multiple empty fields\n2. Observe error display\n3. Fix one error and re-submit", "Inline error messages appear next to each invalid field (not a generic alert). Errors clear as user corrects them.", "High", "UX", true),
    tcRow("TC-131", "Empty States – No Applications Yet", "New student, no applications submitted", "1. Open Application Tracking screen", "Friendly empty state shown: illustration + message 'No applications yet. Start exploring opportunities!' with CTA button.", "Medium", "UX"),
    tcRow("TC-132", "Loading States & Skeleton Screens", "Any data-loading screen, slow connection", "1. Open job listings on throttled connection\n2. Observe loading state", "Skeleton loader / shimmer shown while data loads. No blank white screen. Smooth transition to content.", "Medium", "UX", true),
    tcRow("TC-133", "Accessibility – Screen Reader Support (Mobile)", "VoiceOver (iOS) / TalkBack (Android) enabled", "1. Enable screen reader\n2. Navigate registration, job search, and application screens", "All buttons, form fields, and images have accessible labels. Navigation order logical. Critical actions accessible without vision.", "High", "Accessibility"),
    tcRow("TC-134", "Branding Consistency – Colors & Typography", "Design system documentation available", "1. Compare primary/secondary colors across: mobile app, company portal, admin portal\n2. Check font families and sizes", "Brand colors consistent (hex values match design system). Typography: correct font family, size hierarchy, and weights across all platforms.", "Medium", "UI/UX", true),
    tcRow("TC-135", "Error Page Handling – 404 & 500", "Web portals", "1. Navigate to a non-existent page URL\n2. Simulate a server error (via test endpoint)\n3. Check displayed page", "404: Custom branded page with navigation back to home. 500: Friendly error page with support contact. Stack traces NOT shown to user.", "High", "UX"),
]));
children.push(p(""));
children.push(pageBreak());

// ─── MODULE 15: AI MATCHING ───────────────────────────────────────────────
children.push(subHeading("Module 15 — AI Matching Engine & Recommendations"));
children.push(tcTable([
    tcRow("TC-136", "Match Score Display – Student View", "Student with complete profile, jobs available", "1. Open job listing\n2. Check match score displayed", "Match score (0-100%) shown on listing. Score components visible (or in tooltip): Skills, Education, Location, Experience, Culture Fit.", "High", "Functional"),
    tcRow("TC-137", "Match Score Calculation Accuracy", "Student profile with specific skills/education, test job", "1. Create student profile with known skills\n2. View match score against a job with matching skills\n3. Remove skills from profile\n4. Re-check score", "Score decreases proportionally when matching skills removed. 40% weight for skills reflected in score delta.", "High", "Functional", true),
    tcRow("TC-138", "Bidirectional Recommendation", "Student and company both using platform", "1. Student opens 'Recommended Jobs'\n2. Company opens 'Recommended Candidates'\n3. Verify relevance", "Student sees jobs ranked by best fit. Company sees candidates ranked by best fit for their postings. No irrelevant results on first page.", "High", "Functional"),
    tcRow("TC-139", "Resume Parsing Accuracy", "Student uploads PDF resume with standard format", "1. Upload a well-structured resume PDF\n2. Check auto-populated profile fields\n3. Verify skills, education, experience extracted", "Key fields extracted correctly: name, education (degree, institution, year), skills (technical), experience. At least 80% accuracy on standard formats.", "High", "Functional", true),
    tcRow("TC-140", "Skill Gap Identification", "Student with partial skill match to a job", "1. View a job listing where student has 60% skill match\n2. Check 'Skills Gap' section", "Missing skills displayed clearly: 'You're missing: React.js, TypeScript. Consider adding these to your profile.' Upskilling suggestions shown.", "Medium", "Functional"),
]));
children.push(p(""));

// ─── 5. REGRESSION CHECKLIST ──────────────────────────────────────────────
children.push(sectionHeading("5. Regression Test Checklist (Pre-Release)"));
children.push(p([bold("Purpose: ", 20), run("Run this checklist before every production release to verify no regressions introduced by new changes.", 20)]));
children.push(p(""));

const regItems = [
    "Student registration and OTP verification",
    "Google/Social OAuth login flow",
    "Company registration and admin approval",
    "Job/Internship posting creation and validation",
    "Razorpay payment – successful and failed scenarios",
    "Application credit deduction on apply",
    "One-click apply and quick apply",
    "Company shortlisting → student notification → messaging unlock",
    "Application status timeline progression",
    "Admin login and RBAC enforcement",
    "File upload (resume PDF, portfolio, documents)",
    "In-app messaging (post-shortlist only)",
    "Push notifications on status change",
    "Search and filter functionality",
    "Profile privacy – contact info masking",
    "ATS export to Excel/CSV",
    "HTTPS enforcement on all portals",
    "Mobile app launch time < 3 seconds on 4G",
];
const regRows = regItems.map((item, i) => new TableRow({
    children: [
        new TableCell({ borders: borders(COLOR.border), width: { size: 600, type: WidthType.DXA }, shading: { fill: i % 2 ? COLOR.rowAlt : COLOR.white, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: String(i + 1).padStart(2, '0'), font: "Arial", size: 18 })])] }),
        new TableCell({ borders: borders(COLOR.border), width: { size: 6560, type: WidthType.DXA }, shading: { fill: i % 2 ? COLOR.rowAlt : COLOR.white, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: item, font: "Arial", size: 18 })])] }),
        new TableCell({ borders: borders(COLOR.border), width: { size: 1800, type: WidthType.DXA }, shading: { fill: i % 2 ? COLOR.rowAlt : COLOR.white, type: ShadingType.CLEAR }, margins: cellMargins, children: [p([new TextRun({ text: "☐  Pass  ☐  Fail", font: "Arial", size: 18, color: "555555" })])] }),
    ]
}));

children.push(new Table({
    width: { size: TOTAL_W, type: WidthType.DXA },
    columnWidths: [600, 6560, 1800],
    rows: [
        new TableRow({ tableHeader: true, children: ["#", "Regression Check Item", "Result"].map(h => new TableCell({ borders: borders(COLOR.primary), shading: { fill: COLOR.headerBg, type: ShadingType.CLEAR }, margins: cellMargins, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [bold(h, 18, COLOR.white)] })] })) }),
        ...regRows
    ]
}));
children.push(p(""));

// ─── 6. BUG REPORT TEMPLATE ───────────────────────────────────────────────
children.push(sectionHeading("6. Bug Report Template"));
children.push(infoTable([
    ["Bug ID", "BUG-[MODULE]-[NNN]  (e.g., BUG-AUTH-001)"],
    ["Title", "Short, descriptive summary of the defect"],
    ["Module", "Authentication / Profile / Payment / Search / ATS / Admin / Mobile App / etc."],
    ["Severity", "Critical / High / Medium / Low"],
    ["Priority", "P1 / P2 / P3 / P4"],
    ["Environment", "QA / UAT / Production  |  OS/Browser/Device version"],
    ["Reported By", "QA Engineer name"],
    ["Date", "DD/MM/YYYY"],
    ["Steps to Reproduce", "1. [Step 1]\n2. [Step 2]\n3. [Step 3]"],
    ["Expected Result", "What should happen according to requirements"],
    ["Actual Result", "What actually happened"],
    ["Screenshots/Video", "Attach evidence (mandatory for UI bugs)"],
    ["Test Case Ref", "TC-XXX (linked test case)"],
    ["Assignee", "Developer assigned for fix"],
    ["Fix Version", "Sprint/release version"],
    ["Status", "Open → In Progress → Fixed → Verified → Closed"],
]));
children.push(p(""));

// ─── 7. SUMMARY ───────────────────────────────────────────────────────────
children.push(sectionHeading("7. Test Summary & Coverage"));
children.push(infoTable([
    ["Total Test Cases", "140 (across 15 modules)"],
    ["Critical TC Count", "TC-001, 007, 008, 010, 012, 026, 028, 032, 033, 051-055, 059, 061, 063, 068, 084, 085, 089, 094, 098, 111-114, 117, 118, 119 (25+)"],
    ["High TC Count", "~65 test cases"],
    ["Medium TC Count", "~35 test cases"],
    ["Low TC Count", "~10 test cases"],
    ["Test Types Covered", "Functional, UI/UX, Security, Performance, Integration, Compliance, Payment, Accessibility, Localization"],
    ["Platforms Covered", "iOS 14+ · Android 10+ · Chrome · Firefox · Safari · Edge"],
    ["Automation Candidates", "TC-001 to TC-015 (Auth), TC-051-060 (Payments), TC-111-120 (Security), TC-042-050 (Search), Regression Checklist items"],
    ["Manual Testing", "All UI/UX cases (TC-127-135), Edge cases, AI matching evaluation, Admin workflows"],
    ["Recommended Tools", "Postman/Newman (API) · k6 or JMeter (Performance) · Playwright/Cypress (E2E Web) · Appium/Detox (Mobile) · OWASP ZAP (Security)"],
]));
children.push(p(""));
children.push(p([run("Document prepared following industry-standard QA practices. All test cases are traceable to requirements defined in the Project Overview document. Update this document with actual results, links to bug reports, and sign-off signatures before UAT handoff.", 18, "555555", true)]));

// ═══════════════════════════════════════════════════════════════════════════
//  BUILD DOCUMENT
// ═══════════════════════════════════════════════════════════════════════════
const doc = new Document({
    numbering: { config: [] },
    styles: {
        default: {
            document: { run: { font: "Arial", size: 20, color: COLOR.textDark } }
        },
        paragraphStyles: [
            {
                id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
                run: { size: 36, bold: true, font: "Arial", color: COLOR.primary },
                paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 }
            },
            {
                id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
                run: { size: 28, bold: true, font: "Arial", color: COLOR.accent },
                paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 }
            },
        ]
    },
    sections: [{
        properties: {
            page: {
                size: { width: 15840, height: 12240 },  // Landscape: A4 rotated
                margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }
            }
        },
        headers: {
            default: new Header({
                children: [new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: COLOR.primary, space: 4 } },
                    spacing: { after: 80 },
                    children: [
                        new TextRun({ text: "Internship & Job Portal – Test Case Document  ", font: "Arial", size: 16, color: "888888" }),
                        new TextRun({ text: "v1.0", font: "Arial", size: 16, bold: true, color: COLOR.primary })
                    ]
                })]
            })
        },
        footers: {
            default: new Footer({
                children: [new Paragraph({
                    alignment: AlignmentType.CENTER,
                    border: { top: { style: BorderStyle.SINGLE, size: 4, color: COLOR.primary, space: 4 } },
                    spacing: { before: 80 },
                    children: [
                        new TextRun({ text: "QA Engineering Team  |  Confidential  |  Page ", font: "Arial", size: 16, color: "888888" }),
                        PageNumber.CURRENT,
                    ]
                })]
            })
        },
        children
    }]
});

Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync('./Practice_Session/InternshipPortal_TestCases_v1.0.docx', buffer);
    console.log('SUCCESS: Document written');
}).catch(err => {
    console.error('ERROR:', err);
    process.exit(1);
});