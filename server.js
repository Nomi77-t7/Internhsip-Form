/**
 * Flycon AI — Internship Application Server
 * --------------------------------------------------
 * - Serves the public application form
 * - Accepts submissions (with resume upload) -> saves to data/submissions.json
 *   AND keeps data/submissions.xlsx in sync (one row per applicant)
 * - Admin area (/admin) is protected by a username/password login (session based)
 *   Admin can view all responses, download resumes, and download the master Excel file
 *
 * Run with:  npm install   then   npm start
 * Opens on:  http://localhost:3000
 */

const express = require("express");
const session = require("express-session");
const multer = require("multer");
const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");

const app = express();
const PORT = process.env.PORT || 3000;

// ---------- Paths ----------
const DATA_DIR = path.join(__dirname, "data");
const UPLOADS_DIR = path.join(__dirname, "uploads");
const JSON_PATH = path.join(DATA_DIR, "submissions.json");
const XLSX_PATH = path.join(DATA_DIR, "submissions.xlsx");

[DATA_DIR, UPLOADS_DIR].forEach((dir) => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});
if (!fs.existsSync(JSON_PATH)) fs.writeFileSync(JSON_PATH, "[]", "utf-8");

// ---------- Admin credentials ----------
// Change these any time — they are the only login for /admin
const ADMIN_USERNAME = "Nomi";
const ADMIN_PASSWORD = "nomi123";

// ---------- Domains accepted by the form ----------
const VALID_DOMAINS = [
  "UI/UX Designing",
  "Frontend Development",
  "Backend Development",
  "Artificial Intelligence",
  "Machine Learning",
];

// ---------- Middleware ----------
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(
  session({
    secret: "flycon-ai-internship-secret-key",
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 * 4 }, // 4 hours
  })
);

// IMPORTANT: the protected dashboard route must be registered BEFORE
// express.static, otherwise static middleware would serve the HTML file
// directly from disk and skip the admin auth check entirely.
function requireAdminPage(req, res, next) {
  if (req.session && req.session.isAdmin) return next();
  return res.redirect("/admin/login.html");
}
app.get("/admin/dashboard.html", requireAdminPage, (req, res) => {
  res.sendFile(path.join(__dirname, "public", "admin", "dashboard.html"));
});

// Public static assets (the form itself)
app.use(express.static(path.join(__dirname, "public")));

// ---------- File upload (resume) config ----------
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOADS_DIR),
  filename: (req, file, cb) => {
    const safeName = file.originalname.replace(/[^a-zA-Z0-9.\-_]/g, "_");
    cb(null, `${Date.now()}_${safeName}`);
  },
});
const upload = multer({
  storage,
  limits: { fileSize: 5 * 1024 * 1024 }, // 5MB
  fileFilter: (req, file, cb) => {
    const allowed = [".pdf", ".doc", ".docx"];
    const ext = path.extname(file.originalname).toLowerCase();
    if (allowed.includes(ext)) cb(null, true);
    else cb(new Error("Only PDF, DOC, or DOCX resumes are allowed."));
  },
});

// ---------- Helpers ----------
function readSubmissions() {
  try {
    const raw = fs.readFileSync(JSON_PATH, "utf-8");
    return JSON.parse(raw || "[]");
  } catch (e) {
    return [];
  }
}

function writeSubmissions(list) {
  fs.writeFileSync(JSON_PATH, JSON.stringify(list, null, 2), "utf-8");
}

function syncExcel(list) {
  const rows = list.map((s) => ({
    "Application ID": s.id,
    "First Name": s.firstName,
    "Last Name": s.lastName,
    "Email": s.email,
    "Phone": s.phone || "",
    "Domain": s.domain,
    "University / Institution": s.university || "",
    "LinkedIn Profile": s.linkedin || "",
    "Portfolio / GitHub": s.portfolio || "",
    "Message": s.message || "",
    "Resume File": s.resumeFile || "",
    "Submitted At": s.submittedAt,
  }));

  const worksheet = XLSX.utils.json_to_sheet(rows);
  // Reasonable column widths
  worksheet["!cols"] = [
    { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 26 }, { wch: 14 },
    { wch: 22 }, { wch: 26 }, { wch: 30 }, { wch: 30 }, { wch: 36 },
    { wch: 28 }, { wch: 20 },
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Submissions");
  XLSX.writeFile(workbook, XLSX_PATH);
}

function requireAdmin(req, res, next) {
  if (req.session && req.session.isAdmin) return next();
  if (req.path.startsWith("/api/")) {
    return res.status(401).json({ error: "Not authenticated." });
  }
  return res.redirect("/admin/login.html");
}

// ================= PUBLIC FORM SUBMISSION =================

app.post("/api/submit", upload.single("resume"), (req, res) => {
  try {
    const {
      firstName,
      lastName,
      email,
      phone,
      domain,
      university,
      linkedin,
      portfolio,
      message,
    } = req.body;

    if (!firstName || !lastName || !email || !domain) {
      return res.status(400).json({ error: "Please fill in all required fields." });
    }
    if (!VALID_DOMAINS.includes(domain)) {
      return res.status(400).json({ error: "Please select a valid internship domain." });
    }
    if (!req.file) {
      return res.status(400).json({ error: "Resume upload is required." });
    }

    const list = readSubmissions();
    const newEntry = {
      id: `FAI-${Date.now()}`,
      firstName: firstName.trim(),
      lastName: lastName.trim(),
      email: email.trim(),
      phone: (phone || "").trim(),
      domain,
      university: (university || "").trim(),
      linkedin: (linkedin || "").trim(),
      portfolio: (portfolio || "").trim(),
      message: (message || "").trim(),
      resumeFile: req.file.filename,
      resumeOriginalName: req.file.originalname,
      submittedAt: new Date().toLocaleString("en-GB", { timeZone: "Asia/Karachi" }),
    };

    list.push(newEntry);
    writeSubmissions(list);
    syncExcel(list);

    return res.json({ success: true, message: "Application submitted successfully." });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: err.message || "Something went wrong. Please try again." });
  }
});

// ================= ADMIN AUTH =================

app.post("/admin/login", (req, res) => {
  const { username, password } = req.body;
  if (username === ADMIN_USERNAME && password === ADMIN_PASSWORD) {
    req.session.isAdmin = true;
    return res.json({ success: true });
  }
  return res.status(401).json({ error: "Invalid username or password." });
});

app.post("/admin/logout", (req, res) => {
  req.session.destroy(() => res.json({ success: true }));
});

app.get("/admin/check", (req, res) => {
  res.json({ isAdmin: !!(req.session && req.session.isAdmin) });
});

// ================= ADMIN PROTECTED ROUTES =================

app.get("/api/submissions", requireAdmin, (req, res) => {
  res.json(readSubmissions());
});

app.get("/admin/download-excel", requireAdmin, (req, res) => {
  if (!fs.existsSync(XLSX_PATH)) {
    syncExcel(readSubmissions());
  }
  res.download(XLSX_PATH, "Flycon_AI_Internship_Applications.xlsx");
});

app.get("/admin/resume/:filename", requireAdmin, (req, res) => {
  const filePath = path.join(UPLOADS_DIR, req.params.filename);
  if (!fs.existsSync(filePath)) {
    return res.status(404).send("File not found.");
  }
  res.download(filePath);
});

app.delete("/api/submissions/:id", requireAdmin, (req, res) => {
  const list = readSubmissions();
  const target = list.find((s) => s.id === req.params.id);
  const updated = list.filter((s) => s.id !== req.params.id);
  if (target && target.resumeFile) {
    const filePath = path.join(UPLOADS_DIR, target.resumeFile);
    if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
  }
  writeSubmissions(updated);
  syncExcel(updated);
  res.json({ success: true });
});

app.get("/admin", (req, res) => {
  if (req.session && req.session.isAdmin) {
    return res.redirect("/admin/dashboard.html");
  }
  return res.redirect("/admin/login.html");
});

// ---------- Multer error handler ----------
app.use((err, req, res, next) => {
  if (err instanceof multer.MulterError || err) {
    return res.status(400).json({ error: err.message });
  }
  next();
});

app.listen(PORT, () => {
  console.log(`\n  Flycon AI Internship Form is running!`);
  console.log(`  ➜  Form:        http://localhost:${PORT}`);
  console.log(`  ➜  Admin Login: http://localhost:${PORT}/admin\n`);
});
