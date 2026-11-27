// server.js (final) - Local summarizer + PPTX/DOCX extraction + password-confirmed download/delete
require("dotenv").config();
const express = require("express");
const multer = require("multer");
const cors = require("cors");
const fs = require("fs");
const path = require("path");
const bcrypt = require("bcrypt");
const jwt = require("jsonwebtoken");
const pdfParse = require("pdf-parse"); // use pdf-parse@1.1.1 for CommonJS
const fetch = require("node-fetch");
const { v2: cloudinary } = require("cloudinary");
const JSZip = require("jszip");
const { parseStringPromise } = require("xml2js");

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static("public"));

const PORT = process.env.PORT || 5000;

// Cloudinary config
cloudinary.config({
  cloud_name: process.env.CLOUDINARY_CLOUD_NAME || "",
  api_key: process.env.CLOUDINARY_API_KEY || "",
  api_secret: process.env.CLOUDINARY_API_SECRET || "",
});

// multer memory storage
const upload = multer({ storage: multer.memoryStorage() });

// DB files
const FILE_DB = "./file_db.json";
const USERS_DB = "./users.json";
if (!fs.existsSync(FILE_DB)) fs.writeFileSync(FILE_DB, "[]");
if (!fs.existsSync(USERS_DB)) fs.writeFileSync(USERS_DB, "[]");

const readJSON = (p) => JSON.parse(fs.readFileSync(p, "utf8"));
const writeJSON = (p, d) => fs.writeFileSync(p, JSON.stringify(d, null, 2));

// ------------------------- Auth middleware -------------------------
function auth(req, res, next) {
  try {
    const token = req.headers.authorization?.split(" ")[1];
    if (!token) return res.status(401).json({ error: "Unauthorized" });
    req.user = jwt.verify(token, process.env.JWT_SECRET);
    next();
  } catch (e) {
    return res.status(401).json({ error: "Invalid token" });
  }
}

// ------------------------- Password verify helper -------------------------

 async function verifyPassword(email, plainPassword) {
  try {
    const users = readJSON(USERS_DB);
    const user = users.find((u) => u.email === email);
    if (!user) return false;
    return await bcrypt.compare(plainPassword, user.password);
  } catch {
    return false;
  }
}

// ------------------------- Category by extension -------------------------
function getCategory(ext) {
  ext = (ext || "").toLowerCase();
  if ([".jpg", ".jpeg", ".png", ".gif", ".bmp"].includes(ext)) return "Image";
  if ([".pdf", ".doc", ".docx", ".txt"].includes(ext)) return "Document";
  if ([".ppt", ".pptx"].includes(ext)) return "Presentation";
  if ([".mp4", ".mov", ".avi"].includes(ext)) return "Video";
  return "Other";
}

// ------------------------- PPTX / DOCX Extractors -------------------------
async function extractPptxText(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer);
    // slide XMLs
    const slideFiles = Object.keys(zip.files).filter((f) =>
      f.match(/^ppt\/slides\/slide[0-9]+\.xml$/)
    );
    let text = "";
    for (const fname of slideFiles) {
      const xmlStr = await zip.files[fname].async("string");
      const xml = await parseStringPromise(xmlStr);
      // gather all a:t text nodes
      const paragraphs = [];
      (function walk(node) {
        if (!node || typeof node !== "object") return;
        for (const key of Object.keys(node)) {
          if (key === "a:t") {
            const vals = node[key];
            for (const v of vals) if (typeof v === "string") paragraphs.push(v);
          } else {
            const child = node[key];
            if (Array.isArray(child)) child.forEach(walk);
            else walk(child);
          }
        }
      })(xml);
      text += paragraphs.join(" ") + "\n";
    }
    return text.trim();
  } catch (e) {
    console.warn("extractPptxText error:", e.message || e);
    return "";
  }
}

async function extractDocxText(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer);
    if (!zip.files["word/document.xml"]) return "";
    const xmlStr = await zip.files["word/document.xml"].async("string");
    const xml = await parseStringPromise(xmlStr);
    const paragraphs = [];
    (function walk(node) {
      if (!node || typeof node !== "object") return;
      for (const k of Object.keys(node)) {
        if (k === "w:t") {
          const vals = node[k];
          for (const v of vals) if (typeof v === "string") paragraphs.push(v);
        } else {
          const child = node[k];
          if (Array.isArray(child)) child.forEach(walk);
          else walk(child);
        }
      }
    })(xml);
    return paragraphs.join(" ").trim();
  } catch (e) {
    console.warn("extractDocxText error:", e.message || e);
    return "";
  }
}

const fetch = require("node-fetch");

/* ------------------------ Hugging Face Summarization ------------------------ */
async function hfSummarize(text) {
  const res = await fetch("https://api-inference.huggingface.co/models/facebook/bart-large-cnn", {
    method: "POST",
    headers: {
      "Authorization": `Bearer ${process.env.HUGGINGFACE_API_KEY}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ inputs: text })
  });
  const data = await res.json();
  return data[0]?.summary_text || "No summary generated";
}

/* ------------------------ Hugging Face Keyword/Tag Extraction ------------------------ */
async function hfKeywords(text, maxTags = 8) {
  const words = text.split(/\s+/).filter(w => w.length > 4);
  const candidates = [...new Set(words)].slice(0, 50); // unique top 50 words

  if (!candidates.length) return [];

  const res = await fetch("https://api-inference.huggingface.co/models/facebook/bart-large-mnli", {
    method: "POST",
    headers: {
      "Authorization": `Bearer ${process.env.HUGGINGFACE_API_KEY}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ inputs: text, candidate_labels: candidates })
  });

  const data = await res.json();
  return data?.labels?.slice(0, maxTags) || [];
}

/* ------------------------ Hugging Face Categorization ------------------------ */
async function hfCategorize(text) {
  const categories = ["Technical", "Business", "General"];
  const res = await fetch("https://api-inference.huggingface.co/models/facebook/bart-large-mnli", {
    method: "POST",
    headers: {
      "Authorization": `Bearer ${process.env.HUGGINGFACE_API_KEY}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ inputs: text, candidate_labels: categories })
  });

  const data = await res.json();
  return data?.labels?.[0] || "General";
}

/* ------------------------ Full AI Analysis ------------------------ */
async function analyzeText(text, fileName, category) {
  const content = (text || "").replace(/\s+/g, " ").trim();

  // If no readable text, use filename context
  if (!content) {
    const base = (fileName || "file").replace(/\.[^/.]+$/, "");
    const tags = base.split(/[\s\-_\.]+/).filter(p => p.length > 2).slice(0, 8);
    const summary = `This document appears to be scanned or contains no selectable text. Based on the file name, it likely relates to "${base}".`;

    return {
      summary,
      tags,
      keywords: tags.slice(0, 6),
      excerpt: "",
      metadata: { language: "unknown", domain: "Document", category: category || "Scanned/No-text" }
    };
  }

  // Use Hugging Face AI for summarization, tags, and categorization
  const [summary, tags, categoryAI] = await Promise.all([
    hfSummarize(content),
    hfKeywords(content),
    hfCategorize(content)
  ]);

  // Extract excerpt (first 150 words)
  const excerpt = content.split(/\s+/).slice(0, 150).join(" ");

  return {
    summary,
    tags,
    keywords: tags.slice(0, 6),
    excerpt,
    metadata: { language: "English", domain: categoryAI, category: category || "Document" }
  };
}

// ------------------------- REGISTER / LOGIN -------------------------
app.post("/api/register", async (req, res) => {
  try {
    const { email, password } = req.body;
    if (!email || !password) return res.status(400).json({ error: "Email & password required" });
    const users = readJSON(USERS_DB);
    if (users.find((u) => u.email === email)) return res.status(400).json({ error: "User already exists" });
    const hashed = await bcrypt.hash(password, 10);
    users.push({ email, password: hashed });
    writeJSON(USERS_DB, users);
    res.json({ success: true });
  } catch (e) {
    console.error("REGISTER ERROR:", e);
    res.status(500).json({ error: "Server error" });
  }
});

app.post("/api/login", async (req, res) => {
  try {
    const { email, password } = req.body;
    const users = readJSON(USERS_DB);
    const user = users.find((u) => u.email === email);
    if (!user) return res.status(400).json({ error: "User not found" });
    const match = await bcrypt.compare(password, user.password);
    if (!match) return res.status(400).json({ error: "Incorrect password" });
    const token = jwt.sign({ email }, process.env.JWT_SECRET, { expiresIn: "7d" });
    res.json({ success: true, token });
  } catch (e) {
    console.error("LOGIN ERROR:", e);
    res.status(500).json({ error: "Server error" });
  }
});

// ------------------------- UPLOAD -------------------------
app.post("/api/upload", auth, upload.single("file"), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No file uploaded" });
    const ext = path.extname(req.file.originalname).toLowerCase();
    const category = getCategory(ext);

    // extract text based on type
    let extractedText = "";
    if (ext === ".pdf") {
      try {
        const data = await pdfParse(req.file.buffer);
        extractedText = data && data.text ? data.text : "";
      } catch (e) {
        console.warn("pdf-parse failed:", e.message || e);
        extractedText = "";
      }
    } else if (ext === ".txt") {
      extractedText = req.file.buffer.toString("utf8");
    } else if (ext === ".pptx") {
      extractedText = await extractPptxText(req.file.buffer);
    } else if (ext === ".docx") {
      extractedText = await extractDocxText(req.file.buffer);
    } else {
      extractedText = ""; // images, other binary types
    }

    // prepare AI/local analysis input: if extractedText empty, give filename context so analyzeText can use it
    const analysisInput = extractedText.trim().length > 0
      ? extractedText
      : `Filename: ${req.file.originalname}\nCategory: ${category}\nSize: ${req.file.size} bytes.\nNo selectable text available. Provide best-possible summary and tags based on filename and context.`;

    const analysis = await analyzeText(analysisInput, req.file.originalname, category);

    // upload to Cloudinary (raw). use public_id and append ext for reliable downloads.
    const fileId = Date.now().toString();
    const uploadResult = await new Promise((resolve, reject) => {
      cloudinary.uploader.upload_stream({ resource_type: "raw", public_id: fileId }, (err, result) => {
        if (err) reject(err);
        else resolve(result);
      }).end(req.file.buffer);
    });

    const publicIdWithExt = uploadResult.public_id + (ext || "");

    const meta = {
      id: fileId,
      owner: req.user.email,
      originalName: req.file.originalname,
      size: req.file.size,
      mimeType: req.file.mimetype,
      cloudUrl: uploadResult.secure_url,
      cloudPublicId: publicIdWithExt,
      category,
      summary: analysis.summary,
      tags: Array.isArray(analysis.tags) ? analysis.tags.join(", ") : analysis.tags,
      keywords: Array.isArray(analysis.keywords) ? analysis.keywords.join(", ") : analysis.keywords,
      excerpt: analysis.excerpt,
      metadata: analysis.metadata,
      uploadedAt: new Date().toISOString(),
    };

    const all = readJSON(FILE_DB);
    all.push(meta);
    writeJSON(FILE_DB, all);

    res.json({ success: true, file: meta });
  } catch (e) {
    console.error("UPLOAD ERROR:", e);
    res.status(500).json({ error: "Upload failed" });
  }
});

// ------------------------- LIST FILES -------------------------
app.get("/api/files", auth, (req, res) => {
  try {
    const all = readJSON(FILE_DB);
    res.json(all.filter((f) => f.owner === req.user.email));
  } catch (e) {
    console.error("FILES ERROR:", e);
    res.status(500).json({ error: "Server error" });
  }
});

// ------------------------- DOWNLOAD (password confirm) -------------------------
app.post("/api/download/:id", auth, async (req, res) => {
  try {
    const password = req.body.password || req.headers["x-password"];
    if (!password) return res.status(400).json({ error: "Password required" });

    const ok = await verifyPassword(req.user.email, password);
    if (!ok) return res.status(401).json({ error: "Incorrect password" });

    const all = readJSON(FILE_DB);
    const file = all.find(f => f.id === req.params.id && f.owner === req.user.email);
    if (!file) return res.status(404).json({ error: "File not found" });

    // Cloudinary direct download URL
    const url = cloudinary.url(file.cloudPublicId, {
      resource_type: "raw",
      secure: true,
      flags: "attachment"
    });

    res.json({ success: true, url });
  } catch (e) {
    console.error("DOWNLOAD ERROR:", e);
    res.status(500).json({ error: "Download failed" });
  }
});


// ------------------------- DELETE (password confirm) -------------------------
app.post("/api/delete/:id", auth, async (req, res) => {
  try {
    const password = req.body.password || req.headers["x-password"];
    if (!password) return res.status(400).json({ error: "Password required" });

    const ok = await verifyPassword(req.user.email, password);
    if (!ok) return res.status(401).json({ error: "Incorrect password" });

    const all = readJSON(FILE_DB);
    const file = all.find(f => f.id === req.params.id && f.owner === req.user.email);
    if (!file) return res.status(404).json({ error: "File not found" });

    // Try raw delete
    try {
      await cloudinary.uploader.destroy(file.cloudPublicId, { resource_type: "raw" });
    } catch {
      await cloudinary.uploader.destroy(file.cloudPublicId, { resource_type: "image" });
    }

    const updated = all.filter(f => f.id !== req.params.id);
    writeJSON(FILE_DB, updated);

    res.json({ success: true, message: "File deleted" });
  } catch (e) {
    console.error("DELETE ERROR:", e);
    res.status(500).json({ error: "Delete failed" });
  }
});

// ------------------------- TEST -------------------------
app.get("/test", (req, res) => res.json({ message: "Server working" }));

// ------------------------- START -------------------------
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
