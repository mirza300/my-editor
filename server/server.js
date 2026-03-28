'use strict';

const express        = require('express');
const cors           = require('cors');
const multer         = require('multer');
const path           = require('path');
const fs             = require('fs');
const Database       = require('better-sqlite3');
const { v4: uuidv4 } = require('uuid');
const swaggerJsdoc   = require('swagger-jsdoc');
const swaggerUi      = require('swagger-ui-express');
const mammoth        = require('mammoth');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  AlignmentType, LevelFormat, PageBreak,
} = require('docx');

// ─── Paths & constants ────────────────────────────────────────────────────────
const PORT        = 3001;
const DATA_DIR    = path.join(__dirname, 'data');
const UPLOADS_DIR = path.join(__dirname, 'uploads');
const DB_PATH     = path.join(DATA_DIR, 'edms.db');

[DATA_DIR, UPLOADS_DIR].forEach(d => fs.mkdirSync(d, { recursive: true }));

// ─── Database setup ──────────────────────────────────────────────────────────
const db = new Database(DB_PATH);
db.pragma('journal_mode = WAL');
db.pragma('foreign_keys = ON');

db.exec(`
  CREATE TABLE IF NOT EXISTS documents (
    id           TEXT    PRIMARY KEY,
    title        TEXT    NOT NULL,
    content_html TEXT    NOT NULL DEFAULT '',
    file_path    TEXT,
    mime_type    TEXT,
    file_size    INTEGER,
    created_at   TEXT    NOT NULL,
    updated_at   TEXT    NOT NULL,
    tags         TEXT    NOT NULL DEFAULT '[]',
    metadata     TEXT    NOT NULL DEFAULT '{}'
  );
`);

// ─── Prepared statements ─────────────────────────────────────────────────────
const stmts = {
  list:       db.prepare('SELECT id,title,file_size,mime_type,tags,created_at,updated_at FROM documents ORDER BY updated_at DESC'),
  getById:    db.prepare('SELECT * FROM documents WHERE id = ?'),
  insert:     db.prepare('INSERT INTO documents (id,title,content_html,file_path,mime_type,file_size,created_at,updated_at,tags,metadata) VALUES (@id,@title,@content_html,@file_path,@mime_type,@file_size,@created_at,@updated_at,@tags,@metadata)'),
  update:     db.prepare('UPDATE documents SET title=@title,content_html=@content_html,tags=@tags,metadata=@metadata,updated_at=@updated_at WHERE id=@id'),
  delete:     db.prepare('DELETE FROM documents WHERE id = ?'),
  updateFile: db.prepare('UPDATE documents SET file_path=@file_path,mime_type=@mime_type,file_size=@file_size,updated_at=@updated_at WHERE id=@id'),
};

// ─── Multer (file uploads) ────────────────────────────────────────────────────
const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, UPLOADS_DIR),
  filename:    (_req, file,  cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    cb(null, uuidv4() + ext);
  },
});
const upload = multer({
  storage,
  limits:    { fileSize: 50 * 1024 * 1024 },  // 50 MB
  fileFilter: (_req, file, cb) => {
    const allowed = ['.docx', '.doc', '.txt', '.pdf', '.html'];
    const ext = path.extname(file.originalname).toLowerCase();
    cb(null, allowed.includes(ext));
  },
});

// ─── Express app ─────────────────────────────────────────────────────────────
const app = express();
app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use('/uploads', express.static(UPLOADS_DIR));

// ─── Swagger / OpenAPI ────────────────────────────────────────────────────────
const swaggerOptions = {
  definition: {
    openapi: '3.0.0',
    info: {
      title:       'EDMS Document API',
      version:     '1.0.0',
      description: 'REST API for the Electronic Document Management System (EDMS). Provides CRUD operations for documents, file upload, and export in multiple formats.',
      contact: { name: 'EDMS Support' },
    },
    servers: [{ url: `http://localhost:${PORT}`, description: 'Local development server' }],
    tags: [
      { name: 'Documents', description: 'Document CRUD operations' },
      { name: 'Files',     description: 'File upload and download' },
      { name: 'Export',    description: 'Document export to various formats' },
    ],
    components: {
      schemas: {
        Document: {
          type: 'object',
          properties: {
            id:           { type: 'string', example: 'a1b2c3d4-...' },
            title:        { type: 'string', example: 'My Document' },
            content_html: { type: 'string', example: '<p>Hello world</p>' },
            file_path:    { type: 'string', nullable: true },
            mime_type:    { type: 'string', nullable: true },
            file_size:    { type: 'integer', nullable: true },
            created_at:   { type: 'string', format: 'date-time' },
            updated_at:   { type: 'string', format: 'date-time' },
            tags:         { type: 'string', description: 'JSON array of tag strings', example: '["draft","2024"]' },
            metadata:     { type: 'string', description: 'JSON object of extra metadata', example: '{"author":"Alice"}' },
          },
        },
        DocumentSummary: {
          type: 'object',
          properties: {
            id:         { type: 'string' },
            title:      { type: 'string' },
            file_size:  { type: 'integer', nullable: true },
            mime_type:  { type: 'string', nullable: true },
            tags:       { type: 'string' },
            created_at: { type: 'string', format: 'date-time' },
            updated_at: { type: 'string', format: 'date-time' },
          },
        },
        SuccessResponse: {
          type: 'object',
          properties: {
            success: { type: 'boolean', example: true },
            data:    { },
            error:   { type: 'string', nullable: true, example: null },
          },
        },
        ErrorResponse: {
          type: 'object',
          properties: {
            success: { type: 'boolean', example: false },
            data:    { nullable: true, example: null },
            error:   { type: 'string', example: 'Document not found' },
          },
        },
      },
    },
  },
  apis: [__filename],
};

const swaggerSpec = swaggerJsdoc(swaggerOptions);
app.use('/api/docs', swaggerUi.serve, swaggerUi.setup(swaggerSpec, {
  customSiteTitle: 'EDMS API Docs',
  customCss: '.swagger-ui .topbar { display: none }',
}));
app.get('/api/docs.json', (_req, res) => res.json(swaggerSpec));

// ─── Helpers ──────────────────────────────────────────────────────────────────
const ok    = (res, data)    => res.json({ success: true,  data,  error: null });
const fail  = (res, msg, code = 400) => res.status(code).json({ success: false, data: null, error: msg });
const now   = ()             => new Date().toISOString();
const parseDoc = (row) => row ? { ...row, tags: JSON.parse(row.tags || '[]'), metadata: JSON.parse(row.metadata || '{}') } : null;

// ─── Routes ───────────────────────────────────────────────────────────────────

/**
 * @openapi
 * /api/documents:
 *   get:
 *     summary: List all documents
 *     tags: [Documents]
 *     description: Returns a summary list of all documents, ordered by most-recently updated first.
 *     responses:
 *       200:
 *         description: Successful response
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       type: array
 *                       items:
 *                         $ref: '#/components/schemas/DocumentSummary'
 */
app.get('/api/documents', (_req, res) => {
  try {
    const rows = stmts.list.all().map(r => ({
      ...r,
      tags: JSON.parse(r.tags || '[]'),
    }));
    ok(res, rows);
  } catch (e) {
    fail(res, e.message, 500);
  }
});

/**
 * @openapi
 * /api/documents:
 *   post:
 *     summary: Create a new document
 *     tags: [Documents]
 *     description: Creates a new document record with optional HTML content and metadata.
 *     requestBody:
 *       required: true
 *       content:
 *         application/json:
 *           schema:
 *             type: object
 *             required: [title]
 *             properties:
 *               title:        { type: string, example: "Meeting Notes" }
 *               content_html: { type: string, example: "<p>Notes here</p>" }
 *               tags:         { type: array, items: { type: string }, example: ["meeting","2024"] }
 *               metadata:     { type: object, example: { author: "Bob" } }
 *     responses:
 *       201:
 *         description: Document created
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       $ref: '#/components/schemas/Document'
 *       400:
 *         description: Missing required fields
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 */
app.post('/api/documents', (req, res) => {
  const { title, content_html = '', tags = [], metadata = {} } = req.body;
  if (!title || typeof title !== 'string' || !title.trim()) {
    return fail(res, 'title is required');
  }
  try {
    const row = {
      id:           uuidv4(),
      title:        title.trim(),
      content_html,
      file_path:    null,
      mime_type:    null,
      file_size:    null,
      created_at:   now(),
      updated_at:   now(),
      tags:         JSON.stringify(tags),
      metadata:     JSON.stringify(metadata),
    };
    stmts.insert.run(row);
    res.status(201).json({ success: true, data: parseDoc(stmts.getById.get(row.id)), error: null });
  } catch (e) {
    fail(res, e.message, 500);
  }
});

/**
 * @openapi
 * /api/documents/{id}:
 *   get:
 *     summary: Get a document by ID
 *     tags: [Documents]
 *     parameters:
 *       - in: path
 *         name: id
 *         required: true
 *         schema: { type: string }
 *         description: Document UUID
 *     responses:
 *       200:
 *         description: Document found
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       $ref: '#/components/schemas/Document'
 *       404:
 *         description: Document not found
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 */
app.get('/api/documents/:id', (req, res) => {
  try {
    const row = stmts.getById.get(req.params.id);
    if (!row) return fail(res, 'Document not found', 404);
    ok(res, parseDoc(row));
  } catch (e) {
    fail(res, e.message, 500);
  }
});

/**
 * @openapi
 * /api/documents/{id}:
 *   put:
 *     summary: Update a document
 *     tags: [Documents]
 *     description: Updates the title, content, tags, and/or metadata of an existing document. File attachments are managed separately via the upload endpoint.
 *     parameters:
 *       - in: path
 *         name: id
 *         required: true
 *         schema: { type: string }
 *         description: Document UUID
 *     requestBody:
 *       required: true
 *       content:
 *         application/json:
 *           schema:
 *             type: object
 *             properties:
 *               title:        { type: string }
 *               content_html: { type: string }
 *               tags:         { type: array, items: { type: string } }
 *               metadata:     { type: object }
 *     responses:
 *       200:
 *         description: Document updated
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       $ref: '#/components/schemas/Document'
 *       404:
 *         description: Document not found
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 */
app.put('/api/documents/:id', (req, res) => {
  try {
    const existing = stmts.getById.get(req.params.id);
    if (!existing) return fail(res, 'Document not found', 404);

    const existingParsed = parseDoc(existing);
    const { title = existingParsed.title, content_html = existingParsed.content_html, tags = existingParsed.tags, metadata = existingParsed.metadata } = req.body;

    if (!title || typeof title !== 'string' || !title.trim()) {
      return fail(res, 'title must be a non-empty string');
    }

    stmts.update.run({
      id:           req.params.id,
      title:        title.trim(),
      content_html,
      tags:         JSON.stringify(tags),
      metadata:     JSON.stringify(metadata),
      updated_at:   now(),
    });
    ok(res, parseDoc(stmts.getById.get(req.params.id)));
  } catch (e) {
    fail(res, e.message, 500);
  }
});

/**
 * @openapi
 * /api/documents/{id}:
 *   delete:
 *     summary: Delete a document
 *     tags: [Documents]
 *     description: Permanently deletes a document and its associated uploaded file (if any).
 *     parameters:
 *       - in: path
 *         name: id
 *         required: true
 *         schema: { type: string }
 *         description: Document UUID
 *     responses:
 *       200:
 *         description: Document deleted
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       type: object
 *                       properties:
 *                         deleted: { type: boolean, example: true }
 *       404:
 *         description: Document not found
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 */
app.delete('/api/documents/:id', (req, res) => {
  try {
    const row = stmts.getById.get(req.params.id);
    if (!row) return fail(res, 'Document not found', 404);

    // Clean up uploaded file if present
    if (row.file_path && fs.existsSync(row.file_path)) {
      fs.unlinkSync(row.file_path);
    }

    stmts.delete.run(req.params.id);
    ok(res, { deleted: true });
  } catch (e) {
    fail(res, e.message, 500);
  }
});

/**
 * @openapi
 * /api/documents/{id}/upload:
 *   post:
 *     summary: Upload a file to a document
 *     tags: [Files]
 *     description: |
 *       Attaches a file (.docx, .doc, .txt, .pdf, .html) to a document. The file is stored
 *       in /uploads and its HTML content is extracted (for .docx files using mammoth) and
 *       saved to content_html automatically. Max file size: 50 MB.
 *     parameters:
 *       - in: path
 *         name: id
 *         required: true
 *         schema: { type: string }
 *         description: Document UUID
 *     requestBody:
 *       required: true
 *       content:
 *         multipart/form-data:
 *           schema:
 *             type: object
 *             required: [file]
 *             properties:
 *               file:
 *                 type: string
 *                 format: binary
 *                 description: The file to upload (.docx, .doc, .txt, .pdf, .html)
 *     responses:
 *       200:
 *         description: File uploaded and document updated
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       $ref: '#/components/schemas/Document'
 *       400:
 *         description: No file provided or unsupported type
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 *       404:
 *         description: Document not found
 *         content:
 *           application/json:
 *             schema:
 *               $ref: '#/components/schemas/ErrorResponse'
 */
app.post('/api/documents/:id/upload', (req, res) => {
  upload.single('file')(req, res, async (err) => {
    if (err instanceof multer.MulterError) return fail(res, `Upload error: ${err.message}`);
    if (err) return fail(res, `Upload rejected: ${err.message}`);

    try {
      const row = stmts.getById.get(req.params.id);
      if (!row) {
        if (req.file) fs.unlinkSync(req.file.path);
        return fail(res, 'Document not found', 404);
      }
      if (!req.file) return fail(res, 'No file provided');

      // Delete old file if present
      if (row.file_path && fs.existsSync(row.file_path)) {
        fs.unlinkSync(row.file_path);
      }

      // Extract HTML content from .docx files
      let extractedHtml = '';
      const ext = path.extname(req.file.originalname).toLowerCase();
      if (ext === '.docx' || ext === '.doc') {
        const buf = fs.readFileSync(req.file.path);
        const result = await mammoth.convertToHtml({ buffer: buf });
        extractedHtml = result.value || '';
      } else if (ext === '.html' || ext === '.txt') {
        const raw = fs.readFileSync(req.file.path, 'utf8');
        extractedHtml = ext === '.txt' ? `<p>${raw.replace(/\n\n/g, '</p><p>').replace(/\n/g, '<br>')}</p>` : raw;
      }

      // Update file reference and content
      stmts.updateFile.run({
        id:        req.params.id,
        file_path: req.file.path,
        mime_type: req.file.mimetype,
        file_size: req.file.size,
        updated_at: now(),
      });

      if (extractedHtml) {
        db.prepare('UPDATE documents SET content_html=?, updated_at=? WHERE id=?').run(extractedHtml, now(), req.params.id);
      }

      ok(res, parseDoc(stmts.getById.get(req.params.id)));
    } catch (e) {
      fail(res, e.message, 500);
    }
  });
});

/**
 * @openapi
 * /api/documents/{id}/export:
 *   get:
 *     summary: Export a document
 *     tags: [Export]
 *     description: |
 *       Exports the document in the requested format.
 *       - **docx**: Generates a .docx file from the stored HTML content using the docx library.
 *       - **html**: Returns the raw HTML content as `text/html`.
 *       - **pdf**: Returns 501 (not yet implemented — use LibreOffice headless externally).
 *     parameters:
 *       - in: path
 *         name: id
 *         required: true
 *         schema: { type: string }
 *         description: Document UUID
 *       - in: query
 *         name: format
 *         required: true
 *         schema:
 *           type: string
 *           enum: [docx, html, pdf]
 *         description: Export format
 *     responses:
 *       200:
 *         description: Exported file
 *         content:
 *           application/vnd.openxmlformats-officedocument.wordprocessingml.document:
 *             schema: { type: string, format: binary }
 *           text/html:
 *             schema: { type: string }
 *       400:
 *         description: Invalid format
 *         content:
 *           application/json:
 *             schema: { $ref: '#/components/schemas/ErrorResponse' }
 *       404:
 *         description: Document not found
 *         content:
 *           application/json:
 *             schema: { $ref: '#/components/schemas/ErrorResponse' }
 *       501:
 *         description: PDF export not implemented
 *         content:
 *           application/json:
 *             schema: { $ref: '#/components/schemas/ErrorResponse' }
 */
app.get('/api/documents/:id/export', async (req, res) => {
  const format = (req.query.format || '').toLowerCase();
  const VALID = ['docx', 'html', 'pdf'];
  if (!VALID.includes(format)) {
    return fail(res, `format must be one of: ${VALID.join(', ')}`);
  }

  try {
    const row = stmts.getById.get(req.params.id);
    if (!row) return fail(res, 'Document not found', 404);
    const doc = parseDoc(row);

    if (format === 'html') {
      const safeTitle = doc.title.replace(/[^a-z0-9_\-. ]/gi, '_');
      res.setHeader('Content-Type', 'text/html; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${safeTitle}.html"`);
      return res.send(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${doc.title}</title></head><body>${doc.content_html}</body></html>`);
    }

    if (format === 'pdf') {
      return fail(res, 'PDF export is not implemented on this server. Use LibreOffice headless externally: libreoffice --headless --convert-to pdf file.docx', 501);
    }

    // ── DOCX export ──────────────────────────────────────────────────────────
    const htmlDoc = doc.content_html || '<p></p>';
    const children = htmlToDocxParagraphs(htmlDoc);

    const docxDoc = new Document({
      sections: [{
        properties: {
          page: {
            size:   { width: 11906, height: 16838 },   // A4 in DXA
            margin: { top: 1418, bottom: 1418, left: 1418, right: 1418 }, // ~2.5 cm
          },
        },
        children,
      }],
    });

    const buffer = await Packer.toBuffer(docxDoc);
    const safeTitle = doc.title.replace(/[^a-z0-9_\-. ]/gi, '_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${safeTitle}.docx"`);
    res.send(buffer);

  } catch (e) {
    fail(res, e.message, 500);
  }
});

// ─── HTML → docx paragraph converter (server-side) ───────────────────────────
function htmlToDocxParagraphs(html) {
  const { JSDOM } = require('jsdom');
  let dom;
  try { dom = new JSDOM(html); } catch (_) {
    return [new Paragraph({ children: [new TextRun({ text: html.replace(/<[^>]+>/g, '') })] })];
  }

  const body = dom.window.document.body;
  const paras = [];

  const nodeToRuns = (node) => {
    const runs = [];
    if (node.nodeType === 3) {   // text
      const t = node.textContent;
      if (t) runs.push(new TextRun({ text: t }));
      return runs;
    }
    if (node.nodeType !== 1) return runs;
    const tag = node.tagName.toLowerCase();
    if (tag === 'br') { runs.push(new TextRun({ text: '', break: 1 })); return runs; }
    const bold = ['b','strong'].includes(tag);
    const italic = ['i','em'].includes(tag);
    const underline = tag === 'u';
    for (const child of node.childNodes) {
      const childRuns = nodeToRuns(child);
      if (bold || italic || underline) {
        childRuns.forEach(r => {
          if (r instanceof TextRun) {
            if (bold)      r._data.bold      = true;
            if (italic)    r._data.italics   = true;
            if (underline) r._data.underline = {};
          }
        });
      }
      runs.push(...childRuns);
    }
    return runs;
  };

  const processNode = (node) => {
    if (node.nodeType !== 1) return;
    const tag = node.tagName.toLowerCase();
    const headings = { h1: HeadingLevel.HEADING_1, h2: HeadingLevel.HEADING_2, h3: HeadingLevel.HEADING_3, h4: HeadingLevel.HEADING_4 };

    if (headings[tag]) {
      paras.push(new Paragraph({ heading: headings[tag], children: nodeToRuns(node) }));
    } else if (['p','div'].includes(tag) || !['ul','ol','li','table','thead','tbody','tr','td','th'].includes(tag)) {
      const runs = nodeToRuns(node);
      if (runs.length > 0) paras.push(new Paragraph({ children: runs }));
      else {
        for (const child of node.childNodes) processNode(child);
      }
    } else if (tag === 'ul' || tag === 'ol') {
      for (const li of node.querySelectorAll(':scope > li')) {
        paras.push(new Paragraph({
          bullet: { level: 0 },
          children: nodeToRuns(li),
        }));
      }
    }
  };

  for (const child of body.childNodes) processNode(child);
  if (paras.length === 0) paras.push(new Paragraph({ children: [new TextRun('')] }));
  return paras;
}

// ─── Health check ─────────────────────────────────────────────────────────────
/**
 * @openapi
 * /api/health:
 *   get:
 *     summary: API health check
 *     tags: [Documents]
 *     description: Returns server status and current timestamp.
 *     responses:
 *       200:
 *         description: Server is healthy
 *         content:
 *           application/json:
 *             schema:
 *               allOf:
 *                 - $ref: '#/components/schemas/SuccessResponse'
 *                 - type: object
 *                   properties:
 *                     data:
 *                       type: object
 *                       properties:
 *                         status: { type: string, example: ok }
 *                         time:   { type: string, format: date-time }
 */
app.get('/api/health', (_req, res) => ok(res, { status: 'ok', time: now() }));

// ─── Root redirect ────────────────────────────────────────────────────────────
app.get('/', (_req, res) => res.redirect('/api/docs'));

// ─── 404 handler ─────────────────────────────────────────────────────────────
app.use((_req, res) => fail(res, 'Route not found', 404));

// ─── Error handler ────────────────────────────────────────────────────────────
// eslint-disable-next-line no-unused-vars
app.use((err, _req, res, _next) => fail(res, err.message, 500));

// ─── Start ────────────────────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`\n  EDMS API Server running at http://localhost:${PORT}`);
  console.log(`  Swagger docs:            http://localhost:${PORT}/api/docs`);
  console.log(`  Database:                ${DB_PATH}`);
  console.log(`  Uploads directory:       ${UPLOADS_DIR}\n`);
});

module.exports = app;
