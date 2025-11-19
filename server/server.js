// server/server.js
const express = require('express');
const cors = require('cors');
const bodyParser = require('body-parser');
const fs = require('fs');
const path = require('path');
const { Document, Packer, Paragraph } = require('docx');
const { pathToFileURL } = require('url');
const { fetch } = require('undici');
const { spawn } = require('child_process');

const app = express();
const PORT = process.env.PORT || 5000;

app.use(cors());
app.use(bodyParser.json());
app.use(express.static(path.join(__dirname, '..', 'frontend')));

// ensure temp folder exists
const TEMP_DIR = path.join(__dirname, 'temp');
if (!fs.existsSync(TEMP_DIR)) fs.mkdirSync(TEMP_DIR);
const DOC_PATH = path.join(TEMP_DIR, 'answer.docx');

const OLLAMA_HOST = (process.env.OLLAMA_HOST || 'http://127.0.0.1:11434').replace(/\/$/, '');
const OLLAMA_MODEL = process.env.OLLAMA_MODEL || 'llama3.1';

// POST /ask -> call Ollama and return plain text answer
app.post('/ask', async (req, res) => {
  const question = req.body.question || '';
  if (!question) return res.status(400).json({ error: 'No question provided' });

  try {
    const response = await fetch(`${OLLAMA_HOST}/api/generate`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model: OLLAMA_MODEL,
        prompt: question,
        stream: false,
      }),
    });

    if (!response.ok) {
      const body = await response.text();
      throw new Error(`HTTP ${response.status} ${response.statusText} — ${body}`);
    }

    const data = await response.json();
    const answer = (data && data.response ? String(data.response) : '').trim();

    if (!answer) throw new Error('Empty response from Ollama');

    return res.json({ answer });
  } catch (err) {
    console.error('Ollama request failed:', err);
    const message = err && err.message ? err.message : String(err);
    const unavailable = /ECONNREFUSED|ENOTFOUND|ECONNRESET/.test(message);
    const status = unavailable ? 503 : 500;
    return res.status(status).json({
      error: unavailable ? 'Ollama service is not reachable' : 'Failed to get answer from Ollama',
      details: message,
    });
  }
});

// POST /generate-docx -> create a docx file from provided text and store at temp/answer.docx
app.post('/generate-docx', async (req, res) => {
  const text = req.body.text || '';
  if (!text) return res.status(400).json({ error: 'No text provided' });

  try {
    const doc = new Document({
      sections: [
        {
          properties: {},
          children: [new Paragraph(text)],
        },
      ],
    });

    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(DOC_PATH, buffer);

    // Respond with success and file URI so frontend can trigger Word locally
    res.json({ ok: true, fileUri: pathToFileURL(DOC_PATH).href });
  } catch (err) {
    console.error('DOCX creation failed', err);
    res.status(500).json({ error: 'Failed to create docx', details: String(err) });
  }
});

// GET /open-docx and /answer.docx -> serve latest docx
const sendDocx = (req, res) => {
  if (!fs.existsSync(DOC_PATH)) return res.status(404).send('No document generated yet');

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  // Use "inline" to instruct browser to try opening instead of forcing download
  res.setHeader('Content-Disposition', 'inline; filename="answer.docx"');
  res.setHeader('Cache-Control', 'no-store');
  res.sendFile(DOC_PATH);
};

app.get('/open-docx', sendDocx);
app.get('/answer.docx', sendDocx);

// POST /open-word-local -> launch Microsoft Word with the generated doc (works only on host machine)
app.post('/open-word-local', (req, res) => {
  if (!fs.existsSync(DOC_PATH)) return res.status(404).json({ error: 'No document generated yet' });

  const filePath = DOC_PATH;
  let command;

  if (process.platform === 'win32') {
    // Use start "" "path\to\file"
    command = `start "" "${filePath}"`;
  } else if (process.platform === 'darwin') {
    command = `open -a "Microsoft Word" "${filePath}"`;
  } else {
    command = `xdg-open "${filePath}"`;
  }

  const child = spawn(command, { shell: true, stdio: 'ignore' });

  child.on('error', (err) => {
    console.error('Failed to launch Word:', err);
    res.status(500).json({ error: 'Failed to open Word', details: err.message || String(err) });
  });

  child.on('exit', (code) => {
    if (code === 0 || code === null) {
      res.json({ ok: true });
    } else {
      res.status(500).json({ error: 'Word exited with error', details: `Exit code ${code}` });
    }
  });
});

app.listen(PORT, () => {
  console.log(`Server listening on http://localhost:${PORT}`);
});
