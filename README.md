# Open-in-Word DOCX App

## What it does
Ask a question to a local LLM (Ollama), show the answer in the browser, then open the answer in Microsoft Word with one click.

## Requirements
- Node.js (v14+)
- Ollama installed locally (https://ollama.com)
- A local model pulled, e.g. `llama3.1`

## Setup
1. Install Ollama: follow instructions at https://ollama.com
2. Pull a model, for example:
   ```bash
   ollama pull llama3.1
   ```
3. Install server dependencies
   ```bash
   cd server
   npm install
   ```
4. Start the server
   ```bash
   npm start
   ```
5. Open `http://localhost:5000` in your browser.

## How it opens Word without downloading
The server sends the `.docx` file with header:
```
Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document
Content-Disposition: inline; filename="answer.docx"
```
This signals the browser to try to open the file inline — if the OS and browser are configured to open `.docx` links with Microsoft Word, Word will launch and open the document. Behavior can vary by browser and OS. On many systems Word will open directly.

## Security notes
- This project is intended for local testing only.
- Using shell commands with user input (the `ollama run` exec call) is vulnerable to shell injection — acceptable for local dev but **not** for production. Use sanitized inputs or a proper programmatic API in production.

## Troubleshooting
- If the browser downloads the file instead of opening it, check browser settings and whether MS Word is the default handler for `.docx` files.
- If Ollama fails, verify Ollama is installed and your model name matches the `ollama run` command.
