# my-editor

A browser-based Word document editor built with React and Vite.

## Features

- Import `.docx` files and view them in the browser
- Edit document content in a rich text interface
- Export edited content back to `.docx` format
- Backend server for file upload and storage

## Tech Stack

- **Frontend:** React 19, Vite
- **Document parsing:** mammoth (docx → HTML)
- **Document export:** docx, html-docx-js
- **Backend:** Node.js server with SQLite

## Getting Started

### Install dependencies

```bash
npm install
```

### Run the frontend

```bash
npm run dev
```

### Run the backend

```bash
cd server
npm install
node server.js
```

## Project Structure

```
my-editor/
├── src/
│   ├── App.jsx                  # Root component
│   ├── WordDocumentEditor.jsx   # Core editor component
│   ├── App.css
│   └── index.css
├── server/
│   ├── server.js                # Express backend
│   └── data/                   # SQLite database
├── index.html
└── vite.config.js
```
