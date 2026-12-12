'use strict';

const express = require('express');
const path = require('path');

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';
const ROOT = __dirname;

const BLOCKED_PATHS = new Set([
  '/server.js',
  '/package.json',
  '/package-lock.json',
  '/metadata.json',
]);

app.use((req, res, next) => {
  const normalized = req.path.toLowerCase();
  if (
    BLOCKED_PATHS.has(normalized) ||
    normalized.startsWith('/node_modules/') ||
    normalized.endsWith('.test.js')
  ) {
    return res.status(404).send('Not found');
  }
  next();
});

const fontStaticOptions = { immutable: true, maxAge: '7d' };
app.use('/fonts/fraunces', express.static(path.join(ROOT, 'node_modules/@fontsource/fraunces'), fontStaticOptions));
app.use('/fonts/plus-jakarta-sans', express.static(path.join(ROOT, 'node_modules/@fontsource/plus-jakarta-sans'), fontStaticOptions));
app.use('/fonts/ibm-plex-mono', express.static(path.join(ROOT, 'node_modules/@fontsource/ibm-plex-mono'), fontStaticOptions));

const KNOWN_IMAGE_OR_SCRIPT_EXTS = new Set(['.js', '.jpg', '.jpeg', '.png', '.webp', '.gif', '.svg']);
app.use('/imagens', express.static(path.join(ROOT, 'imagens'), {
  setHeaders(res, filePath) {
    const ext = path.extname(filePath).toLowerCase();
    if (!KNOWN_IMAGE_OR_SCRIPT_EXTS.has(ext)) {
      res.setHeader('Content-Type', 'image/jpeg');
    }
  },
}));

app.use(express.static(ROOT, {
  dotfiles: 'ignore',
  index: 'index.html',
}));

app.get('/health', (_req, res) => {
  res.json({ status: 'ok' });
});

app.listen(PORT, HOST, () => {
  console.log(`Server listening on http://${HOST}:${PORT}`);
});
