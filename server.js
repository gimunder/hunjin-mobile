import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';

const BLOCKED_PATHS = new Set([
  '/server.js',
  '/package.json',
  '/package-lock.json',
  '/metadata.json',
  '/firebase-applet-config.json',
]);

app.use((req, res, next) => {
  const lowerPath = req.path.toLowerCase();
  if (
    BLOCKED_PATHS.has(lowerPath) ||
    lowerPath === '/gas' ||
    lowerPath.startsWith('/gas/') ||
    lowerPath.startsWith('/node_modules') ||
    lowerPath.startsWith('/.')
  ) {
    return res.status(404).end();
  }
  return next();
});

app.use(
  express.static(__dirname, {
    index: 'index.html',
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.webmanifest')) {
        res.setHeader('Content-Type', 'application/manifest+json; charset=utf-8');
      }
      if (filePath.endsWith('sw.js')) {
        res.setHeader('Cache-Control', 'no-cache');
      }
    },
  })
);

app.get('*', (_req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.listen(PORT, HOST, () => {
  console.log(`Server running at http://${HOST}:${PORT}`);
});
