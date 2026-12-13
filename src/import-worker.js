import { importFile } from './files.js';

self.onmessage = event => {
  try {
    self.postMessage({ workbook: importFile(event.data.name, event.data.bytes) });
  } catch (error) {
    self.postMessage({ error: error.message || 'This file could not be read.' });
  }
};
