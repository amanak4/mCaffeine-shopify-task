import { fileURLToPath } from 'url';
import { dirname, join } from 'path';
import { createSampleExcel } from './src/workflows/createSampleExcel.js';
import logger from './src/utils/logger.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

const outputPath = join(__dirname, 'products.xlsx');

createSampleExcel(outputPath).catch(error => {
  logger.error('Failed to create sample Excel file', { error: error.message });
  process.exit(1);
});
