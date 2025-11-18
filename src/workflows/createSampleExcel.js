import ExcelJS from 'exceljs';
import { join } from 'path';
import sampleProducts from '../data/sampleProducts.js';
import logger from '../utils/logger.js';

const HEADERS = [
  'Title',
  'Description',
  'ProductType',
  'Vendor',
  'Tags',
  'Options',
  'Price',
  'SKU',
  'InventoryQuantity',
  'Images',
  'Metafields',
  'Handle',
  'Status',
  'Variant1Title',
  'Variant1SKU',
  'Variant1Price',
  'Variant1InventoryQuantity',
  'Variant1Image',
  'Variant2Title',
  'Variant2SKU',
  'Variant2Price',
  'Variant2InventoryQuantity',
  'Variant2Image',
  'Variant3Title',
  'Variant3SKU',
  'Variant3Price',
  'Variant3InventoryQuantity',
  'Variant3Image'
];

function autoSizeColumns(worksheet) {
  worksheet.columns.forEach(column => {
    const maxLength = column.values.reduce((acc, value) => {
      if (!value) return acc;
      return Math.max(acc, value.toString().length);
    }, 10);
    column.width = Math.min(Math.max(maxLength + 2, 20), 60);
  });
}

function addHeaders(worksheet) {
  worksheet.addRow(HEADERS);
  const headerRow = worksheet.getRow(1);
  headerRow.font = { bold: true };
  headerRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFE0E0E0' }
  };
}

function addSampleRows(worksheet) {
  sampleProducts.forEach(product => {
    worksheet.addRow([
      product.Title,
      product.Description,
      product.ProductType,
      product.Vendor,
      product.Tags,
      product.Options || '', // Format: "Color:Red,Blue|Size:Small,Medium,Large"
      product.Price,
      product.SKU,
      product.InventoryQuantity,
      product.Images,
      product.Metafields,
      product.Handle,
      product.Status,
      product.Variant1Title || '',
      product.Variant1SKU || '',
      product.Variant1Price || '',
      product.Variant1InventoryQuantity || '',
      product.Variant1Image || '',
      product.Variant2Title || '',
      product.Variant2SKU || '',
      product.Variant2Price || '',
      product.Variant2InventoryQuantity || '',
      product.Variant2Image || '',
      product.Variant3Title || '',
      product.Variant3SKU || '',
      product.Variant3Price || '',
      product.Variant3InventoryQuantity || '',
      product.Variant3Image || ''
    ]);
  });
}

export async function createSampleExcel(filePath = join(process.cwd(), 'workflows/products.xlsx')) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Products');

  addHeaders(worksheet);
  addSampleRows(worksheet);
  autoSizeColumns(worksheet);

  await workbook.xlsx.writeFile(filePath);
  logger.info(`Sample Excel file created: ${filePath}`);
  sampleProducts.forEach((product, index) => {
    logger.info(`  ${index + 1}. ${product.Title}`);
  });
}

export default createSampleExcel;

