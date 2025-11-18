import ExcelJS from 'exceljs';
import { fileURLToPath } from 'url';
import { dirname, join } from 'path';
import { existsSync } from 'fs';
import config from '../config/index.js';
import logger from '../utils/logger.js';
import { shopifyRequest } from '../shopify/shopifyClient.js';
import QUERIES from '../shopify/queries.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

const EXCEL_FILE = config.excel.fileName;
const SHOPIFY_STORE = config.shopify.store;

const {
  GET_PRODUCT_BY_HANDLE,
  CREATE_PRODUCT,
  UPDATE_PRODUCT,
  ADJUST_INVENTORY,
  SET_INVENTORY_QUANTITIES,
  PRODUCT_VARIANTS_BULK_UPDATE,
  PRODUCT_VARIANTS_BULK_CREATE,
  GET_VARIANT_INVENTORY,
  GET_INVENTORY_LEVEL,
  CREATE_PRODUCT_IMAGE,
  CREATE_FILE_FROM_URL,
  CREATE_METAFIELD,
  PUBLISH_PRODUCT,
  GET_PUBLICATIONS,
  GET_PRODUCT_WITH_VARIANTS,
  GET_LOCATIONS,
  PRODUCT_VARIANT_MEDIA_ASSIGN
} = QUERIES;

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

const VARIANT_COLUMN_PREFIXES = ['variant1', 'variant2', 'variant3'];

function sanitizePrice(value) {
  if (!value) return null;
  const cleaned = value.toString().trim().replace(/[^0-9.]/g, '');
  return cleaned && !Number.isNaN(parseFloat(cleaned)) ? cleaned : null;
}

function sanitizeQuantity(value) {
  if (value === undefined || value === null || value === '') {
    return null;
  }
  const qty = parseInt(value.toString().trim(), 10);
  return Number.isNaN(qty) || qty < 0 ? null : qty;
}

function extractVariantSpecs(row) {
  const specs = [];

  VARIANT_COLUMN_PREFIXES.forEach((prefix, index) => {
    const title = row[`${prefix}title`] || (index === 0 ? row.title : '');
    const sku = row[`${prefix}sku`] || (index === 0 ? row.sku : '');
    const rawPrice = row[`${prefix}price`] || (index === 0 ? row.price : '');
    const price = sanitizePrice(rawPrice);
    const rawQty = row[`${prefix}inventoryquantity`] ||
      (index === 0 ? row.inventoryquantity : '');
    const inventoryQuantity = sanitizeQuantity(rawQty);
    const imageUrl = row[`${prefix}image`] || '';

    const hasData = [title, sku, price, inventoryQuantity, imageUrl].some(val => val && val.toString().trim() !== '');

    if (hasData) {
      specs.push({
        position: index + 1,
        title: title || `Variant ${index + 1}`,
        sku: sku || '',
        price: price,
        inventoryQuantity,
        imageUrl: imageUrl ? imageUrl.trim() : '',
      });
    }
  });

  if (specs.length === 0) {
    specs.push({
      position: 1,
      title: row.title || 'Default Title',
      sku: row.sku || '',
      price: sanitizePrice(row.price),
      inventoryQuantity: sanitizeQuantity(row.inventoryquantity || row.inventoryQuantity),
      imageUrl: '',
    });
  }

  return specs;
}


// Parse product options from Excel
// Format: "Color:Red,Blue|Size:Small,Medium,Large" or "Color:Red,Blue"
function parseProductOptions(optionsString) {
  if (!optionsString || !optionsString.trim()) {
    return [];
  }

  const productOptions = [];
  // Split by | to get different options (Color, Size, etc.)
  const optionGroups = optionsString.split('|').map(g => g.trim()).filter(g => g);

  optionGroups.forEach((group, index) => {
    // Format: "Color:Red,Blue" or just "Color:Red"
    const parts = group.split(':').map(p => p.trim());
    if (parts.length === 2) {
      const optionName = parts[0];
      const optionValues = parts[1].split(',').map(v => v.trim()).filter(v => v);
      
      if (optionName && optionValues.length > 0) {
        productOptions.push({
          name: optionName,
          values: optionValues.map(value => ({ name: value }))
        });
      }
    }
  });

  return productOptions;
}

// Generate handle from title
function generateHandle(title) {
  return title
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
}

// Check if product exists by handle
async function getProductByHandle(handle) {
  try {
    const response = await shopifyRequest(GET_PRODUCT_BY_HANDLE, { handle });
    return response?.productByHandle;
  } catch (error) {
    // Product not found is not an error - it just means we need to create it
    if (error.message?.includes('Not Found') || error.message?.includes('not found')) {
      return null;
    }
    logger.error(`Error checking product ${handle}`, { error: error.message });
    return null;
  }
}

// Create product with options
async function createProductWithOptions(row, rowNumber) {
  logger.debug('Processing row payload', { rowNumber, row });
  const handle = row.handle || generateHandle(row.title);
  const existingProduct = await getProductByHandle(handle);

  if (existingProduct) {
    logger.info(`[Row ${rowNumber}] Product already exists: ${row.title}`);
    return { product: existingProduct, wasExisting: true };
  }

  // Parse product options from Excel
  const productOptions = parseProductOptions(row.options || row.productOptions || '');

  // Build product input with new format
  const productInput = {
    title: row.title,
    descriptionHtml: row.description || '',
    productType: row.productType || row.producttype || '',
    vendor: row.vendor || '',
    tags: row.tags ? row.tags.split(',').map(t => t.trim()).filter(t => t) : [],
  };

  // Add product options if provided
  if (productOptions.length > 0) {
    productInput.productOptions = productOptions;
    logger.info(`[Row ${rowNumber}] Adding ${productOptions.length} product option(s)`);
  }

  // Create new product
  logger.info(`[Row ${rowNumber}] Creating product ${row.title}`);

  try {
    const response = await shopifyRequest(CREATE_PRODUCT, { product: productInput });

    if (response?.productCreate?.userErrors?.length > 0) {
      logger.error(`[Row ${rowNumber}] Errors creating product`, { errors: response.productCreate.userErrors });
      return null;
    }

    const product = response?.productCreate?.product;
    if (!product) {
      logger.error(`[Row ${rowNumber}] Product creation returned no product`);
      return null;
    }

    logger.info(`[Row ${rowNumber}] ✓ Created product ${product.id}`);
    
    // Always publish product to GLOBAL scope (all publications)
    await handleProductPublishing(product.id, 'GLOBAL', rowNumber);
    
    // Return product with options for variant creation
    return { product, wasExisting: false, productOptions: product.options || [] };
  } catch (error) {
    logger.error(`[Row ${rowNumber}] Error creating product`, { error: error.message });
    return null;
  }
}

// Handle product publishing - always publish to GLOBAL scope (all publications)
async function handleProductPublishing(productId, publishedScope, rowNumber) {
  try {
    // Get publications (sales channels)
    const publicationsResponse = await shopifyRequest(GET_PUBLICATIONS);

    const publications = publicationsResponse?.publications?.edges || [];
    
    // Always publish to GLOBAL scope (all available publications)
    if (publications.length > 0) {
      const publicationInputs = publications.map(p => ({ publicationId: p.node.id }));
      
      const response = await shopifyRequest(PUBLISH_PRODUCT, {
        id: productId,
        input: publicationInputs
      });

      if (response?.publishablePublish?.userErrors?.length > 0) {
        logger.warn(`[Row ${rowNumber}] Errors publishing product`, { errors: response.publishablePublish.userErrors });
      } else {
        logger.info(`[Row ${rowNumber}] ✓ Published product to GLOBAL scope (${publications.length} publication(s))`);
      }
    } else {
      logger.warn(`[Row ${rowNumber}] No publications found to publish to`);
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not publish product`, { error: error.message });
  }
}

// Upload single image to product
async function uploadProductImages(productId, row, rowNumber) {
  const imageData = row.images || row.image || '';
  
  // Get the first valid image URL only
  let imageUrl = '';
  
  if (imageData) {
    const rawUrls = imageData.split(',').map(url => url.trim()).filter(url => url);
    // Take only the first URL
    imageUrl = rawUrls.find(url => url && (url.startsWith('http://') || url.startsWith('https://'))) || '';
  }

  // If no image in main column, check variant images (take first one)
  if (!imageUrl) {
    const variantSpecs = extractVariantSpecs(row);
    for (const spec of variantSpecs) {
      if (spec.imageUrl && spec.imageUrl.trim() && 
          (spec.imageUrl.startsWith('http://') || spec.imageUrl.startsWith('https://'))) {
        imageUrl = spec.imageUrl.trim();
        break; // Take first valid variant image
      }
    }
  }

  if (!imageUrl) {
    logger.info(`[Row ${rowNumber}] No valid image URL found`);
    return [];
  }

  logger.info(`[Row ${rowNumber}] Uploading image to product ${productId}...`);

  try {
    // Wait a bit after product creation
    await sleep(2000);

    const mediaInput = [{
      alt: row.title || 'Image',
      mediaContentType: 'IMAGE',
      originalSource: imageUrl,
    }];

    const response = await shopifyRequest(CREATE_PRODUCT_IMAGE, {
      productId,
      media: mediaInput,
    });

    if (response?.productCreateMedia?.mediaUserErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors uploading image`, { errors: response.productCreateMedia.mediaUserErrors });
    }

    if (response?.productCreateMedia?.media?.length > 0) {
      const mediaItem = response.productCreateMedia.media[0];
      if (mediaItem && (mediaItem.status === 'UPLOADED' || mediaItem.id)) {
        logger.info(`[Row ${rowNumber}] ✓ Uploaded image successfully`);
        return [{
          sourceUrl: imageUrl,
          mediaId: mediaItem.id,
        }];
      }
    }

    return [];
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not upload image`, { error: error.message });
    return [];
  }
}

// Get product with variants
async function getProductWithVariants(productId) {
  try {
    const response = await shopifyRequest(GET_PRODUCT_WITH_VARIANTS, { id: productId });
    return response?.product;
  } catch (error) {
    logger.error('Error fetching product variants', { productId, error: error.message });
    return null;
  }
}

// Handle product variants (update existing/default and create additional ones)
async function handleVariants(productId, row, variantSpecs, rowNumber, existingVariants = null, wasExistingProduct = false) {
  if (!variantSpecs || variantSpecs.length === 0) {
    logger.info(`[Row ${rowNumber}] No variant specs provided, skipping variant handling`);
    return [];
  }
  
  logger.info(`[Row ${rowNumber}] Processing ${variantSpecs.length} variant spec(s)`);
  
  let variants = existingVariants;
  if (!variants) {
    const product = await getProductWithVariants(productId);
    variants = product?.variants?.edges || [];
  }

  const defaultVariant = variants[0]?.node || null;
  const variantBySku = new Map();
  variants.forEach(edge => {
    if (edge?.node?.sku) {
      variantBySku.set(edge.node.sku, edge.node);
    }
  });

  const processedVariantIds = new Set();
  const variantsToCreate = [];

  const locationId = await getFirstLocationId();

  for (let index = 0; index < variantSpecs.length; index++) {
    const spec = variantSpecs[index];
    let targetVariant = null;

    if (spec.sku && variantBySku.has(spec.sku)) {
      targetVariant = variantBySku.get(spec.sku);
      logger.info(`[Row ${rowNumber}] Found existing variant for SKU ${spec.sku}`);
    } else if (index === 0 && defaultVariant && !processedVariantIds.has(defaultVariant.id)) {
      targetVariant = defaultVariant;
      logger.info(`[Row ${rowNumber}] Using default variant for first spec`);
    }

    if (targetVariant) {
      const variantId = await updateExistingVariant(productId, targetVariant, spec, rowNumber, locationId);
      if (variantId) {
        spec.variantId = variantId;
        processedVariantIds.add(variantId);
      }
    } else {
      variantsToCreate.push(spec);
    }
  }

  if (variantsToCreate.length > 0) {
    // Get product options - need to fetch them if not provided
    let productOptions = null;
    try {
      const productResponse = await shopifyRequest(GET_PRODUCT_BY_HANDLE, { 
        handle: row.handle || generateHandle(row.title) 
      });
      productOptions = productResponse?.productByHandle?.options || [];
    } catch (error) {
      logger.warn(`[Row ${rowNumber}] Could not fetch product options`, { error: error.message });
    }
    
    if (productOptions && productOptions.length > 0) {
      await createAdditionalVariants(productId, productOptions, variantsToCreate, rowNumber, locationId);
    } else {
      logger.warn(`[Row ${rowNumber}] Cannot create variants without product options`);
    }
  }

  return variantSpecs;
}

async function updateExistingVariant(productId, targetVariant, spec, rowNumber, locationId) {
  // Use bulk update since productVariantUpdate doesn't exist in API 2025-10
  const bulkInput = {
    id: targetVariant.id,
  };

  if (spec.price) {
    bulkInput.price = spec.price;
    logger.info(`[Row ${rowNumber}] Setting variant price to ${spec.price} for ${spec.sku || targetVariant.id}`);
  }

  // Note: SKU cannot be updated via bulk update in API 2025-10
  if (spec.sku) {
    logger.warn(`[Row ${rowNumber}] SKU ${spec.sku} specified but cannot be updated in API 2025-10`);
  }

  if (spec.inventoryQuantity !== null && spec.inventoryQuantity !== undefined && locationId) {
    bulkInput.inventoryQuantities = [{
      availableQuantity: spec.inventoryQuantity,
      locationId,
    }];
    logger.info(`[Row ${rowNumber}] Setting inventory quantity to ${spec.inventoryQuantity}`);
  }

  try {
    const response = await shopifyRequest(PRODUCT_VARIANTS_BULK_UPDATE, { 
      productId: productId,
      variants: [bulkInput] 
    });

    if (response?.productVariantsBulkUpdate?.userErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors updating variant`, { errors: response.productVariantsBulkUpdate.userErrors });
    } else if (response?.productVariantsBulkUpdate?.productVariants?.length > 0) {
      logger.info(`[Row ${rowNumber}] Updated variant ${response.productVariantsBulkUpdate.productVariants[0].id}`);
      return response.productVariantsBulkUpdate.productVariants[0].id;
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not update variant`, { error: error.message });
  }

  return targetVariant.id;
}

// Parse variant title to extract option values
// Format: "Red / Small" -> ["Red", "Small"] or "Red" -> ["Red"]
function parseVariantTitleToOptionValues(variantTitle) {
  if (!variantTitle) {
    return [];
  }
  // Split by "/" or " / " to get multiple option values
  return variantTitle.split(/\s*\/\s*/).map(v => v.trim()).filter(v => v);
}

async function createAdditionalVariants(productId, productOptions, specs, rowNumber, locationId) {
  // Get product options with IDs - we need optionId for each option value
  if (!productOptions || productOptions.length === 0) {
    logger.warn(`[Row ${rowNumber}] No product options found, cannot create variants`);
    return;
  }

  // Get existing variants to check for duplicates
  let existingVariants = [];
  try {
    const product = await getProductWithVariants(productId);
    existingVariants = product?.variants?.edges || [];
  } catch (err) {
    logger.debug(`[Row ${rowNumber}] Could not fetch existing variants, will try to create all`);
  }

  // Helper function to check if variant already exists
  const variantExists = (optionValues) => {
    return existingVariants.some(edge => {
      const variant = edge.node;
      if (!variant.selectedOptions || variant.selectedOptions.length !== optionValues.length) {
        return false;
      }
      // Check if all option values match
      return optionValues.every((ov, idx) => {
        const variantOption = variant.selectedOptions[idx];
        return variantOption && variantOption.value === ov.name;
      });
    });
  };

  // Build variants input with correct optionValues format, filtering out existing ones
  const variantsInput = [];
  const specsToCreate = [];

  specs.forEach((spec, index) => {
    // Parse variant title to get option values (e.g., "Red / Small" -> ["Red", "Small"])
    const optionValueStrings = parseVariantTitleToOptionValues(spec.title);
    
    // Map option values to the correct format with optionId
    const optionValues = optionValueStrings.map((value, idx) => {
      const productOption = productOptions[idx];
      if (productOption && productOption.id) {
        return {
          name: value,
          optionId: productOption.id
        };
      }
      return null;
    }).filter(ov => ov !== null);

    // Check if this variant already exists
    if (optionValues.length > 0 && !variantExists(optionValues)) {
      const input = { optionValues };

      if (spec.price) {
        input.price = spec.price;
      }
      
      if (spec.inventoryQuantity !== null && spec.inventoryQuantity !== undefined && locationId) {
        input.inventoryQuantities = [{
          availableQuantity: spec.inventoryQuantity,
          locationId,
        }];
      }

      variantsInput.push(input);
      specsToCreate.push(spec);
    } else {
      logger.info(`[Row ${rowNumber}] Variant "${spec.title}" already exists, skipping`);
    }
  });

  if (variantsInput.length === 0) {
    logger.info(`[Row ${rowNumber}] All variants already exist, nothing to create`);
    return;
  }

  try {
    const response = await shopifyRequest(PRODUCT_VARIANTS_BULK_CREATE, {
      productId,
      variants: variantsInput,
    });

    if (response?.productVariantsBulkCreate?.userErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors creating variants`, { errors: response.productVariantsBulkCreate.userErrors });
      return;
    }

    const createdVariants = response?.productVariantsBulkCreate?.productVariants || [];
    for (let index = 0; index < createdVariants.length; index++) {
      const variant = createdVariants[index];
      if (variant && specsToCreate[index]) {
        specsToCreate[index].variantId = variant.id;
        logger.info(`[Row ${rowNumber}] ✓ Created variant ${variant.id} - ${variant.title || specsToCreate[index].title}`);
        
        // Note: SKU cannot be set via bulk create in API 2025-10
        // productVariantUpdate mutation doesn't exist in this API version
        if (specsToCreate[index].sku) {
          logger.warn(`[Row ${rowNumber}] SKU ${specsToCreate[index].sku} specified but cannot be set in API 2025-10 (productVariantUpdate not available)`);
        }
      }
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not create variants`, { error: error.message });
  }
}

// Alternative: Update variant via productVariantsBulkUpdate (if productVariantUpdate doesn't exist)
// Note: ProductVariantsBulkInput only supports: id, price, compareAtPrice, optionValues, weight, weightUnit, inventoryQuantities
// SKU and inventoryManagement must be handled separately via productUpdate
async function updateVariantViaBulkUpdate(productId, variantId, spec, rowNumber, locationId) {
  try {
    const bulkInput = {
      id: variantId,
    };

    if (spec.price) {
      bulkInput.price = spec.price;
    }

    if (spec.inventoryQuantity !== null && spec.inventoryQuantity !== undefined && locationId) {
      bulkInput.inventoryQuantities = [{
        availableQuantity: spec.inventoryQuantity,
        locationId,
      }];
    }

    const response = await shopifyRequest(PRODUCT_VARIANTS_BULK_UPDATE, { 
      productId: productId,
      variants: [bulkInput] 
    });

    if (response?.productVariantsBulkUpdate?.userErrors?.length > 0) {
        logger.warn(`[Row ${rowNumber}] Errors updating variant via bulk update`, { errors: response.productVariantsBulkUpdate.userErrors });
    } else {
      logger.info(`[Row ${rowNumber}] Updated variant via productVariantsBulkUpdate`, { variantId });
    }

    // Note: SKU cannot be updated via bulk update in API 2025-10
    if (spec.sku) {
      logger.warn(`[Row ${rowNumber}] SKU ${spec.sku} specified but cannot be updated in API 2025-10`);
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] productVariantsBulkUpdate failed`, { error: error.message });
  }
}


// Get variant's inventory item ID
async function getVariantInventoryItem(variantId) {
  try {
    const response = await shopifyRequest(GET_VARIANT_INVENTORY, { id: variantId });
    return response?.productVariant;
  } catch (error) {
    logger.warn('Error fetching variant inventory item', { variantId, error: error.message });
    return null;
  }
}

// Set inventory quantity using inventoryAdjustQuantity (queries current, then adjusts)
async function setInventoryQuantity(inventoryItemId, locationId, quantity, rowNumber) {
  try {
    // First, get current inventory level
    let currentQuantity = 0;
    try {
      const levelResponse = await shopifyRequest(GET_INVENTORY_LEVEL, {
        inventoryItemId: inventoryItemId,
        locationId: locationId,
      });
      
      if (levelResponse?.inventoryLevel) {
        currentQuantity = levelResponse.inventoryLevel.available || 0;
        logger.info(`[Row ${rowNumber}] Current inventory: ${currentQuantity}, setting to: ${quantity}`);
      } else {
        // Inventory not tracked at this location yet - we'll activate it first
        logger.info(`[Row ${rowNumber}] Inventory not tracked at location, will activate and set quantity`);
      }
    } catch (levelError) {
      // If we can't get current level, assume 0 and try to set directly
      logger.info(`[Row ${rowNumber}] Could not get current inventory level, assuming 0`);
      currentQuantity = 0;
    }

    // Calculate delta needed
    const delta = quantity - currentQuantity;
    
    if (delta === 0) {
      logger.info(`[Row ${rowNumber}] Inventory already at ${quantity}, no change needed`);
      return;
    }

    // Use inventoryAdjustQuantity to adjust by delta
    const response = await shopifyRequest(ADJUST_INVENTORY, {
      input: {
        inventoryItemId: inventoryItemId,
        locationId: locationId,
        availableDelta: delta,
        reason: "correction",
      }
    });

    if (response?.inventoryAdjustQuantity?.userErrors?.length > 0) {
        logger.warn(`[Row ${rowNumber}] Errors setting inventory`, { errors: response.inventoryAdjustQuantity.userErrors });
    } else {
      const newAvailable = response?.inventoryAdjustQuantity?.inventoryLevel?.available;
      logger.info(`[Row ${rowNumber}] ✓ Set inventory quantity to ${quantity} (was ${currentQuantity}, adjusted by ${delta}). New available: ${newAvailable}`);
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not set inventory quantity`, { error: error.message });
    if (error.response) {
      logger.warn(`[Row ${rowNumber}] Error details`, { response: error.response });
    }
  }
}

// Get the first available location ID
async function getFirstLocationId() {
  const GET_LOCATIONS = `
    query {
      locations(first: 1) {
        edges {
          node {
            id
            name
          }
        }
      }
    }
  `;

  try {
    const response = await shopifyRequest(GET_LOCATIONS);
    const locations = response?.locations?.edges || [];
    if (locations.length > 0) {
      return locations[0].node.id;
    }
  } catch (error) {
    logger.warn('Could not fetch locations, using default location ID');
  }
  
  // Fallback to default location ID format
  return 'gid://shopify/Location/1';
}

// Validate URL format (more lenient)
function isValidUrl(string) {
  if (!string || typeof string !== 'string') {
    return false;
  }
  
  // Trim whitespace
  string = string.trim();
  
  // Check if it starts with http:// or https://
  if (string.startsWith('http://') || string.startsWith('https://')) {
    try {
      const url = new URL(string);
      return url.protocol === 'http:' || url.protocol === 'https:';
    } catch (_) {
      // If URL constructor fails, but it starts with http/https, still consider it valid
      // (some URLs might have special characters that URL constructor doesn't like)
      return string.length > 10; // Basic length check
    }
  }
  
  return false;
}

// Check if a string looks like a URL (not metafield data or other text)
function looksLikeUrl(str) {
  if (!str || typeof str !== 'string') return false;
  str = str.trim();
  
  // Must start with http:// or https://
  if (!str.startsWith('http://') && !str.startsWith('https://')) {
    return false;
  }
  
  // Should contain a domain (have at least one dot after the protocol)
  const afterProtocol = str.split('://')[1];
  if (!afterProtocol || !afterProtocol.includes('.')) {
    return false;
  }
  
  // Should not look like metafield data (no colons in the middle that suggest key:value)
  // URLs can have colons but usually in ports or protocols
  if (afterProtocol.includes(':') && !afterProtocol.match(/:\d+\//)) {
    // If it has a colon but not a port number, it might be metafield data
    const parts = afterProtocol.split(':');
    if (parts.length > 1 && parts[0].length < 10) {
      // Short part before colon suggests it's not a URL
      return false;
    }
  }
  
  return true;
}

// Handle product images
async function handleImages(productId, row, variantSpecs, rowNumber) {
  const imageData = row.images || row.image || '';
  const collectedUrls = [];

  if (imageData) {
    logger.info(`[Row ${rowNumber}] Found potential image data: "${imageData}"`);
    const rawUrls = imageData.split(',').map(url => url.trim()).filter(url => url);
    collectedUrls.push(...rawUrls);
  } else {
    const availableKeys = Object.keys(row).filter(k => k.toLowerCase().includes('image') || k.toLowerCase().includes('img'));
    logger.info(`[Row ${rowNumber}] No image data found in 'images' or 'image' columns.`);
    if (availableKeys.length > 0) {
      const fallbackKey = availableKeys[0];
      const fallbackData = row[fallbackKey] || '';
      if (fallbackData) {
        logger.info(`[Row ${rowNumber}] Using fallback key "${fallbackKey}" with data: "${fallbackData}"`);
        const rawUrls = fallbackData.split(',').map(url => url.trim()).filter(url => url);
        collectedUrls.push(...rawUrls);
      }
    }
  }

  if (variantSpecs && variantSpecs.length > 0) {
    variantSpecs.forEach(spec => {
      if (spec.imageUrl && looksLikeUrl(spec.imageUrl)) {
        collectedUrls.push(spec.imageUrl);
      }
    });
  }

  const imageUrls = Array.from(new Set(collectedUrls.filter(url => looksLikeUrl(url))));

  if (imageUrls.length === 0) {
    logger.info(`[Row ${rowNumber}] No valid image URLs found for product ${row.title || ''}`);
    return [];
  }

  logger.info(`[Row ${rowNumber}] Attempting to add ${imageUrls.length} image(s): ${imageUrls.join(', ')}`);
  return processImageUpload(productId, imageUrls, rowNumber, row.title || '');
}

async function assignVariantMedia(productId, variantSpecs, uploadedMedia, rowNumber) {
  if (!variantSpecs || variantSpecs.length === 0 || !uploadedMedia || uploadedMedia.length === 0) {
    return;
  }

  const mediaMap = new Map();
  uploadedMedia.forEach(item => {
    if (item.sourceUrl) {
      mediaMap.set(item.sourceUrl.trim(), item.mediaId);
    }
  });

  const assignments = [];

  variantSpecs.forEach(spec => {
    if (spec.variantId && spec.imageUrl) {
      const mediaId = mediaMap.get(spec.imageUrl.trim());
      if (mediaId) {
        assignments.push({
          variantId: spec.variantId,
          mediaIds: [mediaId],
        });
      }
    }
  });

  if (assignments.length === 0) {
    return;
  }

  try {
    const response = await shopifyRequest(PRODUCT_VARIANT_MEDIA_ASSIGN, {
      productId,
      variantMediaAssignments: assignments,
    });

    if (response?.productVariantMediaAssign?.userErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors assigning media to variants`, { errors: response.productVariantMediaAssign.userErrors });
    } else {
      logger.info(`[Row ${rowNumber}] Assigned media to ${assignments.length} variant(s)`);
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not assign media to variants`, { error: error.message });
  }
}

// Process image upload: Direct approach - use URLs directly with productCreateMedia
async function processImageUpload(productId, imageUrls, rowNumber, altText) {
  try {
    // Wait a bit after product creation to ensure product is ready
    await sleep(2000);

    logger.info(`[Row ${rowNumber}] Uploading ${imageUrls.length} image(s) to product ${productId}...`);

    // Use productCreateMedia directly with the image URLs
    // This is the recommended approach - Shopify will fetch and process the images
    const mediaInput = imageUrls.map(url => ({
      originalSource: url,
      mediaContentType: 'IMAGE',
      alt: altText || '',
    }));

    const attachResponse = await shopifyRequest(CREATE_PRODUCT_IMAGE, { productId, media: mediaInput });

    if (attachResponse?.productCreateMedia?.mediaUserErrors?.length > 0) {
      const errors = attachResponse.productCreateMedia.mediaUserErrors;
      logger.warn(`[Row ${rowNumber}] Errors uploading images`, { errors });
      
      // If URL approach fails, try fileCreate approach as fallback
      logger.info(`[Row ${rowNumber}] Trying fileCreate approach as fallback...`);
      return processImageUploadViaFileCreate(productId, imageUrls, rowNumber, altText);
    } else if (attachResponse?.productCreateMedia?.media?.length > 0) {
      logger.info(`[Row ${rowNumber}] ✓ Successfully uploaded ${attachResponse.productCreateMedia.media.length} image(s) to product`);
      const uploadedMedia = attachResponse.productCreateMedia.media.map((mediaItem, index) => ({
        sourceUrl: imageUrls[index] || '',
        mediaId: mediaItem.id,
      }));
      return uploadedMedia;
    } else {
      logger.warn(`[Row ${rowNumber}] Image upload completed but no media returned, trying fileCreate approach...`);
      return processImageUploadViaFileCreate(productId, imageUrls, rowNumber, altText);
    }
  } catch (error) {
    logger.error(`[Row ${rowNumber}] Image upload failed`, { error: error.message });
    // Try fileCreate approach as fallback
    return processImageUploadViaFileCreate(productId, imageUrls, rowNumber, altText);
  }
}

// Fallback approach: Create files first, then attach (if direct URL approach fails)
async function processImageUploadViaFileCreate(productId, imageUrls, rowNumber, altText) {
  try {
    logger.info(`[Row ${rowNumber}] Fallback: Creating files from URLs...`);

    // Step 1: Create files from URLs
    const fileInputs = imageUrls.map(url => ({
      originalSource: url,
      contentType: 'IMAGE',
      alt: altText || '',
    }));

    const fileResponse = await shopifyRequest(CREATE_FILE_FROM_URL, { files: fileInputs });

    if (fileResponse?.fileCreate?.userErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors creating files`, { errors: fileResponse.fileCreate.userErrors });
      return;
    }

    const createdFiles = fileResponse?.fileCreate?.files || [];
    if (createdFiles.length === 0) {
      logger.warn(`[Row ${rowNumber}] No files were created from URLs`);
      return;
    }

    logger.info(`[Row ${rowNumber}] Created ${createdFiles.length} file(s), waiting for processing...`);
    
    // Wait for files to be processed (Shopify needs time to process the files)
    await sleep(3000);

    // Step 2: Attach files to product - use the file's image URL if available, or the file ID
    const mediaInput = createdFiles.map(file => {
      // Try to get the image URL from the file, or use the file ID
      const imageUrl = file.image?.url || file.id;
      return {
        originalSource: imageUrl,
        mediaContentType: 'IMAGE',
        alt: altText || '',
      };
    });

    const attachResponse = await shopifyRequest(CREATE_PRODUCT_IMAGE, { productId, media: mediaInput });

    if (attachResponse?.productCreateMedia?.mediaUserErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors attaching files`, { errors: attachResponse.productCreateMedia.mediaUserErrors });
      return [];
    } else if (attachResponse?.productCreateMedia?.media?.length > 0) {
      logger.info(`[Row ${rowNumber}] ✓ Successfully attached ${attachResponse.productCreateMedia.media.length} image(s) via fileCreate`);
      return attachResponse.productCreateMedia.media.map((mediaItem, index) => ({
        sourceUrl: imageUrls[index] || '',
        mediaId: mediaItem.id,
      }));
    }
  } catch (error) {
    logger.error(`[Row ${rowNumber}] fileCreate approach also failed`, { error: error.message });
  }

  return [];
}

// Handle metafields
async function handleMetafields(productId, row, rowNumber) {
  const metafields = [];

  // Parse metafields from row (format: namespace.key:value, namespace.key:value)
  if (row.metafields) {
    const metafieldPairs = row.metafields.split(',').map(pair => pair.trim());
    
    for (const pair of metafieldPairs) {
      const [keyValue, value] = pair.split(':').map(s => s.trim());
      if (keyValue && value) {
        const [namespace, key] = keyValue.split('.');
        if (namespace && key) {
          metafields.push({
            ownerId: productId,
            namespace,
            key,
            value,
            type: 'single_line_text_field', // Default type, adjust as needed
          });
        }
      }
    }
  }

  if (metafields.length === 0) {
    return;
  }

  try {
    const response = await shopifyRequest(CREATE_METAFIELD, { metafields });

    if (response?.metafieldsSet?.userErrors?.length > 0) {
      logger.warn(`[Row ${rowNumber}] Errors setting metafields:`, response.metafieldsSet.userErrors);
    } else {
      logger.info(`[Row ${rowNumber}] Set ${metafields.length} metafield(s)`);
    }
  } catch (error) {
    logger.warn(`[Row ${rowNumber}] Could not set metafields`, { error: error.message });
  }
}

// Read Excel file and process rows
async function processExcelFile(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const worksheet = workbook.getWorksheet(1); // Get first worksheet
  if (!worksheet) {
    throw new Error('No worksheet found in Excel file');
  }

  // Get headers from first row
  // ExcelJS uses 1-based column numbers, so we need to map them correctly
  const headers = [];
  worksheet.getRow(1).eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const headerValue = cell.value ? cell.value.toString().trim() : '';
    headers[colNumber] = headerValue.toLowerCase();
  });

  // Debug: Log headers to help diagnose mapping issues
  const headerList = Object.keys(headers)
    .filter(key => headers[key])
    .map(key => headers[key])
    .join(', ');
  logger.info(`Excel headers found: ${headerList}`);
  logger.info(`Found ${worksheet.rowCount - 1} product rows to process\n`);
  
  // Show column mapping for debugging
  logger.info('Column mapping:');
  Object.keys(headers).forEach((colNum) => {
    if (headers[colNum]) {
      logger.info(`  Column ${colNum}: "${headers[colNum]}"`);
    }
  });
  logger.info('');

  // Process each row (skip header)
  let successCount = 0;
  let errorCount = 0;

  for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber++) {
    const row = worksheet.getRow(rowNumber);
    
    // Build row object from headers - use column numbers directly (1-based)
    const rowData = {};
    Object.keys(headers).forEach((colNumber) => {
      const header = headers[colNumber];
      if (header) {
        const cell = row.getCell(parseInt(colNumber));
        rowData[header] = cell.value ? cell.value.toString().trim() : '';
      }
    });

    // Skip empty rows
    if (!rowData.title) {
      logger.info(`[Row ${rowNumber}] Skipping empty row`);
      continue;
    }

    const variantSpecs = extractVariantSpecs(rowData);

    try {
      // Step 1: Create product with options
      const result = await createProductWithOptions(rowData, rowNumber);
      
      if (!result || !result.product) {
        errorCount++;
        continue;
      }

      const product = result.product;
      const productId = product.id;
      const wasExistingProduct = result.wasExisting;

      // Step 2: Upload images (only for new products, or if images are specified)
      if (!wasExistingProduct || rowData.images || rowData.image) {
        await uploadProductImages(productId, rowData, rowNumber);
      }

      // Step 3: Handle variants
      if (!wasExistingProduct) {
        // For new products, get product options from the creation response
        const productOptions = result.productOptions || [];
        
        if (productOptions.length > 0 && variantSpecs.length > 0) {
          // Create all variants from the specs
          const locationId = await getFirstLocationId();
          await createAdditionalVariants(productId, productOptions, variantSpecs, rowNumber, locationId);
        } else if (variantSpecs.length > 0) {
          logger.warn(`[Row ${rowNumber}] Cannot create variants: ${productOptions.length === 0 ? 'No product options' : 'No variant specs'}`);
        }
      } else {
        // For existing products, use the existing variant handling
        const existingVariants = product.variants?.edges || null;
        await handleVariants(productId, rowData, variantSpecs, rowNumber, existingVariants, wasExistingProduct);
      }

      successCount++;
      logger.info(`[Row ${rowNumber}] ✓ Successfully processed: ${rowData.title}\n`);
    } catch (error) {
      errorCount++;
      logger.error(`[Row ${rowNumber}] ✗ Error processing row`, { error: error.message });
    }
  }

  logger.info('\n=== Summary ===');
  logger.info(`Successfully processed: ${successCount}`);
  logger.info(`Errors: ${errorCount}`);
  logger.info(`Total: ${worksheet.rowCount - 1}`);
}

// Main execution
export async function runProductSync() {
  const filePath = join(__dirname, EXCEL_FILE);

  if (!existsSync(filePath)) {
    logger.error(`Error: Excel file not found: ${filePath}`);
    logger.error('Please create a products.xlsx file or specify EXCEL_FILE in .env');
    process.exit(1);
  }

  logger.info('Starting Shopify product sync...');
  logger.info(`Store: ${SHOPIFY_STORE}`);
  logger.info(`Excel file: ${filePath}\n`);

  try {
    await processExcelFile(filePath);
    logger.info('\n✓ Sync completed successfully!');
  } catch (error) {
    logger.error('Sync failed', { error: error.message });
    process.exit(1);
  }
}

if (process.argv[1] === __filename) {
  runProductSync();
}
