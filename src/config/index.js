import dotenv from 'dotenv';

dotenv.config();

const {
  SHOPIFY_STORE,
  SHOPIFY_ACCESS_TOKEN,
  EXCEL_FILE = 'products.xlsx',
  RATE_LIMIT_DELAY = '500',
  RETRY_DELAY = '2000',
  MAX_RETRIES = '3'
} = process.env;

if (!SHOPIFY_STORE || !SHOPIFY_ACCESS_TOKEN) {
  throw new Error('SHOPIFY_STORE and SHOPIFY_ACCESS_TOKEN must be configured in your environment');
}

const config = {
  shopify: {
    store: SHOPIFY_STORE,
    accessToken: SHOPIFY_ACCESS_TOKEN,
    graphqlVersion: '2024-01'
  },
  excel: {
    fileName: EXCEL_FILE
  },
  rateLimiting: {
    baseDelayMs: Number(RATE_LIMIT_DELAY),
    retryDelayMs: Number(RETRY_DELAY),
    maxRetries: Number(MAX_RETRIES)
  }
};

export default config;

