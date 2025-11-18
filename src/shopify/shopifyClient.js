import { GraphQLClient } from 'graphql-request';
import config from '../config/index.js';
import logger from '../utils/logger.js';

const shopifyUrl = `https://${config.shopify.store}.myshopify.com/admin/api/${config.shopify.graphqlVersion}/graphql.json`;

const client = new GraphQLClient(shopifyUrl, {
  headers: {
    'X-Shopify-Access-Token': config.shopify.accessToken,
    'Content-Type': 'application/json'
  }
});

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

export async function rateLimitedRequest(requestFn) {
  const { baseDelayMs, retryDelayMs, maxRetries } = config.rateLimiting;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      const result = await requestFn();
      await sleep(baseDelayMs);
      return result;
    } catch (error) {
      const statusCode = error.response?.status || error.response?.statusCode;
      const delay = retryDelayMs * Math.pow(2, attempt);

      if (statusCode === 429) {
        logger.warn('Rate limited by Shopify. Retrying.', { attempt: attempt + 1, delay });
        await sleep(delay);
        continue;
      }

      if (attempt === maxRetries) {
        throw error;
      }

      logger.warn('Shopify request failed. Retrying.', { attempt: attempt + 1, delay, error: error.message });
      await sleep(delay);
    }
  }

  throw new Error('Exceeded max retries for Shopify request');
}

export async function shopifyRequest(query, variables = {}) {
  return rateLimitedRequest(() => client.request(query, variables));
}

export default client;

