export const QUERIES = {
  GET_PRODUCT_BY_HANDLE: `
    query getProductByHandle($handle: String!) {
      productByHandle(handle: $handle) {
        id
        title
        handle
        options {
          id
          name
          position
          optionValues {
            id
            name
            hasVariants
          }
        }
        variants(first: 10) {
          edges {
            node {
              id
              sku
              price
            }
          }
        }
      }
    }
  `,
  CREATE_PRODUCT: `
    mutation productCreate($product: ProductCreateInput!) {
      productCreate(product: $product) {
        product {
          id
          title
          handle
          options {
            id
            name
            position
            optionValues {
              id
              name
              hasVariants
            }
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  UPDATE_PRODUCT: `
    mutation productUpdate($input: ProductInput!) {
      productUpdate(input: $input) {
        product {
          id
          title
          handle
          variants(first: 1) {
            edges {
              node {
                id
                price
                sku
                inventoryItem {
                  id
                }
              }
            }
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  UPDATE_PRODUCT_VARIANT: `
    mutation productVariantUpdate($input: ProductVariantInput!) {
      productVariantUpdate(input: $input) {
        productVariant {
          id
          title
          price
          sku
          inventoryItem {
            id
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  ADJUST_INVENTORY: `
    mutation inventoryAdjustQuantity($input: InventoryAdjustQuantityInput!) {
      inventoryAdjustQuantity(input: $input) {
        inventoryLevel {
          available
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  SET_INVENTORY_QUANTITIES: `
    mutation inventorySetQuantities($input: InventorySetQuantitiesInput!) {
      inventorySetQuantities(input: $input) {
        userErrors {
          field
          message
        }
      }
    }
  `,
  // Note: inventoryItemUpdate mutation is not available in this API version
  // SKU updates are handled via productVariantUpdate instead
  UPDATE_INVENTORY_ITEM: null,
  PRODUCT_VARIANTS_BULK_UPDATE: `
    mutation productVariantsBulkUpdate($productId: ID!, $variants: [ProductVariantsBulkInput!]!) {
      productVariantsBulkUpdate(productId: $productId, variants: $variants) {
        productVariants {
          id
          price
          sku
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  PRODUCT_VARIANTS_BULK_CREATE: `
    mutation productVariantsBulkCreate($productId: ID!, $variants: [ProductVariantsBulkInput!]!) {
      productVariantsBulkCreate(productId: $productId, variants: $variants) {
        productVariants {
          id
          title
          selectedOptions {
            name
            value
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  GET_VARIANT_INVENTORY: `
    query getVariant($id: ID!) {
      productVariant(id: $id) {
        id
        inventoryItem {
          id
        }
      }
    }
  `,
  GET_INVENTORY_LEVEL: `
    query getInventoryLevel($inventoryItemId: ID!, $locationId: ID!) {
      inventoryLevel(inventoryItemId: $inventoryItemId, locationId: $locationId) {
        available
        location {
          id
        }
      }
    }
  `,
  CREATE_PRODUCT_IMAGE: `
    mutation productCreateMedia($productId: ID!, $media: [CreateMediaInput!]!) {
      productCreateMedia(productId: $productId, media: $media) {
        media {
          alt
          mediaContentType
          status
          ... on MediaImage {
            id
            image {
              url
            }
          }
        }
        mediaUserErrors {
          field
          message
        }
        product {
          id
          title
        }
      }
    }
  `,
  PRODUCT_VARIANT_MEDIA_ASSIGN: `
    mutation productVariantMediaAssign($productId: ID!, $variantMediaAssignments: [ProductVariantMediaAssignmentInput!]!) {
      productVariantMediaAssign(productId: $productId, variantMediaAssignments: $variantMediaAssignments) {
        userErrors {
          field
          message
        }
      }
    }
  `,
  CREATE_FILE_FROM_URL: `
    mutation fileCreate($files: [FileCreateInput!]!) {
      fileCreate(files: $files) {
        files {
          id
          ... on MediaImage {
            image {
              url
            }
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  CREATE_METAFIELD: `
    mutation metafieldsSet($metafields: [MetafieldsSetInput!]!) {
      metafieldsSet(metafields: $metafields) {
        metafields {
          id
          key
          namespace
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  PUBLISH_PRODUCT: `
    mutation publishablePublish($id: ID!, $input: [PublicationInput!]!) {
      publishablePublish(id: $id, input: $input) {
        publishable {
          ... on Product {
            id
            publishedAt
          }
        }
        userErrors {
          field
          message
        }
      }
    }
  `,
  GET_PUBLICATIONS: `
    query {
      publications(first: 10) {
        edges {
          node {
            id
            name
          }
        }
      }
    }
  `,
  GET_PRODUCT_WITH_VARIANTS: `
    query getProduct($id: ID!) {
      product(id: $id) {
        id
        variants(first: 250) {
          edges {
            node {
              id
              sku
              price
              selectedOptions {
                name
                value
              }
            }
          }
        }
      }
    }
  `,
  GET_LOCATIONS: `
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
  `
};

export default QUERIES;

