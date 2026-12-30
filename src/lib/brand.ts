// The store's name and contacts, in one place. "Template Store" is a working
// name until the owner picks a brand.
export const BRAND = {
  name: "Template Store",
  tagline: "Excel templates made for Kenyan business",
  /** Shown to buyers who need help. Set both before going live. */
  supportEmail: process.env.SUPPORT_EMAIL ?? "",
  whatsapp: process.env.SUPPORT_WHATSAPP ?? "",
} as const;
