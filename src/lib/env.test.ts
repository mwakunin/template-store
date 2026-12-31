import { afterEach, expect, test, vi } from "vitest";

const LIVE = {
  NODE_ENV: "production", APP_URL: "https://example.test", MPESA_ENV: "production", MPESA_CONSUMER_KEY: "k", MPESA_CONSUMER_SECRET: "s",
  MPESA_PASSKEY: "p", MPESA_SHORTCODE: "174379", RESEND_API_KEY: "r", EMAIL_FROM: "a@example.test", OWNER_EMAIL: "o@example.test",
};
/** Settings are kept once read, so each try gets a fresh copy. */
async function read(settings: Record<string, string>) {
  vi.resetModules();
  for (const [name, value] of Object.entries(settings)) vi.stubEnv(name, value);
  return (await import("./env")).env();
}
afterEach(() => { vi.unstubAllEnvs(); });

test("the store runs in production only with everything set, and names what is missing", async () => {
  expect(await read(LIVE)).toMatchObject({ MPESA_ENV: "production" });
  for (const name of Object.keys(LIVE).filter((n) => n !== "NODE_ENV")) await expect(read({ ...LIVE, [name]: "" })).rejects.toThrow(name);
  await expect(read({ ...LIVE, MPESA_ENV: "fake" })).rejects.toThrow("must not be fake");
  await expect(read({ ...LIVE, APP_URL: "http://example.test" })).rejects.toThrow("https://");
});

test("the pretend M-Pesa needs no keys, and Safaricom's test one does", async () => {
  const none = { NODE_ENV: "development", MPESA_CONSUMER_KEY: "", MPESA_CONSUMER_SECRET: "", MPESA_PASSKEY: "", MPESA_SHORTCODE: "" };
  expect(await read({ ...none, MPESA_ENV: "fake" })).toMatchObject({ MPESA_ENV: "fake" });
  await expect(read({ ...none, MPESA_ENV: "sandbox" })).rejects.toThrow(/MPESA_CONSUMER_KEY.*MPESA_CONSUMER_SECRET.*MPESA_PASSKEY.*MPESA_SHORTCODE/);
});
