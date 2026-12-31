// Safaricom Daraja: send a payment prompt, and ask what became of it.
// Started from CVCraft's client, with till support, Kenyan time whatever the
// server's clock says, and unclear answers never read as a failure.
import { env } from "../env";
import { callbackUrl } from "./callback";

export type Outcome =
  | { state: "paid"; code: 0; text: string; receipt?: string }
  | { state: "cancelled" | "failed"; code: number; text: string }
  /** Still on the buyer's phone, or Safaricom could not say. Ask again later. */
  | { state: "unknown" };

/** Certain that no prompt was sent. Any other error leaves that open. */
export class PromptRefused extends Error {}

export interface PromptRequest { paymentId: string; phone: string; amountCents: number; reference: string; description: string }

export interface Mpesa {
  prompt(request: PromptRequest): Promise<{ checkoutRequestId: string }>;
  query(checkoutRequestId: string): Promise<Outcome>;
}

/** `given` comes from outside. Only a whole number counts: Number(null) and Number("") are 0, which means paid. */
export function outcomeFor(given: unknown, text: string, receipt?: string): Outcome {
  const code = typeof given === "string" && /^\d+$/.test(given) ? Number(given) : given;
  if (typeof code !== "number" || !Number.isInteger(code)) return { state: "unknown" };
  if (code === 0) return { state: "paid", code, text, receipt };
  // 4999: "still under processing".
  if (code === 4999) return { state: "unknown" };
  return { state: code === 1032 ? "cancelled" : "failed", code, text };
}

/** Daraja's yyyyMMddHHmmss, in Kenyan time (UTC+3 all year). */
export const timestamp = (now = new Date()): string =>
  new Date(now.getTime() + 3 * 3_600_000).toISOString().replace(/\D/g, "").slice(0, 14);

function setting(name: string): string {
  const value = process.env[name];
  if (!value) throw new Error(`${name} is not set`);
  return value;
}

const base = () => (env().MPESA_ENV === "production" ? "https://api.safaricom.co.ke" : "https://sandbox.safaricom.co.ke");
let token: { value: string; expiresAt: number } | undefined;

async function accessToken(): Promise<string> {
  if (token && Date.now() < token.expiresAt) return token.value;
  const key = Buffer.from(`${setting("MPESA_CONSUMER_KEY")}:${setting("MPESA_CONSUMER_SECRET")}`).toString("base64");
  const res = await fetch(`${base()}/oauth/v1/generate?grant_type=client_credentials`, {
    headers: { Authorization: `Basic ${key}` }, cache: "no-store", signal: AbortSignal.timeout(15_000),
  });
  if (!res.ok) throw new Error(`M-Pesa sign-in failed (${res.status})`);
  const data = (await res.json()) as { access_token: string; expires_in: string };
  token = { value: data.access_token, expiresAt: Date.now() + (Number(data.expires_in) || 3_599) * 1_000 - 60_000 };
  return token.value;
}

async function post(path: string, body: object, bearer: string): Promise<Record<string, string>> {
  const res = await fetch(`${base()}${path}`, {
    method: "POST",
    headers: { Authorization: `Bearer ${bearer}`, "Content-Type": "application/json" },
    body: JSON.stringify(body), cache: "no-store", signal: AbortSignal.timeout(20_000),
  });
  return (await res.json()) as Record<string, string>;
}

function signed() {
  const shortcode = setting("MPESA_SHORTCODE");
  const Timestamp = timestamp();
  const Password = Buffer.from(`${shortcode}${setting("MPESA_PASSKEY")}${Timestamp}`).toString("base64");
  return { BusinessShortCode: shortcode, Password, Timestamp };
}

const daraja: Mpesa = {
  async prompt({ paymentId, phone, amountCents, reference, description }) {
    // A till has two numbers: the till itself, and the store number that signs the request.
    const till = process.env.MPESA_TILL;
    let body: object, bearer: string;
    try {
      body = {
        ...signed(),
        TransactionType: till ? "CustomerBuyGoodsOnline" : "CustomerPayBillOnline",
        Amount: amountCents / 100,
        PartyA: phone,
        PartyB: till || setting("MPESA_SHORTCODE"),
        PhoneNumber: phone,
        CallBackURL: callbackUrl(paymentId),
        AccountReference: reference.slice(0, 12),
        TransactionDesc: description.slice(0, 13),
      };
      bearer = await accessToken();
    } catch (error) {
      throw new PromptRefused("The prompt was never asked for", { cause: error });
    }
    // From here a timeout proves nothing: the prompt may be on the buyer's phone.
    const data = await post("/mpesa/stkpush/v1/processrequest", body, bearer);
    if (data.errorCode || (data.ResponseCode !== undefined && String(data.ResponseCode) !== "0")) {
      throw new PromptRefused(`M-Pesa refused the prompt: ${data.errorMessage ?? data.ResponseDescription ?? "no reason given"}`);
    }
    if (!data.CheckoutRequestID) throw new Error("M-Pesa's answer to the prompt made no sense");
    return { checkoutRequestId: data.CheckoutRequestID };
  },
  async query(checkoutRequestId) {
    const data = await post("/mpesa/stkpushquery/v1/query", { ...signed(), CheckoutRequestID: checkoutRequestId }, await accessToken());
    // While the prompt is open Daraja answers with an error and no ResultCode.
    return outcomeFor(data.ResultCode, data.ResultDesc ?? "");
  },
};

/**
 * Stands in for Safaricom on a developer's computer. The last digit of the
 * phone picks the ending: 1 cancels, 2 fails, anything else pays after 4 seconds.
 */
const fake: Mpesa = {
  async prompt({ phone }) {
    return { checkoutRequestId: `fake_${Date.now()}_${phone.slice(-1)}_${crypto.randomUUID()}` };
  },
  async query(id) {
    const [, sentAt, digit] = id.split("_");
    if (Date.now() - Number(sentAt) < 4_000) return { state: "unknown" };
    if (digit === "1") return outcomeFor(1032, "Request cancelled by user");
    if (digit === "2") return outcomeFor(1, "The balance is insufficient for the transaction");
    return outcomeFor(0, "Paid", `FAKE${id.slice(-6).toUpperCase()}`);
  },
};

export const mpesa = (): Mpesa => (env().MPESA_ENV === "fake" ? fake : daraja);
