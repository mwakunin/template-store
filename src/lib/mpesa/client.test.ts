import { afterEach, beforeEach, expect, test, vi } from "vitest";

const request = { paymentId: "11111111-1111-4111-8111-111111111111", phone: "254712345678", amountCents: 99_900, reference: "TS-00001", description: "Template" };
const token = () => Response.json({ access_token: "t", expires_in: "3599" });
const fetched = vi.fn<typeof fetch>();

// Settings and the sign-in are kept once read, so each test gets a fresh copy.
async function daraja() {
  vi.resetModules();
  const client = await import("./client");
  return { ...client, prompt: () => client.mpesa().prompt(request) };
}
beforeEach(() => {
  for (const [name, value] of Object.entries({ MPESA_ENV: "sandbox", MPESA_CONSUMER_KEY: "k", MPESA_CONSUMER_SECRET: "s", MPESA_PASSKEY: "p", MPESA_SHORTCODE: "174379", MPESA_TILL: "" })) vi.stubEnv(name, value);
  fetched.mockReset();
  vi.stubGlobal("fetch", fetched);
});
afterEach(() => { vi.unstubAllEnvs(); vi.unstubAllGlobals(); });

test("the callback address names the payment, without a word Safaricom may refuse", async () => {
  fetched.mockResolvedValueOnce(token()).mockResolvedValueOnce(Response.json({ ResponseCode: "0", CheckoutRequestID: "ws_1" }));
  expect(await (await daraja()).prompt()).toEqual({ checkoutRequestId: "ws_1" });
  const sent = JSON.parse(String(fetched.mock.calls[1][1]!.body));
  expect(sent).toMatchObject({ Amount: 999, CallBackURL: `http://localhost:3020/api/payments/callback/test-callback-secret/${request.paymentId}` });
});

test("a refusal, or a failed sign-in, is certain: no prompt was sent", async () => {
  for (const last of [Response.json({ errorCode: "500.001.1001", errorMessage: "Busy" }, { status: 500 }), Response.json({ ResponseCode: "1", ResponseDescription: "Rejected" })]) {
    fetched.mockResolvedValueOnce(token()).mockResolvedValueOnce(last);
    const { prompt, PromptRefused } = await daraja();
    await expect(prompt()).rejects.toBeInstanceOf(PromptRefused);
  }
  fetched.mockResolvedValueOnce(new Response("", { status: 503 }));
  const { prompt, PromptRefused } = await daraja();
  await expect(prompt()).rejects.toBeInstanceOf(PromptRefused);
});

test("an answer about a payment counts only with a whole number in it", async () => {
  const about = async (ResultCode: unknown) => {
    fetched.mockResolvedValueOnce(token()).mockResolvedValueOnce(Response.json({ ResultCode, ResultDesc: "" }));
    return (await (await daraja()).mpesa().query("ws_1")).state;
  };
  for (const code of [null, "", undefined, "SFC_IC0003", "4999"]) expect(await about(code)).toBe("unknown");
  expect([await about("0"), await about(0), await about("1032"), await about("1037")]).toEqual(["paid", "paid", "cancelled", "failed"]);
});

test("a timeout, or an answer we can't read, is not a refusal", async () => {
  const unclear = [() => Promise.reject(new Error("timeout")), () => Promise.resolve(new Response("<html>Bad gateway</html>", { status: 502 })), () => Promise.resolve(Response.json({ fault: {} }))];
  for (const last of unclear) {
    fetched.mockResolvedValueOnce(token()).mockImplementationOnce(last);
    const { prompt, PromptRefused } = await daraja();
    const error = await prompt().catch((e: unknown) => e);
    expect(error).toBeInstanceOf(Error);
    expect(error).not.toBeInstanceOf(PromptRefused);
  }
});
