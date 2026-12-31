/** Next.js runs this once, before the server takes its first request. */
export async function register() {
  // The database and file code need Node, so nothing here may load anywhere else.
  if (process.env.NEXT_RUNTIME !== "nodejs") return;
  const { env } = await import("./lib/env");
  env();
}
