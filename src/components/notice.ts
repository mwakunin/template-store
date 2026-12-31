// Why no prompt was sent, carried from the checkout to the order page. Kept in
// the browser, not the address, so nobody can put their own words on our page.
const key = (token: string) => `notice:${token}`;

export function keepNotice(token: string, notice: string | undefined): void {
  // Some browsers refuse storage. The order page then gives its usual message.
  try {
    if (notice) sessionStorage.setItem(key(token), notice);
    else sessionStorage.removeItem(key(token));
  } catch {}
}

export function readNotice(token: string): string | null {
  try { return sessionStorage.getItem(key(token)); } catch { return null; }
}
