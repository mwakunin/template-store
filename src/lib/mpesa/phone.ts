/** Turns 0712…, +254 712…, 0110… into the 2547…/2541… form Safaricom needs. */
export function normalizePhone(typed: string): string | null {
  const digits = typed.replace(/[\s()+-]/g, "");
  const match = /^(?:254|0)?([17]\d{8})$/.exec(digits);
  return match ? `254${match[1]}` : null;
}

export const maskPhone = (phone: string): string => `0${phone.slice(3, 6)} *** ${phone.slice(-3)}`;
