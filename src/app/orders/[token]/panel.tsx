"use client";

import { useEffect, useState, useSyncExternalStore } from "react";
import { button, Field, Problem, quietButton, usePost } from "@/components/form";
import { keepNotice, readNotice } from "@/components/notice";
import { maskPhone, normalizePhone } from "@/lib/mpesa/phone";

type State = "waiting" | "unclear" | "paid" | "cancelled" | "failed" | "unpaid";
/** `downloadsLeft` is 0 once the link has expired. */
interface Status { state: State; downloadsLeft: number }

const POLL_MS = 3_000;
const WHY: Record<Exclude<State, "waiting" | "paid">, string> = {
  unclear: "M-Pesa has not told us yet whether you paid. If you entered your PIN, don't pay again: this page will change by itself when the news comes. If you did not, send the prompt again.",
  cancelled: "The prompt was cancelled on your phone. Nothing was paid.",
  failed: "The payment did not go through. This happens when the PIN is wrong, the balance is too low, or the prompt times out.",
  unpaid: "This order is not paid yet.",
};

const never = () => () => {};

export function OrderPanel({ token, first, email, phone: ordered, price, till, claimed }: {
  token: string; first: Status; email: string; phone: string; price: string; till?: string; claimed: boolean;
}) {
  const [status, setStatus] = useState(first);
  const [offline, setOffline] = useState(false);
  const [phone, setPhone] = useState(ordered);
  const notice = useSyncExternalStore(never, () => readNotice(token), () => null);

  useEffect(() => {
    // Keep watching a failed or unpaid order too: M-Pesa sometimes confirms late,
    // and the owner can confirm a payment to the till.
    if (status.state === "paid") return;
    let current = true; // a slow answer from before the last change is old news
    const timer = setInterval(async () => {
      try {
        const res = await fetch(`/api/orders/${token}`, { cache: "no-store" });
        const latest: Status | undefined = res.ok ? await res.json() : undefined;
        if (!current) return;
        if (latest) setStatus(latest);
        setOffline(!latest);
      } catch { if (current) setOffline(true); }
    }, status.state === "waiting" ? POLL_MS : POLL_MS * 5);
    return () => { current = false; clearInterval(timer); };
  }, [status.state, token]);

  return (
    <div className="mt-8 space-y-8" aria-live="polite">
      {status.state === "paid" && <Ready token={token} left={status.downloadsLeft} email={email} onDownload={() => setStatus((s) => ({ ...s, downloadsLeft: Math.max(0, s.downloadsLeft - 1) }))} />}
      {status.state === "waiting" && (
        <div className="rounded-md bg-brand-soft p-6">
          <p className="flex items-center gap-3 text-xl font-bold"><span aria-hidden className="waiting-dot size-3 rounded-full bg-brand" />Check your phone</p>
          <p className="mt-2">We sent an M-Pesa prompt for {price} to {maskPhone(normalizePhone(phone) ?? phone)}. Enter your PIN there. This page changes by itself once you pay.</p>
          {offline && <p className="mt-3 text-alert">We lost the connection. If you already paid, your payment is safe and this page will catch up.</p>}
        </div>
      )}
      {status.state !== "paid" && status.state !== "waiting" && (
        <>
          <p className="rounded-md bg-alert-soft p-5 text-alert">{notice ?? WHY[status.state]}</p>
          <Retry token={token} phone={phone} price={price} onSent={(to, now) => {
            keepNotice(token, undefined);
            setPhone(to);
            setStatus((s) => (s.state === "paid" ? s : now)); // a slow answer can come after the payment did
          }} />
          {till && <PaidByHand token={token} till={till} price={price} claimed={claimed} />}
        </>
      )}
    </div>
  );
}

function Ready({ token, left, email, onDownload }: { token: string; left: number; email: string; onDownload: () => void }) {
  return (
    <div>
      <p className="text-xl font-bold">Your template is ready</p>
      {left > 0
        // Counted after the click is over: the last one changes this link, and the browser would follow the new address.
        ? <a href={`/api/download/${token}`} onClick={() => setTimeout(onDownload)} className={`${button} mt-4`}>Download the Excel file</a>
        : <a href="/downloads" className={`${button} mt-4`}>Get a new link</a>}
      <p className="mt-3 text-muted">
        {left > 0 ? `You can download it ${left} more ${left === 1 ? "time" : "times"} from this page.` : "This link has run out."} We also emailed the link to {email}.
      </p>
      <h2 className="mt-8 font-bold">When you open it</h2>
      <ol className="mt-2 list-decimal space-y-1 pl-5 text-muted">
        <li>If Excel shows a yellow bar at the top, press Enable Editing.</li>
        <li>Read the Start here sheet.</li>
        <li>Keep a clean copy before you start typing.</li>
      </ol>
    </div>
  );
}

function Retry({ token, phone, price, onSent }: { token: string; phone: string; price: string; onSent: (phone: string, now: Status) => void }) {
  const { post, busy, problem } = usePost<Status>(`/api/orders/${token}/prompt`);
  return (
    <form className="space-y-4" onSubmit={async (e) => {
      e.preventDefault();
      const to = String(new FormData(e.currentTarget).get("phone"));
      const now = await post({ phone: to });
      if (now) onSent(to, now);
    }}>
      <Field label="M-Pesa number" name="phone" type="tel" inputMode="tel" autoComplete="tel" defaultValue={phone} required />
      <Problem>{problem}</Problem>
      <button className={button} disabled={busy}>{busy ? "Sending the prompt…" : `Send the ${price} prompt again`}</button>
    </form>
  );
}

function PaidByHand({ token, till, price, claimed }: { token: string; till: string; price: string; claimed: boolean }) {
  const { post, busy, problem } = usePost(`/api/orders/${token}/claim`);
  const [sent, setSent] = useState(claimed);
  if (sent) {
    return (
      <div className="rounded-md bg-brand-soft p-5">
        <p>Thank you. We will check your M-Pesa code and email your download link.</p>
        <button type="button" className="mt-3 font-bold text-brand underline" onClick={() => setSent(false)}>I typed the wrong code</button>
      </div>
    );
  }
  return (
    <form className="space-y-4 border-t border-line pt-6" onSubmit={async (e) => {
      e.preventDefault();
      if (await post({ code: String(new FormData(e.currentTarget).get("code")) })) setSent(true);
    }}>
      <div>
        <h2 className="text-lg font-bold">No prompt on your phone?</h2>
        <p className="mt-1 text-muted">Pay {price} to Till <strong className="text-ink tabular-nums">{till}</strong> (Lipa na M-Pesa, Buy Goods), then type the code from your M-Pesa message. We check it by hand, so the link takes a little longer.</p>
      </div>
      <Field label="M-Pesa code" name="code" autoCapitalize="characters" autoComplete="off" maxLength={12} placeholder="TLU4AB12CD" required />
      <Problem>{problem}</Problem>
      <button className={quietButton} disabled={busy}>{busy ? "Sending…" : "Send my code"}</button>
    </form>
  );
}
