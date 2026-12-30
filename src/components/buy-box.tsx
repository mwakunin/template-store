"use client";

import { useRouter } from "next/navigation";
import { useState } from "react";
import { button, Field, Problem, usePost } from "./form";
import { keepNotice } from "./notice";

export function BuyBox({ slug, price, free }: { slug: string; price: string; free: boolean }) {
  const router = useRouter();
  const { post, busy, problem } = usePost<{ token: string; notice?: string }>("/api/orders");
  const [leaving, setLeaving] = useState(false);

  async function submit(e: React.FormEvent<HTMLFormElement>) {
    e.preventDefault();
    const form = new FormData(e.currentTarget);
    const order = await post({
      slug,
      email: String(form.get("email") ?? ""),
      ...(free ? {} : { phone: String(form.get("phone") ?? "") }),
      wantsNews: form.get("news") === "on",
    });
    if (order) {
      setLeaving(true);
      keepNotice(order.token, order.notice);
      router.push(`/orders/${order.token}`);
    }
  }

  const working = busy || leaving;
  return (
    <form onSubmit={submit} className="space-y-4 rounded-md border border-line p-5">
      <p className="text-3xl font-bold tabular-nums">{price}</p>
      {!free && <Field label="M-Pesa number" name="phone" type="tel" autoComplete="tel" inputMode="tel" placeholder="0712 345 678" required />}
      <Field label="Email" hint="We send your download link here" name="email" type="email" autoComplete="email" required />
      <label className="flex items-start gap-2.5 text-sm">
        <input type="checkbox" name="news" className="mt-1 size-4 accent-brand" />
        <span>Tell me about new templates and when a tax rate changes</span>
      </label>
      <Problem>{problem}</Problem>
      <button className={button} disabled={working}>
        {free ? (working ? "Getting your file…" : "Get the free template") : working ? "Sending the prompt…" : `Pay ${price} with M-Pesa`}
      </button>
      <p className="text-sm text-muted">
        {free ? "Free to use in any business." : "You get a prompt on your phone. Enter your M-Pesa PIN there and the download opens on the next page."}
      </p>
    </form>
  );
}
