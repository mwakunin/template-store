"use client";

import { useState } from "react";

export const button =
  "inline-flex w-full items-center justify-center rounded-md bg-brand px-5 py-3 text-base font-bold text-white hover:bg-brand-dark disabled:opacity-60";
export const quietButton =
  "inline-flex w-full items-center justify-center rounded-md border border-brand px-5 py-3 text-base font-bold text-brand hover:bg-brand-soft disabled:opacity-60";

export function Field({ label, hint, ...input }: { label: string; hint?: string } & React.InputHTMLAttributes<HTMLInputElement>) {
  return (
    <label className="block">
      <span className="font-semibold">{label}</span>
      {hint && <span className="block text-sm text-muted">{hint}</span>}
      <input {...input} className="mt-1.5 block w-full rounded-sm border border-[#8d9c94] bg-cell px-3 py-2.5 text-base" />
    </label>
  );
}

export const Problem = ({ children }: { children?: React.ReactNode }) => (
  <p role="alert" className={children ? "rounded-sm bg-alert-soft px-3 py-2 text-alert" : "hidden"}>{children}</p>
);

/** Posts JSON and keeps track of whether it is busy and what went wrong. */
export function usePost<T>(url: string) {
  const [busy, setBusy] = useState(false);
  const [problem, setProblem] = useState<string>();
  async function post(body: object): Promise<T | undefined> {
    setBusy(true);
    setProblem(undefined);
    try {
      const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
      const data = await res.json();
      if (!res.ok) { setProblem(data.error); return undefined; }
      return data as T;
    } catch {
      setProblem("We could not reach the store. Check your internet and try again.");
      return undefined;
    } finally {
      setBusy(false);
    }
  }
  return { post, busy, problem };
}
