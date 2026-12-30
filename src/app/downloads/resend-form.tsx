"use client";

import { useState } from "react";
import { button, Field, Problem, usePost } from "@/components/form";

export function ResendForm() {
  const { post, busy, problem } = usePost("/api/resend");
  const [sent, setSent] = useState(false);
  if (sent) {
    return (
      <p role="status" className="rounded-md bg-brand-soft p-5">
        If that email has any templates, the links are on their way. Look in your spam folder too. If you asked in the last ten minutes, use the email we already sent.
      </p>
    );
  }
  return (
    <form className="space-y-4" onSubmit={async (e) => {
      e.preventDefault();
      if (await post({ email: String(new FormData(e.currentTarget).get("email")) })) setSent(true);
    }}>
      <Field label="Email" name="email" type="email" autoComplete="email" required />
      <Problem>{problem}</Problem>
      <button className={button} disabled={busy}>{busy ? "Sending…" : "Email my links"}</button>
    </form>
  );
}
