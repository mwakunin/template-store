import type { Metadata } from "next";
import { ResendForm } from "./resend-form";

export const metadata: Metadata = { title: "Get my downloads" };

export default function DownloadsPage() {
  return (
    <div className="mx-auto max-w-xl px-5 pt-12">
      <h1 className="text-3xl font-bold tracking-tight">Get my downloads</h1>
      <p className="mt-3 mb-8 text-muted">Type the email you used. We will send new links for every template you have, in its newest version if you got it in the last 12 months.</p>
      <ResendForm />
    </div>
  );
}
