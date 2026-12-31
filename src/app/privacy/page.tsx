import type { Metadata } from "next";
import { PlainPage } from "@/components/plain-page";

export const metadata: Metadata = { title: "Privacy" };

export default function PrivacyPage() {
  return (
    <PlainPage title="Privacy" sections={[
      ["What we keep", [
        "Your email, so we can send your download links.",
        "Your phone number and M-Pesa code, if you pay, so we can match your payment.",
        "What you ordered, and when.",
        "A scrambled form of your internet address, to stop abuse. We can't turn it back into the address.",
      ]],
      ["What we don't see", ["Your M-Pesa PIN. You type it on your own phone.", "Anything you type into a template. The file stays on your computer."]],
      ["Who else handles it", ["Safaricom, to take your payment.", "Our email and hosting providers, to send your links and run this site."]],
      ["Your choices", [
        "We only send news if you tick the box.",
        "Reply to any of our emails to see, correct or delete what we keep. We must keep payment records for as long as tax law requires.",
      ]],
    ]} />
  );
}
