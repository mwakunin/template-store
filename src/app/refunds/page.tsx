import type { Metadata } from "next";
import { PlainPage } from "@/components/plain-page";

export const metadata: Metadata = { title: "Refunds" };

export default function RefundsPage() {
  return (
    <PlainPage title="Refunds" sections={[
      ["When we refund you", [
        "The file doesn't work as described, you tell us within 7 days, and we can't fix it.",
        "You paid twice for the same order. We refund the extra payment.",
      ]],
      ["How it works", [
        "Reply to your download email with your order number and what went wrong.",
        "We send the money to the M-Pesa number that paid.",
      ]],
      ["Before you buy", ["Look inside each template on its page. It shows the real sheets.", "Try a free template first to check that our files open well on your computer."]],
    ]} />
  );
}
