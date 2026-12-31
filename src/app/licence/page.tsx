import type { Metadata } from "next";
import { PlainPage } from "@/components/plain-page";

export const metadata: Metadata = { title: "Licence" };

export default function LicencePage() {
  return (
    <PlainPage title="Licence" sections={[
      ["Paid templates", [
        "Use the file in one business, with as many staff as you like.",
        "Change it to suit that business, and keep copies as backups.",
        "Don't sell it, give it away or share it outside that business, changed or not.",
        "Get every new version free for 12 months.",
      ]],
      ["Free templates", ["Use them in any business.", "Change them to suit you.", "Don't sell them."]],
      ["What a template can't do", [
        "Templates are tools, not tax, legal or accounting advice.",
        "Tax rates are right on the date shown in the file. Check important figures with your accountant or KRA.",
      ]],
    ]} />
  );
}
