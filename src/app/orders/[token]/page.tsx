import type { Metadata } from "next";
import { notFound } from "next/navigation";
import { formatKes } from "@/lib/catalog";
import { env } from "@/lib/env";
import { maskPhone } from "@/lib/mpesa/phone";
import { orderNumber, orderState } from "@/lib/orders";
import { OrderPanel } from "./panel";

export const metadata: Metadata = { title: "Your order", robots: { index: false } };

export default async function OrderPage({ params }: { params: Promise<{ token: string }> }) {
  const { token } = await params;
  const found = await orderState(token);
  if (!found) notFound();
  const { order, state } = found;
  return (
    <div className="mx-auto max-w-xl px-5 pt-12">
      <h1 className="text-3xl font-bold tracking-tight">{order.productName}</h1>
      <p className="mt-2 text-muted">Order {orderNumber(order)}, {formatKes(order.amountCents)}</p>
      <OrderPanel
        token={token}
        first={{ state, downloadsLeft: order.downloadsLeft }}
        email={order.email}
        phone={order.phone ? `0${order.phone.slice(3)}` : ""}
        shownPhone={order.phone ? maskPhone(order.phone) : ""}
        price={formatKes(order.amountCents)}
        till={env().MPESA_TILL_DISPLAY}
        claimed={Boolean(order.claimedCode)}
      />
    </div>
  );
}
