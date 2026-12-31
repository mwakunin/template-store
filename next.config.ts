import type { NextConfig } from "next";

const config: NextConfig = {
  poweredByHeader: false,
  // The files for sale are read from disk, so they must travel with the server build.
  // The order routes look for them too, before asking anyone to pay.
  outputFileTracingIncludes: { "/api/{download,orders}/**": ["./private/templates/**"], "/api/orders": ["./private/templates/**"] },
  headers: async () => [
    {
      source: "/:path*",
      headers: [
        { key: "X-Content-Type-Options", value: "nosniff" },
        { key: "X-Frame-Options", value: "DENY" },
        // An order's address is its key, so it must not leak to other sites.
        { key: "Referrer-Policy", value: "same-origin" },
      ],
    },
    { source: "/orders/:path*", headers: [{ key: "X-Robots-Tag", value: "noindex" }] },
  ],
};

export default config;
