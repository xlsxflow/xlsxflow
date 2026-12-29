// Checks the licence service against a stand-in for Polar: node worker/check.ts (Node 24 or later)
import assert from "node:assert/strict";
import { generateKeyPairSync, verify } from "node:crypto";
import worker from "./index.ts";

const { publicKey, privateKey } = generateKeyPairSync("ed25519");
const env = {
  ASSETS: { fetch: async () => new Response("asset") },
  POLAR_ACCESS_TOKEN: "test", POLAR_PRODUCT_ID: "product",
  LICENSE_PRIVATE_KEY: privateKey.export({ type: "pkcs8", format: "der" }).toString("base64"),
};
const ID = "3f2a9c1e-0000-4000-8000-000000000001", CHECKOUT = "3f2a9c1e-0000-4000-8000-000000000002";
const paid = { id: ID, checkout_id: CHECKOUT, created_at: "2026-10-10T08:00:00Z", customer: { email: "Buyer@example.com" }, product_id: "product", status: "paid" };

async function ask(body: object, status: number, polar: unknown) {
  globalThis.fetch = async () => Response.json(polar, { status });
  const res = await worker.fetch(new Request("https://site.test/api/licence", {
    method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body),
  }), env);
  return await res.json() as { success: boolean; license?: string; error?: string; pending?: boolean };
}
const byOrder = { orderId: ID, email: "buyer@example.com" };

for (const [body, reply] of [[byOrder, paid], [{ checkoutId: CHECKOUT }, { items: [paid] }]] as const) {
  const { license } = await ask(body, 200, reply);
  const [payload, signature] = license!.split(".");
  assert(verify(null, Buffer.from(payload), publicKey, Buffer.from(signature, "base64url")));
  // The order's date, however late the key is asked for
  assert.deepEqual(JSON.parse(Buffer.from(payload, "base64url").toString()), { orderId: ID, tier: "pro", issuedAt: "2026-10-10T08:00:00.000Z" });
}
assert.match((await ask({ ...byOrder, email: "other@example.com" }, 200, paid)).error!, /not found/);
assert.match((await ask(byOrder, 404, {})).error!, /not found/);
assert.match((await ask(byOrder, 200, { ...paid, status: "refunded" })).error!, /refunded/);
assert.match((await ask(byOrder, 200, { ...paid, product_id: "other" })).error!, /not for XlsxFlow Pro/);
assert.equal((await ask({ checkoutId: CHECKOUT }, 200, { items: [] })).pending, true);
console.error = () => {}; // the two below log their cause
assert.match((await ask(byOrder, 401, {})).error!, /our side/);
assert.match((await ask(byOrder, 200, { ...paid, created_at: null })).error!, /our side/);
console.log("Licence service: all checks passed");
