/** The Microsoft sign-in routes: what is asked for, and that the scope survives the round trip. */
import { expect, it } from "vitest";
import { sign, verify } from "../src/crypto";
import { CONTACTS_SCOPE, SCOPES } from "../src/graph";

it("the signed sign-in cookie keeps scopes, dots and spaces included", async () => {
	const v = `state|verifier||contacts|${SCOPES} ${CONTACTS_SCOPE}`;
	expect(await verify("a-secret-0123456789", await sign("a-secret-0123456789", v))).toBe(v);
	expect(await verify("another-secret-0123", await sign("a-secret-0123456789", v))).toBeNull();
});
