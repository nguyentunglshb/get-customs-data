import assert from "node:assert/strict"
import test from "node:test"
import { parseCurlCommand } from "../lib/curl"

test("parses URL, headers, cookie, and JSON body from Windows caret curl", () => {
  const input = `curl ^"https://cuakhauso.langson.gov.vn/api/registration-transport/gate/with-role^" ^
  -H ^"authorization: Bearer REDACTED_TOKEN^" ^
  -H ^"content-type: application/json^" ^
  -b ^"refreshToken=REDACTED_COOKIE; refresh-token=REDACTED_COOKIE^" ^
  --data-raw ^"^{^\\^"gateId^\\^":^\\^"cff45a10-a650-47bc-922d-5d6387c43bd3^\\^",^\\^"isPaging^\\^":true,^\\^"pageNumber^\\^":1,^\\^"pageSize^\\^":100,^\\^"fromDate^\\^":^\\^"2026-06-01^\\^",^\\^"toDate^\\^":^\\^"2026-06-30^\\^",^\\^"typeRegistrationTransport^\\^":^[0,1,2,3,4,5^]^}^"`

  const parsed = parseCurlCommand(input)

  assert.equal(parsed.url, "https://cuakhauso.langson.gov.vn/api/registration-transport/gate/with-role")
  assert.equal(parsed.method, "POST")
  assert.equal(parsed.headers.authorization, "Bearer REDACTED_TOKEN")
  assert.equal(parsed.headers["content-type"], "application/json")
  assert.equal(parsed.headers.cookie, "refreshToken=REDACTED_COOKIE; refresh-token=REDACTED_COOKIE")
  assert.deepEqual(JSON.parse(parsed.body).typeRegistrationTransport, [0, 1, 2, 3, 4, 5])
})

test("parses transport types from a compact body", () => {
  const input = `curl "https://example.test/api" -H "content-type: application/json" --data-raw "{\\"typeRegistrationTransport\\":[0,1,2]}"`

  const parsed = parseCurlCommand(input)

  assert.equal(parsed.method, "POST")
  assert.deepEqual(JSON.parse(parsed.body).typeRegistrationTransport, [0, 1, 2])
})

test("uses explicit request method when present", () => {
  const parsed = parseCurlCommand(`curl "https://example.test/api" -X PUT -H "accept: application/json"`)

  assert.equal(parsed.method, "PUT")
  assert.equal(parsed.headers.accept, "application/json")
})
