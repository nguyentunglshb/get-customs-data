import assert from "node:assert/strict"
import test from "node:test"
import {
  buildPageBody,
  normalizeExportRequest,
  TRANSPORT_TYPE_OPTIONS,
} from "../lib/registration-export"

test("transport options expose all supported labels", () => {
  assert.deepEqual(
    TRANSPORT_TYPE_OPTIONS.map((option) => option.value),
    [0, 1, 2, 3, 4, 5],
  )
})

test("normalizes export request and keeps selected transport types", () => {
  const request = normalizeExportRequest({
    url: "https://cuakhauso.langson.gov.vn/api/registration-transport/gate/with-role",
    method: "POST",
    headers: {
      authorization: "Bearer REDACTED_TOKEN",
      "content-type": "application/json",
    },
    body: {
      gateId: "cff45a10-a650-47bc-922d-5d6387c43bd3",
      isPaging: true,
      pageNumber: 1,
      pageSize: 100,
      CompanyPayName: "",
      fromDate: "2026-06-01",
      toDate: "2026-06-30",
      orderbyCreate: false,
      StepCheck: false,
      RegistrationTransportStep: 0,
      typeRegistrationTransport: [0, 1, 2],
      extraServerFlag: "kept",
    },
  })

  assert.deepEqual(request.typeRegistrationTransport, [0, 1, 2])
  assert.equal(request.extraBody.extraServerFlag, "kept")
})

test("buildPageBody preserves unknown fields and overrides paging and transport selection", () => {
  const request = normalizeExportRequest({
    url: "https://example.test/api",
    method: "POST",
    headers: {},
    body: {
      gateId: "gate-1",
      fromDate: "2026-06-01",
      toDate: "2026-06-30",
      pageNumber: 9,
      pageSize: 5,
      typeRegistrationTransport: [0, 1, 2, 3, 4, 5],
      extraServerFlag: "kept",
    },
    typeRegistrationTransport: [0, 1, 2],
  })

  assert.deepEqual(buildPageBody(request, 4), {
    extraServerFlag: "kept",
    gateId: "gate-1",
    fromDate: "2026-06-01",
    toDate: "2026-06-30",
    isPaging: true,
    pageNumber: 4,
    pageSize: 100,
    typeRegistrationTransport: [0, 1, 2],
  })
})

test("rejects missing URL, invalid dates, and empty transport selection", () => {
  assert.throws(
    () =>
      normalizeExportRequest({
        url: "",
        method: "POST",
        headers: {},
        body: { fromDate: "2026-06-01", toDate: "2026-06-30", typeRegistrationTransport: [0] },
      }),
    /API URL is required/,
  )

  assert.throws(
    () =>
      normalizeExportRequest({
        url: "https://example.test/api",
        method: "POST",
        headers: {},
        body: { fromDate: "06-01-2026", toDate: "2026-06-30", typeRegistrationTransport: [0] },
      }),
    /fromDate must use YYYY-MM-DD/,
  )

  assert.throws(
    () =>
      normalizeExportRequest({
        url: "https://example.test/api",
        method: "POST",
        headers: {},
        body: { fromDate: "2026-06-01", toDate: "2026-06-30", typeRegistrationTransport: [] },
      }),
    /Select at least one transport type/,
  )
})
