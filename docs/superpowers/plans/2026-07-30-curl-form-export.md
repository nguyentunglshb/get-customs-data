# Curl Form Export Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Next app screen where users paste a customs-site curl command, apply its params into an editable form, select `typeRegistrationTransport` values with checkboxes, and export the resulting paginated data to Excel.

**Architecture:** Browser code parses the pasted curl and hydrates the editable form for immediate feedback. A Next App Router `POST` Route Handler receives the normalized request, validates it, fetches all pages from the customs API, and returns an `.xlsx` file generated from the formatting logic in `excel.ts`.

**Tech Stack:** Next 16.2.12 App Router, React 19.2.4, TypeScript 5, Tailwind CSS 4, Node test runner through `tsx`, and `xlsx`.

## Global Constraints

- Read relevant guides in `node_modules/next/dist/docs/` before writing App Router, Client Component, or Route Handler code.
- Preserve user worktree changes: `app/favicon.ico`, `app/globals.css`, `app/layout.tsx`, and `app/page.tsx` are currently deleted; `excel.ts` is untracked.
- Do not commit live Authorization tokens or cookies from pasted curl examples.
- The checked `typeRegistrationTransport` values must come directly from the parsed curl body.
- Preserve unknown JSON body params in `extraBody` so export does not drop API fields.
- Export must force `isPaging: true`, `pageNumber`, and `pageSize` during pagination.
- Use the workbook columns, Vietnamese labels, formatting helpers, column widths, and autofilter behavior from `excel.ts`.

---

## File Structure

- Create `lib/curl.ts`: Parse Unix-style and Windows `cmd.exe` caret-escaped curl into URL, method, headers, cookie header, and body text.
- Create `lib/export-types.ts`: Shared request/body/transport types used by the UI, tests, and API route.
- Create `lib/registration-export.ts`: Transport labels, validation, API pagination, row formatting, and Excel workbook generation.
- Create `tests/curl.test.ts`: Unit tests for curl tokenization, header extraction, cookie extraction, and caret-escaped JSON parsing.
- Create `tests/registration-export.test.ts`: Unit tests for validation, body merging, checkbox override behavior, formatting helpers, and workbook output shape.
- Create `app/api/export/route.ts`: Next Route Handler that validates the normalized payload and returns the Excel download.
- Create `app/page.tsx`: Client page containing the curl textarea, apply action, editable form, transport checkboxes, and export/download action.
- Create `app/layout.tsx`: Minimal App Router root layout restored for the public route.
- Create `app/globals.css`: Global Tailwind import and restrained application styling.
- Modify `package.json`: Add `xlsx`, `tsx`, and `test` script.

---

### Task 1: Test Harness And Dependencies

**Files:**
- Modify: `package.json`
- Modify: `yarn.lock`

**Interfaces:**
- Consumes: existing Next/TypeScript package setup.
- Produces: `yarn test` running TypeScript tests with Node's built-in test runner via `tsx`.

- [x] **Step 1: Read required Next docs**

Read these files before writing code in later tasks:

```bash
sed -n '1,220p' node_modules/next/dist/docs/01-app/01-getting-started/05-server-and-client-components.md
sed -n '1,260p' node_modules/next/dist/docs/01-app/01-getting-started/15-route-handlers.md
sed -n '1,220p' node_modules/next/dist/docs/01-app/03-api-reference/03-file-conventions/page.md
```

- [x] **Step 2: Install runtime and test dependencies**

Run:

```bash
yarn add xlsx
yarn add -D tsx
```

Expected: `package.json` includes `xlsx` in `dependencies` and `tsx` in `devDependencies`; `yarn.lock` changes.

- [x] **Step 3: Add test script**

Modify `package.json` scripts to include:

```json
{
  "scripts": {
    "dev": "next dev",
    "build": "next build",
    "start": "next start",
    "lint": "eslint",
    "test": "node --import tsx --test"
  }
}
```

- [x] **Step 4: Verify test command works with no tests**

Run:

```bash
yarn test
```

Expected: the command exits successfully with zero tests or reports no matching test files without TypeScript loader errors.

- [x] **Step 5: Commit**

```bash
git add package.json yarn.lock
git commit -m "chore: add export test dependencies"
```

---

### Task 2: Curl Parser

**Files:**
- Create: `lib/curl.ts`
- Create: `tests/curl.test.ts`

**Interfaces:**
- Consumes: raw pasted curl text.
- Produces: `parseCurlCommand(input: string): ParsedCurl`
- Produces: `ParsedCurl = { url: string; method: string; headers: Record<string, string>; body: string }`

- [x] **Step 1: Write failing parser tests**

Create `tests/curl.test.ts`:

```ts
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
```

- [x] **Step 2: Run parser tests to verify failure**

Run:

```bash
yarn test tests/curl.test.ts
```

Expected: FAIL because `../lib/curl` does not exist.

- [x] **Step 3: Implement parser**

Create `lib/curl.ts`:

```ts
export type ParsedCurl = {
  url: string
  method: string
  headers: Record<string, string>
  body: string
}

const BODY_FLAGS = new Set(["--data", "--data-raw", "--data-binary", "--data-ascii", "-d"])

export function parseCurlCommand(input: string): ParsedCurl {
  const normalized = normalizeWindowsCurl(input)
  const tokens = tokenizeShellLike(normalized)
  const headers: Record<string, string> = {}
  let url = ""
  let method = ""
  let body = ""

  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index]
    const next = tokens[index + 1] ?? ""

    if (token === "curl") continue

    if ((token === "-X" || token === "--request") && next) {
      method = next.toUpperCase()
      index += 1
      continue
    }

    if ((token === "-H" || token === "--header") && next) {
      const separator = next.indexOf(":")
      if (separator > -1) {
        const key = next.slice(0, separator).trim().toLowerCase()
        const value = next.slice(separator + 1).trim()
        if (key) headers[key] = value
      }
      index += 1
      continue
    }

    if ((token === "-b" || token === "--cookie") && next) {
      headers.cookie = next
      index += 1
      continue
    }

    if (BODY_FLAGS.has(token) && next) {
      body = next
      if (!method) method = "POST"
      index += 1
      continue
    }

    if (!token.startsWith("-") && !url && token !== "\\") {
      url = token
    }
  }

  return {
    url,
    method: method || "GET",
    headers,
    body,
  }
}

function normalizeWindowsCurl(input: string): string {
  return input
    .replace(/\u00a0/g, " ")
    .replace(/\^\r?\n/g, " ")
    .replace(/\^/g, "")
}

function tokenizeShellLike(input: string): string[] {
  const tokens: string[] = []
  let current = ""
  let quote: '"' | "'" | null = null
  let escaped = false

  for (const char of input.trim()) {
    if (escaped) {
      current += char
      escaped = false
      continue
    }

    if (char === "\\" && quote !== "'") {
      escaped = true
      continue
    }

    if ((char === '"' || char === "'") && (!quote || quote === char)) {
      quote = quote ? null : char
      continue
    }

    if (!quote && /\s/.test(char)) {
      if (current) {
        tokens.push(current)
        current = ""
      }
      continue
    }

    current += char
  }

  if (escaped) current += "\\"
  if (current) tokens.push(current)

  return tokens
}
```

- [x] **Step 4: Run parser tests to verify pass**

Run:

```bash
yarn test tests/curl.test.ts
```

Expected: PASS.

- [x] **Step 5: Commit**

```bash
git add lib/curl.ts tests/curl.test.ts
git commit -m "feat: parse pasted curl commands"
```

---

### Task 3: Shared Export Types And Validation

**Files:**
- Create: `lib/export-types.ts`
- Create: `lib/registration-export.ts`
- Create: `tests/registration-export.test.ts`

**Interfaces:**
- Consumes: parsed body objects and user-edited form values.
- Produces: `TRANSPORT_TYPE_OPTIONS`
- Produces: `normalizeExportRequest(input: unknown): ExportRequest`
- Produces: `buildPageBody(request: ExportRequest, pageNumber: number): Record<string, unknown>`

- [x] **Step 1: Write failing validation and merge tests**

Create `tests/registration-export.test.ts`:

```ts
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
```

- [x] **Step 2: Run tests to verify failure**

Run:

```bash
yarn test tests/registration-export.test.ts
```

Expected: FAIL because `../lib/registration-export` does not exist.

- [x] **Step 3: Implement shared types**

Create `lib/export-types.ts`:

```ts
export type RegistrationTransportType = 0 | 1 | 2 | 3 | 4 | 5

export type ExportRequest = {
  url: string
  method: string
  headers: Record<string, string>
  gateId: string
  CompanyPayName: string
  fromDate: string
  toDate: string
  orderbyCreate: boolean
  StepCheck: boolean
  RegistrationTransportStep: number
  typeRegistrationTransport: RegistrationTransportType[]
  extraBody: Record<string, unknown>
}

export type GoodsDetail = {
  nameProduct: string | null
}

export type TransportGoods = {
  companyName: string | null
  numberHQ: string | null
  typeHQ: string | null
  datetimeCreateHQ: string | null
  registrationTransportGoodsDetails: GoodsDetail[]
}

export type TransportDetail = {
  licensePlate: string | null
  dedicatedLicensePlate: string | null
  numberOfContainer: string | null
  numberOfTrailer: string | null
  unloadingPlace: string | null
  vehicleType: { name: string | null } | null
}

export type ChangeVehicle = {
  licencePlateChange: string | null
}

export type TransportRegistration = {
  createDate: string | null
  numberOfDeclaration: string | null
  feePayingCompanyName: string | null
  totalWeight: number | null
  type: number | null
  isFinish: boolean | null
  isChangeVehicle: boolean | null
  confirmFinish: boolean | null
  importExportTypeChanges: string[] | null
  registrationTransportGoods: TransportGoods[]
  registrationTransportDetails: TransportDetail[]
  changeVehicles: ChangeVehicle[]
}

export type ApiResponse = {
  result: number
  message?: string
  data?: TransportRegistration[]
}
```

- [x] **Step 4: Implement validation and body merge**

Start `lib/registration-export.ts` with:

```ts
import type {
  ExportRequest,
  RegistrationTransportType,
} from "./export-types"

export const PAGE_SIZE = 100
export const BATCH_SIZE = 5

export const TRANSPORT_TYPE_OPTIONS: Array<{
  value: RegistrationTransportType
  label: string
}> = [
  { value: 0, label: "Nhập khẩu" },
  { value: 1, label: "Xuất khẩu" },
  { value: 2, label: "Xe tự hành" },
  { value: 3, label: "Xe sang Trung Quốc lấy hàng" },
  { value: 4, label: "Trung Quốc thực nhập" },
  { value: 5, label: "Trung Quốc thực xuất" },
]

const KNOWN_BODY_KEYS = new Set([
  "gateId",
  "isPaging",
  "pageNumber",
  "pageSize",
  "CompanyPayName",
  "fromDate",
  "toDate",
  "orderbyCreate",
  "StepCheck",
  "RegistrationTransportStep",
  "typeRegistrationTransport",
])

export function normalizeExportRequest(input: unknown): ExportRequest {
  if (!isRecord(input)) throw new Error("Request payload must be an object")

  const body = isRecord(input.body) ? input.body : {}
  const selectedTypes = readTransportTypes(input.typeRegistrationTransport ?? body.typeRegistrationTransport)
  const url = readString(input.url)
  const fromDate = readString(input.fromDate ?? body.fromDate)
  const toDate = readString(input.toDate ?? body.toDate)

  if (!url) throw new Error("API URL is required")
  if (fromDate && !isIsoDate(fromDate)) throw new Error("fromDate must use YYYY-MM-DD")
  if (toDate && !isIsoDate(toDate)) throw new Error("toDate must use YYYY-MM-DD")
  if (selectedTypes.length === 0) throw new Error("Select at least one transport type")

  return {
    url,
    method: readString(input.method || "POST").toUpperCase(),
    headers: normalizeHeaders(input.headers),
    gateId: readString(input.gateId ?? body.gateId),
    CompanyPayName: readString(input.CompanyPayName ?? body.CompanyPayName),
    fromDate,
    toDate,
    orderbyCreate: readBoolean(input.orderbyCreate ?? body.orderbyCreate),
    StepCheck: readBoolean(input.StepCheck ?? body.StepCheck),
    RegistrationTransportStep: readNumber(input.RegistrationTransportStep ?? body.RegistrationTransportStep),
    typeRegistrationTransport: selectedTypes,
    extraBody: readExtraBody(body),
  }
}

export function buildPageBody(request: ExportRequest, pageNumber: number): Record<string, unknown> {
  return {
    ...request.extraBody,
    gateId: request.gateId,
    CompanyPayName: request.CompanyPayName,
    fromDate: request.fromDate,
    toDate: request.toDate,
    orderbyCreate: request.orderbyCreate,
    StepCheck: request.StepCheck,
    RegistrationTransportStep: request.RegistrationTransportStep,
    isPaging: true,
    pageNumber,
    pageSize: PAGE_SIZE,
    typeRegistrationTransport: request.typeRegistrationTransport,
  }
}

function normalizeHeaders(value: unknown): Record<string, string> {
  if (!isRecord(value)) return {}
  return Object.fromEntries(
    Object.entries(value).map(([key, headerValue]) => [key.toLowerCase(), readString(headerValue)]),
  )
}

function readExtraBody(body: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(body).filter(([key]) => !KNOWN_BODY_KEYS.has(key)))
}

function readTransportTypes(value: unknown): RegistrationTransportType[] {
  if (!Array.isArray(value)) return []
  const allowed = new Set(TRANSPORT_TYPE_OPTIONS.map((option) => option.value))
  return value.filter((item): item is RegistrationTransportType => allowed.has(item as RegistrationTransportType))
}

function readString(value: unknown): string {
  return typeof value === "string" ? value : ""
}

function readBoolean(value: unknown): boolean {
  return value === true
}

function readNumber(value: unknown): number {
  return typeof value === "number" && Number.isFinite(value) ? value : 0
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value)
}

function isIsoDate(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value)
}
```

- [x] **Step 5: Run tests to verify pass**

Run:

```bash
yarn test tests/registration-export.test.ts
```

Expected: PASS.

- [x] **Step 6: Commit**

```bash
git add lib/export-types.ts lib/registration-export.ts tests/registration-export.test.ts
git commit -m "feat: normalize customs export requests"
```

---

### Task 4: Excel Formatting And API Fetch Pagination

**Files:**
- Modify: `lib/registration-export.ts`
- Modify: `tests/registration-export.test.ts`

**Interfaces:**
- Consumes: `ExportRequest`, `TransportRegistration[]`, `fetch`-compatible function.
- Produces: `formatDateTime(value: string | null | undefined): string`
- Produces: `registrationsToRows(data: TransportRegistration[]): Array<Record<string, string | number>>`
- Produces: `createWorkbookBuffer(data: TransportRegistration[]): Buffer`
- Produces: `fetchAllRegistrations(request: ExportRequest, fetcher?: typeof fetch): Promise<TransportRegistration[]>`

- [x] **Step 1: Add failing formatting and pagination tests**

Append to `tests/registration-export.test.ts`:

```ts
import {
  createWorkbookBuffer,
  fetchAllRegistrations,
  formatDateTime,
  registrationsToRows,
} from "../lib/registration-export"

test("formats rows using the excel.ts column labels", () => {
  const rows = registrationsToRows([
    {
      createDate: "2026-06-01T08:09:10",
      numberOfDeclaration: "DECL-1",
      feePayingCompanyName: "Company A",
      totalWeight: 12.5,
      type: 0,
      isFinish: true,
      isChangeVehicle: false,
      confirmFinish: true,
      importExportTypeChanges: ["A12"],
      registrationTransportGoods: [
        {
          companyName: "Goods Co",
          numberHQ: "HQ-1",
          typeHQ: "E42",
          datetimeCreateHQ: "2026-06-02T01:02:03",
          registrationTransportGoodsDetails: [{ nameProduct: "Banana" }],
        },
      ],
      registrationTransportDetails: [
        {
          licensePlate: "12A-34567",
          dedicatedLicensePlate: null,
          numberOfContainer: "CONT-1",
          numberOfTrailer: "MOOC-1",
          unloadingPlace: "Lang Son",
          vehicleType: { name: "Truck" },
        },
      ],
      changeVehicles: [{ licencePlateChange: "99C-00001" }],
    },
  ])

  assert.equal(rows[0].STT, 1)
  assert.equal(rows[0]["Ngày tạo"], "01/06/2026 08:09:10")
  assert.equal(rows[0]["Loại tờ khai"], "Nhập khẩu")
  assert.equal(rows[0]["Trạng thái"], "Đã hoàn thành")
  assert.equal(rows[0]["LLCN xác nhận"], "Có")
  assert.equal(rows[0]["Hàng hóa"], "Banana")
})

test("creates a non-empty workbook buffer", () => {
  const buffer = createWorkbookBuffer([])

  assert.ok(Buffer.isBuffer(buffer))
  assert.ok(buffer.byteLength > 100)
})

test("fetches pages until a short page is returned", async () => {
  const requestedPages: number[] = []
  const request = normalizeExportRequest({
    url: "https://example.test/api",
    method: "POST",
    headers: { authorization: "Bearer REDACTED_TOKEN" },
    body: { typeRegistrationTransport: [0] },
  })

  const fetcher: typeof fetch = async (_url, init) => {
    const body = JSON.parse(String(init?.body))
    requestedPages.push(body.pageNumber)
    return Response.json({
      result: 1,
      data: body.pageNumber === 1 ? Array.from({ length: 100 }, () => emptyRegistration()) : [],
    })
  }

  const rows = await fetchAllRegistrations(request, fetcher)

  assert.equal(rows.length, 100)
  assert.deepEqual(requestedPages, [1, 2, 3, 4, 5])
})

function emptyRegistration() {
  return {
    createDate: null,
    numberOfDeclaration: null,
    feePayingCompanyName: null,
    totalWeight: null,
    type: null,
    isFinish: null,
    isChangeVehicle: null,
    confirmFinish: null,
    importExportTypeChanges: null,
    registrationTransportGoods: [],
    registrationTransportDetails: [],
    changeVehicles: [],
  }
}
```

- [x] **Step 2: Run tests to verify failure**

Run:

```bash
yarn test tests/registration-export.test.ts
```

Expected: FAIL because the export and fetch functions are not implemented.

- [x] **Step 3: Implement formatting, workbook, and fetch functions**

Extend `lib/registration-export.ts` with code adapted from `excel.ts`:

```ts
import XLSX from "xlsx"
import type { ApiResponse, TransportRegistration } from "./export-types"

export async function fetchAllRegistrations(
  request: ExportRequest,
  fetcher: typeof fetch = fetch,
): Promise<TransportRegistration[]> {
  const allData: TransportRegistration[] = []
  let currentPage = 1

  while (true) {
    const pageNumbers = Array.from({ length: BATCH_SIZE }, (_, index) => currentPage + index)
    const pages = await Promise.all(pageNumbers.map((pageNumber) => fetchPage(request, pageNumber, fetcher)))
    let reachedLastPage = false

    for (let index = 0; index < pages.length; index += 1) {
      const rows = pages[index] ?? []
      allData.push(...rows)

      if (rows.length < PAGE_SIZE) {
        reachedLastPage = true
        break
      }
    }

    if (reachedLastPage) return allData
    currentPage += BATCH_SIZE
  }
}

async function fetchPage(
  request: ExportRequest,
  pageNumber: number,
  fetcher: typeof fetch,
): Promise<TransportRegistration[]> {
  const response = await fetcher(request.url, {
    method: request.method || "POST",
    headers: {
      ...request.headers,
      "content-type": request.headers["content-type"] || "application/json",
    },
    body: JSON.stringify(buildPageBody(request, pageNumber)),
  })
  const json = (await response.json()) as ApiResponse

  if (!response.ok || json.result !== 1) {
    throw new Error(`Trang ${pageNumber}: ${json.message || `HTTP ${response.status}`}`)
  }

  return json.data ?? []
}

export function registrationsToRows(data: TransportRegistration[]): Array<Record<string, string | number>> {
  return data.map((registration, index) => {
    const goods = registration.registrationTransportGoods ?? []
    const vehicles = registration.registrationTransportDetails ?? []
    const changeVehicles = registration.changeVehicles ?? []

    return {
      STT: index + 1,
      "Ngày tạo": formatDateTime(registration.createDate),
      "Mã tờ khai phí": registration.numberOfDeclaration ?? "",
      "Số tờ khai Hải quan": uniqueValues(goods.map((item) => item.numberHQ)),
      "Công ty nộp phí": registration.feePayingCompanyName ?? "",
      "Hàng hóa": uniqueValues(goods.flatMap((item) => (item.registrationTransportGoodsDetails ?? []).map((detail) => detail.nameProduct))),
      "Tổng trọng lượng(Tấn)": registration.totalWeight ?? "",
      "Loại tờ khai": transportTypeLabel(registration.type),
      "Trạng thái": finishStatus(registration.isFinish),
      "LLCN xác nhận": yesNo(registration.confirmFinish),
      "Biển số xe": uniqueValues(vehicles.map((item) => item.licensePlate)),
      "Biển số xe chuyên trách": uniqueValues(vehicles.map((item) => item.dedicatedLicensePlate)),
      "Biển số xe sang tải": uniqueValues(changeVehicles.map((item) => item.licencePlateChange)),
      "Loại hình xe": uniqueValues(vehicles.map((item) => item.vehicleType?.name)),
      "Số container": uniqueValues(vehicles.map((item) => item.numberOfContainer)),
      "Số mooc": uniqueValues(vehicles.map((item) => item.numberOfTrailer)),
      "Doanh nghiệp tờ khai HQ": uniqueValues(goods.map((item) => item.companyName)),
      "Loại hình hải quan": uniqueValues(goods.map((item) => item.typeHQ)),
      "Loại hình XNK": uniqueValues(registration.importExportTypeChanges ?? []),
      "Ngày đăng ký tờ khai Hải quan": uniqueValues(goods.map((item) => formatDateTime(item.datetimeCreateHQ))),
      "Địa điểm dỡ hàng": uniqueValues(vehicles.map((item) => item.unloadingPlace)),
    }
  })
}

export function createWorkbookBuffer(data: TransportRegistration[]): Buffer {
  const worksheet = XLSX.utils.json_to_sheet(registrationsToRows(data))
  worksheet["!cols"] = [
    { wch: 12 }, { wch: 20 }, { wch: 22 }, { wch: 25 }, { wch: 18 },
    { wch: 45 }, { wch: 22 }, { wch: 16 }, { wch: 20 }, { wch: 16 },
    { wch: 20 }, { wch: 25 }, { wch: 22 }, { wch: 45 }, { wch: 25 },
    { wch: 18 }, { wch: 40 }, { wch: 22 }, { wch: 25 }, { wch: 28 },
    { wch: 40 },
  ]
  worksheet["!autofilter"] = { ref: worksheet["!ref"] ?? "A1:U1" }

  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, worksheet, "Dữ liệu")
  return XLSX.write(workbook, { type: "buffer", bookType: "xlsx" }) as Buffer
}

export function formatDateTime(value: string | null | undefined): string {
  if (!value) return ""
  const [date = "", time = ""] = value.split("T")
  const [year, month, day] = date.split("-")
  if (!year || !month || !day) return value
  return `${day}/${month}/${year}${time ? ` ${time.slice(0, 8)}` : ""}`
}

function uniqueValues(values: Array<string | null | undefined>): string {
  return [...new Set(values.map((value) => value?.trim()).filter(Boolean))].join("\n")
}

function transportTypeLabel(value: number | null | undefined): string {
  return TRANSPORT_TYPE_OPTIONS.find((option) => option.value === value)?.label ?? ""
}

function finishStatus(value: boolean | null | undefined): string {
  if (value == null) return ""
  return value ? "Đã hoàn thành" : "Chưa hoàn thành"
}

function yesNo(value: boolean | null | undefined): string {
  if (value == null) return ""
  return value ? "Có" : "Không"
}
```

- [x] **Step 4: Run tests to verify pass**

Run:

```bash
yarn test tests/registration-export.test.ts
```

Expected: PASS.

- [x] **Step 5: Commit**

```bash
git add lib/registration-export.ts tests/registration-export.test.ts
git commit -m "feat: generate customs export workbook"
```

---

### Task 5: Export Route Handler

**Files:**
- Create: `app/api/export/route.ts`
- Modify: `tests/registration-export.test.ts`

**Interfaces:**
- Consumes: `normalizeExportRequest`, `fetchAllRegistrations`, `createWorkbookBuffer`.
- Produces: `POST(request: Request): Promise<Response>` at `/api/export`.

- [x] **Step 1: Add route helper behavior tests**

Add this test to `tests/registration-export.test.ts` to lock filename behavior used by the route:

```ts
import { exportFilename } from "../lib/registration-export"

test("creates dated Vietnamese export filename", () => {
  assert.equal(
    exportFilename(new Date("2026-07-30T00:00:00Z")),
    "du-lieu-dang-ky-van-tai-2026-07-30.xlsx",
  )
})
```

- [x] **Step 2: Implement filename helper**

Add to `lib/registration-export.ts`:

```ts
export function exportFilename(date = new Date()): string {
  return `du-lieu-dang-ky-van-tai-${date.toISOString().slice(0, 10)}.xlsx`
}
```

- [x] **Step 3: Run tests**

Run:

```bash
yarn test tests/registration-export.test.ts
```

Expected: PASS.

- [x] **Step 4: Implement route**

Create `app/api/export/route.ts`:

```ts
import {
  createWorkbookBuffer,
  exportFilename,
  fetchAllRegistrations,
  normalizeExportRequest,
} from "../../../lib/registration-export"

export async function POST(request: Request): Promise<Response> {
  try {
    const payload = await request.json()
    const exportRequest = normalizeExportRequest(payload)
    const registrations = await fetchAllRegistrations(exportRequest)
    const workbook = createWorkbookBuffer(registrations)

    return new Response(workbook, {
      headers: {
        "content-type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "content-disposition": `attachment; filename="${exportFilename()}"`,
        "x-record-count": String(registrations.length),
      },
    })
  } catch (error) {
    const message = error instanceof Error ? error.message : "Export failed"
    return Response.json({ error: message }, { status: 400 })
  }
}
```

- [x] **Step 5: Run lint and build**

Run:

```bash
yarn lint
yarn build
```

Expected: PASS once the app files are restored in Task 6; if build fails because `app/page.tsx` or `app/layout.tsx` is still missing, commit the route after lint and rerun build in Task 6.

- [x] **Step 6: Commit**

```bash
git add app/api/export/route.ts lib/registration-export.ts tests/registration-export.test.ts
git commit -m "feat: add customs export route"
```

---

### Task 6: App UI And Form Hydration

**Files:**
- Create: `app/layout.tsx`
- Create: `app/page.tsx`
- Create: `app/globals.css`

**Interfaces:**
- Consumes: `parseCurlCommand`, `TRANSPORT_TYPE_OPTIONS`, normalized payload shape accepted by `/api/export`.
- Produces: public home page with curl textarea, apply action, editable params, transport checkboxes, and export download.

- [x] **Step 1: Restore root layout**

Create `app/layout.tsx`:

```tsx
import type { Metadata } from "next"
import "./globals.css"

export const metadata: Metadata = {
  title: "Customs Data Export",
  description: "Export customs registration transport data from a pasted curl command.",
}

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode
}>) {
  return (
    <html lang="vi">
      <body>{children}</body>
    </html>
  )
}
```

- [x] **Step 2: Create global styles**

Create `app/globals.css`:

```css
@import "tailwindcss";

:root {
  color: #18202a;
  background: #f7f8fb;
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  min-height: 100vh;
  font-family: Arial, Helvetica, sans-serif;
}

button,
input,
select,
textarea {
  font: inherit;
}
```

- [x] **Step 3: Implement client page**

Create `app/page.tsx` with a `"use client"` component. The component must:

```ts
type FormState = {
  url: string
  method: string
  headers: Record<string, string>
  body: Record<string, unknown>
  gateId: string
  CompanyPayName: string
  fromDate: string
  toDate: string
  orderbyCreate: boolean
  StepCheck: boolean
  RegistrationTransportStep: number
  typeRegistrationTransport: number[]
}
```

Use these handlers:

```ts
function applyCurl() {
  const parsed = parseCurlCommand(curlText)
  const body = parsed.body ? JSON.parse(parsed.body) : {}
  if (!isRecord(body)) throw new Error("Curl body must be a JSON object")

  setForm({
    url: parsed.url,
    method: parsed.method,
    headers: parsed.headers,
    body,
    gateId: readString(body.gateId),
    CompanyPayName: readString(body.CompanyPayName),
    fromDate: readString(body.fromDate),
    toDate: readString(body.toDate),
    orderbyCreate: body.orderbyCreate === true,
    StepCheck: body.StepCheck === true,
    RegistrationTransportStep: readNumber(body.RegistrationTransportStep),
    typeRegistrationTransport: readTransportTypes(body.typeRegistrationTransport),
  })
}

function toggleTransportType(value: number) {
  setForm((current) => ({
    ...current,
    typeRegistrationTransport: current.typeRegistrationTransport.includes(value)
      ? current.typeRegistrationTransport.filter((item) => item !== value)
      : [...current.typeRegistrationTransport, value].sort((a, b) => a - b),
  }))
}
```

The rendered UI should include:

```tsx
<main className="min-h-screen px-4 py-6 sm:px-6 lg:px-8">
  <div className="mx-auto grid max-w-7xl gap-6 lg:grid-cols-[minmax(320px,0.9fr)_minmax(420px,1.1fr)]">
    <section className="space-y-3">
      <h1 className="text-2xl font-semibold">Customs Data Export</h1>
      <textarea aria-label="Paste curl command" />
      <button type="button">Apply</button>
    </section>
    <section aria-label="Export parameters">
      form fields and transport checkboxes
    </section>
  </div>
</main>
```

Use visible labels for fields. Use native checkboxes for each `TRANSPORT_TYPE_OPTIONS` item. Keep styling dense and tool-like, with no landing-page hero.

- [x] **Step 4: Implement export action**

In `app/page.tsx`, add `exportData`:

```ts
async function exportData() {
  setExportStatus("Exporting...")
  const response = await fetch("/api/export", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      ...form,
      body: form.body,
      typeRegistrationTransport: form.typeRegistrationTransport,
    }),
  })

  if (!response.ok) {
    const payload = await response.json().catch(() => ({ error: "Export failed" }))
    throw new Error(typeof payload.error === "string" ? payload.error : "Export failed")
  }

  const blob = await response.blob()
  const filename = readFilename(response.headers.get("content-disposition")) || "du-lieu-dang-ky-van-tai.xlsx"
  const url = URL.createObjectURL(blob)
  const link = document.createElement("a")
  link.href = url
  link.download = filename
  link.click()
  URL.revokeObjectURL(url)
  setExportStatus(`Exported ${response.headers.get("x-record-count") ?? "0"} records`)
}
```

- [x] **Step 5: Run lint and build**

Run:

```bash
yarn lint
yarn build
```

Expected: PASS.

- [x] **Step 6: Commit**

```bash
git add app/layout.tsx app/page.tsx app/globals.css
git commit -m "feat: add curl export form UI"
```

---

### Task 7: Final Verification

**Files:**
- Modify only files needed to fix issues found by verification.

**Interfaces:**
- Consumes: full feature from Tasks 1-6.
- Produces: verified app ready for user testing.

- [x] **Step 1: Run all automated checks**

Run:

```bash
yarn test
yarn lint
yarn build
```

Expected: PASS for all commands.

- [x] **Step 2: Start the dev server**

Run:

```bash
yarn dev
```

Expected: Next starts and prints a local URL, usually `http://localhost:3000`.

- [x] **Step 3: Manually verify with the redacted sample shape**

In the browser:

1. Paste the Windows caret-style curl shape from the design spec, using real credentials only in the browser.
2. Click Apply.
3. Confirm URL is `https://cuakhauso.langson.gov.vn/api/registration-transport/gate/with-role`.
4. Confirm `fromDate` is `2026-06-01`.
5. Confirm `toDate` is `2026-06-30`.
6. Confirm all six transport checkboxes are checked when the curl body has `[0,1,2,3,4,5]`.
7. Change the selected transport values to `[0,1,2]`.
8. Click Export.
9. Confirm the downloaded filename starts with `du-lieu-dang-ky-van-tai-`.

- [x] **Step 4: Fix verification issues**

If a check fails, make the smallest focused fix in the relevant file and rerun the failed command. Use these mappings:

```text
Parser failure -> lib/curl.ts and tests/curl.test.ts
Validation or workbook failure -> lib/registration-export.ts and tests/registration-export.test.ts
Route failure -> app/api/export/route.ts
UI hydration or download failure -> app/page.tsx
Style/layout issue -> app/globals.css and app/page.tsx
```

- [ ] **Step 5: Commit verification fixes**

If Step 4 changed files:

```bash
git add app lib tests package.json yarn.lock
git commit -m "fix: polish customs export workflow"
```

If Step 4 did not change files, do not create an empty commit.

---

## Self-Review

- Spec coverage: Tasks cover curl paste/apply, Windows caret curl normalization, editable form hydration, checkbox state from `typeRegistrationTransport`, unknown param preservation, server-side pagination, Excel output, validation, and final verification.
- Unfinished-marker scan: The plan contains no incomplete-work markers or vague implementation slots.
- Type consistency: `ParsedCurl`, `ExportRequest`, `normalizeExportRequest`, `buildPageBody`, `fetchAllRegistrations`, `createWorkbookBuffer`, and `TRANSPORT_TYPE_OPTIONS` are introduced before they are consumed.
