import type { ExportRequest, RegistrationTransportType } from "./export-types"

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
  "CompanyPayName",
  "fromDate",
  "toDate",
  "orderbyCreate",
  "StepCheck",
  "RegistrationTransportStep",
  "typeRegistrationTransport",
  "isPaging",
  "pageNumber",
  "pageSize",
])

const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/

export function normalizeExportRequest(input: unknown): ExportRequest {
  const raw = asRecord(input, "Export request must be an object")
  const body = asRecord(raw.body ?? {}, "Export body must be an object")
  const headers = normalizeHeaders(raw.headers)
  const selectedTypes = raw.typeRegistrationTransport ?? body.typeRegistrationTransport

  const request: ExportRequest = {
    url: readString(raw.url).trim(),
    method: readString(raw.method || "POST").trim().toUpperCase() || "POST",
    headers,
    gateId: readString(body.gateId),
    CompanyPayName: readString(body.CompanyPayName),
    fromDate: readString(body.fromDate),
    toDate: readString(body.toDate),
    orderbyCreate: readBoolean(body.orderbyCreate),
    StepCheck: readBoolean(body.StepCheck),
    RegistrationTransportStep: readNumber(body.RegistrationTransportStep),
    typeRegistrationTransport: normalizeTransportTypes(selectedTypes),
    extraBody: readExtraBody(body),
  }

  validateRequest(request)

  return request
}

export function buildPageBody(request: ExportRequest, pageNumber: number): Record<string, unknown> {
  const body: Record<string, unknown> = {
    ...request.extraBody,
  }

  if (request.gateId) body.gateId = request.gateId
  if (request.CompanyPayName) body.CompanyPayName = request.CompanyPayName
  if (request.fromDate) body.fromDate = request.fromDate
  if (request.toDate) body.toDate = request.toDate
  if (request.orderbyCreate) body.orderbyCreate = request.orderbyCreate
  if (request.StepCheck) body.StepCheck = request.StepCheck
  if (request.RegistrationTransportStep) {
    body.RegistrationTransportStep = request.RegistrationTransportStep
  }

  body.isPaging = true
  body.pageNumber = pageNumber
  body.pageSize = 100
  body.typeRegistrationTransport = request.typeRegistrationTransport

  return body
}

function validateRequest(request: ExportRequest) {
  if (!request.url) {
    throw new Error("API URL is required")
  }

  validateDate("fromDate", request.fromDate)
  validateDate("toDate", request.toDate)

  if (request.typeRegistrationTransport.length === 0) {
    throw new Error("Select at least one transport type")
  }
}

function validateDate(fieldName: string, value: string) {
  if (value && !DATE_PATTERN.test(value)) {
    throw new Error(`${fieldName} must use YYYY-MM-DD`)
  }
}

function normalizeHeaders(value: unknown): Record<string, string> {
  if (!value || typeof value !== "object" || Array.isArray(value)) return {}

  return Object.fromEntries(
    Object.entries(value).map(([key, headerValue]) => [key.toLowerCase(), readString(headerValue)]),
  )
}

function normalizeTransportTypes(value: unknown): RegistrationTransportType[] {
  if (!Array.isArray(value)) return []

  return value.filter(isRegistrationTransportType)
}

function isRegistrationTransportType(value: unknown): value is RegistrationTransportType {
  return (
    typeof value === "number" &&
    Number.isInteger(value) &&
    TRANSPORT_TYPE_OPTIONS.some((option) => option.value === value)
  )
}

function readExtraBody(body: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(
    Object.entries(body).filter(([key]) => !KNOWN_BODY_KEYS.has(key)),
  )
}

function asRecord(value: unknown, errorMessage: string): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new Error(errorMessage)
  }

  return value as Record<string, unknown>
}

function readString(value: unknown): string {
  return typeof value === "string" ? value : ""
}

function readBoolean(value: unknown): boolean {
  return typeof value === "boolean" ? value : false
}

function readNumber(value: unknown): number {
  return typeof value === "number" && Number.isFinite(value) ? value : 0
}
