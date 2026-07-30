import * as XLSX from "xlsx"
import type {
  ApiResponse,
  ExportRequest,
  RegistrationTransportType,
  TransportRegistration,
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
  body.pageSize = PAGE_SIZE
  body.typeRegistrationTransport = request.typeRegistrationTransport

  return body
}

export async function fetchAllRegistrations(
  request: ExportRequest,
  fetcher: typeof fetch = fetch,
): Promise<TransportRegistration[]> {
  const allData: TransportRegistration[] = []
  let currentPage = 1

  while (true) {
    const pageNumbers = Array.from({ length: BATCH_SIZE }, (_, index) => currentPage + index)
    const pages = await Promise.all(
      pageNumbers.map((pageNumber) => fetchPage(request, pageNumber, fetcher)),
    )
    let reachedLastPage = false

    for (const rows of pages) {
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

export function registrationsToRows(
  data: TransportRegistration[],
): Array<Record<string, string | number>> {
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
      "Hàng hóa": uniqueValues(
        goods.flatMap((item) =>
          (item.registrationTransportGoodsDetails ?? []).map((detail) => detail.nameProduct),
        ),
      ),
      "Tổng trọng lượng(Tấn)": registration.totalWeight ?? "",
      "Loại tờ khai": transportTypeLabel(registration.type),
      "Trạng thái": finishStatus(registration.isFinish),
      "LLCN xác nhận": yesNo(registration.confirmFinish),
      "Biển số xe": uniqueValues(vehicles.map((item) => item.licensePlate)),
      "Biển số xe chuyên trách": uniqueValues(
        vehicles.map((item) => item.dedicatedLicensePlate),
      ),
      "Biển số xe sang tải": uniqueValues(
        changeVehicles.map((item) => item.licencePlateChange),
      ),
      "Loại hình xe": uniqueValues(vehicles.map((item) => item.vehicleType?.name)),
      "Số container": uniqueValues(vehicles.map((item) => item.numberOfContainer)),
      "Số mooc": uniqueValues(vehicles.map((item) => item.numberOfTrailer)),
      "Doanh nghiệp tờ khai HQ": uniqueValues(goods.map((item) => item.companyName)),
      "Loại hình hải quan": uniqueValues(goods.map((item) => item.typeHQ)),
      "Loại hình XNK": uniqueValues(registration.importExportTypeChanges ?? []),
      "Ngày đăng ký tờ khai Hải quan": uniqueValues(
        goods.map((item) => formatDateTime(item.datetimeCreateHQ)),
      ),
      "Địa điểm dỡ hàng": uniqueValues(vehicles.map((item) => item.unloadingPlace)),
    }
  })
}

export function createWorkbookBuffer(data: TransportRegistration[]): Buffer {
  const worksheet = XLSX.utils.json_to_sheet(registrationsToRows(data))
  worksheet["!cols"] = [
    { wch: 12 },
    { wch: 20 },
    { wch: 22 },
    { wch: 25 },
    { wch: 18 },
    { wch: 45 },
    { wch: 22 },
    { wch: 16 },
    { wch: 20 },
    { wch: 16 },
    { wch: 20 },
    { wch: 25 },
    { wch: 22 },
    { wch: 45 },
    { wch: 25 },
    { wch: 18 },
    { wch: 40 },
    { wch: 22 },
    { wch: 25 },
    { wch: 28 },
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

export function exportFilename(date = new Date()): string {
  return `du-lieu-dang-ky-van-tai-${date.toISOString().slice(0, 10)}.xlsx`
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
