const API_URL =
  "https://cuakhauso.langson.gov.vn/api/registration-transport/gate/with-role"

const token = `eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJqdGkiOiJhNWVjYjllZS00ZjE0LTQxNGItYWNhZC04MjE3YzIwNzdjOWIiLCJodHRwOi8vc2NoZW1hcy54bWxzb2FwLm9yZy93cy8yMDA1LzA1L2lkZW50aXR5L2NsYWltcy9uYW1lIjoiY3ZfdmlldHRlbCIsImh0dHA6Ly9zY2hlbWFzLnhtbHNvYXAub3JnL3dzLzIwMDUvMDUvaWRlbnRpdHkvY2xhaW1zL25hbWVpZGVudGlmaWVyIjoiMWZiNWRmODYtY2UyMC00ZmE3LWE4YzgtZjE1ZTBkOTM3M2IwIiwiaHR0cDovL3NjaGVtYXMubWljcm9zb2Z0LmNvbS93cy8yMDA4LzA2L2lkZW50aXR5L2NsYWltcy9yb2xlIjpbIm1hbnlSb2xlIiwiUGFya2luZ01hbmFnZW1lbnQiXSwiZ2F0ZUlkIjoiY2ZmNDVhMTAtYTY1MC00N2JjLTkyMmQtNWQ2Mzg3YzQzYmQzIiwic2lnbmFsciI6ImV5SmhiR2NpT2lKSVV6STFOaUlzSW5SNWNDSTZJa3BYVkNKOS5leUpsZUhBaU9qRTNPRFUwT0RBMU5Ea3NJbWx6Y3lJNklsWk9VRlF0U1ZSTFZqUWlMQ0poZFdRaU9pSk1VMDVNYjJkcGMzUnBZM01pZlEuNlAyQU1iZUQzdFh3RVBscXFsNzFFdHlDdnBZbUJrQ0F2UVE4MDZlMTVNSSIsImV4cCI6MTc4NTQ4MDU0OSwiaXNzIjoiVk5QVC1JVEtWNCIsImF1ZCI6IkxTTkxvZ2lzdGljcyJ9.mTr1TpJ8R9CjW4VvHHKINt7udWP4x3dfh9m-pGHiNCk`

import * as XLSX from "xlsx"

declare const process: { exitCode?: number }

type RegistrationTransportType = 0 | 1 | 2 | 3 | 4 | 5

type RegistrationTransportTypeMapping = {
  [key in RegistrationTransportType]: string
}

const registrationTransportTypeMapping: RegistrationTransportTypeMapping = {
  0: "Nhập khẩu",
  1: "Xuất khẩu",
  2: "Xe tự hành",
  3: "Xe sang Trung Quốc lấy hàng",
  4: "Trung Quốc thực nhập",
  5: "Trung Quốc thực xuất",
}

const PAGE_SIZE = 100
const BATCH_SIZE = 5
const OUTPUT_FILE = "du-lieu-dang-ky-van-tai-thang-06-2026.xlsx"

const requestBody = {
  gateId: "cff45a10-a650-47bc-922d-5d6387c43bd3",
  isPaging: true,
  CompanyPayName: "",
  fromDate: "2026-07-01",
  toDate: "2026-07-30",
  orderbyCreate: false,
  StepCheck: false,
  RegistrationTransportStep: 0,
  typeRegistrationTransport: [0, 1, 2],
}

type GoodsDetail = {
  nameProduct: string | null
}

type TransportGoods = {
  companyName: string | null
  numberHQ: string | null
  typeHQ: string | null
  datetimeCreateHQ: string | null
  registrationTransportGoodsDetails: GoodsDetail[]
}

type TransportDetail = {
  licensePlate: string | null
  dedicatedLicensePlate: string | null
  numberOfContainer: string | null
  numberOfTrailer: string | null
  unloadingPlace: string | null
  vehicleType: {
    name: string | null
  } | null
}

type ChangeVehicle = {
  licencePlateChange: string | null
}

type TransportRegistration = {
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

type ApiResponse = {
  result: number
  message?: string
  data?: TransportRegistration[]
}

async function fetchPage(pageNumber: number): Promise<TransportRegistration[]> {
  const response = await fetch(API_URL, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${token}`, // nếu cần
    },
    body: JSON.stringify({
      ...requestBody,
      pageNumber,
      pageSize: PAGE_SIZE,
    }),
  })

  const json = (await response.json()) as ApiResponse

  if (!response.ok || json.result !== 1) {
    throw new Error(
      `Trang ${pageNumber}: ${json.message || `HTTP ${response.status}`}`,
    )
  }

  return json.data ?? []
}

async function fetchAllData(): Promise<TransportRegistration[]> {
  const allData: TransportRegistration[] = []
  let currentPage = 1

  while (true) {
    const pageNumbers = Array.from(
      { length: BATCH_SIZE },
      (_, index) => currentPage + index,
    )
    const pages = await Promise.all(pageNumbers.map(fetchPage))
    let reachedLastPage = false

    for (let index = 0; index < pages.length; index++) {
      const rows = pages[index] ?? []
      const pageNumber = pageNumbers[index]

      console.log(`Trang ${pageNumber}: ${rows.length} bản ghi`)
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

function uniqueValues(values: Array<string | null | undefined>): string {
  return [
    ...new Set(values.map((value) => value?.trim()).filter(Boolean)),
  ].join("\n")
}

function formatDateTime(value: string | null | undefined): string {
  if (!value) return ""

  const [date = "", time = ""] = value.split("T")
  const [year, month, day] = date.split("-")

  if (!year || !month || !day) return value
  return `${day}/${month}/${year}${time ? ` ${time.slice(0, 8)}` : ""}`
}

function finishStatus(value: boolean | null | undefined): string {
  if (value == null) return ""
  return value ? "Đã hoàn thành" : "Chưa hoàn thành"
}

function yesNo(value: boolean | null | undefined): string {
  if (value == null) return ""
  return value ? "Có" : "Không"
}

function exportToExcel(data: TransportRegistration[]) {
  const rows = data.map((registration, index) => {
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
          (item.registrationTransportGoodsDetails ?? []).map(
            (detail) => detail.nameProduct,
          ),
        ),
      ),
      "Tổng trọng lượng(Tấn)": registration.totalWeight ?? "",
      "Loại tờ khai":
        registration.type !== null && registration.type !== undefined
          ? registrationTransportTypeMapping[
              registration.type as RegistrationTransportType
            ]
          : "",
      "Trạng thái": finishStatus(registration.isFinish),
      "LLCN xác nhận": yesNo(registration.confirmFinish),
      "Biển số xe": uniqueValues(vehicles.map((item) => item.licensePlate)),
      "Biển số xe chuyên trách": uniqueValues(
        vehicles.map((item) => item.dedicatedLicensePlate),
      ),
      "Biển số xe sang tải": uniqueValues(
        changeVehicles.map((item) => item.licencePlateChange),
      ),
      "Loại hình xe": uniqueValues(
        vehicles.map((item) => item.vehicleType?.name),
      ),
      "Số container": uniqueValues(
        vehicles.map((item) => item.numberOfContainer),
      ),
      "Số mooc": uniqueValues(vehicles.map((item) => item.numberOfTrailer)),
      "Doanh nghiệp tờ khai HQ": uniqueValues(
        goods.map((item) => item.companyName),
      ),
      "Loại hình hải quan": uniqueValues(goods.map((item) => item.typeHQ)),
      "Loại hình XNK": uniqueValues(registration.importExportTypeChanges ?? []),
      "Ngày đăng ký tờ khai Hải quan": uniqueValues(
        goods.map((item) => formatDateTime(item.datetimeCreateHQ)),
      ),
      "Địa điểm dỡ hàng": uniqueValues(
        vehicles.map((item) => item.unloadingPlace),
      ),
    }
  })

  const worksheet = XLSX.utils.json_to_sheet(rows)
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
  XLSX.writeFile(workbook, OUTPUT_FILE)
}

async function main() {
  const data = await fetchAllData()
  exportToExcel(data)
  console.log(`Đã xuất ${data.length} bản ghi ra ${OUTPUT_FILE}`)
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.message : error)
  process.exitCode = 1
})
