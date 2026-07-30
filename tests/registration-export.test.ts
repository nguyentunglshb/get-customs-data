import assert from "node:assert/strict"
import test from "node:test"
import {
  buildPageBody,
  createWorkbookBuffer,
  exportFilename,
  fetchAllRegistrations,
  formatDateTime,
  normalizeExportRequest,
  registrationsToRows,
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
    CompanyPayName: "",
    fromDate: "2026-06-01",
    toDate: "2026-06-30",
    orderbyCreate: false,
    StepCheck: false,
    RegistrationTransportStep: 0,
    isPaging: true,
    pageNumber: 4,
    pageSize: 100,
    typeRegistrationTransport: [0, 1, 2],
  })
})

test("buildPageBody preserves falsy API fields from the pasted curl body", () => {
  const request = normalizeExportRequest({
    url: "https://example.test/api",
    method: "POST",
    headers: {},
    body: {
      gateId: "gate-1",
      CompanyPayName: "",
      fromDate: "2026-06-01",
      toDate: "2026-06-30",
      orderbyCreate: false,
      StepCheck: false,
      RegistrationTransportStep: 0,
      typeRegistrationTransport: [0, 1, 2, 3, 4, 5],
    },
  })

  assert.deepEqual(buildPageBody(request, 1), {
    gateId: "gate-1",
    CompanyPayName: "",
    fromDate: "2026-06-01",
    toDate: "2026-06-30",
    orderbyCreate: false,
    StepCheck: false,
    RegistrationTransportStep: 0,
    isPaging: true,
    pageNumber: 1,
    pageSize: 100,
    typeRegistrationTransport: [0, 1, 2, 3, 4, 5],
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
  assert.equal(formatDateTime("2026-06-01T08:09:10"), "01/06/2026 08:09:10")
})

test("creates dated Vietnamese export filename", () => {
  assert.equal(
    exportFilename(new Date("2026-07-30T00:00:00Z")),
    "du-lieu-dang-ky-van-tai-2026-07-30.xlsx",
  )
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
