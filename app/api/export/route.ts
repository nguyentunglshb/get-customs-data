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

    return new Response(new Uint8Array(workbook), {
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
