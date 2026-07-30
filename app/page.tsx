"use client"

import { useState } from "react"
import { parseCurlCommand } from "../lib/curl"
import { TRANSPORT_TYPE_OPTIONS } from "../lib/registration-export"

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

const emptyForm: FormState = {
  url: "",
  method: "POST",
  headers: {},
  body: {},
  gateId: "",
  CompanyPayName: "",
  fromDate: "",
  toDate: "",
  orderbyCreate: false,
  StepCheck: false,
  RegistrationTransportStep: 0,
  typeRegistrationTransport: [],
}

export default function Page() {
  const [curlText, setCurlText] = useState("")
  const [form, setForm] = useState<FormState>(emptyForm)
  const [parseStatus, setParseStatus] = useState("")
  const [exportStatus, setExportStatus] = useState("")
  const [isExporting, setIsExporting] = useState(false)
  const [fileName, setFileName] = useState(() => defaultExportBaseName())

  function applyCurl() {
    try {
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
      setParseStatus("Curl applied")
      setExportStatus("")
    } catch (error) {
      setParseStatus(error instanceof Error ? error.message : "Could not parse curl")
    }
  }

  function updateField<K extends keyof FormState>(key: K, value: FormState[K]) {
    setForm((current) => ({ ...current, [key]: value }))
  }

  function toggleTransportType(value: number) {
    setForm((current) => ({
      ...current,
      typeRegistrationTransport: current.typeRegistrationTransport.includes(value)
        ? current.typeRegistrationTransport.filter((item) => item !== value)
        : [...current.typeRegistrationTransport, value].sort((a, b) => a - b),
    }))
  }

  async function exportData() {
    if (isExporting) return

    try {
      setIsExporting(true)
      setExportStatus("Exporting...")
      const response = await fetch("/api/export", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({
          ...form,
          body: {
            ...form.body,
            gateId: form.gateId,
            CompanyPayName: form.CompanyPayName,
            fromDate: form.fromDate,
            toDate: form.toDate,
            orderbyCreate: form.orderbyCreate,
            StepCheck: form.StepCheck,
            RegistrationTransportStep: form.RegistrationTransportStep,
          },
          typeRegistrationTransport: form.typeRegistrationTransport,
        }),
      })

      if (!response.ok) {
        const payload = await response.json().catch(() => ({ error: "Export failed" }))
        throw new Error(typeof payload.error === "string" ? payload.error : "Export failed")
      }

      const blob = await response.blob()
      const filename =
        normalizeDownloadFilename(fileName) ||
        readFilename(response.headers.get("content-disposition")) ||
        "du-lieu-dang-ky-van-tai.xlsx"
      const url = URL.createObjectURL(blob)
      const link = document.createElement("a")
      link.href = url
      link.download = filename
      link.click()
      URL.revokeObjectURL(url)
      setExportStatus(`Exported ${response.headers.get("x-record-count") ?? "0"} records`)
    } catch (error) {
      setExportStatus(error instanceof Error ? error.message : "Export failed")
    } finally {
      setIsExporting(false)
    }
  }

  const canExport = Boolean(form.url && form.typeRegistrationTransport.length && !isExporting)

  return (
    <main className="min-h-screen px-4 py-6 sm:px-6 lg:px-8">
      <div className="mx-auto grid max-w-7xl gap-6 lg:grid-cols-[minmax(320px,0.9fr)_minmax(420px,1.1fr)]">
        <section className="space-y-3">
          <div>
            <h1 className="text-2xl font-semibold">Customs Data Export</h1>
            <p className="mt-1 text-sm text-slate-600">
              Paste a customs curl command, apply its parameters, then download the Excel export.
            </p>
          </div>
          <label className="block text-sm font-medium" htmlFor="curl-input">
            Curl command
          </label>
          <textarea
            id="curl-input"
            aria-label="Paste curl command"
            className="min-h-[420px] w-full resize-y rounded border border-slate-300 bg-white p-3 font-mono text-sm leading-6 shadow-sm outline-none focus:border-slate-700"
            value={curlText}
            onChange={(event) => setCurlText(event.target.value)}
            spellCheck={false}
          />
          <div className="flex flex-wrap items-center gap-3">
            <button
              type="button"
              className="rounded bg-slate-900 px-4 py-2 text-sm font-semibold text-white hover:bg-slate-700 disabled:cursor-not-allowed disabled:bg-slate-400"
              onClick={applyCurl}
              disabled={!curlText.trim()}
            >
              Apply
            </button>
            {parseStatus ? <p className="text-sm text-slate-700">{parseStatus}</p> : null}
          </div>
        </section>

        <section
          aria-label="Export parameters"
          className="space-y-5 rounded border border-slate-200 bg-white p-4 shadow-sm"
        >
          <div className="grid gap-4 sm:grid-cols-2">
            <TextField label="API URL" value={form.url} onChange={(value) => updateField("url", value)} />
            <TextField
              label="HTTP method"
              value={form.method}
              onChange={(value) => updateField("method", value.toUpperCase())}
            />
            <TextField
              label="Authorization"
              value={form.headers.authorization ?? ""}
              onChange={(value) =>
                updateField("headers", { ...form.headers, authorization: value })
              }
            />
            <TextField label="Gate ID" value={form.gateId} onChange={(value) => updateField("gateId", value)} />
            <TextField
              label="From date"
              type="date"
              value={form.fromDate}
              onChange={(value) => updateField("fromDate", value)}
            />
            <TextField
              label="To date"
              type="date"
              value={form.toDate}
              onChange={(value) => updateField("toDate", value)}
            />
            <TextField
              label="CompanyPayName"
              value={form.CompanyPayName}
              onChange={(value) => updateField("CompanyPayName", value)}
            />
            <TextField
              label="RegistrationTransportStep"
              type="number"
              value={String(form.RegistrationTransportStep)}
              onChange={(value) => updateField("RegistrationTransportStep", Number(value))}
            />
            <TextField
              label="File name"
              value={fileName}
              onChange={setFileName}
            />
          </div>

          <fieldset className="grid gap-3 border-0 p-0">
            <legend className="mb-1 text-sm font-semibold">Options</legend>
            <label className="flex items-center gap-2 text-sm">
              <input
                type="checkbox"
                checked={form.orderbyCreate}
                onChange={(event) => updateField("orderbyCreate", event.target.checked)}
              />
              orderbyCreate
            </label>
            <label className="flex items-center gap-2 text-sm">
              <input
                type="checkbox"
                checked={form.StepCheck}
                onChange={(event) => updateField("StepCheck", event.target.checked)}
              />
              StepCheck
            </label>
          </fieldset>

          <fieldset className="border-0 p-0">
            <legend className="mb-2 text-sm font-semibold">typeRegistrationTransport</legend>
            <div className="grid gap-2 sm:grid-cols-2">
              {TRANSPORT_TYPE_OPTIONS.map((option) => (
                <label
                  key={option.value}
                  className="flex items-center gap-2 rounded border border-slate-200 px-3 py-2 text-sm"
                >
                  <input
                    type="checkbox"
                    checked={form.typeRegistrationTransport.includes(option.value)}
                    onChange={() => toggleTransportType(option.value)}
                  />
                  <span>{option.value} - {option.label}</span>
                </label>
              ))}
            </div>
          </fieldset>

          <div className="flex flex-wrap items-center gap-3 border-t border-slate-200 pt-4">
            <button
              type="button"
              className="rounded bg-emerald-700 px-4 py-2 text-sm font-semibold text-white hover:bg-emerald-600 disabled:cursor-not-allowed disabled:bg-slate-400"
              onClick={exportData}
              disabled={!canExport}
            >
              {isExporting ? "Fetching records..." : "Export Excel"}
            </button>
            {exportStatus ? <p className="text-sm text-slate-700">{exportStatus}</p> : null}
          </div>
          {isExporting ? (
            <div
              className="h-2 overflow-hidden rounded bg-slate-200"
              aria-label="Fetching records progress"
              role="progressbar"
            >
              <div className="h-full w-1/3 animate-pulse rounded bg-emerald-600" />
            </div>
          ) : null}
        </section>
      </div>
    </main>
  )
}

function TextField({
  label,
  value,
  onChange,
  type = "text",
}: {
  label: string
  value: string
  onChange: (value: string) => void
  type?: string
}) {
  return (
    <label className="grid gap-1 text-sm font-medium">
      <span>{label}</span>
      <input
        className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm outline-none focus:border-slate-700"
        type={type}
        value={value}
        onChange={(event) => onChange(event.target.value)}
      />
    </label>
  )
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value)
}

function readString(value: unknown): string {
  return typeof value === "string" ? value : ""
}

function readNumber(value: unknown): number {
  return typeof value === "number" && Number.isFinite(value) ? value : 0
}

function readTransportTypes(value: unknown): number[] {
  if (!Array.isArray(value)) return []
  return value
    .filter((item): item is number => typeof item === "number" && Number.isInteger(item))
    .sort((a, b) => a - b)
}

function readFilename(value: string | null): string {
  if (!value) return ""
  return value.match(/filename="([^"]+)"/)?.[1] ?? ""
}

function defaultExportBaseName(date = new Date()): string {
  const month = String(date.getMonth() + 1).padStart(2, "0")
  return `du_lieu_dang_ky_van_tai_thang_${month}`
}

function normalizeDownloadFilename(value: string): string {
  const trimmed = value.trim()
  if (!trimmed) return ""
  return trimmed.toLowerCase().endsWith(".xlsx") ? trimmed : `${trimmed}.xlsx`
}
