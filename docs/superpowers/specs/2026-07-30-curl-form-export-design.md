# Curl Form Excel Export Design

## Goal

Build the exporter UI into the current `get-customs-data` Next app. Users paste a curl command copied from the customs site, apply it into an editable form, choose `typeRegistrationTransport` values with checkboxes, then export the resulting data to Excel.

## User Flow

1. User opens the app and sees the exporter tool as the first screen.
2. User pastes a curl command into a textarea.
3. User clicks an apply action.
4. The app parses the curl and populates editable form fields from the request URL, headers, method, and JSON body.
5. User reviews or changes the fields, especially the transport type checkboxes.
6. User clicks export.
7. The app fetches paginated data from the parsed API request and downloads an `.xlsx` file.

## UI Design

The page will replace the starter screen in `app/page.tsx` with a work-focused exporter interface.

The curl area contains:

- A textarea for the raw curl command.
- An apply button.
- A short parse status or validation error.

The form area contains editable controls for the normalized request:

- API URL.
- HTTP method, defaulting to `POST` when curl includes a body.
- Authorization header value when present.
- `gateId`.
- `fromDate`.
- `toDate`.
- `CompanyPayName`.
- `RegistrationTransportStep`.
- `orderbyCreate`.
- `StepCheck`.
- `typeRegistrationTransport` checkboxes:
  - `0` - Nhập khẩu.
  - `1` - Xuất khẩu.
  - `2` - Xe tự hành.
  - `3` - Xe sang Trung Quốc lấy hàng.
  - `4` - Trung Quốc thực nhập.
  - `5` - Trung Quốc thực xuất.

The export area contains:

- A primary export button.
- A status line for progress, success, and errors.
- The record count after export when available.

## Architecture

Add small, well-bounded modules under the current app:

- `lib/curl.ts`: parse a pasted curl command into URL, method, headers, and body text.
- `lib/registration-export.ts`: hold transport type labels, API fetch pagination, data formatting, and Excel workbook generation.
- `app/api/export/route.ts`: accept the normalized form payload, validate it, fetch all pages, and return the Excel file response.
- `app/page.tsx`: client UI for paste, apply, edit, checkbox selection, and download.

The implementation should adapt the working behavior already proven in `../ts`, but live fully inside `get-customs-data`.

## Data Flow

Parsing happens in the browser so users immediately see what was extracted from the curl. The parser reads:

- First non-flag URL argument.
- `-X` or `--request` method.
- `-H` or `--header` headers.
- Common body flags such as `--data-raw`, `--data`, and `-d`.

After parsing, the UI JSON-parses the curl body and maps supported body params into the editable form. Unknown body params are preserved in an `extraBody` object so exporting does not accidentally drop fields the API needs.

On export, the client sends a normalized payload to `/api/export`. The route merges the editable fields and preserved body params, forces paging fields for each page, overrides `typeRegistrationTransport` from the checkboxes, fetches in batches, and returns an Excel buffer.

## Validation And Errors

The app blocks export when:

- API URL is missing.
- No transport type is selected.
- Date fields are malformed when present.
- Curl body cannot be parsed as a JSON object.

The API route returns clear JSON errors for validation failures and API failures. API errors include the page number and server message when available.

## Excel Output

The workbook keeps the current `../ts/excel.ts` columns, labels, formatting helpers, column widths, autofilter, and Vietnamese text. The downloaded filename uses the current date, for example `du-lieu-dang-ky-van-tai-2026-07-30.xlsx`.

## Testing And Verification

Verification should include:

- Parse a sample curl with Authorization header and JSON body.
- Confirm the form hydrates URL, token, dates, company, gate, flags, registration step, and transport types.
- Confirm checkbox changes override `typeRegistrationTransport`.
- Run lint and build for the current Next app.
- Manually export with a real curl if credentials are valid and network access is available.

## Out Of Scope

- Saving curl history.
- User accounts.
- Background jobs.
- Database storage.
- Editing Excel columns in the UI.
