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
