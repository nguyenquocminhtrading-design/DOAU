// DOAU Exco writer sidecar — reads a prompt from stdin and prints the
// OpenCode agent's text response on stdout. It uses the official OpenCode SDK
// with the user's existing OpenCode provider/model configuration; no API key
// is stored in this repository.
//
// Run: bun index.mjs < prompt.md
import { OpenCode } from "@opencode/sdk"

let input = ""
for await (const chunk of process.stdin) input += chunk

try {
  await using opencode = await OpenCode.create()
  const session = await opencode.sessions.create({
    location: { directory: process.cwd() },
  })
  const result = await opencode.sessions.prompt({
    sessionID: session.id,
    text: input,
  })
  // The SDK can return text in a few shapes across versions; extract the first
  // non-empty text field while keeping stdout strictly the model response.
  const findText = (v) => {
    if (!v) return ""
    if (typeof v === "string") return v
    if (Array.isArray(v)) {
      for (const x of v) {
        const t = findText(x)
        if (t) return t
      }
      return ""
    }
    if (typeof v === "object") {
      for (const key of ["text", "content", "parts", "messages", "result", "data"]) {
        if (key in v) {
          const t = findText(v[key])
          if (t) return t
        }
      }
    }
    return ""
  }
  const text = findText(result) || findText(result?.messages) || ""
  if (!text) throw new Error("OpenCode returned no text")
  process.stdout.write(text)
} catch (err) {
  process.stderr.write(String(err?.stack || err))
  process.exit(1)
}
