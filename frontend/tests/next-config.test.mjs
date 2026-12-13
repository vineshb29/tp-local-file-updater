import assert from "node:assert/strict"
import { test } from "node:test"

import nextConfig from "../next.config.mjs"

function toBytes(size) {
  if (typeof size === "number") {
    return size
  }

  const match = String(size).trim().match(/^(\d+(?:\.\d+)?)\s*(b|kb|mb|gb)$/i)
  assert.ok(match, `Unexpected size format: ${size}`)

  const value = Number(match[1])
  const unit = match[2].toLowerCase()
  const multipliers = {
    b: 1,
    kb: 1024,
    mb: 1024 * 1024,
    gb: 1024 * 1024 * 1024,
  }

  return value * multipliers[unit]
}

test("allows local file updater uploads through the Next proxy above 10MB", () => {
  const experimental = nextConfig.experimental ?? {}

  assert.equal(
    experimental.middlewareClientMaxBodySize,
    undefined,
    "Use proxyClientMaxBodySize; middlewareClientMaxBodySize is deprecated in Next 16.",
  )
  assert.ok(
    experimental.proxyClientMaxBodySize,
    "Expected experimental.proxyClientMaxBodySize to be configured for multipart proxy uploads.",
  )
  assert.ok(
    toBytes(experimental.proxyClientMaxBodySize) > 10 * 1024 * 1024,
    "Expected the Next proxy upload limit to be above the 10MB default.",
  )
})
