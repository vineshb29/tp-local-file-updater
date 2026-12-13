/**
 * Centralized API Configuration
 * All backend API URLs should be imported from this file
 */

/**
 * Get the base API URL from environment variable
 * Falls back to localhost:8000 for local development
 */
function normalizeLoopbackBase(url: string): string {
  const trimmed = url.trim().replace(/\/+$/, '')
  if (typeof window === "undefined") {
    return trimmed
  }

  try {
    const parsed = new URL(trimmed)
    const currentHost = window.location.hostname
    const loopbackHosts = new Set(["localhost", "127.0.0.1"])

    // In local dev, keep frontend and backend on the same loopback hostname
    // so browser-origin checks do not depend on localhost vs 127.0.0.1.
    if (loopbackHosts.has(parsed.hostname) && loopbackHosts.has(currentHost)) {
      parsed.hostname = currentHost
      return parsed.toString().replace(/\/+$/, '')
    }
  } catch {
    return trimmed
  }

  return trimmed
}

function getApiBaseUrl(): string {
  const envUrl = process.env.NEXT_PUBLIC_API_URL?.trim()
  if (envUrl) {
    return normalizeLoopbackBase(envUrl)
  }

  // In production, default to same-origin so deployments do not depend on localhost fallback.
  if (process.env.NODE_ENV === "production") {
    if (typeof window !== "undefined") {
      return window.location.origin.replace(/\/+$/, "")
    }
    // Server-side fallback for production builds where window is unavailable.
    return ""
  }

  // Dev fallback for local runs.
  return "http://localhost:8000"
}

/**
 * Get the API root (with /api suffix)
 * This is the base for all API endpoints
 */
function getApiRoot(): string {
  const base = getApiBaseUrl()

  // Relative API root for same-origin proxying.
  if (!base) {
    return "/api"
  }
  
  // If URL already ends with /api, return as-is
  if (/\/api$/i.test(base)) {
    return base
  }
  
  // Otherwise append /api
  return `${base}/api`
}

// Export the configured URLs
export const API_BASE_URL = getApiBaseUrl()
export const API_ROOT = getApiRoot()

// Common endpoint paths
export const API_ENDPOINTS = {
  // Chat endpoints
  CHAT: `${API_ROOT}/chat`,
  CHAT_STREAM: `${API_ROOT}/chat/stream`,
  
  // PowerPoint endpoints
  PPT_BASE: `${API_ROOT}/ppt`,
  PPT_GENERATE: `${API_ROOT}/ppt/generate`,
  PPT_GENERATE_STRUCTURED: `${API_ROOT}/ppt/generate-structured`,
  PPT_DOWNLOAD: `${API_ROOT}/ppt/download`,
  PPT_DOWNLOAD_STRUCTURED: `${API_ROOT}/ppt/download-structured`,
  PPT_PLAN: `${API_ROOT}/agent/agentic/plan`,
  PPT_EXECUTE: `${API_ROOT}/agent/agentic/execute`,
  PPT_FINALIZE: `${API_ROOT}/agent/agentic/finalize`,
  PPT_FINALIZE_SUGGESTIONS: `${API_ROOT}/agent/agentic/finalize/suggestions`,
  PPT_AGENTIC_GENERATE: `${API_ROOT}/agent/agentic/generate/`,
  
  // Tax Memo endpoints
  TAX_MEMO_GENERATE: `${API_ROOT}/tax-memo/generate`,

  // TaxJarvis voice endpoints
  TAXJARVIS_CONFIG: `${API_ROOT}/taxjarvis/config`,
  TAXJARVIS_SDP: `${API_ROOT}/taxjarvis/webrtc/sdp`,
  TAXJARVIS_TOOL_RUN: `${API_ROOT}/taxjarvis/tools/run`,

  // Other endpoints can be added here as needed
} as const

/**
 * Build a full URL for a given path
 * Useful for custom endpoints not in the predefined list
 */
export function buildApiUrl(path: string): string {
  // Remove leading slash if present
  const cleanPath = path.replace(/^\/+/, '')
  
  // If path starts with 'api/', use API_BASE_URL directly
  if (cleanPath.startsWith('api/')) {
    return `${API_BASE_URL}/${cleanPath}`
  }
  
  // Otherwise use API_ROOT
  return `${API_ROOT}/${cleanPath}`
}

/**
 * Check if we're in development mode
 */
export function isDevelopment(): boolean {
  return process.env.NODE_ENV === 'development'
}

/**
 * Check if we're in production mode
 */
export function isProduction(): boolean {
  return process.env.NODE_ENV === 'production'
}
