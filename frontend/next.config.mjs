import path from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))

let userConfig = undefined
try {
  userConfig = await import('./v0-user-next.config')
} catch (e) {
  // ignore error
}

/** @type {import('next').NextConfig} */
const defaultApiTarget =
  process.env.NODE_ENV === 'production'
    ? 'https://your-backend.azurewebsites.net'
    : 'http://localhost:8000'

function getApiRoot(target) {
  const normalizedTarget = target.replace(/\/+$/, '')
  return /\/api$/i.test(normalizedTarget) ? normalizedTarget : `${normalizedTarget}/api`
}

const nextConfig = {
  outputFileTracingRoot: __dirname,
  typescript: {
    ignoreBuildErrors: false,
  },
  outputFileTracingRoot: process.cwd(),
  images: {
    unoptimized: true,
  },
  turbopack: {},
  // Avoid symlink issues on synced folders by disabling optimizePackageImports
  experimental: {
    webpackBuildWorker: true,
    parallelServerBuildTraces: true,
    parallelServerCompiles: true,
    optimizePackageImports: [],
    proxyClientMaxBodySize: '100mb',
  },
  // Use webpack instead of turbopack to avoid symlink issues
  webpack: (config) => {
    config.snapshot = {
      ...config.snapshot,
      managedPaths: [],
    }
    return config
  },
  async rewrites() {
    // Proxy backend APIs to FastAPI. Override API_PROXY_TARGET env if different.
    const apiTarget =
      process.env.API_PROXY_TARGET ||
      process.env.NEXT_PUBLIC_API_URL ||
      defaultApiTarget
    return [
      {
        source: '/api/:path*',
        destination: `${getApiRoot(apiTarget)}/:path*`,
      },
    ]
  },
}

mergeConfig(nextConfig, userConfig)

function mergeConfig(nextConfig, userConfig) {
  if (!userConfig) {
    return
  }

  for (const key in userConfig) {
    if (
      typeof nextConfig[key] === 'object' &&
      !Array.isArray(nextConfig[key])
    ) {
      nextConfig[key] = {
        ...nextConfig[key],
        ...userConfig[key],
      }
    } else {
      nextConfig[key] = userConfig[key]
    }
  }
}

export default nextConfig
