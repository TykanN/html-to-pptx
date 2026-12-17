'use strict'
const fs = require('node:fs')
const path = require('node:path')

function dependency(name) {
  try { return require.resolve(name) } catch { return null }
}

function chromiumPath() {
  const override = process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
  if (override) return fs.existsSync(override) ? path.resolve(override) : null
  if (!dependency('playwright')) return null
  const full = require('playwright').chromium.executablePath()
  // Derive the cache from Playwright itself, including local or relocated browser installs.
  const match = full.match(/^(.*)[\\/]chromium-(\d+)[\\/]/)
  const candidates = []
  if (match) {
    const shell = path.join(match[1], 'chromium_headless_shell-' + match[2])
    for (const file of [
      'chrome-headless-shell-linux64/chrome-headless-shell',
      'chrome-headless-shell-mac-arm64/chrome-headless-shell',
      'chrome-headless-shell-mac-x64/chrome-headless-shell',
      'chrome-headless-shell-win64/chrome-headless-shell.exe',
      'chrome-mac/headless_shell', 'chrome-linux/headless_shell', 'chrome-win/headless_shell.exe'
    ]) candidates.push(path.join(shell, file))
  }
  return [...candidates, full].find(file => fs.existsSync(file)) || null
}

if (require.main === module) {
  console.log(JSON.stringify({
    node: process.version, playwright: dependency('playwright'), chromium: chromiumPath()
  }))
}
module.exports = {chromiumPath, dependency}
