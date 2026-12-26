/** Behavioral checks for packaged smoke probe results. */

import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  assertAttachmentProbe,
  assertOfficeSkillsLoadable,
  ATTACHMENT_PROBE_FILE_TEXT,
  ATTACHMENT_PROBE_IMAGE_EDGE,
  ATTACHMENT_PROBE_REQUEST_EDGE,
  hostRuntimeDirectory,
  smokeOfficeOperations,
  type AttachmentProbeResult,
} from '../scripts/smoke-runtime.ts'

/** Split an absolute path so expectations hold with either separator. */
const segments = (path: string): string[] => path.split(/[\\/]/u)

const probe: AttachmentProbeResult = {
  image: {
    mediaType: 'image/png', width: ATTACHMENT_PROBE_IMAGE_EDGE, height: ATTACHMENT_PROBE_IMAGE_EDGE, storedBytes: 611,
    request: { mediaType: 'image/jpeg', width: ATTACHMENT_PROBE_REQUEST_EDGE, height: ATTACHMENT_PROBE_REQUEST_EDGE, depth: 'uchar', space: 'srgb' },
  },
  // The probe text is ASCII, so its length is its byte length.
  file: { bytes: ATTACHMENT_PROBE_FILE_TEXT.length, text: ATTACHMENT_PROBE_FILE_TEXT },
}

const loadedSkills = [
  { name: 'office', bytes: 772 },
  { name: 'office-docx', bytes: 4543 },
  { name: 'office-pptx', bytes: 5167 },
  { name: 'office-xlsx', bytes: 5611 },
]

describe('assertOfficeSkillsLoadable', () => {
  it('accepts all four Office skills with nonempty bodies and no path', () => {
    expect(() => { assertOfficeSkillsLoadable(loadedSkills) }).not.toThrow()
  })

  it('rejects an unlisted or empty Office skill and reports every result', () => {
    const results = loadedSkills.map(skill => skill.name === 'office-docx' ? { ...skill, bytes: 0 } : skill)
    expect(() => { assertOfficeSkillsLoadable(results) }).toThrow(
      `desktop runtime: packaged Office skills are not loadable: ${JSON.stringify(results)}`,
    )
  })

  it('rejects results missing a bundled Office skill', () => {
    const results = loadedSkills.filter(skill => skill.name !== 'office-xlsx')
    expect(() => { assertOfficeSkillsLoadable(results) }).toThrow(
      `desktop runtime: packaged Office skills are not loadable: ${JSON.stringify(results)}`,
    )
  })

  it('ignores empty results for skills outside the bundled Office set', () => {
    expect(() => { assertOfficeSkillsLoadable([...loadedSkills, { name: 'other', bytes: 0 }]) }).not.toThrow()
  })
})

describe('smokeOfficeOperations', () => {
  const intel = { platform: 'darwin', arch: 'x64' } as const
  const hosted = { RUNNER_ENVIRONMENT: 'github-hosted', DSH_DESKTOP_UNSIGNED: '1', DSH_OFFICE_CONVERSION_TIMEOUT_MS: '180000' }
  const run = (environment: NodeJS.ProcessEnv = hosted, arch = 'x64') =>
    smokeOfficeOperations('http://localhost/', 'test', { ...intel, arch }, environment)
  const timeout = () => new Response('engine timeout', { status: 504, headers: { 'x-office-kit-error': 'timeout' } })
  function valid(path: string): Response {
    if (path.endsWith('/pdf')) return new Response('%PDF-1.7\n%%EOF\n')
    if (path.endsWith('/images')) return Response.json(['89504e470d0a1a0a'])
    return new Response('504b0304')
  }
  afterEach(() => { vi.restoreAllMocks() })

  it('retries only the timed-out export and gives each operation its own engine deadline plus HTTP overhead', async () => {
    const paths: string[] = []
    const deadlines = vi.spyOn(AbortSignal, 'timeout')
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => {})
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const path = new URL(String(input)).pathname.slice('/desktop-smoke-office/'.length)
      const fail = path === 'xlsx/ods' && !paths.includes(path)
      paths.push(path)
      return fail ? timeout() : valid(path)
    })
    await run()
    expect(paths).toEqual(['docx/pdf', 'docx/images', 'docx/odt', 'xlsx/pdf', 'xlsx/images', 'xlsx/ods', 'xlsx/ods',
      'xlsx/recalculate', 'pptx/pdf', 'pptx/images', 'pptx/odp'])
    expect(deadlines.mock.calls).toEqual(paths.map(() => [240_000]))
    expect(warning).toHaveBeenCalledWith(expect.stringContaining('xlsx ods timed out'))
  })

  it('stops on the second engine timeout and identifies the failed operation', async () => {
    const request = vi.spyOn(globalThis, 'fetch').mockImplementation(async () => timeout())
    await expect(run()).rejects.toThrow('docx pdf failed on attempt 2')
    expect(request).toHaveBeenCalledTimes(2)
  })

  it.each([
    ['self-hosted', '1', 'x64'], ['github-hosted', '0', 'x64'], ['github-hosted', '1', 'arm64'],
  ])('does not retry outside unsigned hosted Intel builds (%s, unsigned=%s, %s)', async (runner, unsigned, arch) => {
    const request = vi.spyOn(globalThis, 'fetch').mockImplementation(async () => timeout())
    await expect(run({ RUNNER_ENVIRONMENT: runner, DSH_DESKTOP_UNSIGNED: unsigned }, arch)).rejects.toThrow('attempt 1')
    expect(request).toHaveBeenCalledOnce()
  })

  it.each([
    ['unclassified gateway timeout', 'docx/pdf', () => new Response('timeout', { status: 504 })],
    ['provider failure', 'docx/pdf', () => new Response('provider failed', { status: 500 })],
    ['transport failure', 'docx/pdf', () => { throw new Error('disconnected') }],
    ['truncated PDF', 'docx/pdf', () => new Response('%PDF-1.7')],
    ['empty image list', 'xlsx/images', () => Response.json([])],
    ['invalid PNG', 'docx/images', () => Response.json(['bad'])],
    ['invalid ODS', 'xlsx/ods', () => new Response('bad')],
    ['invalid recalculation', 'xlsx/recalculate', () => new Response('bad')],
  ] as const)('fails immediately on %s', async (_label, operation, failure) => {
    const request = vi.spyOn(globalThis, 'fetch').mockImplementation(async (input) => {
      const path = String(input)
      return path.endsWith(operation) ? failure() : valid(path)
    })
    await expect(run()).rejects.toThrow(`${operation.replace('/', ' ')} failed on attempt 1`)
    expect(request.mock.calls.filter(([input]) => String(input).endsWith(operation))).toHaveLength(1)
  })
})

describe('assertAttachmentProbe', () => {
  it('accepts a normalized PNG, its smaller request version and the verbatim file', () => {
    expect(() => { assertAttachmentProbe(probe) }).not.toThrow()
  })

  it('accepts a WebP request version for an image with alpha', () => {
    const webp = { ...probe, image: { ...probe.image, request: { ...probe.image.request, mediaType: 'image/webp' } } }
    expect(() => { assertAttachmentProbe(webp) }).not.toThrow()
  })

  const rejected: ReadonlyArray<readonly [string, AttachmentProbeResult]> = [
    ['an unnormalized image size', { ...probe, image: { ...probe.image, width: ATTACHMENT_PROBE_IMAGE_EDGE + 1 } }],
    ['a missing stored object', { ...probe, image: { ...probe.image, storedBytes: 0 } }],
    ['an enlarged request image', { ...probe, image: { ...probe.image, request: { ...probe.image.request, width: ATTACHMENT_PROBE_IMAGE_EDGE } } }],
    ['an unverified request colour space', { ...probe, image: { ...probe.image, request: { ...probe.image.request, space: 'rgb' } } }],
    ['a truncated file body', { ...probe, file: { bytes: ATTACHMENT_PROBE_FILE_TEXT.length - 1, text: ATTACHMENT_PROBE_FILE_TEXT } }],
    ['different file bytes', { ...probe, file: { ...probe.file, text: 'desktop runtime attachment smoke' } }],
  ]
  it.each(rejected)('rejects %s and reports the complete result', (_case, result) => {
    expect(() => { assertAttachmentProbe(result) }).toThrow(
      `desktop runtime: image or file attachment round-trip failed: ${JSON.stringify(result)}`,
    )
  })
})

describe('hostRuntimeDirectory', () => {
  it('reads a packaged Linux runtime from its unpacked copy', () => {
    expect(segments(hostRuntimeDirectory('/install/resources/app.asar/dsh', 'linux')))
      .toEqual(['', 'install', 'resources', 'app.asar.unpacked', 'dsh'])
  })

  it.each(['win32', 'darwin'] as const)('keeps the archived runtime for packaged %s', (platform) => {
    const runtime = '/install/resources/app.asar/dsh'
    expect(hostRuntimeDirectory(runtime, platform)).toBe(runtime)
  })

  it('keeps a prepared Linux runtime outside an application archive', () => {
    const runtime = '/build/targets/linux-x64/dsh'
    expect(hostRuntimeDirectory(runtime, 'linux')).toBe(runtime)
  })
})
