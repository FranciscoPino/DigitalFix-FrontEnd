// @vitest-environment jsdom
import { PublicClientApplication } from '@azure/msal-browser'
import type { AccountInfo, AuthenticationResult } from '@azure/msal-browser'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { digitalFixApi } from './api'

const account: AccountInfo = {
  homeAccountId: 'home', localAccountId: 'local', environment: 'example.com',
  tenantId: 'tenant', username: 'test@example.com',
}
const instance = new PublicClientApplication({ auth: { clientId: 'test-client' } })
const acquireTokenSilent = vi.spyOn(instance, 'acquireTokenSilent')
  .mockResolvedValue({ accessToken: 'test-token' } as AuthenticationResult)
const orderId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'

afterEach(() => {
  vi.unstubAllGlobals()
  vi.clearAllMocks()
})

describe('consultas de reportes y auditoría al BFF', () => {
  it('envía las rutas de reportes y el token de acceso', async () => {
    const fetchMock = vi.fn().mockResolvedValue({ ok: true, status: 200, json: async () => ({}) })
    vi.stubGlobal('fetch', fetchMock)

    await digitalFixApi.reportKpis(instance, account)
    await digitalFixApi.topServices(instance, account)

    expect(fetchMock.mock.calls[0][0]).toMatch(/\/api\/report\/kpis\?range=last24h$/)
    expect(fetchMock.mock.calls[1][0]).toMatch(/\/api\/report\/top-services\?range=last7d$/)
    expect(fetchMock.mock.calls[0][1].headers.Authorization).toBe('Bearer test-token')
    expect(acquireTokenSilent).toHaveBeenCalledWith(expect.objectContaining({ account }))
  })

  it('codifica los filtros y consulta el timeline de la orden', async () => {
    const fetchMock = vi.fn().mockResolvedValue({ ok: true, status: 200, json: async () => [] })
    vi.stubGlobal('fetch', fetchMock)

    await digitalFixApi.searchAudit(instance, account, { userId: 'ana+ventas@empresa.cl', eventType: 'WORK ORDER' })
    await digitalFixApi.auditByOrder(instance, account, orderId)

    const url = new URL(fetchMock.mock.calls[0][0])
    expect(url.pathname).toMatch(/\/api\/audit$/)
    expect(url.searchParams.get('userId')).toBe('ana+ventas@empresa.cl')
    expect(url.searchParams.get('eventType')).toBe('WORK ORDER')
    expect(fetchMock.mock.calls[1][0]).toMatch(new RegExp(`/api/audit/${orderId}$`))
  })

  it('propaga errores de autorización sin reintentar', async () => {
    const fetchMock = vi.fn().mockResolvedValue({ ok: false, status: 403, text: async () => 'Forbidden' })
    vi.stubGlobal('fetch', fetchMock)

    await expect(digitalFixApi.searchAudit(instance, account, {})).rejects.toThrow('API 403: Forbidden')
    expect(fetchMock).toHaveBeenCalledTimes(1)
  })
})
