// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react'
import type { AccountInfo, IPublicClientApplication } from '@azure/msal-browser'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { digitalFixApi } from './api'
import type { AuditEvent } from './api'
import { AuditView, ReportsView } from './ReportsAudit'

vi.mock('./api', () => ({
  digitalFixApi: { reportKpis: vi.fn(), topServices: vi.fn(), searchAudit: vi.fn(), auditByOrder: vi.fn() },
}))

const account: AccountInfo = {
  homeAccountId: 'home', localAccountId: 'local', environment: 'example.com',
  tenantId: 'tenant', username: 'test@example.com',
}
const instance = {} as IPublicClientApplication
const orderId = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
const events: AuditEvent[] = [
  { id: '1', workOrderId: orderId, type: 'WORK_ORDER_CREATED', userId: 'ana+ventas@empresa.cl', role: null, timestamp: '2026-01-01T10:00:00Z', sourceIp: null, payload: { status: 'CREATED' } },
  { id: '2', workOrderId: orderId, type: 'WORK_ORDER_CLOSED', userId: 'otro', role: 'Admin', timestamp: '2026-01-02T10:00:00Z', sourceIp: null, payload: { status: 'CLOSED' } },
]

beforeEach(() => vi.resetAllMocks())
afterEach(cleanup)

describe('Reportería', () => {
  it('muestra los indicadores y servicios devueltos por la API', async () => {
    vi.mocked(digitalFixApi.reportKpis).mockResolvedValue({ ordersPerHour: 14, activeOrders: 3, averageResolutionMinutes: 52.5, source: 'projection', range: 'last24h' })
    vi.mocked(digitalFixApi.topServices).mockResolvedValue([{ serviceId: 'service-1', total: 6 }])
    render(<ReportsView account={account} instance={instance} />)
    expect(await screen.findByText('52,5 min')).toBeTruthy()
    expect(screen.getByText('14')).toBeTruthy()
    expect(await screen.findByText('service-1')).toBeTruthy()
  })

  it('muestra un error parcial sin ocultar los servicios disponibles', async () => {
    vi.mocked(digitalFixApi.reportKpis).mockRejectedValue(new Error('API 403'))
    vi.mocked(digitalFixApi.topServices).mockResolvedValue([{ serviceId: 'service-1', total: 6 }])
    render(<ReportsView account={account} instance={instance} />)
    expect(await screen.findByRole('alert')).toHaveProperty('textContent', expect.stringContaining('API 403'))
    expect(await screen.findByText('service-1')).toBeTruthy()
  })
})

describe('Auditoría', () => {
  it('consulta los filtros por usuario y muestra el resultado', async () => {
    vi.mocked(digitalFixApi.searchAudit).mockResolvedValueOnce(events).mockResolvedValueOnce([events[0]])
    render(<AuditView account={account} instance={instance} />)
    await screen.findByText('2 eventos encontrados')
    fireEvent.change(screen.getByLabelText('Usuario registrado'), { target: { value: 'ana+ventas@empresa.cl' } })
    fireEvent.click(screen.getByRole('button', { name: 'Buscar' }))
    await screen.findByText('1 evento encontrado')
    expect(digitalFixApi.searchAudit).toHaveBeenLastCalledWith(instance, account, { userId: 'ana+ventas@empresa.cl', eventType: '' })
    expect(screen.getByText('WORK_ORDER_CREATED')).toBeTruthy()
    expect(screen.queryByText('WORK_ORDER_CLOSED')).toBeNull()
  })

  it('valida el UUID y combina los filtros con el timeline de la orden', async () => {
    vi.mocked(digitalFixApi.searchAudit).mockResolvedValue(events)
    vi.mocked(digitalFixApi.auditByOrder).mockResolvedValue(events)
    render(<AuditView account={account} instance={instance} />)
    await screen.findByText('2 eventos encontrados')
    fireEvent.change(screen.getByLabelText('UUID de la orden'), { target: { value: 'inválido' } })
    fireEvent.click(screen.getByRole('button', { name: 'Buscar' }))
    expect(screen.getByRole('alert').textContent).toContain('UUID válido')
    expect(digitalFixApi.auditByOrder).not.toHaveBeenCalled()
    fireEvent.change(screen.getByLabelText('UUID de la orden'), { target: { value: orderId } })
    fireEvent.change(screen.getByLabelText('Usuario registrado'), { target: { value: 'ana+ventas@empresa.cl' } })
    fireEvent.change(screen.getByLabelText('Tipo de evento'), { target: { value: 'WORK_ORDER_CREATED' } })
    fireEvent.click(screen.getByRole('button', { name: 'Buscar' }))
    await waitFor(() => expect(digitalFixApi.auditByOrder).toHaveBeenCalledWith(instance, account, orderId))
    expect(await screen.findByText('1 evento encontrado')).toBeTruthy()
    expect(screen.queryByText('WORK_ORDER_CLOSED')).toBeNull()
  })

  it('permite reintentar un error y muestra el estado vacío', async () => {
    vi.mocked(digitalFixApi.searchAudit).mockRejectedValueOnce(new Error('API 503')).mockResolvedValueOnce([])
    render(<AuditView account={account} instance={instance} />)
    expect(await screen.findByRole('alert')).toHaveProperty('textContent', expect.stringContaining('API 503'))
    fireEvent.click(screen.getByRole('button', { name: 'Actualizar' }))
    expect(await screen.findByText('No se encontraron eventos para los filtros seleccionados.')).toBeTruthy()
    expect(digitalFixApi.searchAudit).toHaveBeenCalledTimes(2)
  })

  it('muestra los eventos más recientes primero con su fecha original', async () => {
    vi.mocked(digitalFixApi.searchAudit).mockResolvedValue(events)
    render(<AuditView account={account} instance={instance} />)
    await screen.findByText('2 eventos encontrados')
    const times = screen.getAllByText(/2026/).filter((element) => element.tagName === 'TIME')
    expect(times.map((element) => element.getAttribute('datetime'))).toEqual([
      '2026-01-02T10:00:00Z', '2026-01-01T10:00:00Z',
    ])
  })
})
