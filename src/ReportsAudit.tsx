import { useEffect, useState } from 'react'
import type { FormEvent } from 'react'
import type { AccountInfo, IPublicClientApplication } from '@azure/msal-browser'
import { BarChart3, RefreshCw, ShieldCheck } from 'lucide-react'
import { digitalFixApi } from './api'
import type { AuditEvent, ReportKpis, TopService } from './api'

type Props = { account: AccountInfo; instance: IPublicClientApplication }
type Result<T> = { data: T | null; loading: boolean; error: string }
type AuditFilters = { workOrderId: string; userId: string; eventType: string }

const emptyFilters: AuditFilters = { workOrderId: '', userId: '', eventType: '' }
const uuidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i
const loadingResult = <T,>(): Result<T> => ({ data: null, loading: true, error: '' })
const errorMessage = (error: unknown) => error instanceof Error ? error.message : 'Error desconocido'

export function ReportsView({ account, instance }: Props) {
  const [kpis, setKpis] = useState<Result<ReportKpis>>(loadingResult)
  const [services, setServices] = useState<Result<TopService[]>>(loadingResult)
  const [refresh, setRefresh] = useState(0)

  useEffect(() => {
    let active = true
    digitalFixApi.reportKpis(instance, account)
      .then((data) => { if (active) setKpis({ data, loading: false, error: '' }) })
      .catch((error: unknown) => { if (active) setKpis({ data: null, loading: false, error: errorMessage(error) }) })
    digitalFixApi.topServices(instance, account)
      .then((data) => { if (active) setServices({ data, loading: false, error: '' }) })
      .catch((error: unknown) => { if (active) setServices({ data: null, loading: false, error: errorMessage(error) }) })
    return () => { active = false }
  }, [account, instance, refresh])

  return <>
    <ViewHeader eyebrow="INTELIGENCIA OPERACIONAL" title="Reportería" onRefresh={() => {
      setKpis(loadingResult())
      setServices(loadingResult())
      setRefresh((value) => value + 1)
    }} />
    <p className="view-note"><BarChart3 size={16} /> Consultas al BFF. Los cambios de Kafka pueden tardar en reflejarse.</p>
    <section aria-label="Indicadores operacionales">
      {kpis.loading && <p className="empty-message" role="status">Cargando indicadores...</p>}
      {kpis.error && <p className="api-error" role="alert">No se pudieron cargar los indicadores: {kpis.error}</p>}
      {kpis.data && <div className="stats">
        <Metric label="Órdenes creadas · últimas 24 horas" value={kpis.data.ordersPerHour.toLocaleString('es-CL')} tone="lime" />
        <Metric label="Órdenes activas · actuales" value={kpis.data.activeOrders.toLocaleString('es-CL')} tone="amber" />
        <Metric label="Resolución promedio · histórico" value={`${kpis.data.averageResolutionMinutes.toLocaleString('es-CL', { maximumFractionDigits: 1 })} min`} tone="blue" />
      </div>}
      {kpis.data && <p className="view-caption">Los indicadores usan la proyección de reportería actualizada por Kafka. La API devuelve 0 si no hay resoluciones.</p>}
    </section>
    <section className="panel table-panel" aria-label="Servicios más solicitados">
      <div className="table-top"><span><strong>Servicios más solicitados</strong> · últimos 7 días</span><span>Hasta 10 servicios</span></div>
      {services.loading && <p className="empty-message" role="status">Cargando servicios...</p>}
      {services.error && <p className="api-error" role="alert">No se pudieron cargar los servicios: {services.error}</p>}
      {services.data && services.data.length === 0 && <p className="empty-message">No hay servicios solicitados en los últimos 7 días.</p>}
      {services.data && services.data.length > 0 && <table><thead><tr><th>Identificador del servicio</th><th>Órdenes</th></tr></thead>
        <tbody>{services.data.map((service) => <tr key={service.serviceId}><td><code>{service.serviceId}</code></td><td>{service.total.toLocaleString('es-CL')}</td></tr>)}</tbody>
      </table>}
    </section>
  </>
}

function Metric({ label, value, tone }: { label: string; value: string; tone: string }) {
  return <article className="stat"><span className={`stat-mark ${tone}`}><BarChart3 size={16} /></span><small>{label}</small><strong>{value}</strong></article>
}

export function AuditView({ account, instance }: Props) {
  const [draft, setDraft] = useState<AuditFilters>(emptyFilters)
  const [filters, setFilters] = useState<AuditFilters>(emptyFilters)
  const [validationError, setValidationError] = useState('')
  const [events, setEvents] = useState<Result<AuditEvent[]>>(loadingResult)
  const [refresh, setRefresh] = useState(0)

  useEffect(() => {
    let active = true
    const request = filters.workOrderId
      ? digitalFixApi.auditByOrder(instance, account, filters.workOrderId)
      : digitalFixApi.searchAudit(instance, account, { userId: filters.userId, eventType: filters.eventType })
    request.then((data) => {
      if (!active) return
      const filtered = filters.workOrderId
        ? data.filter((event) => (!filters.userId || event.userId === filters.userId) && (!filters.eventType || event.type === filters.eventType))
        : data
      setEvents({ data: [...filtered].sort((a, b) => Date.parse(b.timestamp) - Date.parse(a.timestamp)), loading: false, error: '' })
    }).catch((error: unknown) => {
      if (active) setEvents({ data: null, loading: false, error: errorMessage(error) })
    })
    return () => { active = false }
  }, [account, instance, filters, refresh])

  const search = (event: FormEvent) => {
    event.preventDefault()
    const next = { workOrderId: draft.workOrderId.trim(), userId: draft.userId.trim(), eventType: draft.eventType.trim() }
    if (next.workOrderId && !uuidPattern.test(next.workOrderId)) {
      setValidationError('Ingresa un UUID válido para la orden.')
      return
    }
    setValidationError('')
    setEvents(loadingResult())
    setFilters(next)
  }

  const clear = () => {
    setDraft(emptyFilters)
    setEvents(loadingResult())
    setFilters({ ...emptyFilters })
    setValidationError('')
  }

  return <>
    <ViewHeader eyebrow="CUMPLIMIENTO" title="Auditoría de eventos" onRefresh={() => {
      setEvents(loadingResult())
      setRefresh((value) => value + 1)
    }} />
    <p className="view-note"><ShieldCheck size={16} /> Eventos registrados por audit desde Kafka. La actualización puede tardar unos segundos.</p>
    <p className="view-caption">El usuario registrado proviene de la orden y no necesariamente identifica al actor autenticado. Rol e IP pueden no estar disponibles. Las fechas se muestran en la zona horaria del navegador.</p>
    <section className="panel table-panel" aria-label="Eventos de auditoría">
      <form className="inline-form audit-filters" onSubmit={search}>
        <label>UUID de la orden<input value={draft.workOrderId} onChange={(event) => setDraft({ ...draft, workOrderId: event.target.value })} placeholder="UUID completo (opcional)" /></label>
        <label>Usuario registrado<input value={draft.userId} onChange={(event) => setDraft({ ...draft, userId: event.target.value })} placeholder="Coincidencia exacta" /></label>
        <label>Tipo de evento<input value={draft.eventType} onChange={(event) => setDraft({ ...draft, eventType: event.target.value })} placeholder="Ej. WORK_ORDER_CREATED" /></label>
        <div className="audit-filter-actions"><button className="primary">Buscar</button><button type="button" className="secondary" onClick={clear}>Limpiar</button></div>
      </form>
      {validationError && <p className="api-error" role="alert">{validationError}</p>}
      {events.loading && <p className="empty-message" role="status">Cargando eventos...</p>}
      {events.error && <p className="api-error" role="alert">No se pudieron cargar los eventos: {events.error}</p>}
      {events.data && events.data.length === 0 && <p className="empty-message">No se encontraron eventos para los filtros seleccionados.</p>}
      {events.data && events.data.length > 0 && <div className="audit-list">
        <div className="table-top"><span>{events.data.length} {events.data.length === 1 ? 'evento encontrado' : 'eventos encontrados'}</span></div>
        {events.data.map((event) => <AuditRow key={event.id} event={event} />)}
      </div>}
    </section>
  </>
}

function AuditRow({ event }: { event: AuditEvent }) {
  const date = new Date(event.timestamp)
  const timestamp = Number.isNaN(date.getTime()) ? event.timestamp : date.toLocaleString('es-CL')
  return <article className="audit-event">
    <div className="audit-event-heading"><strong>{event.type}</strong><time dateTime={event.timestamp}>{timestamp}</time></div>
    <p>Orden: <code>{event.workOrderId}</code></p>
    <p>Usuario: {event.userId || 'No registrado'} · Rol: {event.role || 'No registrado'} · IP: {event.sourceIp || 'No registrada'}</p>
    <details><summary>Ver datos del evento</summary><p>Evento: <code>{event.id}</code></p><pre>{JSON.stringify(event.payload, null, 2)}</pre></details>
  </article>
}

function ViewHeader({ eyebrow, title, onRefresh }: { eyebrow: string; title: string; onRefresh: () => void }) {
  return <div className="toolbar"><div><span className="eyebrow">{eyebrow}</span><h2>{title}</h2></div>
    <button className="secondary" type="button" onClick={onRefresh}><RefreshCw size={15} /> Actualizar</button>
  </div>
}
