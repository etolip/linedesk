import { describe, expect, it } from 'vitest'
import { createTeamsConnector, isTeamsWebhookUrl, teamsMessage } from './teams.ts'
import type { AppAccess, AppError, FinishedCall } from './types.ts'

type Reply = { status?: number; body?: unknown; text?: string; headers?: Record<string, string> }
type Seen = { url: string; method: string; headers: Headers; body: string }

function fakeFetch(route: (url: string, req: Seen) => Reply) {
  const seen: Seen[] = []
  const doFetch = (async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = String(input)
    const req = {
      url,
      method: init?.method ?? 'GET',
      headers: new Headers(init?.headers),
      body: String(init?.body ?? ''),
    }
    seen.push(req)
    const reply = route(url, req)
    return new Response(reply.text ?? JSON.stringify(reply.body ?? {}), {
      status: reply.status ?? 200,
      headers: reply.headers,
    })
  }) as typeof fetch
  return { doFetch, seen }
}

const HOOK =
  'https://default123.environment.api.powerplatform.com/powerautomate/automations/direct/workflows/abc/triggers/manual/paths/invoke'

const call = (over: Partial<FinishedCall> = {}): FinishedCall => ({
  callId: 'call-1',
  direction: 'in',
  callerNumber: '+15035550142',
  businessNumber: '+15035550100',
  startedAt: '2026-11-16T15:00:00.000Z',
  durationSec: 125,
  title: 'Leaking water heater',
  summary: 'Water heater leaks in the basement.',
  nextSteps: ['Call back with a time', ' '],
  callUrl: 'https://app.example/#call/call-1',
  caller: { name: 'Dana Whitfield', email: null, company: null, phone: '+15035550142' },
  linkedRecordId: null,
  urgent: false,
  labels: {
    nextSteps: 'Next steps',
    openCall: 'Open the call in Linedesk',
    caller: 'Caller',
    number: 'Number',
    urgent: 'Urgent',
    when: 'Nov 16, 2026',
    duration: 'Duration',
  },
  ...over,
})

const accessOf = (webhookUrl?: string): AppAccess => {
  const fn = (async () => '') as AppAccess
  if (webhookUrl !== undefined) fn.webhookUrl = async () => webhookUrl
  return fn
}

describe('isTeamsWebhookUrl', () => {
  it('accepts official HTTPS Power Automate and Teams webhook hosts', () => {
    expect(isTeamsWebhookUrl(HOOK)).toBe(true)
    expect(isTeamsWebhookUrl('https://prod-01.westus.logic.azure.com/workflows/123/triggers/manual/paths/invoke')).toBe(
      true,
    )
    expect(isTeamsWebhookUrl('https://tenant.webhook.office.com/webhookb2/abc/IncomingWebhook/def/ghi')).toBe(true)
    expect(isTeamsWebhookUrl('https://env.api.powerplatform.us/powerautomate/workflows/1')).toBe(true)
  })

  it('rejects non-HTTPS, arbitrary hosts, bare origins, and credentials', () => {
    expect(isTeamsWebhookUrl('http://prod-01.westus.logic.azure.com/workflows/123')).toBe(false)
    expect(isTeamsWebhookUrl('https://evil.example.com/logic.azure.com/workflows/1')).toBe(false)
    expect(isTeamsWebhookUrl('https://logic.azure.com/workflows/1')).toBe(false)
    expect(isTeamsWebhookUrl('https://prod-01.westus.logic.azure.com/')).toBe(false)
    expect(isTeamsWebhookUrl('https://user:pass@prod-01.westus.logic.azure.com/workflows/1')).toBe(false)
  })
})

describe('teamsMessage', () => {
  it('builds an Adaptive Card v1.4 payload with facts, duration, steps, and action', () => {
    const msg = teamsMessage(call({ urgent: true }))
    expect(msg.type).toBe('message')
    const card = msg.attachments[0].content
    expect(card.type).toBe('AdaptiveCard')
    expect(card.version).toBe('1.4')
    expect(card.body[0].text).toBe('Leaking water heater')
    expect(card.body[1]).toMatchObject({ color: 'Attention', text: 'Urgent' })
    expect(card.body[2]).toEqual({
      type: 'FactSet',
      facts: [
        { title: 'Caller', value: 'Dana Whitfield' },
        { title: 'Number', value: '+15035550142' },
        { title: 'Duration', value: '2m 5s' },
      ],
    })
  })
})

describe('createTeamsConnector', () => {
  it('posts Adaptive Card JSON and accepts 202 Accepted', async () => {
    const { doFetch, seen } = fakeFetch(() => ({ status: 202, text: '' }))
    const logged: string[] = []
    const res = await createTeamsConnector({ fetch: doFetch }).pushCall(accessOf(HOOK), call(), {
      onLogged: async id => {
        logged.push(id)
      },
    })
    expect(res).toEqual({ recordId: null, activityId: 'call-1' })
    expect(logged).toEqual(['call-1'])
    expect(seen).toHaveLength(1)
  })

  it('rejects invalid webhook URLs and maps HTTP error statuses', async () => {
    const { doFetch } = fakeFetch(() => ({ status: 404, text: 'Not Found' }))
    await expect(
      createTeamsConnector({ fetch: doFetch }).pushCall(accessOf('https://evil.com/x'), call()),
    ).rejects.toMatchObject({ app: 'teams', kind: 'auth' } satisfies Partial<AppError>)
    await expect(createTeamsConnector({ fetch: doFetch }).pushCall(accessOf(HOOK), call())).rejects.toMatchObject({
      app: 'teams',
      kind: 'auth',
    } satisfies Partial<AppError>)
  })
})
