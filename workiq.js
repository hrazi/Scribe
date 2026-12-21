import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { EventSourceParserStream } from 'eventsource-parser/stream';
import { setTimeout as delay } from 'node:timers/promises';

const endpoint = new URL('https://workiq.svc.cloud.microsoft/mcp');
const subscriptions = '/copilot/communications/realtimeActivityFeed/multiActivitySubscriptions';

export class AppError extends Error {
  constructor(message, status = 502, options) {
    super(message, options);
    this.status = status;
  }
}

function failure(status, detail = '') {
  if (status === 401) return new AppError('Sign in again to continue with WorkIQ.', 401);
  if (status === 403 || /access denied|forbidden/i.test(detail))
    return new AppError('WorkIQ denied access. Check meeting permissions and tenant policy.', 403);
  if (status === 429) return new AppError('WorkIQ is busy. Try again in a minute.', 429);
  if (status === 413 || /too large|4 MB/i.test(detail))
    return new AppError('This transcript exceeds the WorkIQ download limit. Open it in Teams.', 413);
  if (/invalid format/i.test(detail))
    return new AppError('WorkIQ rejected the requested transcript format. Open the transcript in Teams.');
  if (/\b8501\b/.test(detail))
    return new AppError('WorkIQ could not match the live meeting (8501). Check that the meeting is running with transcription on and select the current calendar invite.', 400);
  if (/\b9001\b/.test(detail)) return new AppError('No live transcript is available for this meeting.', 404);
  return new AppError(`WorkIQ could not complete the request${status ? ` (${status})` : ''}. Check the meeting and your access.`);
}

export function unpack(result, name) {
  const text = result.content?.find(part => part.type === 'text')?.text;
  if (result.isError) throw failure(result.structuredContent?.statusCode, JSON.stringify(result.structuredContent?.error) || text);
  let value = result.structuredContent;
  if (!value && text) {
    try { value = JSON.parse(text); }
    catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
      throw failure(null, text);
    }
  }
  const item = value?.results?.[0] ?? (Array.isArray(value) ? value[0] : value);
  if (!item || item.error || item.statusCode >= 400)
    throw failure(item?.statusCode, JSON.stringify(item?.error));
  if (name === 'delete_entity') return item;
  return item.data ?? item;
}

export async function withWorkIQ(getToken, operation) {
  const client = new Client({ name: 'teams-transcript', version: '1.0.0' });
  const sessionId = crypto.randomUUID();
  const transport = new StreamableHTTPClientTransport(endpoint, {
    fetch: async (url, options) => {
      if (new URL(url).origin !== endpoint.origin) throw new AppError('Unexpected WorkIQ host.');
      const headers = new Headers(options.headers);
      headers.set('Authorization', `Bearer ${await getToken()}`);
      return fetch(url, { ...options, headers, redirect: 'error' });
    }
  });
  const call = async (name, args, options) => {
    const result = await client.callTool({ name, arguments: { ...args, sessionId } }, undefined, options);
    return unpack(result, name);
  };
  try {
    await client.connect(transport);
    return await operation(new Meetings(call, getToken));
  } catch (error) {
    if (error instanceof AppError || error.name === 'AbortError') throw error;
    if (typeof error.code === 'number') throw failure(error.code);
    throw new AppError('Could not reach WorkIQ or read its response. Check your connection and sign-in.');
  } finally {
    await client.close();
  }
}

export function teamsUrl(value) {
  if (typeof value !== 'string' || !/^https:\/\/teams\.(?:microsoft\.com|cloud\.microsoft|live\.com)\/(?:l\/meetup-join|meet)\/[^\s]+$/i.test(value))
    throw new AppError('Paste a Teams meeting join link from the invitation.', 400);
  return value;
}

function segment(id) {
  if (typeof id !== 'string' || !id || id === '.' || id === '..') throw new AppError('Invalid resource ID.', 400);
  return encodeURIComponent(id);
}

function transcriptRoot(id) {
  return `/me/onlineMeetings/${segment(id)}/transcripts`;
}

export function parseVtt(input) {
  const blocks = input.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').split(/\n[ \t]*\n+/);
  if (!/^WEBVTT(?:\s|$)/.test(blocks[0])) throw new AppError('Expected a WebVTT transcript from WorkIQ.');
  const rows = [];
  for (const block of blocks) {
    if (/^(NOTE|STYLE|REGION)(\s|$)/.test(block)) continue;
    const lines = block.split('\n');
    const index = lines.findIndex(line => line.includes('-->'));
    if (index < 0) continue;
    const time = lines[index].trim().split(/\s+/)[0].split('.')[0];
    const body = lines.slice(index + 1).join(' ');
    const voice = body.match(/<v(?:\.[^ >]+)*\s+([^>]+)>/);
    const text = body.replace(/<[^>]*>/g, '').trim();
    const decode = s => s.replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&nbsp;', ' ').replaceAll('&amp;', '&');
    if (text) rows.push({ time, speaker: decode(voice?.[1] || 'Speaker'), text: decode(text) });
  }
  if (!rows.length) throw new AppError('No readable speech was found in the transcript.');
  return rows;
}

export class Meetings {
  constructor(call, getToken, request = fetch) {
    this.call = call;
    this.getToken = getToken;
    this.request = request;
  }

  read(path) {
    return this.call('fetch', { entityUrls: [path] });
  }

  async list(path) {
    const results = [];
    const root = path.split('?')[0];
    for (let page = 0; page < 50; page++) {
      const data = await this.read(path);
      if (!Array.isArray(data.value)) throw new AppError('Unexpected WorkIQ collection.');
      results.push(...data.value);
      if (!data['@odata.nextLink']) return results;
      const next = new URL(data['@odata.nextLink'], 'https://graph.microsoft.com');
      if (next.pathname.replace(/^\/(v1\.0|beta)/, '') !== root)
        throw new AppError('Unexpected WorkIQ continuation path.');
      path = root + next.search;
    }
    throw new AppError('Too many results. Choose a narrower time window.');
  }

  async calendar(start, end) {
    const duration = Date.parse(end) - Date.parse(start);
    if (!(duration > 0 && duration <= 26 * 3600000)) throw new AppError('Select one calendar day.', 400);
    const events = await this.list(`/me/calendarView?startDateTime=${encodeURIComponent(start)}&endDateTime=${encodeURIComponent(end)}&$select=subject,start,end,onlineMeeting,isCancelled&$top=50`);
    return events.filter(e => !e.isCancelled && e.onlineMeeting?.joinUrl)
      .map(e => ({ title: e.subject || 'Teams meeting', start: e.start, end: e.end, url: e.onlineMeeting.joinUrl }))
      .sort((a, b) => a.start.dateTime.localeCompare(b.start.dateTime));
  }

  async lookup(url, fields) {
    const filter = `JoinWebUrl eq '${teamsUrl(url).replaceAll("'", "''")}'`;
    const meetings = await this.list(`/me/onlineMeetings?$filter=${encodeURIComponent(filter).replaceAll("'", '%27')}&$select=${fields}`);
    if (meetings.length > 1) throw new AppError('Multiple meetings matched. Use the original link from your calendar.', 400);
    return meetings[0];
  }

  async archive(url) {
    const meeting = await this.lookup(url, 'id,subject');
    if (!meeting) throw new AppError('Could not identify the meeting. Use the original link from your calendar.', 404);
    const { id, subject } = meeting;
    const items = await this.list(`${transcriptRoot(id)}?$select=id,createdDateTime,endDateTime&$top=50`);
    return { id, subject, items: items.sort((a, b) => Date.parse(b.createdDateTime) - Date.parse(a.createdDateTime)) };
  }

  async download(meetingId, transcriptId) {
    // Teams rejects WorkIQ's default JSON/plain-text format for transcripts.
    const path = `${transcriptRoot(meetingId)}/${segment(transcriptId)}/content?$format=text%2Fvtt`;
    const file = await this.call('fetch_blob', { path });
    if (!file.base64Content) throw new AppError('WorkIQ did not return transcript bytes.');
    return parseVtt(Buffer.from(file.base64Content, 'base64').toString('utf8'));
  }

  async catchUp(entityUrl, userId, signal, receive, emit) {
    while (!signal.aborted) {
      // WorkIQ centers the requested window on seedDateTime.
      const jsonBody = { userId, artifactTypes: ['Transcript'], seedDateTime: new Date(Date.now() - 60000).toISOString(), rangeInSec: 60, maxResults: 100 };
      let nextLink;
      let count = 0;
      let wait = 10000;
      try {
        do {
          const suffix = nextLink ? `?skipToken=${encodeURIComponent(nextLink)}` : '';
          const page = await this.call('do_action', {
            actionUrl: `${entityUrl}/getArtifacts${suffix}`, jsonBody
          }, { signal, timeout: 15000 });
          if (signal.aborted) return;
          if (!Array.isArray(page.payloads)) throw new AppError('Unexpected WorkIQ catch-up response.');
          count += page.payloads.length;
          for (const frame of page.payloads) receive(frame, true);
          if (page.nextLink && nextLink === page.nextLink) throw new AppError('WorkIQ repeated a transcript page.');
          nextLink = page.nextLink;
        } while (nextLink && !signal.aborted);
        if (!signal.aborted) emit({ type:'check', count });
      } catch (error) {
        if (signal.aborted) return;
        if (error instanceof AppError && error.status === 404) {
          emit({ type:'check', count, message:'WorkIQ reports no live transcript yet (9001).' });
        } else {
          const reason = error instanceof AppError ? error.message : 'WorkIQ did not respond.';
          const retry = error.status === 429 || error.status >= 500 || error.code === -32001;
          if (error.status === 429) wait = 60000;
          emit({ type:'check', failed:true, message:`${reason} ${retry ? `Retrying in ${wait / 1000}s.` : 'Catch-up stopped.'}` });
          if (!retry) return;
        }
      }
      await delay(wait, undefined, { signal });
    }
  }

  async listen(stream, entityUrl, userId, signal, emit) {
    const seen = new Set();
    const receive = (frame, recovered = false) => {
      if (signal.aborted || typeof frame.text !== 'string' || !frame.text.trim()) return;
      const time = frame.audioCaptureDateTime;
      const key = Date.parse(time);
      if (Number.isFinite(key)) {
        if (seen.has(key)) return;
        seen.add(key);
      }
      emit({ type:'segment', speaker:frame.speaker?.user?.displayName || 'Speaker',
        time, text:frame.text, ...(recovered && { recovered:true }) });
    };
    const stop = new AbortController();
    const catchUpSignal = AbortSignal.any([signal, stop.signal]);
    // A quiet SSE connection may not send response headers until the first event.
    emit({ type:'status', message:'Subscribed. Opening live stream...' });
    const recovery = this.catchUp(entityUrl, userId, catchUpSignal, receive, emit).catch(error => {
      if (!catchUpSignal.aborted) emit({ type:'check', failed:true, message:'WorkIQ catch-up stopped unexpectedly.' });
    });
    try {
      const response = await this.request(stream, {
        headers: { Accept: 'text/event-stream', Authorization: `Bearer ${await this.getToken()}` },
        signal, redirect: 'error'
      });
      if (!response.ok) throw failure(response.status);
      if (!response.headers.get('content-type')?.startsWith('text/event-stream'))
        throw new AppError('WorkIQ did not return an event stream.');
      emit({ type:'status', message:'Live stream open.' });
      const events = response.body.pipeThrough(new TextDecoderStream(), { signal })
        .pipeThrough(new EventSourceParserStream({ maxBufferSize: 1024 * 1024 }));
      for await (const { event, data } of events) {
        if (event && !['message', 'segment', 'status', 'terminated', 'error'].includes(event)) continue;
        if (!event && !data.trim().startsWith('{')) continue;
        const frame = JSON.parse(data);
        if (event === 'error') throw failure(null, String(frame.code));
        if (event === 'terminated') {
          emit({ type: 'status', message: frame.reason || 'Meeting ended.' });
          return;
        }
        if (event === 'status') emit({ type: 'status', message: `WorkIQ stream: ${frame.state}` });
        else receive(frame);
      }
      throw new AppError('The stream disconnected. Start live mode again to reconnect.');
    } finally {
      stop.abort();
      await recovery;
    }
  }

  async live(url, signal, emit) {
    const joinUrl = teamsUrl(url);
    const { id: userId } = await this.read('/me?$select=id');
    if (!userId) throw new AppError('Could not identify the signed-in user.');
    signal.throwIfAborted();
    // Calendar links can resolve in onlineMeetings but fail live subscription with 8501.
    const meeting = await this.lookup(joinUrl, 'joinMeetingIdSettings');
    const { joinMeetingId, passcode, isPasscodeRequired } = meeting?.joinMeetingIdSettings ?? {};
    const meetingInfo = joinMeetingId && (!isPasscodeRequired || passcode)
      ? { '@odata.type': '#microsoft.graph.joinMeetingIdMeetingInfo', joinMeetingId, ...(passcode && { passcode }) }
      : { '@odata.type': '#microsoft.graph.joinUrlMeetingInfo', joinUrl };
    signal.throwIfAborted();
    const subscription = await this.call('create_entity', {
      parentUrl: subscriptions,
      jsonBody: {
        '@odata.type': '#microsoft.graph.multiActivitySubscription', userId,
        meetingInfo,
        activities: { transcript: { '@odata.type': '#microsoft.graph.transcriptActivity' } }
      }
    });
    if (!subscription.id) throw new AppError('WorkIQ did not confirm a subscription ID. Check Teams before retrying.');
    const entityUrl = `${subscriptions}/${segment(subscription.id)}`;
    try {
      signal.throwIfAborted();
      const activity = subscription.activities?.transcript?.transport?.url
        ? subscription : await this.read(entityUrl);
      const stream = new URL(activity.activities?.transcript?.transport?.url ?? '', endpoint);
      if (stream.origin !== endpoint.origin || !/^\/mcp\/streams(?:\/|$)/.test(stream.pathname))
        throw new AppError('WorkIQ did not provide a trusted stream URL.');
      await this.listen(stream, entityUrl, userId, signal, emit);
    } finally {
      try {
        const result = await this.call('delete_entity', { entityUrl });
        if (!(result.statusCode >= 200 && result.statusCode < 300))
          throw new AppError('Missing unsubscribe acknowledgement.');
      } catch (error) {
        throw new AppError('Could not confirm unsubscribe. Check the meeting in Teams.', 502, { cause: error });
      }
    }
  }
}
