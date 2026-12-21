import test from 'node:test';
import assert from 'node:assert/strict';
import { Meetings, parseVtt, unpack } from './workiq.js';

const joinUrl = 'https://teams.microsoft.com/l/meetup-join/19%3ameeting%40thread/0?context=%7B%7D';

test('saved transcript: resolve original URL, page recurring meetings, download the selected recording', async () => {
  const vtt = '\uFEFFWEBVTT\r\n\r\n1\r\n00:00:12.343 --> 00:00:14.789\r\n<v Lee>Notes &amp;\r\nupdates.</v>\r\n';
  const api = new Meetings(async (name, args) => {
    if (name === 'fetch_blob') {
      assert.equal(args.path, '/me/onlineMeetings/a%2Bb/transcripts/older/content?$format=text%2Fvtt');
      return { base64Content: Buffer.from(vtt).toString('base64') };
    }
    const path = args.entityUrls[0];
    if (path.startsWith('/me/onlineMeetings?')) {
      assert.equal(new URL(path, 'https://example.org').searchParams.get('$filter'), `JoinWebUrl eq '${joinUrl}'`);
      return unpack({ structuredContent: { results: [{ statusCode: 200, data: { value: [{ id: 'a+b' }] } }] } });
    }
    if (path.endsWith('skiptoken=abc%3D')) return { value: [{ id: 'newer', createdDateTime: '2026-09-15' }] };
    return {
      value: [{ id: 'older', createdDateTime: '2026-09-08' }],
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/onlineMeetings/a%2Bb/transcripts?$skiptoken=abc%3D'
    };
  });
  const archive = await api.archive(joinUrl);
  assert.deepEqual(archive.items.map(i => i.id), ['newer','older']);
  assert.deepEqual(await api.download(archive.id, archive.items[1].id),
    [{ time: '00:00:12', speaker: 'Lee', text: 'Notes & updates.' }]);
  assert.throws(() => parseVtt('file unavailable'), /WebVTT/);
});

test('invalid transcript format is not reported as a meeting access issue', () => {
  const detail = { statusCode: 400, error: { error: { code: 'BadRequest', message: "Invalid format 'application/json, text/plain' specified." } } };
  const result = { isError: true, content: [{ type: 'text', text: JSON.stringify(detail) }] };
  assert.throws(() => unpack(result, 'fetch_blob'), /transcript format/i);
});

test('policy denial is reported, not mistaken for an empty transcript list', async () => {
  const api = new Meetings(async () => unpack({ structuredContent: { results: [{ statusCode: 403 }] } }));
  await assert.rejects(api.archive(joinUrl), { status: 403 });
  await assert.rejects(api.archive('https://example.org/meet/1'), { status: 400 });
});

function liveMeeting(stream, request, settings, artifacts = () => ({ payloads: [] })) {
  const calls = [];
  const api = new Meetings(async (name, args) => {
    calls.push({ name, args });
    if (name === 'fetch') {
      if (args.entityUrls[0] === '/me?$select=id') return { id: 'caller' };
      assert.match(args.entityUrls[0], /joinMeetingIdSettings/);
      return { value: [{ joinMeetingIdSettings: settings }] };
    }
    if (name === 'create_entity') return unpack({ structuredContent: { statusCode: 200,
      data: { id: 'sub', activities: { transcript: { status: 'running', transport: { url: stream } } } }
    } }, name);
    if (name === 'do_action') return artifacts(args);
    if (name === 'delete_entity') return unpack({ structuredContent: { statusCode: 204, data: null } }, name);
    assert.fail(`Unexpected tool: ${name}`);
  }, async () => 'test', request);
  return { api, calls };
}

test('live stream: resolves calendar links to numeric join details, reads fragmented SSE, and unsubscribes', async () => {
  const settings = { joinMeetingId: '1234567890123', passcode: 'fixture', isPasscodeRequired: true };
  const { api, calls } = liveMeeting('/mcp/streams?t=test', async () => new Response(new ReadableStream({
    start(controller) {
      const encoder = new TextEncoder();
      controller.enqueue(encoder.encode('event: segment\r\ndata: {"speaker":{"user":{"displayName":"A"}},"tex'));
      controller.enqueue(encoder.encode('t":"Hello","audioCaptureDateTime":"2026-05-01T12:00:05Z"}\r\n\r\nevent: terminated\ndata: {"reason":"Ended"}\n\n'));
      controller.close();
    }
  }), { headers: { 'content-type':'text/event-stream' } }), settings);
  const events = [];
  await api.live(joinUrl, new AbortController().signal, event => events.push(event));
  const creates = calls.filter(c => c.name === 'create_entity');
  assert.equal(creates.length, 1);
  const { jsonBody, parentUrl } = creates[0].args;
  assert.equal(jsonBody.userId, 'caller');
  assert.deepEqual(jsonBody.meetingInfo, {
    '@odata.type': '#microsoft.graph.joinMeetingIdMeetingInfo', joinMeetingId: settings.joinMeetingId, passcode: settings.passcode
  });
  assert.ok(!JSON.stringify(events).includes(settings.passcode));
  assert.deepEqual(events.find(e => e.type === 'segment'), { type:'segment', speaker:'A', time:'2026-05-01T12:00:05Z', text:'Hello' });
  assert.equal(events.at(-1).message, 'Ended');
  assert.equal(calls.at(-1).name, 'delete_entity');
  assert.equal(calls.at(-1).args.entityUrl, `${parentUrl}/sub`);
});

test('catch-up delivers words before the stream sends headers, and Stop cancels both paths', async () => {
  const stop = new AbortController();
  const timeout = setTimeout(() => stop.abort(), 1000);
  const pending = (_, { signal }) => new Promise((resolve, reject) => {
    signal.throwIfAborted();
    signal.addEventListener('abort', () => reject(signal.reason), { once:true });
  });
  const { api, calls } = liveMeeting('/mcp/streams?t=test', pending, undefined, ({ jsonBody }) => {
    const end = Date.parse(jsonBody.seedDateTime) + jsonBody.rangeInSec * 1000;
    assert.ok(Math.abs(Date.now() - end) < 2000);
    return unpack({ structuredContent: { statusCode: 200, data: {
      payloads: [{ text:'Recovered', audioCaptureDateTime:new Date().toISOString() }], nextLink:null
    } } }, 'do_action');
  });
  const events = [];
  try {
    await assert.rejects(api.live(joinUrl, stop.signal, event => {
      events.push(event);
      if (event.type === 'check') stop.abort();
    }), { name:'AbortError' });
  } finally { clearTimeout(timeout); }
  assert.equal(events.find(e => e.type === 'segment')?.text, 'Recovered');
  assert.equal(events.find(e => e.type === 'check')?.count, 1);
  assert.equal(calls.at(-1).name, 'delete_entity');
});

test('quiet stream recovers paged WorkIQ speech, deduplicates overlaps and accepts unnamed events', async () => {
  const frame = { audioCaptureDateTime: '2026-12-21T17:51:34Z', speaker: { user: { displayName: 'Test' } }, text: 'First' };
  const next = { ...frame, audioCaptureDateTime: '2026-12-21T17:51:35Z', text: 'Next' };
  const last = { ...frame, audioCaptureDateTime: '2026-12-21T17:51:36Z', text: 'Last' };
  let controller;
  const { api, calls } = liveMeeting('/mcp/streams?t=test', async () => new Response(new ReadableStream({
    start(stream) { controller = stream; }
  }), { headers: { 'content-type':'text/event-stream' } }), undefined, ({ actionUrl, jsonBody }) => {
    assert.equal(jsonBody.userId, 'caller');
    assert.deepEqual(jsonBody.artifactTypes, ['Transcript']);
    if (actionUrl.endsWith('/getArtifacts')) return { payloads: [frame], nextLink: 'a+/=' };
    assert.ok(actionUrl.endsWith('/getArtifacts?skipToken=a%2B%2F%3D'));
    return { payloads: [next], nextLink: null };
  });
  const lines = [];
  await api.live(joinUrl, AbortSignal.timeout(2000), event => {
    if (event.type !== 'segment') return;
    lines.push(event.text);
    if (event.text === 'Next') {
      controller.enqueue(new TextEncoder().encode(`event: segment\ndata: ${JSON.stringify(next)}\n\ndata: ${JSON.stringify(last)}\n\nevent: terminated\ndata: {}\n\n`));
      controller.close();
    }
  });
  assert.deepEqual(lines, ['First','Next','Last']);
  assert.equal(calls.at(-1).name, 'delete_entity');
});

test('live meeting lookup error 8501 is actionable without revealing join details', () => {
  const detail = { statusCode: 400, error: { code: 'meeting_not_found', upstream: '8501', message: 'private details' } };
  for (const result of [{ structuredContent: detail }, { content: [{ type:'text', text:JSON.stringify(detail) }] }]) {
    assert.throws(() => unpack({ ...result, isError:true }, 'create_entity'), error =>
      error.message.includes('8501') && error.message.includes('transcription') && !error.message.includes('private details'));
  }
});

test('stream cancellation and untrusted transport both remove only the created subscription', async () => {
  const controller = new AbortController();
  const stopped = liveMeeting('/mcp/streams/one', async (_, { signal }) => {
    controller.abort();
    signal.throwIfAborted();
  });
  await assert.rejects(stopped.api.live(joinUrl, controller.signal, () => {}), { name:'AbortError' });
  assert.equal(stopped.calls.find(c => c.name === 'create_entity').args.jsonBody.meetingInfo.joinUrl, joinUrl);
  assert.equal(stopped.calls.at(-1).name, 'delete_entity');
  const foreign = liveMeeting('https://example.org/mcp/streams/one', () => assert.fail('Unexpected request'));
  await assert.rejects(foreign.api.live(joinUrl, new AbortController().signal, () => {}), /trusted stream/);
  assert.equal(foreign.calls.at(-1).name, 'delete_entity');
});
