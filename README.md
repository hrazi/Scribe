# Scribe

Read Microsoft Teams transcripts during a meeting or after it ends. Scribe runs on
your computer and retrieves transcripts through **Microsoft WorkIQ**. It doesn't
record audio or start transcription in Teams.

Choose a meeting from your calendar or paste a Teams join link. Search by speaker
or phrase, then save the transcript as a timestamped text file.

[Quick start](#quick-start) · [Compare modes](#when-each-transcript-mode-works) ·
[Post-meeting transcript](#post-meeting-transcript) ·
[Real-time meeting transcript](#real-time-meeting-transcript)

**Technical details:** [Post-meeting retrieval](#post-meeting-retrieval) ·
[Real-time streaming and recovery](#real-time-streaming-and-recovery)

## Quick start

Install [Node.js](https://nodejs.org/) 22 or later with npm, then run:

```sh
git clone https://github.com/hrazi/Scribe.git
cd Scribe
npm ci
npm start
```

Open [http://localhost:12798](http://localhost:12798) in a browser on the same
computer. You can search the fictional sample transcript without signing in.

For real meetings, select **Sign in with Microsoft** using a work or school
account with [Work IQ enabled for your organization][enable-work-iq].
If sign-in fails, use `localhost` rather than `127.0.0.1` and check that the
sign-in redirect matches the [configured port](#configuration-and-privacy).

## When each transcript mode works

Both modes need a Teams meeting that WorkIQ can identify from the calendar
invite or join link. Permission to use one mode doesn't guarantee access to the other.

| Condition | Post-meeting | Real-time (Live) |
| --- | --- | --- |
| Required access | Your account can list and download the saved transcript through WorkIQ. See [Teams transcript API access][api-access]. | The organizer's organization must [allow AI and enable Work IQ access][live-access]. Your [Work IQ policy][mcp-policy] must allow subscriptions. |
| Attendance | You need access to the saved transcript, not an active meeting connection. | [Join and stay in the meeting][live-guide] with the account you use in Scribe. An invitation alone isn't enough. |
| Meeting hasn't started | No transcript yet for this occurrence. | Wait for the meeting and transcription to start. |
| Meeting is running and Teams is transcribing | Wait for Teams to save and process the transcript. | **Use Live.** New lines appear as WorkIQ delivers them. |
| Only captions or a recording, with no transcription | No transcript to download. Scribe doesn't transcribe recordings. | No transcript lines. Check [Teams transcription and caption settings][captions]. |
| Transcription started late or stopped early | Only the portions Teams transcribed and saved are available. | No new lines while transcription is off. Live can recover up to two minutes of recent speech, not the full history. |
| Meeting ended, transcript still processing | Try again after Teams finishes processing. | No new live speech. |
| Meeting ended, saved transcript available | **Use Post-meeting.** Select the correct date for recurring meetings. WorkIQ's download limit is 4 MB per transcript. | The meeting is no longer live. |

## Post-meeting transcript

Use **Post-meeting** after Teams has saved the transcript. You don't need to
stay in the meeting, but your account must be able to
[access the saved transcript][api-access] through WorkIQ.

### How to read a saved transcript

1. Select **Post-meeting** and choose a calendar date and meeting, or paste the
   original Teams join link.
2. Select **Find transcript**. If there are several transcripts, choose one by
   date and time. Recurring meetings can share a join link.
3. Search by speaker or words. **Save TXT** downloads all loaded lines, not just
   the search results.

**No transcript listed?** Check the meeting date and confirm you can open the
transcript in Teams. If Teams is still processing it, try again later. For files
over WorkIQ's 4 MB download limit, use Teams directly.

[Technical details](#post-meeting-retrieval) ·
[Post-meeting diagram](https://hrazi.github.io/Scribe/#saved) ·
Microsoft Learn: [List transcripts][list-transcripts] and [get transcript content][get-transcript]

## Real-time meeting transcript

Use **Live** while the meeting is in progress. The organizer's organization must
[allow AI and enable Work IQ access][live-access], and your
[Work IQ policy][mcp-policy] must allow live subscriptions.

### How to follow a live meeting

1. Join the meeting in Teams with the account you use in Scribe. Get the
   required participant consent and make sure **transcription** is
   running in Teams. Live captions alone aren't enough.
2. In Scribe, select **Live**, choose the meeting, then select **Start live
   stream** and confirm.
3. Watch the transcript and the **WorkIQ check** counter under the title. Scribe
   listens for new speech and independently checks the previous two minutes
   about every 10 seconds. It removes duplicates by capture time.
4. Select **Stop live stream** to unsubscribe. Save the text before leaving the
   page if you need a copy.

**Meeting not found (8501)?** Select the current calendar invitation and confirm
you're still in the meeting with the same account you used to sign in to Scribe.

**Connected but no lines?** Check for new words in the Teams transcript, then
wait for two WorkIQ checks. A zero count means WorkIQ returned no lines for
that window. For earlier speech, use [Post-meeting](#post-meeting-transcript)
after Teams finishes processing the transcript.

[Technical details](#real-time-streaming-and-recovery) ·
[Real-time diagram](https://hrazi.github.io/Scribe/#live) ·
Microsoft Learn: [Work IQ real-time transcripts (preview)][live-guide]

## Configuration and privacy

Scribe listens only on the local loopback interface. The Node.js server handles
Microsoft sign-in and keeps tokens in memory. Sessions expire after eight hours
or when the server restarts. Scribe doesn't write transcripts to a database.
**Save TXT** creates a local file that remains after sign-out.

The server contacts Microsoft for authentication and meeting data. Keep meeting
links, passcodes, transcripts, and sign-in information out of GitHub issues.

| Environment variable | Default | Purpose |
| --- | --- | --- |
| `PORT` | `12798` | Local HTTP port. The sign-in redirect is `http://localhost:<PORT>/callback`. |
| `WORKIQ_CLIENT_ID` | Work IQ CLI public client ID | Override with a public client ID authorized for WorkIQ and the local redirect. Do not supply a client secret. |

## How it works

![Scribe architecture: the browser talks to a local Node.js server, which signs in through Microsoft Entra ID and retrieves Teams transcripts through Work IQ.](docs/architecture.png)

[View the illustrated guide on GitHub Pages](https://hrazi.github.io/Scribe/)
to explore the architecture, saved transcript flow, and live catch-up flow.
Only the guide is hosted. The transcript reader runs locally.

[Download for offline reading](https://github.com/hrazi/Scribe/raw/refs/heads/main/docs/architecture.html) ·
[HTML source](docs/architecture.html) · [Editable diagrams](docs/architecture.excalidraw)

[The browser](index.html) sends requests to [the local Node.js server](server.js).
The server signs the user in with MSAL and the authorization code flow with PKCE.
It keeps the delegated `WorkIQAgent.Ask` token in memory. [The WorkIQ client](workiq.js)
uses that token to call [Work IQ MCP tools][tools] at
`https://workiq.svc.cloud.microsoft/mcp`. Neither mode calls Microsoft Graph directly.

Both modes start with a Teams join URL. `POST /api/calendar` uses `fetch` on
`/me/calendarView` to find `onlineMeeting.joinUrl` for the selected day. Pasting
a link skips that step. The examples below show WorkIQ tool arguments before
Scribe adds a `sessionId` shared by the calls in one local request. Values in
angle brackets are placeholders, not real meeting data.

### Post-meeting retrieval

**1. Resolve the meeting and list its transcripts.** The browser sends
`POST /api/archive` with `{ "url": "<joinUrl>" }`. `Meetings.archive()` makes
two WorkIQ `fetch` calls, each with one relative path in `entityUrls`:

```text
/me/onlineMeetings?$filter=JoinWebUrl%20eq%20%27<encodedJoinUrl>%27&$select=id,subject
/me/onlineMeetings/<meetingId>/transcripts?$select=id,createdDateTime,endDateTime&$top=50
```

The first call matches the original join URL and returns the online meeting
`id`, **not** the calendar event ID or numeric join code. The second returns
transcript IDs and dates. Scribe follows `@odata.nextLink`, sorts newest first,
and returns `{ id, subject, items }`. The browser automatically loads a single
result or asks the user to choose an occurrence when there are several.

**2. Download the selected file.** `POST /api/download` takes `meetingId` and
`transcriptId`. `Meetings.download()` URL-encodes each ID and calls `fetch_blob`:

```json
{
  "path": "/me/onlineMeetings/<meetingId>/transcripts/<transcriptId>/content?$format=text%2Fvtt"
}
```

The explicit `text/vtt` format matters: Teams can reject the default
JSON/plain-text format with HTTP 400. The response contains `base64Content`,
which the server decodes as UTF-8 WebVTT.

**3. Parse the cues.** `parseVtt()` extracts the start time, speaker from the
`<v ...>` tag, and spoken text. For example, this cue:

```text
00:01:12.500 --> 00:01:15.000
<v Alex>Let's review the schedule.</v>
```

becomes one row in the JSON array returned to the browser:

```json
{ "time": "00:01:12", "speaker": "Alex", "text": "Let's review the schedule." }
```

Saved timestamps are offsets within the transcript. Missing speaker names
appear as `Speaker`. No live subscription is created.

### Real-time streaming and recovery

**1. Identify the caller and meeting.** After confirmation, the browser sends
`POST /api/live` with `{ "url": "<joinUrl>", "confirmed": true }`. The server
allows one active stream per signed-in session. `Meetings.live()` calls `fetch`
on `/me?$select=id` for the caller's `userId`, then uses the same `JoinWebUrl`
filter as above with `$select=joinMeetingIdSettings`.

**2. Subscribe once.** Scribe prefers the numeric `joinMeetingId` and passcode
because a link that resolves for saved transcripts can fail live lookup with
error `8501`. It includes `passcode` when supplied. If the ID or a required
passcode is missing, it uses `joinUrlMeetingInfo` with the original
`joinUrl` instead. The numeric form of the `create_entity` call is:

```json
{
  "parentUrl": "/copilot/communications/realtimeActivityFeed/multiActivitySubscriptions",
  "jsonBody": {
    "@odata.type": "#microsoft.graph.multiActivitySubscription",
    "userId": "<callerId>",
    "meetingInfo": {
      "@odata.type": "#microsoft.graph.joinMeetingIdMeetingInfo",
      "joinMeetingId": "<numericJoinId>",
      "passcode": "<meetingPasscode>"
    },
    "activities": {
      "transcript": { "@odata.type": "#microsoft.graph.transcriptActivity" }
    }
  }
}
```

WorkIQ returns a subscription `id` and `activities.transcript.transport.url`.
If the URL is missing, Scribe fetches the subscription by ID. It accepts only
the WorkIQ origin and the `/mcp/streams` path or its subpaths.

**3. Receive speech over two independent paths.** `Meetings.listen()` starts
catch-up before waiting for the live connection to open. A slow stream therefore
doesn't block retrieval of recent speech.

| Path | Request | What Scribe reads |
| --- | --- | --- |
| Live stream | Authenticated `GET` to the returned URL with `Accept: text/event-stream` | Server-sent events (SSE) carrying speech, status, termination, or errors. |
| Catch-up | WorkIQ `do_action` on the subscription's `getArtifacts` action | `payloads[]` from the previous two minutes, checked immediately and then about every 10 seconds. |

For example, a check at `12:02:00Z` centers the window at `12:01:00Z` and
looks 60 seconds in each direction:

```json
{
  "actionUrl": "/copilot/communications/realtimeActivityFeed/multiActivitySubscriptions/<subscriptionId>/getArtifacts",
  "jsonBody": {
    "userId": "<callerId>",
    "artifactTypes": ["Transcript"],
    "seedDateTime": "2026-01-01T12:01:00.000Z",
    "rangeInSec": 60,
    "maxResults": 100
  }
}
```

Unlike the saved transcript list, this response uses `nextLink` as an opaque
token. Scribe URL-encodes the entire value as `?skipToken=...` and repeats the
action with the same body until no token remains.

**4. Merge and deliver.** Both paths feed the same handler. It reads `text`,
`speaker.user.displayName`, and `audioCaptureDateTime`, skips blank text, and
deduplicates valid capture times at millisecond precision. The **WorkIQ check**
count shows returned payloads before deduplication, not new lines.

The server sends newline-delimited JSON (`application/x-ndjson`) over the open
`/api/live` response. A recovered line looks like this:

```json
{"type":"segment","speaker":"Alex","time":"2026-01-01T12:01:12.500Z","text":"Let's review the schedule.","recovered":true}
```

The browser inserts late lines in capture order and displays local clock times,
not the elapsed offsets used in saved transcripts.

**5. Unsubscribe.** `POST /api/stop` or a browser disconnect aborts the stream
and catch-up loop. On exit, including termination or an error, the server calls
`delete_entity` with `entityUrl` set to the subscription's `parentUrl` plus
`/<subscriptionId>`. It reports an error if WorkIQ doesn't confirm removal.

Run `npm test` for the [automated tests](workiq.test.js). They use simulated
WorkIQ responses and don't require Microsoft sign-in.

## License

[MIT](LICENSE)

[enable-work-iq]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/enable-work-iq
[api-access]: https://learn.microsoft.com/en-us/microsoftteams/meeting-transcript-api-access
[live-access]: https://learn.microsoft.com/en-us/microsoftteams/meeting-transcript-api-access#manage-work-iq-access-to-real-time-transcripts
[mcp-policy]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/policy-governance-mcp
[live-guide]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/real-time-transcripts
[captions]: https://learn.microsoft.com/en-us/microsoftteams/meeting-transcription-captions
[tools]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/tool-reference
[list-transcripts]: https://learn.microsoft.com/en-us/graph/api/onlinemeeting-list-transcripts?view=graph-rest-1.0
[get-transcript]: https://learn.microsoft.com/en-us/graph/api/calltranscript-get?view=graph-rest-1.0
