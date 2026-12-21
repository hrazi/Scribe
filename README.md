# Scribe

Read Microsoft Teams transcripts during a meeting or after it ends. Scribe runs on
your computer and retrieves transcripts through **Microsoft WorkIQ**. It doesn't
record audio or start transcription in Teams.

Choose a meeting from your calendar or paste a Teams join link. Search by speaker
or phrase, then save the transcript as a timestamped text file.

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

## How to read a saved transcript

1. Select **Post-meeting** and choose a calendar date and meeting, or paste the
   original Teams join link.
2. Select **Find transcript**. If there are several transcripts, choose one by
   date and time. Recurring meetings can share a join link.
3. Search by speaker or words. **Save TXT** downloads all loaded lines, not just
   the search results.

## How to follow a live meeting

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

Live mode doesn't load the entire meeting history. Use **Post-meeting** for the
saved transcript once Teams finishes processing it.

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| Sign-in fails | Open `localhost`, not `127.0.0.1`. Check that your organization allows WorkIQ and that the sign-in redirect matches the configured port. |
| No saved transcript | Check that Teams saved a transcript, that processing has finished, and that you can open it in Teams. WorkIQ's `fetch_blob` download limit is 4 MB. |
| Live meeting not found (8501) | Select the current calendar invitation and confirm that the meeting is running with transcription on. |
| Stream open but no lines | Check for new words in the Teams transcript. Wait for two WorkIQ checks. A zero count means WorkIQ returned no lines for that window; a connection alone doesn't confirm speech delivery. |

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

[The web reader](index.html) talks to [the local server](server.js).
[The WorkIQ client](workiq.js) calls [Work IQ MCP tools][tools] at
`https://workiq.svc.cloud.microsoft/mcp`. Neither mode calls Microsoft Graph
directly.

- **Post-meeting:** `fetch` resolves the meeting and lists transcripts.
  `fetch_blob` requests WebVTT with `$format=text%2Fvtt` so Scribe can parse
  speaker names and timestamps. Microsoft Learn documents the underlying Graph
  operations: [list transcripts][list-transcripts] and [get transcript content][get-transcript].
- **Live:** `create_entity` creates a [Work IQ real-time transcript subscription (preview)][live-guide].
  Scribe reads the server-sent events stream and uses `getArtifacts` to recover recent
  speech even if the stream is slow to open. `delete_entity` removes the
  subscription when the stream stops.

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
