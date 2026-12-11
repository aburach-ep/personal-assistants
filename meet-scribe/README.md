# meet-scribe

Claude skill that converts Teams meeting transcripts into one structured Markdown document and replies with a link to it.

## Usage
Ask Claude (Cowork, this project folder selected):
- "process my latest meeting"
- "meet-scribe the SAP-AI sync from yesterday"
- "write up all my Teams meetings from this week"

## Flow
Outlook calendar search → event's `meetingTranscriptUrl` → transcript → `target-docs/<MeetingSubject>-<DD-MM-YY>.md` → link in chat.

## Document structure
Meeting subject → Executive Summary → Discussed Topics (grouped by topic, who said what) → Open Questions → Action Items → Transcript caveats.

## Rules
- Nothing is invented: every statement must trace to the transcript; unknowns are `Not stated`.
- Speaker attribution is kept exactly as labelled in the transcript.
- Action items only for explicit commitments.

## Layout
```
meet-scribe/
├─ skill/SKILL.md            source of the skill (installed copy lives in your Claude skills)
├─ templates/meeting-notes.md  reference copy of the document template
└─ target-docs/              generated documents
   └─ <MeetingSubject>-<DD-MM-YY>.md
```
(`meetings/` is a leftover from the first version and is no longer used.)

## Requirements
- Microsoft 365 connector (Outlook calendar + meeting transcripts) connected.
- Transcription enabled in the Teams meeting.

## Updating the skill
Edit `skill/SKILL.md`, then ask Claude to re-save the `meet-scribe` skill with overwrite.
