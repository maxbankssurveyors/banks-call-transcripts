# Daily call transcripts

Every morning GitHub runs `transcribe_calls.py`. It:

1. looks in **maxwell@banks-surveyors.co.uk** for Elevate call-recording emails (Elevate now emails every recorded call there, with the .mp3 attached),
2. transcribes each new recording with Whisper (`large-v3-turbo` by default),
3. saves one note per call to SharePoint → **Banks Chartered Surveyors › Documents › Banks Chartered surveyors › Call Transcripts**, filed by year and month, plus a daily index listing that day's calls.

```
Call Transcripts/
  2026/
    2026-12/
      2026-12-09 1004 - Jessica - 07700 900461.md
      2026-12-09 1122 - Luke - 01632 960555.md
      2026-12-09 - Daily index.md
  _processed.json      ← list of recordings already done (don't delete)
```

Each note has the date, time, length, other party's number, whose line it was, and the full transcript with timestamps. If a recording has each person on a separate channel, the transcript is split into Speaker A and Speaker B. Nothing in the mailbox is changed or deleted.

## One-off setup (about 15 minutes)

### 1. Let the script read the mailbox and write to SharePoint

You need a Microsoft 365 admin account for this.

1. Go to **entra.microsoft.com → Applications → App registrations → New registration**.
   Name it `Call transcripts`, leave everything else as it is, and click **Register**.
2. On the app's **Overview** page, copy the **Application (client) ID** and the **Directory (tenant) ID**.
3. **API permissions → Add a permission → Microsoft Graph → Application permissions**. Add:
   - `Mail.Read`
   - `Sites.ReadWrite.All`

   Then click **Grant admin consent for Banks Surveyors**.
4. **Certificates & secrets → New client secret**. Choose 24 months and copy the **Value** straight away (it's only shown once).

*Optional, but recommended:* `Mail.Read` lets the app read every mailbox in the company. An Exchange admin can limit it to Max's mailbox only, using an *application access policy* or *RBAC for Applications* in Exchange Online.

### 2. Add the secrets to GitHub

In the repository: **Settings → Secrets and variables → Actions → New repository secret**. Add three secrets:

| Name | Value |
|---|---|
| `AZURE_TENANT_ID` | Directory (tenant) ID |
| `AZURE_CLIENT_ID` | Application (client) ID |
| `AZURE_CLIENT_SECRET` | the client secret value |

Optional settings go under the **Variables** tab. The defaults are already set for Banks Surveyors:

| Variable | Default |
|---|---|
| `MAILBOX` | `maxwell@banks-surveyors.co.uk` |
| `SHAREPOINT_SITE` | `bankssurveyors.sharepoint.com:/sites/BanksCharteredSurveyors` |
| `BASE_FOLDER` | `Banks Chartered surveyors/Call Transcripts` |
| `WHISPER_MODEL` | `large-v3-turbo` (use `large-v3` for the best accuracy, but it's about 5× slower) |
| `SUBJECT_KEYWORDS` | `recording` (words the email subject must contain) |

### 3. Test it

Go to **Actions → Daily call transcripts → Run workflow**. The repository is public, so run logs show only "done" or "failed" (ci_quiet.py). To check transcripts before uploading, run `transcribe_calls.py` with `DRY_RUN=1` on a PC. After that it runs by itself every morning at about 05:40.

## Good to know

- **Runner time:** The repository is public, so GitHub's runner minutes are free. Each run splits the day's calls across 4 runners at once (the shards input). With `large-v3-turbo`, transcription takes roughly as long as the call itself,.
- **Missed calls are caught up:** each run looks back 14 days, so if a run fails or is skipped, the next one picks up whatever was missed.
- **Off-net calls:** Elevate doesn't record calls forwarded to mobiles, so they won't show up here.
- **Accuracy:** Whisper copes well with UK accents. Names, house numbers and phone numbers are the most likely things to be misheard, so check the recording before relying on them. To improve spelling of names and local places, edit `DEFAULT_PROMPT` at the top of the script.
