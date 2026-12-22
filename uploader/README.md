# Video uploader

Posts videos from Google Drive to YouTube (@fudonal) and Instagram (@brainbytes_in)
through the official YouTube and Instagram services. GitHub runs it, so no computer
has to stay on.

## How it works

- Put a video in the Drive folder **Fact videos / Ready to post**. That is the approval
  step: videos anywhere else are never posted.
- The title, caption and hashtags come from the video's row in a `captions.md` file in
  "Fact videos" or one of its subfolders. A video without a row is not posted.
- Every hour the uploader posts one video, publicly, to both accounts.
- Videos whose names start with `kids-` are marked "made for kids" on YouTube.
- Progress is saved in `posted.json` on the `uploader-state` branch, so each video goes
  to each account once. If an upload breaks off at a point where the video may already
  be public, it is not tried again, and the run shows an error.
- Instagram collects videos from a public link. The uploader puts the video on this
  repository's "Video handoff" release for that, and removes it right afterwards.

Accounts, folder names and limits are in `config.json`.

## One-time setup

Never put any of these values in a file, a chat or a commit. They go only in
[repository secrets](https://github.com/surajkadam21699-dotcom/suraj-kadam/settings/secrets/actions).

### 1. Google (YouTube and Drive)

Use the Google account that owns @fudonal and the "Fact videos" folder.

1. In [Google Cloud](https://console.cloud.google.com/projectcreate), create a project.
2. Turn on the [YouTube Data API v3](https://console.cloud.google.com/apis/library/youtube.googleapis.com)
   and the [Google Drive API](https://console.cloud.google.com/apis/library/drive.googleapis.com).
3. Open [Google Auth Platform](https://console.cloud.google.com/auth/overview) and set up the app.
   For the user type, choose **Personal** if it is offered. Otherwise choose **External**, then
   select **Publish app** under Audience, because sign-ins in Testing stop working after 7 days.
4. Under Clients, create a client of type **Web application** with this authorized redirect URI:
   `https://developers.google.com/oauthplayground`
5. Save the client ID as the secret `GOOGLE_CLIENT_ID` and the client secret as
   `GOOGLE_CLIENT_SECRET`.
6. Open the [OAuth Playground](https://developers.google.com/oauthplayground/). In the settings
   (gear icon), select **Use your own OAuth credentials** and enter the client ID and secret.
7. In the box for your own scopes, enter this line and select **Authorize APIs**:

   `https://www.googleapis.com/auth/youtube.upload https://www.googleapis.com/auth/youtube.readonly https://www.googleapis.com/auth/drive.readonly`

8. Sign in, choose the @fudonal channel if asked, and allow everything.
9. Select **Exchange authorization code for tokens**. Save the refresh token as the secret
   `GOOGLE_REFRESH_TOKEN`.

### 2. Instagram

1. In [Meta for Developers](https://developers.facebook.com/apps/), create an app with the
   use case **Other** and the type **Business**. Meta sometimes renames these options.
2. Add the **Instagram** product and open **API setup with Instagram login**.
3. Under **Generate access tokens**, add @brainbytes_in, log in and allow publishing.
4. Save the token as the secret `INSTAGRAM_TOKEN`.

Instagram tokens last about 60 days. Generate a new one and replace the secret before then.

### 3. Test, then turn on

1. Open [Upload videos](https://github.com/surajkadam21699-dotcom/suraj-kadam/actions/workflows/upload-videos.yml),
   select **Run workflow** and leave "Test the setup without posting" ticked. It signs in to
   your accounts and lists what it would post. Until `INSTAGRAM_TOKEN` exists, it covers
   YouTube only, and Instagram posts for the same videos follow once the token is added.
2. When that passes, add the
   [repository variable](https://github.com/surajkadam21699-dotcom/suraj-kadam/settings/variables/actions)
   `UPLOADS_ON` with the value `true`. To pause uploads, change it to `false`.

## Tests

    pip install -r uploader/requirements.txt pytest
    pytest uploader
