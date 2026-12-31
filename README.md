# Ratings Tracker

## Put it online once (nothing to install on the office laptop)
1. Check that your firm allows the tracker and rating emails on an outside server.
2. On github.com create a PRIVATE repository and upload app.py, engine.py and requirements.txt. Do not upload your tracker or emails.
3. On share.streamlit.io sign in with GitHub, choose Create app, pick the repository, main file app.py, Deploy.
4. In the app's Sharing settings, allow only your own email.

## Every day
1. Upload the master tracker and the day's .msg emails, then press Process.
2. Check the "Entries read" table: every email should show a sensible count.
3. "Add" rows are ticked. Open each "Check" row's rationale and tick it only if it qualifies.
4. Fill blanks in the table, then download the updated tracker. Keep it as your next master.

If a link cannot be opened, save the release as PDF from your browser and upload it in box 3.

## Limits
- Opening agency links has not been tested against the live sites. India Ratings pages load by script, so expect to save those as PDF.
- Remarks are sentences copied from the rationale. Read and shorten them.
- Promoter, industry and group come from your tracker's earlier rows. For new issuers use the search link.
- The India Ratings email has headlines only, so its amounts must come from the release.
