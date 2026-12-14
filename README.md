# Lily and Arty

A shared weekly babysitting planner. Lily's work shifts are filled in; Kyle flags days he needs a sitter and Lily marks Can do, Maybe or Can't. No logins: answers are stored in a Google Sheet.

## One-off setup (about 5 minutes)

1. Create a new Google Sheet (any name, e.g. "Lily and Arty").
2. In the Sheet, go to Extensions > Apps Script. Delete what's there and paste in `apps-script/Code.gs`. Save.
3. Click Deploy > New deployment. Choose type "Web app".
   - Execute as: Me
   - Who has access: Anyone
4. Click Deploy, approve the Google permissions prompt, and copy the Web app URL (ends in `/exec`).
5. In `index.html`, paste that URL into `const SCRIPT_URL = "";` and commit.
6. In the repo on GitHub: Settings > Pages > Source: Deploy from a branch, Branch: main, folder: / (root). Save.
7. The site appears at `https://<your-username>.github.io/<repo-name>/` after a minute or two. Send that link to Lily.

## Notes

- Anyone with the link can view and edit. Keep the link between you and Lily.
- Shifts repeat each week. To change them, edit the `SHIFTS` list near the top of the script in `index.html`.
- The page refreshes saved answers every 20 seconds.
