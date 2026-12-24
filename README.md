# Dodge Street Spikers

Weekly volleyball sign-up and team maker. Free: GitHub Pages for the site, a private Google Sheet for the data, Google Drive for the photos.

| Page | Who it's for |
|---|---|
| `/join` | Players. No login: find your name, tap your time. |
| `/gallery` | Everyone. Photos of games, events and jerseys, plus the club's YouTube playlist by game day. |
| `/admin` | Admins. One code each, typed once per device. |

`config.js` holds the Google Sheet's web app link. While it's empty, `/admin` saves only in the browser it's opened in and `/join` says "Opening soon".

## Connect the Google Sheet (once)

1. Make a new, empty Google Sheet. Keep it private, because it holds the admin codes.
2. Open **Extensions > Apps Script**. Delete what's there, paste all of `sheet/Code.gs`, and save. For the videos, put the playlist's id in `PLAYLIST` near the top. Keep that id out of this public repo if the playlist is unlisted.
3. Choose **setup** at the top and press **Run**. Allow it when Google asks: it needs the Sheet, Drive (for the photos) and the internet (for the playlist). The Sheet now has its tabs, and the codes are in the **Admins** tab.
4. Click **Deploy > New deployment**, choose **Web app**, set **Execute as: Me** and **Who has access: Anyone**, then **Deploy**.
5. Copy the web app link (it ends with `/exec`) into `config.js`.
6. Open `/admin`, log in, then **Settings > Load a club file** to bring in the players and past games.

## Later

- **Add an admin:** in the Sheet, **Volleyball > Add an admin**. **Remove one:** delete their row in the Admins tab.
- **Change the script:** paste the new code, then **Deploy > Manage deployments > Edit > Version: New version > Deploy**. The link stays the same.
- **Add photos:** `/admin`, then the **Gallery** tab. They're saved in the Drive folder "Dodge Street Spikers photos", and anyone with the link can see them.
- **Add videos:** put them in the playlist with the game date and part in the title, like "December 18, 2026 | Part 11". The gallery checks about once an hour, when someone opens it.
- **See who changed what:** the **Changes** tab.
- Don't edit the hidden **Data** tab. The **Next game** and **Players** tabs are for reading only.
