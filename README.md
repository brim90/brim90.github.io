# danbrimmicombe.co.uk

My personal holding page - just my photo, name, location (South West, UK), a link to LinkedIn and an email button. Deliberately minimal - no work content.

Rebuilt in December 2026, replacing the old Jekyll blog template.

## What's in this repo

| File / folder | What it is |
|---|---|
| `index.html` | The whole homepage - plain HTML and CSS in one file, no JavaScript, no framework, no build step |
| `404.html` | The "page not found" page, matching the homepage design |
| `img/dan.jpg` | Profile photo (400 x 400, cropped square around the face) - also the link preview image and the iPhone home-screen icon |
| `favicon.svg` | The "DB" browser tab icon |
| `fonts/` | Inter and Space Grotesk font files, served from this site rather than Google so visitors' browsers don't contact Google. Both are free under the SIL Open Font License (licence files included) |
| `CNAME` | Tells GitHub Pages to serve the site on `danbrimmicombe.co.uk` - **don't delete** |
| `.nojekyll` | Switches off GitHub's Jekyll processing so files are served exactly as they are, including `.well-known` - **don't delete** |
| `.well-known/appspecific/` | Tesla third-party public key - needs to stay at this exact path - **don't delete** |

## How it's hosted

- **GitHub Pages** serves the site straight from the `master` branch of this repo. Any change pushed to `master` goes live in a minute or two.
- **Cloudflare** (personal account) manages the domain's DNS. The root and `www` A records point at GitHub Pages' four IP addresses (185.199.108-111.153), proxied through Cloudflare.
- Cloudflare's **Email Address Obfuscation** scrambles the email link on the page so spam bots can't easily read it.

## Email

The "Email me" button uses `hello@danbrimmicombe.co.uk`. That isn't a real mailbox - **Cloudflare Email Routing** forwards it to my personal Gmail. Free, and if it ever gets spammed I can switch it off or change it in Cloudflare without touching Gmail.

To manage it: Cloudflare dashboard > danbrimmicombe.co.uk > Email > Email Routing > Routing rules.

The old IONOS records were removed when this was set up, so nothing on this domain uses IONOS any more.

Nothing sends email *from* @danbrimmicombe.co.uk, so the domain has a DMARC record (`_dmarc`, policy `reject`) plus Cloudflare's SPF record. Together they tell inboxes to reject anyone pretending to send from it. If I ever want to send email as this domain (e.g. reply from hello@), those records need updating first.

## Making changes

**Easiest way (no tools needed):**

1. Open this repo on github.com.
2. Click the file you want to change (usually `index.html`), then the pencil icon to edit.
3. Make the change, click **Commit changes**, and commit straight to `master`.
4. Wait a couple of minutes and refresh the site.

**Common edits in `index.html`:**

- **LinkedIn link** - search for `linkedin.com/in/`
- **Email address** - search for `mailto:`
- **Location or the "Thanks for stopping by." line** - search for the text itself
- **Colours** - in the `<style>` block at the top. Main colours: background `#F6F6F3`, text `#121417`. There's a dark-mode version under `@media (prefers-color-scheme:dark)`
- **Fonts** - Space Grotesk (name) and Inter (everything else), loaded from the `fonts/` folder by the `@font-face` lines at the top of the `<style>` block

**Changing the photo:** upload a new square photo to the `img` folder named `dan.jpg` (replacing the old one). Around 400 x 400 is plenty.

## Design copy

There's an editable design version of this page in Claude (artifact titled "danbrimmicombe.co.uk redesign"). It's handy for trying changes visually first, but it's separate from this repo - anything changed there has to be copied into `index.html` to go live.

## If the site doesn't update

- Give GitHub Pages a couple of minutes after committing.
- If you still see the old version, Cloudflare may be serving a stored copy: Cloudflare dashboard > danbrimmicombe.co.uk > Caching > Configuration > **Purge Everything**.
- Check the repo's **Actions** tab on GitHub to see if the Pages deploy failed.
