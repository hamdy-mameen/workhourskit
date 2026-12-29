# WorkHoursKit

A free, browser-based toolkit for work time calculations.

## Included in this first MVP
- Working Hours Calculator (supports overnight shifts and unpaid breaks)
- Overtime Calculator
- Weekly Timesheet Generator with `.xlsx` export

## Run locally
Open `index.html` in a modern browser. Excel export uses the SheetJS browser library from jsDelivr, so an internet connection is needed for that feature.

## Deploy on Cloudflare Workers
This is a static site with no build step:
- Connect this GitHub repository to Cloudflare Workers.
- Production branch: `main`
- Build command: leave blank
- Build output directory: `/` (or `.` if the dashboard requires a value)

All calculations run in the visitor's browser. No user-entered timesheet data is sent to a server.

## Before public launch
- Add a real custom domain when the project can afford one.
- Update sitemap/canonical URLs after the final domain is chosen.
- Privacy Policy, Terms of Use, and Contact pages are included. Review them whenever hosting, analytics, advertising, or data practices change.
- Test the calculators and Excel export on desktop and mobile.

## SEO files
- `robots.txt` allows public crawling and points crawlers to the sitemap.
- `sitemap.xml` lists the homepage and the three public information pages.
- Canonical and Open Graph metadata are included in all four HTML pages.
- After deployment, submit `sitemap.xml` in Google Search Console.

## Monthly Employee Attendance Sheet

Daily status, clock-in/out, breaks, worked hours and overtime, with Attendance and Summary Excel worksheets. Calculations run locally in the browser.
