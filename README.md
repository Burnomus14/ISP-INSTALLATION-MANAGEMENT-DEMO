# ISP Installation Management

A workflow guide and sample implementation for managing ISP installation requests. The showcase repository contains fictional sample data only; it is not connected to FastWiFi's live customer systems.

## Workflow

1. **Apply** — The customer submits contact, location, package, and survey-readiness details.
2. **Capture** — The request is recorded with a unique Application ID.
3. **Verify** — Survey-ready applicants receive a verification link; inquiries are recorded separately.
4. **Notify** — The customer and administrator receive a confirmation after verification.
5. **Decide** — The administrator confirms the customer and records an approval decision.
6. **Schedule and install** — An approved job gets an agreed time and assigned technician before dispatch.
7. **Track** — The team records the installation outcome and follows the operational dashboard.

**Important:** A form submission is a request, not proof that service is available. Verify the customer before approval. Do not schedule without approval, an agreed date and time, and an assigned technician.

## Project files

- `Code.js` and `Portal.html` — Apps Script source examples.
- `docs/` — Responsive, OneUI-inspired workflow guide with animated customer, admin, and technician walkthroughs and Light, Dark, and AMOLED themes.
- `Installation Records/DEMO_INSTALLATION_APPLICATIONS.xlsx` — Fictional customer and technician records with a sample dashboard.
- `.clasp.example.json` — Placeholder configuration template. Copy to `.clasp.json` and set your own Apps Script ID for local use; never commit the real ID.

All names and records in the sample workbook are fictional. `.invalid` email addresses and zero-filled phone values are placeholders. Form URLs are demo placeholders, not live application links. Original customer records, QR codes, posters, and contact-bearing PDFs are intentionally excluded.

## GitHub Pages

The site source is in `docs/`. Its guided mock screens use fictional data and illustrate customer application and verification, admin review and scheduling, and technician tasks including offline sync. Use the gear-shaped **Settings** button to choose Light, Dark, or true-black AMOLED; the initial appearance follows the device preference, a manual choice is remembered, and it applies to every tour-step preview. AMOLED uses true-black surfaces throughout the guide and all previews. The included GitHub Actions workflow deploys it from the `main` branch. In repository **Settings → Pages**, choose **GitHub Actions** as the build and deployment source.

After the first successful deployment, the site will be available at:

<https://burnomus14.github.io/ISP-INSTALLATION-MANAGEMENT-DEMO/>

Contact details are omitted from this public demo.
