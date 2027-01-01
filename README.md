# Northstar Wealth

Local-first personal wealth management for macOS and iOS.

## Current milestone

This first milestone is a polished dashboard prototype with:

- Multi-asset portfolio overview and USD aggregation mock data
- Net-worth trend visualization and asset-allocation breakdown
- Responsive macOS/mobile layout
- Manual investment-entry flow
- Local statement upload flow for CSV/XLS/XLSX/PDF files
- Privacy cues for local processing and local-only storage

The financial-provider, PAN, OAuth, biometric, and encrypted persistence integrations are intentionally not faked in the UI. They should be implemented behind server-side adapters with explicit consent, provider documentation, and security review.

## Run locally

```bash
npm install
npm run dev
```

## Security direction

- Keep PANs, OAuth tokens, and statements out of logs and source control.
- Use the macOS/iOS Keychain for secrets and platform biometric APIs for unlock.
- Bind the local API to localhost by default; use a private VPN for remote mobile access.
- Add encrypted SQLite storage, migrations, audit events, file validation, and a provider abstraction before using real financial data.
- Do not assume a PAN-only mutual-fund lookup is available or compliant; verify the provider's consent and authorization model first.
