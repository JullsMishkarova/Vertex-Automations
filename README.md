# Vertex Automations / Vertex Lab

Static Bulgarian and English marketing site. Only `public/` is deployable.

## Editing and preview

Edit `build_site.py` for page content; edit `public/styles.css` and `public/script.js` for shared presentation and interactions.

```sh
python build_site.py
python -m http.server 8765 --bind 127.0.0.1 --directory public
```

Generated HTML is committed so hosting needs no build dependencies. Regenerate after content changes. Netlify publishes `public/`, never the repository root. Legacy root website files are retained for reference and are not deployed.

## Content boundary

Publish only product purpose, intended audiences and verified status. Do not add product implementation code, architecture, algorithms, internal decision logic, customer data or confidential know-how to this public repository or its deployment output. Presence in Vertex Lab does not establish release readiness. Product-specific capabilities, demo access, dates and performance claims require evidence before publication.

## Review status

Prepared on `feature/vertex-lab` from `e17f3c3`. Production and main require explicit owner approval. Do not merge or publish production automatically.

- Contact links use email/phone; no form submission or delivery is claimed.
- TLS configuration for the existing custom domain remains outside this change.
- `main.jsx` was removed from this branch; it remains in earlier public Git history and the current production deployment until separately addressed.
- No changes to Netlify Forms, access control, domain configuration or environment variables.
