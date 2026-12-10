# What may never be committed (public repository)

This repository is public. It holds code, open-licence fonts, colours and public logos only.

Never commit:
1. Agent source content of any kind: documents from internal file stores, briefs, claims, figures, data, transcripts, emails, finance, people's names or contact details.
2. Client brand guideline documents, unreleased campaign assets, key visuals, photography or templates.
3. Licensed or commercial fonts. Use an open-licence font or the Arial fallback in theme.json.
4. A theme for a pitch or for a client relationship that is not public, or unreleased campaign names. Use the neutral `default` theme until the work is announced.
5. Credentials, tokens, URLs to internal systems, or platform project or workspace IDs.
6. Real client content in `examples/`. Use dummy text only.

Before each commit: search the diff for client and campaign names in text, numbers with % or $, source or decision ids (for example "SRC-", "DEC-") and email addresses.
