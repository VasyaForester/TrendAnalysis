---
name: ai-security-trends-analysis
description: Analyzes AI/LLM security trends from news, advisories, standards, and papers; produces evidence-backed quarterly briefs with citations and confidence levels. Use when the user asks for AI security trends, LLM security news, threat landscape updates, model vulnerabilities, jailbreaks, prompt injection, supply-chain risk, agent security, model governance, NIST/OWASP guidance, incident analysis, or when given security documents to summarize and synthesize.
---

# AI Security Trends Analysis

## Quick start (default behavior)

When asked to analyze AI security trends/news/documents:

1. Define the analysis window (default: quarterly) and audience (default: balanced: exec + technical).
2. Collect sources with a bias toward primary materials:
   - Vendor advisories / engineering posts
   - Gov/CERT guidance and alerts (CISA, NCSC, ENISA, CERTs)
   - Standards/guidance (NIST, OWASP, MITRE, ISO)
   - Peer-reviewed papers / reputable preprints (note venue + limitations)
   - Security news: treat as leads; verify using primary sources
3. Extract claims as **atomic statements** and attach a source link to each.
4. Cross-check key claims across at least 2 independent sources when feasible.
5. Produce a Markdown report using the template below, including:
   - What changed vs last period
   - Practical impact (who is affected, how)
   - Defensive recommendations
   - Confidence levels and open questions

## Source handling rules (non-negotiable)

- Prefer primary sources over commentary.
- Always include links for the key claims.
- If a claim can’t be sourced, label it **Unverified** and keep it out of “Key takeaways”.
- Separate “Observed in the wild” from “Proof-of-concept / lab”.
- Do not infer exploitation or prevalence from a single blog post.
- Be explicit about uncertainty and limitations (dataset, eval scope, vendor incentives).

## Report template (Markdown)

Use this structure unless the user asks otherwise:

```markdown
# AI Security Trends (Qx YYYY) — [Scope]

## Executive summary (5–10 bullets)
- [Trend] — why it matters — who is affected — confidence

## What materially changed this quarter
- **Trend 1**: 2–4 bullets with citations
- **Trend 2**: ...

## Threat landscape (by attack surface)
### Model & prompt interface
- Prompt injection, jailbreaks, data exfil, tool abuse, indirect prompt injection

### Retrieval & data layer (RAG)
- Poisoning, sensitive data leakage, provenance and access control failures

### Agents & tool-use
- Permissioning, sandboxing, SSRF, supply-chain, delegated auth pitfalls

### Training / fine-tuning / model supply chain
- Data poisoning, model tampering, dependency risks, artifact integrity

### Deployment & operations
- Logging/telemetry, incident response, red-teaming, evals, rate limits

## Incidents & case studies (if any)
- Incident: what happened, root causes (as reported), mitigations, lessons

## Defensive recommendations (prioritized)
1. [Action] — why — who owns it — quick win vs strategic

## Metrics & signals to track
- Leading indicators, detection ideas, validation checks

## Open questions / disagreements in the literature
- What we still don’t know and what would change our mind

## Appendix
### Source list
- [Title](link) — type (advisory/paper/standard) — date

### Claim ledger (optional)
- Claim → Source(s) → Confidence → Notes
```

## Confidence rubric

Use one of: **High / Medium / Low**.

- **High**: Multiple credible primary sources or strong empirical evidence; clear mechanism; reproducible.
- **Medium**: Credible source with partial evidence; limited reproduction; plausible but not broadly confirmed.
- **Low**: Single source; unclear methods; strong incentives/bias; speculative; limited details.

## How to work with user-provided documents

If the user provides a PDF/doc/article:

1. Summarize the document’s claims and scope.
2. Extract 5–20 key claims into a “claim ledger”.
3. Identify what is novel vs previously known.
4. Validate claims via external sources if the user wants “trend positioning”.
5. Output:
   - “What it says”
   - “What it implies”
   - “What to do next”

## When web research is needed

Use web research when:
- The user asks for “latest/current/this quarter” information.
- You must confirm dates, versions, affected products, or incident details.
- You need primary sources for a claim.

If web research is unavailable, explicitly say so and provide a best-effort analysis without inventing citations.

## Additional resources

- For deeper evaluation of source quality and synthesis methods, see [reference.md](reference.md).
- For ready-to-run prompt examples, see [examples.md](examples.md).

