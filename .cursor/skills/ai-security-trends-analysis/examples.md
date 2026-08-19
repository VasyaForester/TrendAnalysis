# Examples: prompts that trigger this skill

## Quarterly trends brief (balanced)

User:
> Create a quarterly AI security trends report for Q1 2026. Focus on what changed, what’s being exploited, and practical defenses for an enterprise deploying LLM apps with RAG and agent tools. Include citations.

Expected output:
- Markdown report using the template in `SKILL.md`
- Primary sources prioritized; news treated as leads
- Confidence levels on each major trend

## “What does this document mean?” (paper/advisory)

User:
> Here’s a PDF about indirect prompt injection against tool-using agents. Summarize its claims, what’s novel, and how it changes our defenses. Then position it vs the current landscape.

Expected output:
- “What it says / implies / do next”
- Claim ledger for key assertions
- External validation (if requested/possible)

## Rapid incident brief

User:
> There’s a report about an LLM plugin/tool being abused to exfiltrate data. What happened and what should we change this week?

Expected output:
- Short incident summary with citations
- Immediate mitigations (permissions, sandboxing, monitoring)
- Explicit “unknowns” section

## Standards mapping

User:
> Map our LLM app security controls to OWASP LLM Top 10 and NIST AI RMF. Identify gaps and propose a roadmap.

Expected output:
- Control mapping table (Markdown)
- Gap list + prioritized roadmap
- Notes on interpretation where standards are ambiguous

