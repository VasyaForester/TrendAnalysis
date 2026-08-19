# Reference: AI security research workflow

## Source quality checklist

Score each source quickly (write 1–2 lines per item when stakes are high):

- **Primary vs secondary**: Is it an original advisory/paper/standard, or commentary?
- **Method transparency**: Are methods, assumptions, and limitations described?
- **Reproducibility**: Are artifacts, code, data, or steps provided?
- **Conflict of interest**: Vendor incentives, marketing framing, policy agenda.
- **Scope clarity**: Which models, versions, settings, and threat model?
- **External validation**: Any independent replication or corroboration?
- **Timeliness**: Publication date vs the period being analyzed.

## Synthesis rules (to avoid “trend hallucinations”)

- Prefer “trend = repeated pattern across multiple independent observations” over “interesting one-off”.
- Do not merge different threats into one trend unless the mechanism is shared.
- Separate:
  - **Capability** (what could happen) vs
  - **Likelihood** (how often it happens) vs
  - **Impact** (what it costs when it does).
- Treat benchmarks and jailbreak leaderboards as **measurement tools**, not the phenomenon itself.

## Suggested “attack surface” taxonomy

Use this to organize claims consistently across reports:

1. **Prompt/model interface**
   - Jailbreaks, prompt injection, indirect prompt injection, data exfiltration, policy bypass
2. **Tools, actions, and agents**
   - Tool abuse, permission escalation, SSRF, sandbox escapes, delegated auth pitfalls
3. **RAG / knowledge integration**
   - Retrieval poisoning, document injection, provenance failure, access-control leakage
4. **Model supply chain**
   - Training data poisoning, model backdoors, weight tampering, artifact integrity
5. **Infrastructure & ops**
   - Secrets management, logging, detection, rate limits, abuse monitoring, incident response
6. **Governance & assurance**
   - Evals, red-teaming, safety cases, model cards, compliance mapping

## Claim ledger format (recommended)

Keep a compact ledger while researching; include it in the appendix when helpful:

```text
Claim:
Source(s):
Date(s):
Scope (model/version/system):
Evidence type (empirical / advisory / theoretical):
Confidence (High/Medium/Low):
Notes (limits, threat model, counterevidence):
```

## “So what?” translation prompts

Use these to translate research into action:

- Who is affected (builders, deployers, SOC, compliance, end users)?
- What preconditions are required (access, tools enabled, data in RAG, permissions)?
- What is the plausible attacker path?
- What controls break the chain (design-time vs runtime)?
- What can we measure to know we improved?

## Red flags

Treat as reasons to downgrade confidence:

- No dates/versions, vague setup, or missing threat model
- Only screenshots; no reproducible steps
- Conflates “prompt injection” with “data poisoning” without mechanism
- Claims “in the wild” without incident references or telemetry details
- Selective reporting without negative results

