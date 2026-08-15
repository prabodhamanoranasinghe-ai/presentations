# Speaker notes — Product vs SaaS (10 minutes)

Open `index.html` in Chrome. Press **F** for fullscreen, **N** for on-screen notes, arrows to advance.

Target pace: **~55–70 seconds per slide**. Do not read the slides. Use them as the visual and speak the argument.

---

## 0:00–0:45 · Slide 1 — Title

Welcome a mixed room on purpose: engineering, QA, design, content, marketing, and management.

**Say:** We are traditionally a product company. We are expanding into SaaS and client software. This is not a rebrand. It is a second way of building — with different constraints. If we treat client work like product work, we miss dates. If we treat the product like a pile of client projects, we fragment the company.

Promise the room: practical examples, not theory. Each function will see what changes for them.

---

## 0:45–1:45 · Slide 2 — Same company, two operating systems

**Say:** We are adding an operating system, not replacing one.

- Product work still matters: we own the vision, we build for a market, success is adoption.
- Client SaaS adds a contract, a date, and a named buyer who will accept or reject the work.
- The failure mode is becoming a services shop that rebuilds a new product for every logo.

Walk Keep / Add / Avoid quickly. Pause on Avoid. That is the cultural risk.

---

## 1:45–3:00 · Slide 3 — Two models at a glance

Walk the table **top to bottom**. Do not read every cell.

Spend time on two rows:

1. **“Done”** — Product people hear “users got value.” Client work is not done until the client accepts. That changes QA, content, and demo culture.
2. **“Saying no”** — In product, saying no is craft. In client work, saying no is a change request, not a hallway conversation.

If asked about revenue: product is license/subscription/usage; client work is project fees plus ongoing subscription or support. Both can coexist. Mixing them in one SOW without naming them is how margin disappears.

---

## 3:00–4:00 · Slide 4 — How priorities change

The clock is now real. Discovery belongs **before** we sign. After we sign, learning still happens — through change control.

The line at the bottom is the management message: security, tenant isolation, and a stable core are not optional in either model. Speed never buys a fork of the company.

---

## 4:00–5:10 · Slide 5 — Engineering

This is the heart of the talk for builders.

**Wrong:** `if (client === "ACME")` and client-named branches.
**Right:** configuration, modules, a workflow engine.

Ask the room (10 seconds): *Where do we already have client-specific branches or hardcoded names?* That is the debt we retire first.

Definition of Done for client work includes operability: logs, metrics, rollback — not just “it demoed.”

---

## 5:10–6:20 · Slide 6 — QA, Design, Content, Marketing

One example each. Do not lecture all four equally if time is tight; pick the functions in the room.

- **QA:** two packs — platform regression and client UAT. Tenant isolation is a release gate. A core bug is everyone’s P1; a client-label typo is a client defect.
- **Design:** theme through tokens (brand, density, locale). A hospital wanting “clinical density” is not a second app.
- **Content:** do not rewrite the product story for every RFP. Core narrative + industry one-pagers + contract-traceable UAT guides.
- **Marketing:** “we built X for Y” is a case study only after X can be sold to the next client.

---

## 6:20–7:30 · Slide 7 — Customization vs productization

Slow down. This is the decision that protects the company.

**Default answer is Configure.** Customize is allowed for legal, data, or true one-offs — and it must expire or productize. Productize when a second client would pay for it.

Three filter questions, out loud:

1. Would a second client pay for this in 6–12 months?
2. Is it a workflow/rule, or a one-off integration?
3. Can it be a setting, template, or module — not a fork?

Get a visible nod from sales and delivery before you advance.

---

## 7:30–8:30 · Slide 8 — From request to capability

Trace **one** example through the five steps. Pick the one closest to real work (ERP, hospital dashboard, or approvals).

The naming rule is the sound bite: *If we cannot name it without the client’s name, it is not a product yet.*

Packaging is not extra polish. Docs, QA pack, and a one-pager are how the second client pays for what the first client funded.

---

## 8:30–9:20 · Slide 9 — Department playbook

This is the “so what on Monday.”

Call out **management** explicitly: dual scoreboard (adoption **and** on-time delivery) and a platform tax on every SOW. If client projects do not fund the shared platform, the product pays the tax in secret — as burnout and forks.

Three guardrails: no hallway scope; every custom line item has an expiry or a productization path; we do not start work we cannot support.

---

## 9:20–10:00 · Slide 10 — Close

Read principles 3 and 5 slowly.

Next 30 days are operational, not slogans:

1. Shared intake + classify template
2. Monthly productize review
3. Client Definition of Done: config not fork, docs, QA pack

**Close:** We are not choosing between product and SaaS. We are learning to turn client pressure into product strength.

If time remains: put one live client request on the table and classify it in the room (customize / configure / productize / out of scope). That makes the framework real.

---

## If you are asked…

| Question | Short answer |
|---|---|
| Are we becoming a services company? | No. Client work is a channel for product learning and revenue — with guardrails. |
| Who decides customize vs productize? | PM + engineering lead in 48 hours, visible to sales. Not a hallway yes. |
| What about a huge client who wants a fork? | Price the fork as a separate product line, or decline. A silent fork is the expensive option. |
| Does this slow sales? | It slows bad sales. It makes good sales repeatable. |
| What do we measure? | Product: adoption, retention, platform health. Client: on-time acceptance, margin, support load, reuse rate. |
