# Teamdust

- Linux development uses `pnpm dev:fake` (`TEAMDUST_MODE=fake`); live mode requires macOS with Microsoft Teams 2 signed in.
- Before editing code, read `docs/STYLE_GUIDE.md` for enforced module organization, structural budgets, and lint rules. Before editing interface code in `apps/web`, also read `docs/DESIGN.md` for Teamdust's warm-stone visual system, layout rhythm, and component patterns.
- Validate changes with `pnpm style:check && pnpm typecheck && pnpm test && pnpm build` (`pnpm style:check` runs `fmt:check`, `lint`, `style:ratchet:check`, `deadcode`, and `react:doctor`). When shrinking a legacy oversized file or function, run `pnpm style:ratchet` to lower its ceiling.
- PR reviews use Greptile (`greptile-apps[bot]`, check `Greptile Review`, `.greptile/config.json` with `requiredConfidenceScore: 5` enforced by the `main` ruleset). Wait for Greptile on the latest head commit, fix valid findings or reply on false positives, resolve all threads, and loop until `Greptile Review` passes before merging.

## Enforced invariants

- Style budgets, naming, anti-slop guardrails & zero-growth structural ratchet: `scripts/lint/oxlintConfig.ts`, `scripts/lint/teamdustPlugin.ts`, `scripts/lint/ratchet.json`, `scripts/styleRatchet.ts`, `docs/STYLE_GUIDE.md`
- Dead code, unused exports & dependency hygiene: `knip.json` (`pnpm deadcode`)
- React health & anti-pattern gate (`apps/web`): `doctor.config.json`, `scripts/lint/react-doctor-baseline.json` (`pnpm react:doctor`)
- Deterministic import sorting, Tailwind v4 class sorting (`cn`), & JSDoc formatting: `vite.config.ts` (`vp fmt`)
- `packages/contracts` schema-only purity & `packages/shared` subpath exports (no barrel, no `node:*`): `scripts/lint/oxlintConfig.ts`, `scripts/repoInvariants.test.ts`
- `node:sqlite` restricted to `apps/server/src/store/` (and read-only `tokenStore.ts`); Teams internals kept in `apps/server/src/teams/`: `scripts/lint/oxlintConfig.ts`, `scripts/repoInvariants.test.ts`
- `apps/web` dumb client boundary (no `node:*` or server imports): `scripts/lint/oxlintConfig.ts`
- No inline, standalone `//`, or non-JSDoc block comments: `scripts/lint/oxlintConfig.ts` (`eslint/no-inline-comments`), `scripts/repoInvariants.test.ts`
- Semantic tokens only, warm stone ground, WCAG AA contrast, no shortcuts outside `ShortcutsModal`, no thick accent bars/main-pane shadows/native checkboxes/scroll-key remounts, Lucide `2.2` stroke & `MARKER_ICON`: `scripts/designInvariants.test.ts`

## CI runs on Jog

Jobs whose `runs-on` is `jog`, `jog-4vcpu`, `jog-8vcpu`, `jog-16vcpu`, or `jog-32vcpu` run on Jog (`https://usejog.com`), not on GitHub-hosted machines.
Keep them on Jog: never switch a failing job back to `ubuntu-latest` to make it pass.
If a job fails because a tool is missing, add a step that installs it.
Sizes, prices, and preinstalled tools: https://usejog.com/llms.txt
