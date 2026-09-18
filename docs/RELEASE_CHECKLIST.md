# Word Lesson Plan V1: Release & Branch Protection Checklist

This checklist defines the operational gates, repository protections, and release procedures for freezing and deploying Word Lesson Plan V1.

---

## 1. GitHub Repository Branch Protection (`main`)

### CURRENT REPOSITORY STATE:
- main protected: NO
- required status check: NOT YET ENABLED

> [!WARNING]
> Branch protection rules are NOT yet enabled on the GitHub remote repository. The controls below reflect required target configuration (TO DO) that must be applied in GitHub Repository Settings -> Branches -> Branch protection rules for pattern `main`.

### Target Branch Protection Controls (TO DO)
- [ ] **Require a pull request before merging**:
  - Require at least 1 approving review.
  - Dismiss stale pull request approvals when new commits are pushed.
- [ ] **Require status checks to pass before merging**:
  - Check: `Require branches to be up to date before merging` (ensures test suite runs on current main).
  - Status Check Name: `Teacher Module CI` (specifically the `test` job).
  - Required sub-steps enforced:
    1. `npm ci`
    2. `npm run lint:teacher`
    3. `npm run test:teacher` (must pass 337/337 tests)
    4. `npm test` (full repository test suite)
- [ ] **Block force pushes**:
  - Ensure `Allow force pushes` is unchecked for all users (including admins).
- [ ] **Block branch deletions**:
  - Ensure `Allow deletions` is unchecked.
- [ ] **Require linear history** (recommended):
  - Squash and merge or rebase merge only.

---

## 2. Pre-Release Verification Gates

Execute each command locally prior to tagging, releasing, or deploying:

| Step | Command | Expected Output | Critical Check |
| :--- | :--- | :--- | :--- |
| 1 | `npm run check` | Exit 0 | Syntax check all JavaScript files |
| 2 | `npm run lint:teacher` | Exit 0 | Node syntax check on all 61 teacher modules |
| 3 | `npm run test:teacher` | Exit 0, 337 passed, 0 failed | Core pedagogical and OOXML invariants |
| 4 | `npm test` | Exit 0, all suites green | Server, taskpane, design-engine, teacher |
| 5 | `npm audit` | 9 vulnerabilities documented in `SECURITY_DEFERRED.md` | Zero un-evaluated or unmitigated CVEs |

---

## 3. Deployment & Environment Readiness

1. **Node.js Runtime**:
   - Ensure target environment runs **Node.js >= 24.0.0** (specified in `package.json` engines).
2. **Storage Root (`TEACHER_STORAGE_DIR`)**:
   - Ensure writable persistent directory with sufficient disk space for textbook PDFs, generated plans, Word templates, and weekly ZIP exports.
   - Verify automated permissions for temporary staging directories (`storage.paths.temp`).
3. **API Keys**:
   - Verify `GEMINI_API_KEY` (or custom 9router endpoint) is loaded securely from environment variables.
   - Confirm server starts cleanly: `node server.js`.

---

## 4. Rollback & Emergency Invariants

- **Storage Isolation**: Weekly ZIP exports use atomic temporary writes (`.tmp-[uuid]`) and POSIX `fsync` before file replacement. Interrupted or failed exports never corrupt existing valid ZIP archives.
- **Database Rollback**: SQLite database schema migrations in `src/teacher/db.js` use `CREATE TABLE IF NOT EXISTS` and idempotent column additions.
- **Frozen Baseline**: If regressions occur, revert to commit `8a33df715b6ddc159d6b66f9fa7e5f09de23d915` (or release commit) immediately.
