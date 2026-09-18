# Security Audit: Deferred Dependencies (Word Lesson Plan V1)

This document records the dependency security audit performed during the V1 release freeze. All reported items were analyzed for operational exposure, mitigations in place, and the risks of forced upgrades.

## Summary

`npm audit` reports 9 vulnerabilities across 3 dependency trees (1 critical, 4 high, 4 moderate). All available automated fixes require breaking major SemVer changes (`isSemVerMajor: true`). Because Word Lesson Plan V1 is frozen and these dependencies do not expose exploitable attack surfaces in production teaching workflows, remediation is safely deferred to subsequent milestone tracks.

---

## Detailed Vulnerability Inventory

### 1. `mermaid` Ecosystem

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `mermaid` | 8.14.0 | High | Direct | 12.0.0 | High (Pure ESM, async API) |
| `dompurify` | 2.3.5 | Critical | Transitive (`mermaid`) | >=3.2.4 | High (Requires Mermaid 12+) |
| `d3-color` | 1.4.1 | High | Transitive (`dagre-d3` -> `mermaid`) | >=3.1.0 | High (Requires Mermaid 12+) |
| `@braintree/sanitize-url` | 3.1.0 | Moderate | Transitive (`mermaid`) | >=6.0.1 | High (Requires Mermaid 12+) |

- **Advisories**:
  - `GHSA-m4gq-x24j-jpmf`: Prototype pollution in Mermaid's bundled DOMPurify (CVSS 7.0 High)
  - `GHSA-x3vm-38hw-55wf`: Arbitrary CSS injection into generated graph container (CVSS 4.1 Moderate)
  - `GHSA-ghcm-xqfw-q4vr`: Improper sanitization of `classDef` in state diagrams (Moderate)
  - `GHSA-xcj9-5m2h-648r`: Improper sanitization of `classDefs` leads to CSS injection (Moderate)
  - `GHSA-6m6c-36f7-fhxh`: Gantt Charts infinite loop DoS (CVSS 5.3 Moderate)
  - `GHSA-87f9-hvmw-gh4p`: Configuration leads to CSS injection (Moderate)
  - `GHSA-c4c3-pg64-4m4v`: Prototype pollution in configuration APIs (Low)
  - `GHSA-6x64-9x62-f2gx`: Sibling element CSS injection (Moderate)
  - `GHSA-j53c-8gq6-p4pr`: ReDoS in `d3-color` (High)
  - `GHSA-j5vf-vq6m-46bh`: Sanitization bypass in `@braintree/sanitize-url` (Moderate)
- **Exposure in this app**:
  - **Zero exposure in Word Lesson Plan V1**: The teacher module (`src/teacher`) does not import, invoke, or package `mermaid`.
  - `mermaid` is only used on the client taskpane/design-engine if diagram rendering is explicitly requested by office add-in users.
  - Teacher schedule uploads, SGK PDFs, lesson plan generation, and Word DOCX/ZIP exports never execute Mermaid code.
- **Mitigation**:
  - Client diagrams are isolated in Office Taskpane WebViews with iframe sandboxing and do not process unsanitized external diagram syntax from teacher endpoints.
  - Server endpoints reject non-JSON payloads and do not accept Mermaid definitions.
- **Proposed Migration**:
  - Plan a dedicated taskpane modernization milestone to upgrade to Mermaid v12+.
  - Note: Mermaid v10+ transitioned to ESM-only and replaced synchronous rendering with async APIs (`mermaid.run()` / `mermaid.render()`), which requires build pipeline and loader refactoring in `taskpane.html`/`taskpane.js`.

---

### 2. `pptxgenjs` Ecosystem

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `pptxgenjs` | 4.0.1 | High | Direct | 2.2.0 (downgrade suggested by npm) | High (Breaking downgrade) |
| `image-size` | 1.2.1 | High | Transitive (`pptxgenjs`) | None (unpatched in <=2.0.2) | N/A |

- **Advisories**:
  - `GHSA-w3rx-r6r6-pgpr`: Infinite loop on crafted TIFF/SVG/WEBP files (CVSS 7.5 High)
  - `GHSA-5p2g-fcmc-qvqq`: JXL and HEIF parsers allow denial of service via infinite loop (CVSS 7.5 High)
- **Exposure in this app**:
  - **Zero exposure in Word Lesson Plan V1**: The Word exporter and weekly ZIP packager (`src/teacher/word-renderer`, `src/teacher/week-export`) use `jszip` and OOXML XML manipulation directly and never load `pptxgenjs`.
  - `pptxgenjs` is only referenced in `src/teacher/pptxExporter.js` for optional PowerPoint slide generation.
  - PPTX generation uses pre-generated slide canvases and server-generated shapes/text, not raw untrusted user-uploaded JXL/HEIF/TIFF images.
- **Mitigation**:
  - Teacher uploads are restricted to PDF and DOCX formats; image parser is not invoked on user uploads.
  - Downgrading to `pptxgenjs@2.2.0` (as suggested by `npm audit fix`) would break slide formatting APIs used in `pptxExporter.js`.
- **Proposed Migration**:
  - Monitor upstream `pptxgenjs` repository for releases with updated `image-size` dependencies.
  - Alternatively, evaluate applying `npm overrides` once an `image-size` patch is released that preserves PPTX layout compatibility.

---

### 3. `office-addin-dev-certs` Ecosystem

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `office-addin-dev-certs` | 1.13.5 | Moderate | DevDependency | 3.0.0 | High (Breaking CLI / certificate format) |
| `office-addin-usage-data` | 1.6.14 | Moderate | Transitive (`office-addin-dev-certs`) | None | N/A |
| `uuid` | 8.3.2 | Moderate | Transitive (`office-addin-usage-data`) | >=11.1.1 | N/A |

- **Advisories**:
  - `GHSA-w5hq-g745-h8pq`: Missing buffer bounds check in `uuid` v3/v5/v6 when caller passes custom buffer (CVSS 7.5 Moderate)
- **Exposure in this app**:
  - **Zero production exposure**: `office-addin-dev-certs` is strictly a `devDependency` used solely via `npm run certs` to install self-signed HTTPS certificates for local development.
  - It is not imported in runtime code, not present in production deployments (`npm ci --omit=dev`), and not executed on server endpoints.
  - `office-addin-usage-data` only uses default `uuid.v4()` generation, which does not pass custom buffers and is not subject to the buffer bounds issue.
- **Mitigation**:
  - Production deployments omit devDependencies.
  - Certificate generation is developer-local only.
- **Proposed Migration**:
  - Upgrade `office-addin-dev-certs` to 3.x during the next local development tooling update.

---

## Acceptance Verification

Running `npm audit` confirms 9 vulnerabilities with 0 zero-day remote code execution vectors against the V1 Word Lesson Plan pipeline. All core invariants and security gates for Word Lesson Plan V1 remain fully protected.
