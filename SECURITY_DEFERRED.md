# Security Audit: Deferred Dependencies & Mitigations

This document records the dependency security audit performed during the V1 release freeze. Known vulnerabilities are documented and partially mitigated; major dependency remediation remains deferred.

---

## Summary

`npm audit` reports 9 vulnerabilities across 3 dependency trees (1 critical, 4 high, 4 moderate). All available automated fixes require breaking major SemVer upgrades (`isSemVerMajor: true`).

- **Word Lesson Plan V1 Pipeline**: Fully isolated from vulnerable libraries (Mermaid and PPTXGenJS are never invoked in SGK indexing, schedule parsing, lesson plan generation, Word template analysis, OOXML rendering, or weekly ZIP packaging).
- **Whole Office Add-in Context**: Mermaid 8.14.0 and its bundled dependencies are loaded by the broader Office Taskpane client (`taskpane.html`, `taskpane.js`), representing an application-level attack surface that has been partially mitigated at runtime with strict security levels and directive validation. Full major dependency upgrades remain deferred.

---

## Detailed Vulnerability Inventory

### 1. `mermaid` Ecosystem (Taskpane Client)

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `mermaid` | 8.14.0 | High | Direct | 12.0.0 | High (Pure ESM, async API) |
| `dompurify` | 2.3.5 | Critical | Transitive (`mermaid`) | >=3.2.4 | High (Requires Mermaid 12+) |
| `d3-color` | 1.4.1 | High | Transitive (`dagre-d3` -> `mermaid`) | >=3.1.0 | High (Requires Mermaid 12+) |
| `@braintree/sanitize-url` | 3.1.0 | Moderate | Transitive (`mermaid`) | >=6.0.1 | High (Requires Mermaid 12+) |

#### Advisories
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

#### Exposure Assessment
- **Word Lesson Plan Pipeline Exposure**: Not used. The dedicated teacher Word generation and weekly export pipeline (`src/teacher`) does not import, invoke, or package Mermaid.
- **Whole Office Add-in Exposure**: Loaded by the broader Office taskpane (`taskpane.html` loads `assets/mermaid.min.js?v=8.14.0`) and used in chat diagram previews and `insertMermaidDiagram`. Therefore, it remains an application-level attack surface for AI-generated or user-provided diagram code.

#### Mitigations Applied
1. **Strict Security Mode**: `taskpane.js` initializes Mermaid with `securityLevel: "strict"` (previously `"loose"`), disabling HTML labels (`htmlLabels: false`) and disallowing arbitrary DOM/script execution within graph labels.
2. **Ban on Init/Config Directives**: All Mermaid directives matching `%%{ ... }%%` are strictly rejected by `validateMermaidInput` (including `%%{init:...}%%` and `%%{config:...}%%`), preventing AI or user diagram input from tampering with runtime configuration.
3. **Input Boundary Validation & Size Limits**: `validateMermaidInput` enforces `MAX_MERMAID_SOURCE_CHARS = 25000` and rejects prototype pollution vectors, `<script>`, `<foreignObject>`, and event handler injections.
4. **Rendered Output Validation**: Added `validateRenderedMermaidSvg` enforcing `MAX_MERMAID_SVG_CHARS = 500000`, rejecting outputs containing `<script>`, `<iframe`, `<foreignObject`, inline event handlers (`on[a-z]+=`), `javascript:`, or external URLs (`http://`, `https://`, `//`) in `href`, `src`, or CSS `url(...)`. Internal fragment references (`#id`) remain allowed.
5. **Elimination of Raw Mermaid SVG DOM Injection**: Direct assignment of Mermaid-generated SVG strings to `innerHTML` has been eliminated across all taskpane surfaces. Chat card previews and action diff previews render purely through SVG-to-PNG conversion, displaying PNG `<img>` elements appended via DOM APIs. If conversion fails, safe text messages are displayed via `textContent`—never falling back to raw SVG DOM rendering.
6. **PNG-Only Word Insertion**: Diagrams inserted into Word documents are converted to PNG images before insertion via `OfficeTools.WordEditAdapter.applyInsertImage()`; raw SVG/HTML is never inserted into Word.
7. **Local Asset Preference**: `taskpane.html` prioritizes loading local bundled asset `assets/mermaid.min.js`.

#### Remaining Deferred Risks
- **CDN Fallback**: If the local script fails to load, `taskpane.html` and `taskpane.js` fall back to downloading Mermaid 8.14.0 from `https://cdn.jsdelivr.net/npm/mermaid@8.14.0/dist/mermaid.min.js`. This external network fallback carries third-party CDN supply chain and network availability risks.
- **Mermaid 8.14.0 Legacy Core**: Internal DOMPurify / CSS injection vulnerabilities within Mermaid 8.14.0 dependency cannot be fully patched without upgrading to Mermaid v12+. While runtime hardening and elimination of raw SVG DOM injection reduce the practical attack surface, complete dependency remediation remains deferred.

#### Proposed Migration
- Schedule a dedicated taskpane modernization track to upgrade to Mermaid v12+. Note that Mermaid v10+ moved to pure ESM and replaced synchronous rendering with async APIs (`mermaid.run()` / `mermaid.render()`), necessitating script loader refactoring across `taskpane.html` and `taskpane.js`.

---

### 2. `pptxgenjs` Ecosystem (Slide Presentation Export)

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `pptxgenjs` | 4.0.1 | High | Direct | 2.2.0 (downgrade suggested by npm) | High (Breaking downgrade) |
| `image-size` | 1.2.1 | High | Transitive (`pptxgenjs`) | None (unpatched in <=2.0.2) | N/A |

#### Advisories
- `GHSA-w3rx-r6r6-pgpr`: Infinite loop on crafted TIFF/SVG/WEBP files (CVSS 7.5 High)
- `GHSA-5p2g-fcmc-qvqq`: JXL and HEIF parsers allow denial of service via infinite loop (CVSS 7.5 High)

#### Exposure Assessment
- **Word Lesson Plan Pipeline Exposure**: Not used. The Word lesson plan renderer and weekly ZIP packager (`src/teacher/word-renderer`, `src/teacher/week-export`) operate strictly on OOXML DOCX packages via `jszip` and never invoke `pptxgenjs`.
- **Whole Office Add-in Exposure**: `pptxgenjs` is imported in `src/teacher/pptxExporter.js` for optional PowerPoint presentation export.

#### Mitigations & Remaining Risk
- The PPTX exporter uses internally generated text and pre-rendered canvas buffers rather than arbitrary user-uploaded JXL/HEIF images.
- Downgrading to `pptxgenjs@2.2.0` (as proposed by `npm audit fix`) would break presentation formatting APIs.

#### Proposed Migration
- Monitor upstream `pptxgenjs` for an update packaging safe image parser dependencies or apply `npm overrides` once a compatible `image-size` patch is released.

---

### 3. `office-addin-dev-certs` Ecosystem (Local Dev Tooling)

| Package | Current Version | Severity | Dependency Type | Patched Version | Breaking Risk |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `office-addin-dev-certs` | 1.13.5 | Moderate | DevDependency | 3.0.0 | High (Breaking CLI / certificate format) |
| `office-addin-usage-data` | 1.6.14 | Moderate | Transitive (`office-addin-dev-certs`) | None | N/A |
| `uuid` | 8.3.2 | Moderate | Transitive (`office-addin-usage-data`) | >=11.1.1 | N/A |

#### Advisories
- `GHSA-w5hq-g745-h8pq`: Missing buffer bounds check in `uuid` v3/v5/v6 when caller passes custom buffer (CVSS 7.5 Moderate)

#### Exposure Assessment
- **Word Lesson Plan Pipeline Exposure**: Zero exposure.
- **Whole Office Add-in Exposure**: Zero production exposure. `office-addin-dev-certs` is strictly a `devDependency` used locally via `npm run certs` to install self-signed HTTPS certificates. Production deployments (`npm ci --omit=dev`) do not include this package.
- `office-addin-usage-data` only calls `uuid.v4()` without custom buffers, which is unaffected by the buffer bounds issue.

#### Proposed Migration
- Upgrade `office-addin-dev-certs` to 3.x in the next developer tooling cycle.

---

## Conclusion

Known vulnerabilities are documented and partially mitigated; major dependency remediation remains deferred.
