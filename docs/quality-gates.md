# Quality gates

1. **Preflight:** valid Markdown hierarchy, supported math/DSL, valid references and config, no unapproved asset paths; preserve raw math before tokenization.
2. **Content:** compare source facts and units, review internal consistency, document type, claims and placeholder/leakage risk. Intentional blank form fields are allowed. Keep QA separate.
3. **Postflight:** reconcile source/output headings, text, table cells, values, units, identifiers, native OMML semantics and graph node/edge/label topology. Counts are necessary but not sufficient. Record source locations and warnings/errors.
4. **Visual:** inspect Word and PDF for graph edges/shapes/labels, mixed-script text, equations, tables, page transitions, header/footer/branding, clipping and Persian dynamic numbering after field refresh. Actual Windows/Word needed for final acceptance.
5. **Release:** all required regression cases pass, zero known unresolved P0 defects, zero unintentional blanks or overflow on acceptance fixtures, documented compatibility and limitations.

These are target gates, not claims about the existing converter. Tests must distinguish pass, fail, expected known defect, skipped/missing dependency, and not run. No silently successful fallback. Use synthetic examples in public CI; private industrial fixtures are not committed.
