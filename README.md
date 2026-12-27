# lyc

Personal skill & tool repository.

## Contents

| Path | Description |
|---|---|
| `flux-ppt-suite/` | WorkBuddy user-level skill: build editable PPTX strictly from a personal `.pptx` template (v1.2.0) |

### flux-ppt-suite

`按我的模板做PPT（套版）` — a WorkBuddy skill that fills a content document into a fixed `.pptx` template:

- keeps template theme, fonts, logo, footer and layouts; only replaces text, no new decorations;
- writes content-page titles into the template's **native top title placeholder** (top title bar, right of the logo);
- writes chapter-page titles into the template's **native chapter title placeholder** (inside the red ribbon);
- runs quality gate, exports `.pptx`, normalizes title placeholders back to the template's native minimal XML, and does delivery + readback checks.

```
flux-ppt-suite/
├── SKILL.md                 # entry instructions (version, rules, 7-step workflow, pitfalls)
├── references/workflow.md   # full commands, JSON schemas, quality gate details
└── scripts/
    ├── pm.py                # import / authoring / check / export / deliver / readback
    ├── inspect.py           # list text slots & native placeholders per slide
    ├── apply_edits.py       # apply text edits to authoring SVG
    ├── add_titles.py        # add native placeholder titles (pg / ch)
    ├── finalize_titles.py   # restore native minimal XML for title placeholders
    ├── preview.py           # render preview PNGs via headless browser
    └── (Python 3.10+, standard library only)
```

#### Install

1. Copy the `flux-ppt-suite` folder into your WorkBuddy skills directory:
   - Windows: `%USERPROFILE%\.workbuddy\skills\flux-ppt-suite\`
   - macOS / Linux: `~/.workbuddy/skills/flux-ppt-suite/`
2. In WorkBuddy, call the skill with `flux-ppt-suite` or a trigger phrase such as `按模板做PPT` / `用我的模板做PPT`.

#### Dependencies

- Python 3.10+ (standard library only for the scripts in `scripts/`);
- the underlying engine skill `qh-ppt-master-zh` (PPT Master, Edit Native PPTX roundtrip route) — `pm.py` auto-locates it and bootstraps the official engine cache on first run;
- optional: local Microsoft PowerPoint for real-render verification, and `msedge` for `preview.py`.

#### Version

- `1.2.0` — content-page titles → native top title placeholder; chapter-page titles → native chapter-title placeholder; `pm.py check` always refreshes the JSON quality gate report; title placeholder XML finalized back to template-native form after export.
