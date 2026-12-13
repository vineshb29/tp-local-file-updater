# PowerPoint template source of truth

## Decision

The approved `.pptx` template is the canonical source of truth for all client-ready PPTX generation.

Canonical template path:

```text
backend/app/assets/templates/company_client_template.pptx
```

HTML is not canonical.

HTML may be used only for:

- browser preview,
- draft editing UI,
- debugging generated content,
- slide thumbnails,
- optional review layer,
- comparing intended content against generated slides.

HTML must not be used as:

- the primary layout template,
- the placeholder source of truth,
- the brand source,
- the master slide source,
- the final generation source,
- a replacement for PPTX masters, layouts, or placeholders.

## Why PPTX Is Canonical

The PPTX file preserves the PowerPoint-native information needed for client-ready decks:

- slide masters,
- theme colours,
- theme fonts,
- layout names,
- placeholder IDs and types,
- footer and master objects,
- PowerPoint-native behaviour,
- speaker notes where supported.

Using the PPTX directly avoids drift between what the template defines and what the generator outputs.

## Correct Flow

```text
Approved PPTX template
  -> TemplateReader
  -> LayoutCatalog
  -> BrandTokens
  -> DeckPlan JSON
  -> Template-aware PPTX generator
  -> Validator
  -> RenderQA
  -> Optional HTML preview
```

In this flow, HTML mirrors the DeckPlan or rendered output. It does not define the deck.

## Wrong Flow

```text
PPTX template
  -> converted HTML
  -> agent uses HTML placeholders
  -> recreated PPTX
```

This flow causes drift between the browser preview and the actual PowerPoint output. It also loses or approximates PowerPoint-native details such as master objects, layout relationships, placeholder IDs, theme fonts, theme colours, and native slide behaviour.

## Implementation Rule

New generation paths must inspect and fill the real PPTX template through template-aware code. If an HTML layer is added or maintained, document it as preview, editing, debugging, thumbnail, or review support only.
