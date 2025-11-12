# Humanitarian CLA & Viral Content Generator

This script leverages [Causal Layered Analysis (CLA)](https://en.wikipedia.org/wiki/Causal_layered_analysis) to deconstruct and reimagine humanitarian policy documents. CLA is a futures studies methodology that unpacks issues across four dimensions:

 * __Litany__: Surface-level narratives and urgent calls to action ("We need more aid funding!").
 * __Systems__: The policies, institutions, and resource flows that shape outcomes.
 * __Worldviews__: The paradigms and ideologies that frame problems ("Refugees are a security threat").
 * __Myths & Metaphors__: The unconscious narratives that underpin all layers ("Aid is a band-aid").

## Why CLA?

CLA helps us move beyond superficial solutions by addressing the root metaphors that limit our thinking. For example:

 * If a policy treats refugees as "floods" to be contained, CLA reveals how this metaphor dehumanizes people and narrows policy options to "building walls."
 * By reframing refugees as "neighbors seeking safety," we open pathways for dignity-centered solutions.

## What This Script Does

 * Analyzes: Extracts the dominant metaphor governing a humanitarian document.
 * Reimagines: Generates three alternative metaphors that center human dignity.
 * Operationalizes: Builds concrete policy options from each new metaphor.
 * Amplifies: Creates viral video scripts to shift public discourse.


## When to Use This Tool

 * When policy solutions feel stuck or ineffective
 * When public discourse around an issue has become polarized
 * When you need to shift narratives in a dignity-centered direction
 * When developing advocacy campaigns that challenge underlying assumptions

## Setup

Create a python environment and install dependencies:

```
uv venv --python 3.12
source .venv/bin/activate
uv pip install -r requirements.txt
```

Get a Google Gemini API key:
 * Follow Google's instructions
 * Add your key to .env following the .ev.template

The AI agentic system is accessible through a web interface that you can run with:

```
uv run python3 app.py
```

The script outputs:

 * The governing metaphor in the document
 * Three alternative metaphors with full CLA stacks
 * For each alternative:
 *  * A 7-episode viral video series script (titles, hooks, visual prompts)
 *  * Platform-specific posting schedule
 *  * Hashtag bank


