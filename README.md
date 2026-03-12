# image-batch-sku-organizer

Codex skill for reorganizing product image batches from an Excel index into SKU folders with Art-Nr-based filenames while leaving the source folder untouched.

## Install

Use Codex's GitHub installer against the repo root:

```bash
python3 ~/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo chuang1203/image-batch-sku-organizer \
  --path . \
  --name image-batch-sku-organizer
```

Restart Codex after installation.

## Repository layout

- `SKILL.md`: trigger description and workflow
- `agents/openai.yaml`: UI metadata
- `scripts/organize_batch.py`: organizer script
