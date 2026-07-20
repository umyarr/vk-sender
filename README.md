[English](README.md) · [Русский](translations/ru/README.md) · [中文](translations/zh/README.md)

# VK Sender

A practical VK outreach toolkit for collecting public community contacts and preparing reviewed, personalized messages.

## Workflow

1. `collect_admins.py` gathers available community contacts into an Excel file.
2. The operator reviews and selects recipients.
3. `message.txt` defines a reusable template with `{name}`, `{region}`, `{user_id}`, and `{vk_url}` placeholders.
4. `send.py --dry-run` previews every message without sending.
5. `send.py --send` requires explicit confirmation and records deliveries to prevent duplicates.

## Safeguards

- Dry-run is the recommended default
- Explicit confirmation before sending
- Duplicate-delivery protection through a local send log
- Per-recipient skip controls
- API pacing and readable error handling

Use the toolkit only for legitimate, consent-aware communication and in accordance with VK rules and applicable law.

## Setup

```bash
pip install -r requirements.txt
cp .env.example .env
python send.py --dry-run
```

Set `VK_TOKEN` in `.env`. Never commit or share the token.

## Files

- `collect_admins.py` — contact collection
- `send.py` — preview and delivery workflow
- `message.txt` — message template
- Excel files — operator-managed source and recipient data, excluded from Git where appropriate
