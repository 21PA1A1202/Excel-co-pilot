# Extractor Service

This module contains the extractor backend logic used to parse and transform incoming data for the project.

## Folder Purpose

- `backend/extractor/` hosts extraction-specific code and related configs.
- Keep parsing, normalization, and mapping logic here.

## Recommended Structure

```text
backend/extractor/
├── src/           # extractor implementation
├── tests/         # unit/integration tests
├── .env           # local secrets/config (do not commit)
├── package.json   # scripts + dependencies
└── README.md
```

## Local Setup

1. Install dependencies:

```bash
npm install
```

2. Configure environment variables in `.env`.

3. Start in development mode:

```bash
npm run dev
```

## Suggested Scripts

- `npm run dev` - start extractor in watch/dev mode
- `npm run build` - compile for production
- `npm run test` - run tests
- `npm run lint` - run linter

## Notes

- Do not commit secrets from `.env`.
- Add sample input/output fixtures under `tests/fixtures` for stable regression testing.
