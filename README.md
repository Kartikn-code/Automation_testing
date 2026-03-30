# Playwright TypeScript Automation Testing

## Setup

1. `npm install`
2. `npm run install:browsers` (downloads Chromium, Firefox, WebKit)

## Run Tests

- `npm test` - Run all tests
- `npm run test:headed` - Run in headed mode
- `npm run test:ui` - Interactive UI mode
- `npm run test:debug` - Debug mode

## Config

- `playwright.config.ts`: Multi-browser projects, HTML reporter
- `tsconfig.json`: Strict TypeScript for tests
- Tests in `./tests/`

Example test: `tests/example.spec.ts` visits playwright.dev.
