# @elisra-devops/docgen-skins

TypeScript library that turns adapted Azure DevOps data into the JSON "skin" objects (paragraphs, tables, files, HTML) that the DocGen renderer writes into a Word document.

It does not call Azure DevOps and does not create Word files. Position in DocGen:

```text
docgen-data-provider  ->  docgen-content-control  ->  docgen-skins  ->  docgen-json-to-word
      (fetch)                 (fetch + adapt)        (shape JSON)          (render .docx)
```

`docgen-content-control` is the consumer. The DocGen system overview is in `docgen-api-gate` under `docs/system-overview.md`.

## Usage

```ts
import Skins from '@elisra-devops/docgen-skins';

const skins = new Skins('json', templatePath);
const blocks = await skins.addNewContentToDocumentSkin(
  contentControlTitle, skinType, adaptedData,
  headerStyles, styles, headingLevel,
  includeAttachments, insertPageBreak, isFlattened
);
```

The call **returns** the generated blocks. An unknown `skinType` throws.

## Skin types

| `skinType` | Produces |
|---|---|
| `table` | table from query results |
| `trace-table` | traceability table |
| `str-table` (alias `test-str`) | test report table |
| `test-plan` (aliases `test-std`, `test-stp`) | test description; `test-stp` uses the STP layout |
| `paragraph` | paragraphs from query results |
| `cover-page` | cover page paragraphs |
| `system-overview` | system overview section |
| `installation` | installation section |
| `test-reporter` | test reporter data |
| `time-machine-report` | historical query compare: summary, compare table, per-item differences |

## Layout

| Path | Contents |
|---|---|
| `src/index.ts` | the `Skins` class: dispatch and every generator |
| `src/models/json/` | the output block models (paragraph, table, file, HTML) |
| `src/snippets/`, `src/services/` | text runs, logger, run context |
| `src/test/` | Jest tests, including `integration/` |
| `samples/` | example skin JSON |

## Develop

Node 20 (the version CI uses).

```bash
npm ci
npm run lint
npm test
npm run build      # tsc -> bin/
```

Environment variables read by the logger: `LOG_LEVEL`, `LOG_FORMAT`, `DIAGNOSTICS_CAPTURE_ENABLED`.

To try a change inside content-control before publishing, run `npm pack` here and install the resulting `.tgz` there. Don't commit that dependency change.

## Release

Today (GitHub Actions):

- Pull requests to `main`: `ci.yml` (lint, test) and `npm-token.yml`, which blocks the merge if the publish token is missing or expired.
- Merge to `main`: `release.yml` builds, bumps the version from the commit messages, commits `CI: bumps version to X.Y.Z [skip ci]`, publishes to npm, and reverts the bump if publishing fails. Changes only under `.github/` don't publish.

After the move to Azure DevOps Server these workflows don't run. The pipeline that replaces them must keep the same behaviour and publish to the JFrog npm repository.

**Release order:** publish this package before `docgen-content-control`, then raise the dependency version there.

## Rules

- Content-control and the Word renderer depend on the output shape. Treat a change to it as a cross-repository change.
- Legacy saved data keys (for example `testCaseLinkedMom`, now "related items") stay accepted.
- Tests come with every behaviour change.

## Publishing to JFrog

This is a library: it is published, not deployed. `docgen-content-control` installs it while its image is built.

| JFrog npm repository | Purpose |
|---|---|
| local | holds the `@elisra-devops` packages (publish here) |
| remote | proxies the public npm registry |
| virtual | combines both (install from here) |

The pipeline, on merge to `main`:

1. Raise the version (a published version can't be overwritten).
2. Install, test, build and publish, with the credentials coming from the pipeline's secret store:

```bash
npm ci
npm test
npm run build
npm publish --registry https://<jfrog>/artifactory/api/npm/<npm-local>/
```

3. In `docgen-content-control`, install the new version, commit `package.json` and `package-lock.json`, build and push its image, and update the image tag in the deployment. The change reaches production only after this step.
