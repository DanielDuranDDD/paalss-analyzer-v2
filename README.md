# PAALSS Transcript Analyzer

PAALSS Transcript Analyzer is a bilingual Streamlit application for converting Spanish aided-AAC language transcripts into a structured PAALSS-style report, a clinician-facing recommendations document, and standardized spreadsheet data. The system is designed as a reviewable clinical drafting workflow rather than an autonomous assessment tool: it preserves the source transcript, records the model and system prompt used for each run, and keeps every generated artifact available for clinician review.

The application combines account management, transcript ingestion, language-model orchestration, persistent analysis history, document generation, and administrative data export in one deployable service. This README describes the system as implemented and is intended to be the primary handoff guide for the next developer or maintainer.

## System Workflow

A user signs in as either an **Admin** or **Clinician**. The first account created in a new database automatically becomes the initial Admin. Admins can manage Clinician accounts, register AAC Users, select the active model, and maintain separate English and Spanish system prompts. Clinicians can create and manage only their own analyses; Admins can search and access analyses across Clinicians.

A new analysis begins by selecting a registered AAC User and uploading a `.docx` or `.txt` transcript. The parser extracts available sample metadata, normalizes the utterances, and stores a consecutively numbered transcript. The transcript remains editable, and numbering is recalculated both in the browser and again on the server before saving or analysis. This dual mechanism is intentional: the JavaScript layer gives immediate visual feedback, while the Python normalization remains the authoritative data-processing step.

Running an analysis performs two sequential language-model calls. The first produces the PAALSS report from the active language-specific system prompt and numbered transcript. The second receives both the transcript and the completed report and produces a separate recommendations document. The selected model and system prompt are saved with the analysis as snapshots for traceability. Reports and recommendations can then be downloaded as `.docx` files, while individual analyses or filtered collections can be exported as formatted `.xlsx` workbooks.

## Architecture

The project is deliberately small, but several responsibilities are concentrated in `app.py`. Understanding the boundaries below is important before making changes.

| Path | Responsibility |
| --- | --- |
| `app.py` | Streamlit UI, authentication flow, session state, role-based access, transcript editing, analysis orchestration, search, DOCX downloads, and XLSX export generation. |
| `lib/transcript_parser.py` | `.docx` and `.txt` ingestion, metadata extraction, table continuation handling, utterance normalization, and numbered transcript construction. |
| `lib/ollama.py` | Ollama model discovery and chat requests. Native Ollama endpoints are attempted first, with automatic fallback to OpenAI-compatible endpoints. Both streaming and non-streaming calls are supported. |
| `lib/prompts.py` | Default English and Spanish PAALSS prompts and the second-stage recommendations request. |
| `lib/storage.py` | SQLite/PostgreSQL abstraction, schema initialization, additive migrations, password hashing, sessions, settings, AAC Users, analyses, search, rename, and deletion. |
| `lib/docx_report.py` | Conversion of plain-text model output into a lightly formatted Word document. |
| `samples/` | Reference transcript and output documents for understanding the expected input and report structure. |
| `.devcontainer/` | Python 3.11 development-container configuration and automatic Streamlit startup. |

The current implementation has no separate API service. Streamlit executes the application, accesses the database, calls the model provider, and generates downloadable files directly.

## Requirements and Local Setup

Python **3.11** is recommended because it matches the included development container. A local Ollama server or an Ollama Cloud account is also required. PostgreSQL is optional for local development but strongly recommended for any persistent hosted deployment.

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

On Windows PowerShell:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Create `.streamlit/secrets.toml` from the example file, but replace all values with credentials created for the target environment. A safe configuration template is:

```toml
OLLAMA_HOST = "https://ollama.com"
OLLAMA_API_KEY = "replace-with-your-ollama-api-key"
OLLAMA_MODEL = "qwen3-vl:235b-cloud"
COOKIE_SECRET = "replace-with-a-long-random-secret"

# Optional locally; required for reliable hosted persistence.
DATABASE_URL = "postgresql://username:password@host:port/database"
```

For a local Ollama instance, use a host such as `http://localhost:11434` and omit `OLLAMA_API_KEY` when the server does not require authentication. `OLLAMA_MODEL` is only the bootstrap default; after initialization, the active model is stored in the database and controlled through the Admin interface. `COOKIE_SECRET` encrypts the authentication cookie and must be stable across application restarts. Changing it invalidates existing browser cookies.

The optional `APP_TIMEZONE` environment variable controls the date used in automatically generated analysis titles. It defaults to `America/New_York`. `SUPABASE_URL` is not read by the application; Supabase deployments use the PostgreSQL connection supplied through `DATABASE_URL`. The checked-in `.paalss_settings.json` file is also not read by the current runtime and should not be treated as an active configuration source.

Start the application with:

```bash
streamlit run app.py
```

The development container performs dependency installation automatically and starts Streamlit on port `8501`.

## Initial Configuration

On a completely new database, open the application and create the first account. That account becomes an Admin. The Admin should then register the required AAC User IDs, create Clinician accounts, verify the active model, and review both language-specific system prompts before any production analysis is performed.

The interface language is stored per user and in an encrypted browser cookie. Changing the interface to English or Spanish also changes which system prompt is used for the next analysis. Existing analyses retain their generated text and saved prompt/model snapshots; rerunning an analysis uses the currently active model and current prompt, not the historical snapshot.

## Transcript Input Contract

The `.docx` parser is optimized for the supplied PAALSS-style transcript format. It reads metadata from document paragraphs and utterances from tables. A table row is treated as a new utterance when it contains a purely numeric cell; the first non-empty cell after that number is treated as the utterance text. Rows without a number can be appended as continuations when they align with the previous utterance column. This supports transcripts split across multiple Word tables and page boundaries.

Recognized metadata includes participant or learner name, date, session, and sample fields in common English or Spanish forms. Metadata extraction is intentionally conservative. Unrecognized fields remain in the source document but are not automatically added to the analysis record.

A `.txt` transcript should contain one utterance per non-empty line. Existing prefixes such as `1.`, `1)`, or `1-` are accepted; otherwise, lines are numbered in their original order.

Before model submission, normalization removes typographic quotation marks and underscores, joins apparent hard-hyphenated word breaks, converts slash-delimited AAC selections to spaces, removes most non-language punctuation, and collapses repeated whitespace. These transformations directly affect the linguistic sample. Changes to normalization rules should therefore be validated against representative transcripts and reviewed by a PAALSS domain expert.

## Data and Persistence

When `DATABASE_URL` is absent, the application uses SQLite at:

```text
data/app.db
```

When `DATABASE_URL` is present, the same storage interface uses PostgreSQL through `psycopg`. Database initialization occurs automatically at startup. The schema includes:

- `users` for credentials, roles, and language preferences;
- `sessions` for 12-hour authenticated sessions;
- `settings` for active-model and language-specific prompt configuration;
- `aac_users` for registered AAC User IDs; and
- `analyses` for transcript content, metadata, outputs, ownership, source filename, model/prompt snapshots, and timestamps.

Schema evolution is handled through additive startup checks. New columns may be added automatically, but destructive or semantic migrations are not implemented. Any change involving renamed fields, altered data types, constraints, or data backfills should be introduced through an explicit migration process rather than extending the current helper blindly.

SQLite is appropriate for a single local instance. It is not suitable for Streamlit Community Cloud or other environments with ephemeral filesystems, multiple application replicas, or durability requirements. For Supabase, use a PostgreSQL/Supavisor **session pooler** connection string when the direct database hostname is unavailable from the deployment environment.

## Authentication and Authorization

Passwords are stored using PBKDF2-HMAC-SHA256 with a random salt and 390,000 iterations. Legacy plaintext passwords, if encountered, are upgraded to the hashed format after a successful login. Authentication sessions are stored in the database and referenced by an encrypted browser cookie.

Clinicians are restricted to analyses whose `user_id` matches their account. Admins may access all analyses through search and administrative workflows. The sidebar intentionally lists only the current account's analyses, even for an Admin; cross-Clinician access is provided through the main **Search** tab. Rename and delete operations repeat authorization checks in the storage layer rather than relying only on UI visibility.

## Model Integration

The model client first attempts native Ollama endpoints:

```text
GET  /api/tags
POST /api/chat
```

If those endpoints return `404`, it falls back to OpenAI-compatible endpoints:

```text
GET  /v1/models
POST /v1/chat/completions
```

Model discovery is cached for 120 seconds. Analysis calls use a temperature of `0.2` and a 120-second request timeout. Streaming is enabled by default in the interface but may be disabled per run. The application validates the selected model against the provider's model list when that list is available.

The report and recommendations are generated separately. Do not merge these requests without reviewing both the prompt design and downstream export behavior: the second request depends on the first report as evidence and is explicitly instructed not to reproduce the PAALSS report.

## Exports and Reporting

Word exports are generated from plain text using heading heuristics. The result is intentionally simple: it preserves content and makes major numbered sections readable, but it does not reproduce a custom institutional template.

Spreadsheet exports contain a fixed 29-column PAALSS administrative data view. Values are extracted from report text by matching expected English and Spanish labels. This creates an important maintenance invariant: **prompt structure and spreadsheet parsing must evolve together**. Renaming report fields, changing section wording, or allowing less structured model output can cause valid values to export as `NA` without raising an error. Any prompt change should be tested against both the rendered report and the resulting spreadsheet.

The XLSX file is assembled directly as Office Open XML inside a ZIP archive, avoiding an additional spreadsheet dependency. It includes a styled header, wrapped cells, frozen header row, automatic filtering, and bounded column widths.

## Deployment

A production-style Streamlit deployment requires the repository, `app.py` as the entry point, the secrets listed above, and a persistent PostgreSQL database. The application creates required tables on first startup. After deployment, verify the following sequence before allowing real use: database connectivity, Admin login, model discovery, report generation, recommendations generation, DOCX downloads, individual spreadsheet export, all-results export, session persistence, and Clinician access isolation.

Do not depend on a hosted instance's local `data/app.db`. Do not deploy with the fallback cookie secret, example credentials, or a shared development database. Rotate any credential that has ever appeared in a committed file, archive, screenshot, or shared workspace.

## Security, Privacy, and Clinical Use

Uploaded transcripts, identifiers, generated reports, recommendations, and spreadsheet exports may contain sensitive clinical information. Keep secrets out of version control, restrict database and deployment access, use encrypted transport, apply an appropriate retention policy, and avoid using real participant data in development or demonstrations.

This codebase does not by itself establish HIPAA compliance or any other regulatory posture. It does not provide a business associate agreement, formal audit logging, field-level encryption, automated retention enforcement, consent management, or independent clinical validation. The model output is drafting support only. A qualified Clinician must review the transcript, calculations, classifications, recommendations, and final documents before they are used in assessment, treatment planning, research, or recordkeeping.

## Maintenance Guidance

The most fragile areas are the Streamlit session-state sequence, the custom CSS selectors, the browser-side transcript renumbering script, and the coupling between prompt labels and spreadsheet extraction. Streamlit reruns the entire script after most interactions, so editor state must be changed before keyed widgets are instantiated. The current pending-state mechanism around rename and delete dialogs exists specifically to avoid `StreamlitAPIException` errors and should not be removed without an equivalent state-transition design.

The CSS targets Streamlit's generated DOM and may require revision after a Streamlit upgrade. The live-renumbering component also reaches into the parent document to locate the transcript textarea by its accessible label. Changes to labels, widget structure, component isolation, or Streamlit internals can affect this behavior even when the Python code remains valid.

There is currently no automated test suite. At minimum, future work should add tests for Word-table continuation parsing, text normalization, transcript renumbering, role-scoped data access, SQLite/PostgreSQL parity, prompt-to-export field extraction, and representative Ollama native/OpenAI-compatible responses. Use de-identified fixtures and compare generated spreadsheet values, not only whether a file was created.

When modifying the system, preserve the end-to-end contract: source transcript → normalized numbered transcript → PAALSS report → recommendations → persisted snapshots → clinician-reviewed downloads and exports. A change is complete only when that entire path still behaves correctly in both English and Spanish and under both Admin and Clinician accounts.
