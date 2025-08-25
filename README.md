# EAB Mentor/Mentee Matchmaking — Extended v1.2

**New:** Semantic mentor matching + Google/Microsoft free/busy + Docker + CI/CD.

## Setup
```bash
npm install
cp .env.example .env
# (Optional) OpenAI for semantic matching
export OPENAI_API_KEY=...
# (Optional) Google: place service account JSON and set GOOGLE_SA_JSON + GOOGLE_CALENDAR_ID
# (Optional) Microsoft: set MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET, MS_DEFAULT_SCHEDULES
npm run dev
```

## Semantic Matching
- Endpoint: `POST /suggest-mentors/semantic` with `{ "interests": "AI, retail" }`.
- Caches mentor embeddings in `mentors.embedding`.
- Backfill existing mentors: `npm run embed:backfill` (one‑time).

## Free/Busy
- Endpoint: `GET /api/freebusy?provider=google|microsoft&from=ISO&to=ISO&email=addr`.
- If providers are not configured, returns demo slots so the UI still works.

## Docker
```bash
docker build -t eab-mentor-matchmaking .
docker run --rm -p 3000:3000 -v eab_data:/data eab-mentor-matchmaking
# or
docker compose up --build
```

## CI Publishing (GitHub Actions)
1) Add Actions secrets: `DOCKERHUB_USERNAME`, `DOCKERHUB_TOKEN` (optional for Docker Hub)

2) (Optional) Add Actions variable: `IMAGE_NAME=eab-mentor-matchmaking`

3) Push to `main` (or tag `vX.Y.Z`). Images published to GHCR and/or Docker Hub.

