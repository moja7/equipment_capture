#!/usr/bin/env bash
# Deploy the SOW mapper to Cloud Run. Does not print secret values.
set -euo pipefail

PROJECT="${GOOGLE_CLOUD_PROJECT:?Set GOOGLE_CLOUD_PROJECT}"
REGION="${GOOGLE_CLOUD_REGION:-us-central1}"
SERVICE="${CLOUD_RUN_SERVICE:-sow-mapper}"
IMAGE="${CLOUD_RUN_IMAGE:-${REGION}-docker.pkg.dev/${PROJECT}/sow-mapper/${SERVICE}}"

gcloud config set project "${PROJECT}" >/dev/null
gcloud services enable run.googleapis.com artifactregistry.googleapis.com cloudbuild.googleapis.com secretmanager.googleapis.com

if ! gcloud artifacts repositories describe sow-mapper --location="${REGION}" >/dev/null 2>&1; then
  gcloud artifacts repositories create sow-mapper --repository-format=docker --location="${REGION}"
fi

SECRET_FLAGS=()
if gcloud secrets describe XAI_API_KEY >/dev/null 2>&1; then
  SECRET_FLAGS+=(--set-secrets=XAI_API_KEY=XAI_API_KEY:latest)
fi

gcloud builds submit --tag "${IMAGE}" .
gcloud run deploy "${SERVICE}" \
  --image "${IMAGE}" \
  --region "${REGION}" \
  --allow-unauthenticated \
  --memory 2Gi \
  --cpu 1 \
  --timeout 540 \
  --set-env-vars "AI_PROVIDER=grok,GROK_MODEL=grok-4" \
  "${SECRET_FLAGS[@]}"

gcloud run services describe "${SERVICE}" --region "${REGION}" --format='value(status.url)'
