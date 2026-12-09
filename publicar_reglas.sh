#!/bin/bash
# Publica firestore.rules en el proyecto Firebase sin usar el editor de la consola.
# Uso en Google Cloud Shell:  bash publicar_reglas.sh contadores-toledo
P=${1:-contadores-toledo}
T=$(gcloud auth print-access-token)
H=(-H "Authorization: Bearer $T" -H "Content-Type: application/json" -H "x-goog-user-project: $P")
BODY=$(python3 -c "import json;print(json.dumps({'source':{'files':[{'name':'firestore.rules','content':open('firestore.rules').read()}]}}))")
RS=$(curl -s -X POST "${H[@]}" -d "$BODY" "https://firebaserules.googleapis.com/v1/projects/$P/rulesets" | python3 -c "import sys,json;d=json.load(sys.stdin);print(d.get('name') or d)")
echo "Ruleset: $RS"
REL="projects/$P/releases/cloud.firestore"
curl -s -X PATCH "${H[@]}" -d "{\"release\":{\"name\":\"$REL\",\"rulesetName\":\"$RS\"}}" "https://firebaserules.googleapis.com/v1/$REL" | grep -q rulesetName \
 || curl -s -X POST "${H[@]}" -d "{\"name\":\"$REL\",\"rulesetName\":\"$RS\"}" "https://firebaserules.googleapis.com/v1/projects/$P/releases"
echo; echo "FIN"
