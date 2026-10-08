# Déploiement rapide – MCP Office

Archive prête à déployer : code, catalogues PowerPoint et Word (`catalog/pptx.json`, `catalog/docx.json`), **modèles d'entreprise embarqués** et **bibliothèque d'unités d'œuvre** (`catalog/bundle/`). Le serveur produit présentations et documents Word dès le démarrage, sans SharePoint.

> ⚠ L'archive contient les modèles Niji (documents **C2 - restricted**) et des extraits de réponses à appels d'offres (bibliothèque d'UO) : ne pas la publier, ne pousser l'image que sur un registre privé.

## Installation locale sur un poste Windows (kit-local)

Pour un usage individuel (ex. publication Word d'avv_forge), le serveur tourne dans WSL avec Docker :

```powershell
# prérequis : WSL avec une distribution (wsl --install -d Ubuntu) et Docker dans cette distribution
#             (Docker Desktop avec intégration WSL, ou Docker Engine installé dans Ubuntu)
powershell -ExecutionPolicy Bypass -File .\kit-local\install-local.ps1            # -Distro <nom> si ce n'est pas « Ubuntu »
```

Le script copie le serveur dans `~/mcp-office-local/mcp-office` (WSL), génère une clé d'API à la première
installation, construit et démarre le conteneur sur `http://127.0.0.1:8000/mcp`, installe le démarrage automatique
(tâche planifiée « MCP Office - maintien WSL ») et le raccourci « MCP Office - démarrer le serveur » sur le Bureau.
**Mise à jour** : relancer le même script depuis la nouvelle archive (clé et volumes conservés).
Clé d'API : `wsl -d Ubuntu -- bash -lc "grep MCP_API_KEY ~/mcp-office-local/mcp-office/.env"`.

Fabriquer l'archive depuis le dépôt : `python make_deploy.py` (ajoute `catalog/bundle/`, jamais le `.env`).

## Prérequis (serveur partagé)
- Docker avec Compose (testé : Docker 29.3).
- Un nom d'hôte HTTPS derrière le reverse-proxy interne (liens de téléchargement et page de dépôt de diapos ; autoriser des requêtes de 50 Mo sur `/import/`).

## Mise en route
```bash
unzip mcp-office-deploiement-*.zip && cd mcp-office
cp .env.example .env
#   MCP_API_KEY      : clé longue et aléatoire (ex. openssl rand -hex 32)
#   PUBLIC_BASE_URL  : URL publique du service (https://mcp-office.intranet...)
#   SP_* / TEMPLATE_DIR : facultatifs (seulement pour changer de modèle plus tard)
docker compose up -d --build
docker compose logs | grep -E "PowerPoint|Word"
#   PowerPoint : modèle « C2-Niji-Proposition commerciale type 2026-v3.2.potx » …, 39 diapos
#   Word : modèle « C2-Niji-Word_Modele de doc-2026-v1.1.docx », 13 blocs, 3 cadres, 16 UO en bibliothèque
curl http://127.0.0.1:8000/health         # {"ok":true}
```
Le port est lié à `127.0.0.1:8000` : le reverse-proxy le publie en HTTPS. Pour l'exposer directement : `BIND_ADDR=0.0.0.0` dans l'environnement.

## Brancher LibreChat
Dans `librechat.yaml` (bloc complet dans le README, section « Configuration LibreChat ») :
```yaml
mcpServers:
  office:
    type: streamable-http
    url: https://mcp-office.intranet.example/mcp     # ou http://mcp-office:8000/mcp sur le même réseau Docker
    headers:
      Authorization: "Bearer ${MCP_OFFICE_KEY}"
      X-User-Id: "{{LIBRECHAT_USER_ID}}"
    timeout: 60000
```

## Exploitation
- Volumes : `catalog-state` (modèle épinglé, analyse, diapos des utilisateurs) et `out` (fichiers générés, purgés après `FILE_TTL`).
- Nouveau modèle : `python server.py bundle` avec les nouveaux `.potx` / `.docx`, reconstruire l'image, puis `docker compose down -v` (ou outil `refresh_template` si une source est configurée).
- Bibliothèque d'UO : `python server.py bundle-uo <dossier de mémoires techniques .docx>`, puis reconstruire l'image.
- Détails, sécurité, limites et TODO : `README.md`.
