# Data Permute

Outil de transformation de fichiers de données — fonctionne entièrement dans le navigateur.

Import : **CSV · TSV · XLSX · XLS · ODS**  
Export : **CSV · JSON · GeoJSON · KML**

## Installation locale

```bash
npm install
npm run dev
```

L'app tourne sur `http://localhost:5173`

## Build de production

```bash
npm run build
# Le dossier dist/ contient les fichiers statiques à déployer
```

## Déploiement

### Vercel (recommandé — 0 configuration)

```bash
npm install -g vercel
vercel
# Suivre les instructions, choisir "Vite" comme framework
# Redéployer : vercel --prod
```

```bash

```

## Stack

- React 18 + Vite
- SheetJS (xlsx) — import/export tableurs
- Lucide React — icônes
- PDF.js (cdnjs, chargé à la demande) — import dictionnaire PDF

## Notes

- Aucun backend, aucune donnée n'est envoyée sur un serveur
- Tout le traitement se fait côté client (navigateur)
