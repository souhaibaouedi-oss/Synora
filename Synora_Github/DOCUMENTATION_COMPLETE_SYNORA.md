# SYNORA — DOCUMENTATION COMPLÈTE DE RECONSTRUCTION

> Ce document est conçu pour être utilisé directement comme **prompt de reconstruction**.
> Il décrit l’application Synora telle qu’elle doit être recréée depuis zéro, sans dépendre du code existant.

## 1. Mission

Construire une application Windows locale nommée **Synora**.

Synora importe un catalogue produit au format Excel (`.xlsx` ou `.xlsm`), détecte les colonnes utiles, enrichit chaque produit avec des informations et des images trouvées sur le web, puis produit un nouveau classeur Excel enrichi.

Contraintes fondamentales :

- Application desktop locale pour Windows.
- Interface utilisateur moderne, basée sur Qt WebEngine.
- Python 3.11 ou supérieur.
- Aucun compte, aucune clé API et aucun serveur backend requis.
- Le fichier Excel original ne doit jamais être écrasé.
- Chaque exécution doit partir du fichier source original.
- Les résultats non sauvegardés restent temporaires.
- Le traitement doit être parallélisé.
- Les recherches réseau doivent être résilientes aux blocages anti-bot.
- La qualité doit être honnête : une image générique ou une correspondance incertaine ne doit jamais être présentée comme une correspondance exacte.
- La distribution finale doit être portable avec PyInstaller `--onedir`.

---

## 2. Résultat attendu

À la fin de la reconstruction, l’application doit :

1. Ouvrir une fenêtre desktop Synora.
2. Permettre d’importer un fichier Excel par sélecteur ou glisser-déposer.
3. Inspecter les feuilles et détecter les colonnes.
4. Autoriser l’exécution uniquement si une colonne `Designation` ou `Product URL` est reconnue.
5. Exécuter le traitement en arrière-plan sans bloquer l’interface.
6. Afficher progression, produit courant, compteurs, durée estimée et arrêt demandé.
7. Produire un fichier Excel temporaire enrichi.
8. Afficher une vue de prévisualisation des résultats.
9. Permettre d’enregistrer le résultat sous un nouveau nom/emplacement.
10. Conserver les données d’exécution dans un emplacement writable.
11. Générer une distribution Windows portable complète.

---

## 3. Architecture globale

### 3.1. Couche application

```text
main.py
  └── QApplication
       └── SynoraMainWindow
            ├── QWebEngineView
            ├── QWebChannel
            └── SynoraBridge
                 └── SynoraEngine
                      └── extracteur_produits
```

### 3.2. Séparation des responsabilités

- `main.py` : démarrage Qt, variables d’environnement WebEngine, nom de l’application.
- `config.py` : racines applicatives, répertoire runtime, ressources, création des dossiers.
- `ui/main_window.py` : fenêtre principale, WebEngine, drag/drop, pont web, fermeture.
- `ui/bridge.py` : traduction des actions JavaScript en méthodes Python et gestion des threads.
- `core/engine.py` : adaptateur Qt pour le moteur de traitement.
- `core/excel_manager.py` : inspection Excel et détection des colonnes.
- `core/cache_manager.py` : activation, désactivation et suppression du cache.
- `core/image_manager.py` : façade de téléchargement et création d’archive.
- `core/preview_manager.py` : construction du payload de prévisualisation.
- `core/extracteur_produits.py` : moteur complet de recherche, extraction, scoring, Excel et CLI.
- `frontend_gnome/index.html` : structure HTML de l’application.
- `frontend_gnome/css/style.css` : thème GNOME/Ubuntu violet-orange.
- `frontend_gnome/js/app.js` : état UI, événements, WebChannel et rendu.

### 3.3. Communication Qt ↔ JavaScript

- Le Python expose un objet nommé `bridge` via `QWebChannel`.
- Le JavaScript initialise `QWebChannel` avec `qt.webChannelTransport`.
- Les méthodes Python utilisent `@Slot(...)`.
- Les événements Python utilisent `Signal(...)`.
- Les callbacks JavaScript utilisent `.connect(...)`.

Le pont doit rester la seule frontière entre la page web et les services Python.

---

## 4. Arborescence cible

```text
Synora/
├── main.py
├── config.py
├── requirements.txt
├── README.md
├── build_windows.bat
├── launch_synora_gnome.bat
├── create_desktop_shortcut.ps1
├── build/
│   └── Synora.spec
├── core/
│   ├── __init__.py
│   ├── engine.py
│   ├── extracteur_produits.py
│   ├── excel_manager.py
│   ├── cache_manager.py
│   ├── image_manager.py
│   └── preview_manager.py
├── ui/
│   ├── __init__.py
│   ├── main_window.py
│   ├── bridge.py
│   └── styles.py
├── frontend_gnome/
│   ├── index.html
│   ├── css/
│   │   └── style.css
│   └── js/
│       └── app.js
├── assets/
│   ├── synora_icon.png
│   └── synora_icon.ico
├── tests/
│   └── test_synora.py
├── data/
│   ├── cache/
│   ├── temp/
│   │   └── runs/
│   └── logs/
└── exports/
```

Les dossiers `data`, `exports`, `build` et `.venv` peuvent être générés.

---

## 5. Dépendances

Créer `requirements.txt` avec les plages suivantes :

```text
PySide6>=6.7,<7
openpyxl>=3.1,<4
requests>=2.32,<3
beautifulsoup4>=4.12,<5
lxml>=5,<6
Pillow>=10,<13
curl_cffi>=0.7,<1
ddgs>=9,<10
pyinstaller>=6.10,<7
```

Python minimum : 3.11.

### Dépendances optionnelles du moteur

Le moteur doit pouvoir démarrer si ces modules ne sont pas présents :

- `curl_cffi` : fallback vers `requests`.
- `Pillow` : téléchargement possible mais sans validation de dimensions.
- `ddgs` : fallback vers Bing HTML et DuckDuckGo HTML.

---

## 6. Chemins, configuration et runtime

### 6.1. Racine applicative

`APP_ROOT` :

- En développement : répertoire contenant `config.py`.
- En exécution PyInstaller : répertoire contenant `Synora.exe`.

### 6.2. Racine runtime

`RUNTIME_ROOT` :

1. Si `SYNORA_DATA_DIR` est défini : ce chemin résolu.
2. Si l’application est gelée (`sys.frozen`) et `LOCALAPPDATA` existe :
   `%LOCALAPPDATA%\Synora`.
3. Sinon : `APP_ROOT`.

Chemins dérivés :

```text
DATA_DIR     = RUNTIME_ROOT/data
CACHE_DIR    = DATA_DIR/cache
TEMP_DIR     = DATA_DIR/temp
LOG_DIR      = DATA_DIR/logs
EXPORTS_DIR  = RUNTIME_ROOT/exports
```

Créer tous ces répertoires au démarrage.

### 6.3. Ressources PyInstaller

`resource_path(relative)` :

- Si `sys._MEIPASS` existe : `_MEIPASS/relative`.
- Sinon : `APP_ROOT/relative`.

Répertoires ressources :

```text
GNOME_FRONTEND_DIR = resource_path("frontend_gnome")
ASSETS_DIR         = resource_path("assets")
```

### 6.4. Variables Qt WebEngine

Avant toute importation Qt, définir :

```text
QTWEBENGINE_CHROMIUM_FLAGS=--disable-gpu --disable-gpu-compositing
QTWEBENGINE_DISABLE_SANDBOX=1
QT_OPENGL=software
```

Ces variables rendent l’application plus fiable sur les machines Windows sans accélération GPU.

---

## 7. Point d’entrée

`main.py` doit :

1. Configurer les variables d’environnement Qt.
2. Importer `QApplication`.
3. Créer `QApplication(sys.argv)`.
4. Définir le nom d’application `Synora`.
5. Définir le nom d’organisation `Synora`.
6. Créer `SynoraMainWindow(APP_ROOT)`.
7. Afficher la fenêtre.
8. Exécuter la boucle Qt.
9. Retourner le code de sortie.

---

## 8. Fenêtre principale

`SynoraMainWindow` doit être une `QMainWindow`.

### 8.1. Apparence

- Titre : `Synora`.
- Taille minimale : 680 × 760.
- Taille initiale : 680 × 920.
- Icône : `assets/synora_icon.png`.
- Feuille de style globale Qt sombre.
- Page centrale : `QWebEngineView`.
- Menu contextuel WebEngine désactivé.

### 8.2. Page WebEngine

- Charger `frontend_gnome/index.html` depuis `GNOME_FRONTEND_DIR`.
- Créer une `QWebEnginePage`.
- Créer un `QWebChannel`.
- Enregistrer l’objet Python `bridge` sous le nom `bridge`.
- Attacher le canal à la page.
- Après `loadFinished(ok=True)`, émettre `bridge.ready` avec un léger délai de 120 ms.

### 8.3. Glisser-déposer

Créer `DropWebView`, dérivé de `QWebEngineView`.

- `dragEnterEvent` accepte les URLs.
- `dropEvent` extrait la première URL locale.
- Émettre `fileDropped(local_path)`.
- Le signal doit appeler `SynoraBridge.importFile`.

### 8.4. Fermeture

Lors de la fermeture :

1. Demander l’arrêt du moteur.
2. Attendre la fin du worker.
3. Nettoyer le cache.
4. Accepter la fermeture.

---

## 9. Pont Python ↔ UI

`SynoraBridge` doit dériver de `QObject`.

### 9.1. Signaux

```text
ready
imported(dict)
progress(dict)
completed(dict)
error(str)
stopping
saved(str)
previewReady(dict)
```

### 9.2. État interne

```text
engine
current_source
current_output
current_images
_current_sheet
_last_summary
_duration_seconds
_inspection
_thread
_worker
```

### 9.3. Méthodes exposées

#### `chooseFile()`

Ouvrir `QFileDialog.getOpenFileName` :

- Titre : `Import an Excel file`.
- Filtre : `Excel files (*.xlsx *.xlsm)`.
- Si un chemin est choisi : appeler `importFile`.

#### `importFile(path)`

1. Résoudre le chemin.
2. Appeler `engine.inspect`.
3. Stocker `current_source`.
4. Stocker l’inspection.
5. Émettre `imported`.
6. En cas d’erreur : émettre `error("Type: message")`.

#### `run(options)`

1. Vérifier qu’un fichier valide est importé.
2. Vérifier qu’aucun thread n’est actif.
3. Réinitialiser l’arrêt.
4. Choisir la feuille depuis `options.sheet` ou l’inspection.
5. Créer un `QThread`.
6. Créer un `EngineWorker`.
7. Déplacer le worker dans le thread.
8. Relier progression, fin et erreur.
9. Démarrer le thread.

#### `stop()`

- Si un traitement est actif : demander l’arrêt au moteur.
- Émettre `stopping`.

#### `reset()`

- Interdire la réinitialisation pendant un traitement.
- Nettoyer les résultats temporaires.
- Effacer les chemins courants.
- Effacer l’inspection.
- Nettoyer le cache.

#### `saveOutput()`

1. Vérifier que `current_output` existe.
2. Ouvrir `QFileDialog.getSaveFileName`.
3. Forcer l’extension `.xlsx`.
4. Interdire l’écriture sur le fichier source.
5. Créer le dossier destination.
6. Copier le fichier avec métadonnées (`shutil.copy2`).
7. Nettoyer les artefacts temporaires non sauvegardés.
8. Mettre `current_output` sur la destination.
9. Émettre `saved(destination)`.

#### `openOutput()`, `openImages()`, `openExports()`

- Utiliser `QDesktopServices.openUrl(QUrl.fromLocalFile(...))`.
- `openExports` ouvre `current_output.parent` si disponible, sinon `EXPORTS_DIR`.
- Toute erreur doit être rapportée via `error`.

#### `loadPreview()`

Construire une prévisualisation avec `build_preview` :

- fichier résultat,
- fichier source,
- dossier images,
- feuille courante,
- résumé,
- durée.

Émettre `previewReady`.

### 9.4. Worker

`EngineWorker(QObject)` doit :

- Recevoir `SynoraEngine`, source, feuille et options.
- Mesurer la durée avec `time.perf_counter`.
- Appeler `engine.process`.
- Ajouter `duration_seconds`.
- Émettre `finished(dict)`.
- En cas d’erreur : émettre `error("Type: message")`.

### 9.5. Fin de thread

- Quitter le thread.
- Attendre au maximum 15 secondes.
- Supprimer plus tard le thread et le worker.
- Remettre les références à `None`.

### 9.6. Nettoyage

Un chemin est considéré temporaire uniquement s’il appartient à :

- `TEMP_DIR`, ou
- `EXPORTS_DIR`.

Ne supprimer aucun chemin extérieur à ces racines.

Pour un reset ou une sauvegarde :

- Supprimer les fichiers temporaires.
- Supprimer récursivement les dossiers temporaires.
- Ignorer les erreurs de nettoyage sans masquer les erreurs principales.

---

## 10. Adaptateur moteur

`SynoraEngine` doit être la façade Python utilisée par le pont.

### 10.1. Initialisation

- Logger `synora` niveau `INFO`.
- Ajouter un `FileHandler` vers `LOG_DIR/synora.log`.
- Format : `%(asctime)s %(levelname)s %(message)s`.
- Nettoyer le cache au démarrage.

### 10.2. `inspect(path)`

Appeler `inspect_workbook`.

### 10.3. Arrêt

- `request_stop()` appelle `engine.demander_arret()`.
- `reset_stop()` remet `engine.CONFIG.stop_requested=False`.

### 10.4. `process(...)`

Entrées :

```text
source
sheet
options
progress_callback
```

Étapes :

1. Résoudre le fichier source.
2. Créer `TEMP_DIR/runs`.
3. Définir :
   - sortie : `<stem>_synora.xlsx`
   - images : `<stem>_synora_images`
4. Supprimer l’ancien résultat temporaire.
5. Supprimer récursivement l’ancien dossier images.
6. Recréer le dossier images.
7. Configurer le cache.
8. Appliquer toutes les options au `CONFIG` global.
9. Appeler `traiter_excel(source, temp_output, sheet, source_path=source)`.
10. Retourner :

```python
{
    "result": summary,
    "output": str(temp_output),
    "images": str(temp_images_dir),
    "input": str(source),
    "saved": False,
}
```

### 10.5. Options

Valeurs par défaut de l’UI :

```python
{
    "sheet": selected_sheet,
    "characteristics": True,
    "images": True,
    "download_images": False,
    "download_all_images": False,
    "threads": 7,
    "cache": True,
    "force": False,
}
```

Mapping vers le moteur :

```text
cache               -> use_cache
threads             -> max(1, int)
verify_images       -> max(0, int), défaut 2
max_images          -> max(1, int), défaut 5
max_pages           -> max(1, int), défaut 2
download_images     -> telecharger
download_all_images -> toutes_images
force               -> force
limit               -> max(0, int), défaut 0
timeout             -> max(5, int), défaut 12
pause               -> max(0.0, float), défaut 0
characteristics     -> search_characteristics
images              -> search_images
```

Forcer :

```text
verbose=False
rapide=False
sauvegarde_secondes=10
```

---

## 11. Inspection Excel

`inspect_workbook(path)` doit :

1. Vérifier l’extension `.xlsx` ou `.xlsm`.
2. Vérifier que le fichier existe.
3. Charger le classeur en lecture seule.
4. Lister toutes les feuilles.
5. Refuser un classeur sans feuille.
6. Pour chaque feuille :
   - lire les 10 premières lignes,
   - détecter la ligne d’en-tête,
   - détecter les colonnes,
   - compter les lignes de données,
   - compter les lignes peuplées dans l’aperçu,
   - retourner les informations.
7. Sélectionner la première feuille par défaut.
8. Considérer la feuille valide si elle contient `designation` ou `url`.

Payload de retour :

```python
{
    "path": absolute_path,
    "name": filename,
    "sheets": [
        {
            "name": sheet_name,
            "row_count": count,
            "recognized": {"role": "header"},
            "header_row": 1-based_header_row,
            "preview_rows": populated_preview_rows,
        }
    ],
    "sheet": selected_sheet,
    "row_count": selected_row_count,
    "recognized": selected_recognized,
    "valid": True_or_False,
    "message": "",
}
```

Si aucune colonne utile n’est trouvée :

```text
No Designation or Product URL column detected.
```

---

## 12. Détection des colonnes

Créer `detecter_colonnes(entetes)` avec les rôles :

- `ref`
- `designation`
- `marque`
- `modele`
- `url`

### Alias de référence

```text
reference, ref, reference produit, code, code produit, sku, ean,
code article, article, no article, id
```

### Alias de désignation

```text
designation, description, produit, libelle, nom, nom produit,
titre, intitule, designation produit, libelle produit,
product, name, title
```

### Alias de marque

```text
marque, brand, fabricant, marque fabricant, manufacturer,
marque produit
```

### Alias de modèle

```text
modele, model, modele produit, reference modele, ref modele,
model number, numero de modele
```

### Alias d’URL

```text
url produit, url, lien, lien produit, page, page produit,
url page, lien fiche, fiche produit, product url, link,
url source, source
```

Normaliser les en-têtes :

- minuscules,
- suppression des accents,
- suppression des espaces et ponctuation,
- forme compacte.

Exclusions importantes :

- `ref` ne doit pas reconnaître `titre`, `description trouvee`, `statut`, `image`.
- `designation` ne doit pas reconnaître `categorie`, `sous categorie`, `statut`, `image`.
- `modele` ne doit pas reconnaître `marque`, `brand`, `fabricant`.
- `url` ne doit pas reconnaître `source image`, `fichier image`, `statut`.

La ligne d’en-tête est celle parmi les 10 premières lignes ayant le meilleur nombre de rôles détectés. Si le meilleur score est inférieur à 2, utiliser la première ligne.

---

## 13. Structure Excel de sortie

Pour chaque produit, ajouter les colonnes suivantes :

| Clé interne | En-tête |
|---|---|
| `titre` | Titre |
| `marque_trouvee` | Marque trouvée |
| `url_finale` | URL finale |
| `image_principale` | Image principale |
| `images` | Images (toutes) |
| `nb_images` | Nb images |
| `prix` | Prix |
| `devise` | Devise |
| `dispo` | Disponibilité |
| `sku` | Réf. trouvée |
| `gtin` | EAN / GTIN |
| `description` | Description |
| `specs` | Caractéristiques |
| `site_marque` | Site marque |
| `type_image` | Type d'image |
| `requete_image` | Requête image |
| `origine` | Origine |
| `fichier_image` | Fichier image |
| `confiance` | Confiance |
| `statut` | Statut |

Règles :

- Réutiliser une colonne existante par nom normalisé.
- Sinon ajouter la colonne à la fin.
- Conserver toutes les colonnes d’entrée.
- Écrire les valeurs vides comme `None`.
- Convertir le prix en nombre flottant lors de l’écriture Excel.
- Une ligne est déjà faite si `Statut` est non vide, sauf avec `force=True`.

Colonnes supprimées avant export final :

```text
Titre
Marque trouvée
Images (toutes)
Nb images
Prix
Devise
Disponibilité
Réf. trouvée
EAN / GTIN
Site marque
Type d'image
Requête image
Origine
Fichier image
```

Le fichier temporaire conserve ces colonnes pendant le traitement, puis les supprime avant le résultat final.

---

## 14. Traitement Excel

### 14.1. Chargement

`TableauExcel` doit :

1. Résoudre le chemin source.
2. Copier le source vers la sortie si les chemins diffèrent.
3. Charger le classeur avec `openpyxl`.
4. Sélectionner la feuille demandée ou la première.
5. Détecter la ligne d’en-tête.
6. Détecter les indices de colonnes.
7. Conserver les indices du fichier source si `source_path` est fourni.

`source_path` est essentiel pour garantir que chaque exécution parte des colonnes originales.

### 14.2. Lignes à traiter

Une ligne est traitée si elle contient au moins :

- désignation,
- URL,
- référence,
- ou modèle.

Une ligne vide est ignorée.

Une ligne dont `Statut` est déjà rempli est ignorée, sauf `force`.

`limit` limite le nombre de lignes réellement à traiter.

### 14.3. Mémoïsation des doublons

Regrouper les lignes strictement identiques selon :

```text
ref + designation + marque + modele + url
```

Une seule recherche est exécutée par groupe.

Le résultat est copié sur toutes les lignes du groupe.

### 14.4. Concurrence

- Utiliser `ThreadPoolExecutor(max_workers=CONFIG.threads)`.
- Publier `progress("start", total, processed=0)`.
- Chaque groupe est soumis dans le pool.
- Lire les résultats avec `as_completed`.
- Écrire les résultats sur les lignes correspondantes.
- Émettre un événement `progress` après chaque groupe.
- Sauvegarder toutes les 15 lignes ou toutes les `sauvegarde_secondes`.
- Respecter `CONFIG.pause`.

### 14.5. Résumé

Résumé final :

```python
{
    "ok": successful_rows,
    "ko": error_rows,
    "images": image_count,
    "lignes": processed_rows,
    "resume": {
        "complet": ...,
        "infos_images": ...,
        "image_seule": ...,
        "generique": ...,
        "autre": ...,
        "echec": ...,
    },
    "stopped": bool,
    "retry_attempts": attempts,
    "retry_remaining": remaining,
}
```

### 14.6. Retraitement de confiance zéro

Après le premier passage, retrouver les lignes dont `Confiance` vaut exactement 0.

- Maximum 3 tentatives.
- Exécuter les tentatives en parallèle.
- Émettre `progress("retry", ...)`.
- Réécrire les résultats.
- Arrêter si `stop_requested`.
- Retourner `attempts` et `remaining`.

---

## 15. Moteur de recherche

### 15.1. Configuration globale

`Config` doit contenir :

```text
threads=6
verif_images=3
max_images=15
max_pages=3
telecharger=False
toutes_images=False
dossier_images=images
dossier_travail=.
force=False
limite=0
timeout=12
pause=0
verbose=True
use_cache=True
rapide=False
sauvegarde_secondes=20
search_characteristics=True
search_images=True
progress_callback=None
stop_requested=False
```

### 15.2. Pools

Créer des pools séparés :

- `_SEARCH_POOL` : 32 workers pour recherches Bing/DDG/ddgs.
- `_FETCH_POOL` : 24 workers pour ouverture des pages.
- `_IMG_POOL` : 24 workers pour images.
- `_TEXT_POOL` : 12 workers pour texte.
- `_DDGS_POOL` : 8 workers pour ddgs.

Cette séparation évite qu’une recherche lente bloque les lignes Excel.

### 15.3. Cache

Cache JSON : `<dossier_travail>/cache/cache.json`.

Règles :

- Cache mémoire global.
- Chargement paresseux.
- Protection par lock.
- Sauvegarde toutes les 30 écritures.
- `use_cache=False` désactive lecture et écriture.
- `clear_cache` supprime le fichier et remet le moteur en état désactivé.

### 15.4. Sessions HTTP

Créer une session `requests` thread-local :

- headers navigateur,
- pool de 32 connexions,
- retries = 0.

Créer des sessions `curl_cffi` thread-local par profil :

```text
chrome
firefox135
safari15_5
safari17_2_ios
```

Ne pas remplacer le `User-Agent` lors du changement de profil.

### 15.5. Téléchargement de page

`recuperer(url)` doit :

1. Retourner un résultat mémoire déjà connu.
2. Essayer `curl_cffi` avec les profils dans l’ordre.
3. Accepter les codes 200–399.
4. Refuser les contenus non HTML/XML.
5. Exiger au moins 400 caractères.
6. Sur 401/403/429/503, essayer le profil suivant.
7. Revenir à `requests`.
8. Sur erreur de certificat, retenter une fois avec `verify=False`.
9. Mettre en cache les pages HTML.
10. Limiter le cache mémoire à 400 entrées.

### 15.6. Santé des moteurs

Suivre pour chaque moteur :

```text
ok
ko
echecs
blocage
```

- Deux échecs consécutifs déclenchent une pause.
- Une erreur 403/429/503 est bloquante.
- Pause initiale : 45 secondes.
- Doublement jusqu’à 300 secondes.
- Une réussite remet les échecs à zéro.

Moteurs :

```text
bing
ddg
ddgs
bing_img
```

---

## 16. Recherche texte

Moteurs disponibles :

1. `ddgs` si le module est installé.
2. Bing HTML.
3. DuckDuckGo HTML.

Règles :

- Déduplication des résultats par URL.
- Réutilisation du cache.
- Ne conserver qu’au moins 3 résultats avant d’ajouter les moteurs suivants.
- Normaliser `title`, `href`, `body`.
- Nettoyer les liens Bing encapsulés `bing.com/ck/a`.
- Décoder les liens DuckDuckGo `uddg`.

### 16.1. Filtrage des résultats

Écarter :

- réseaux sociaux,
- YouTube,
- Wikipédia,
- blogs, forums,
- actualités,
- comparateurs / pages de recherche,
- listings,
- pages de connexion,
- panier,
- pages catalogue.

Favoriser les domaines connus :

```text
fnac.com, darty.com, boulanger.com, cdiscount.com, amazon.fr,
carrefour.fr, auchan.fr, leroymerlin.fr, castorama.fr,
materiel.net, topachat.com, ldlc.com, rueducommerce.fr,
sony.fr, samsung.com, apple.com, jbl.com, bose.fr, dyson.fr,
philips.fr, lg.com, gopro.com, braun.fr, anker.com,
logitech.com, xiaomi.com, bosch-home.fr, ...
```

Le moteur doit donner une pénalité aux pages génériques, éditoriales, notices, défis anti-bot et pages de listing.

---

## 17. Recherche d’images

### 17.1. Bing Images

Construire une URL Bing Images avec la requête.

Parser les éléments `a.iusc` :

- `murl` : URL image.
- `t` : titre.
- `purl` : page source.
- `w`, `h` : dimensions.

### 17.2. ddgs Images

Si Bing donne moins de deux résultats pertinents, utiliser `DDGS().images`.

### 17.3. Requêtes visuelles

`requetes_image(ref, designation, marque)` doit produire au maximum deux requêtes.

Priorités :

1. Désignation + référence discriminante.
2. Désignation + marque.
3. Désignation simplifiée.
4. Catégorie française.
5. Catégorie anglaise.
6. Désignation + référence.

### 17.4. Recherche visuelle

`recherche_visuelle` doit retourner :

- pages candidates,
- images candidates.

Bing Images fournit à la fois les images et les pages d’origine.

Les pages sont filtrées :

- URL de recherche exclue,
- titre générique exclu,
- titre doit contenir des mots du produit,
- référence doit être présente si elle est discriminante,
- au moins deux mots forts doivent correspondre.

### 17.5. Images de secours

Lorsque aucune fiche exploitable ne contient d’image, chercher des images de secours.

Niveaux de requêtes :

1. désignation + marque + référence,
2. désignation,
3. catégorie française,
4. catégorie anglaise,
5. désignation simplifiée.

Limiter à quatre niveaux et à deux requêtes utiles.

Classer les images :

- proche,
- générique.

Une image générique ne doit pas compléter une série si une image proche existe.

---

## 18. Extraction de page

`extraire_page(url, ref, designation, marque)` doit :

1. Télécharger la page.
2. Parser avec BeautifulSoup/lxml.
3. Extraire JSON-LD.
4. Extraire OpenGraph.
5. Extraire le titre.
6. Extraire marque, prix, devise, disponibilité, description.
7. Extraire SKU, GTIN, caractéristiques.
8. Extraire les images.
9. Retourner une structure normalisée.

### 18.1. JSON-LD

Rechercher tous les scripts `application/ld+json`.

Détecter récursivement les objets avec `@type` contenant `Product`.

Extraire :

- `name`
- `brand`
- `description`
- `image`
- `sku`
- `mpn`
- `productID`
- `gtin13`, `gtin12`, `gtin8`, `gtin`, `ean`
- `url`
- `offers.price`
- `offers.lowPrice`
- `offers.priceCurrency`
- `offers.availability`
- `additionalProperty`
- `hasVariant`

### 18.2. OpenGraph

Extraire :

- `og:title`
- `twitter:title`
- `og:description`
- `twitter:description`
- `description`
- `og:image`
- `twitter:image`
- `image_src`
- prix,
- devise,
- disponibilité,
- marque,
- URL canonique.

### 18.3. DOM

Extraire :

- `<h1>`
- `<title>`
- `<img>` et attributs de lazy loading,
- `srcset`,
- `<source>`,
- liens vers images,
- caractéristiques sous forme clé-valeur,
- prix,
- devise.

### 18.4. Structure de page

```python
{
    "titre": "",
    "marque": "",
    "description": "",
    "prix": None,
    "devise": "",
    "dispo": "",
    "sku": "",
    "gtin": "",
    "specs": [],
    "images": [],
    "url_finale": "",
    "url_canonique": "",
    "page_listing": False,
    "erreur": "",
}
```

---

## 19. Sélection et validation des images

### 19.1. Candidats

Collecter les images depuis :

- JSON-LD,
- OpenGraph,
- DOM,
- lazy loading,
- `srcset`,
- scripts JavaScript.

Normaliser les URL relatives avec `urljoin`.

### 19.2. Écarter

Écarter les images contenant ou représentant :

- logo,
- favicon,
- icône,
- sprite,
- placeholder,
- bannière,
- publicité,
- avatar,
- pixel,
- spinner,
- emoji,
- drapeau,
- paiement,
- rating,
- étoiles,
- menu,
- header/footer,
- réseaux sociaux,
- images de produits associés,
- fichiers SVG/GIF,
- miniatures trop petites.

### 19.3. Déduplication

Créer une clé d’image qui fusionne les variantes de taille :

- Amazon `_AC_SX679_`,
- Shopify `_1024x1024`,
- WooCommerce `-300x300`,
- PrestaShop `-large_default`,
- scripts `image.php?id=`.

Conserver la variante la plus grande.

### 19.4. Score

Attribuer un score selon :

- source JSON-LD,
- OpenGraph,
- galerie,
- image principale,
- dimensions,
- domaine connu,
- mots de la désignation,
- code modèle,
- référence,
- texte ALT,
- présence dans une zone de produit,
- absence de mots pertinents,
- bannière ou publicité,
- produits associés.

### 19.5. Probe

Tester les meilleures images en parallèle.

Une image est valide si :

- elle répond,
- elle est réellement une image,
- elle est assez grande,
- elle n’est pas une vignette.

---

## 20. Correspondance produit

Le moteur doit calculer un type de correspondance :

```text
exacte
proche
générique
à vérifier
```

### 20.1. Exacte

Une correspondance est exacte si :

- le code modèle est présent,
- ou la référence discriminante est présente,
- ou au moins deux mots forts correspondent,
- ou un jeton modèle fort correspond.

### 20.2. Proche

Une correspondance est proche si :

- un mot fort est présent,
- ou une fiche de marque contient un mot pertinent,
- ou une image de secours est pertinente mais non exacte.

### 20.3. À vérifier

Une correspondance doit être « à vérifier » si :

- un autre code modèle est détecté,
- les dimensions annoncées contredisent la désignation,
- le titre est éditorial,
- la page est hors sujet,
- les preuves sont insuffisantes.

### 20.4. Générique

Une image générique est une image de la bonne catégorie mais sans preuve du produit exact.

Elle doit être marquée explicitement comme générique.

---

## 21. Traitement d’un produit

`traiter_produit(ref, designation, marque, url, ligne=0, modele="")` doit suivre ce flux.

### 21.1. Normalisation

- Nettoyer les espaces.
- Séparer marque et modèle si la marque contient `Marque (Modèle)`.
- Ajouter le modèle à la désignation si nécessaire.
- Ajouter `https://` à une URL sans protocole.
- Garder uniquement la première URL si un texte contient plusieurs valeurs.

### 21.2. Modes désactivés

Si `search_characteristics=False` et `search_images=False` :

- retourner une ligne vide,
- `statut="⚠️ ignored — search disabled"`,
- `confiance=0`.

### 21.3. URL fournie

Si une URL est fournie :

1. Ouvrir immédiatement la page.
2. Ne pas lancer une recherche avant d’avoir évalué cette page.
3. Si elle est exploitable : l’utiliser.
4. Sinon : conserver une page de secours.
5. Chercher une meilleure page si nécessaire.

### 21.4. Recherche visuelle

Si `search_images=True` :

1. Lancer `recherche_visuelle`.
2. Construire la liste des pages.
3. Limiter à `max_pages`.
4. Ouvrir les pages en parallèle.
5. Garder la meilleure page.
6. Lancer une image de secours en parallèle si nécessaire.

### 21.5. Recherche texte

Si `search_characteristics=True`, que la page n’est pas trouvée et que `rapide=False` :

1. Lancer `trouver_urls`.
2. Ouvrir les pages en parallèle.
3. Garder la meilleure page.

### 21.6. Dernier recours

Si aucune page n’est trouvée :

- Utiliser les extraits de recherche comme fiche minimale.
- Sinon ouvrir une page supplémentaire issue des résultats.
- Sinon retourner une ligne sans information.

### 21.7. Images

Si aucune image n’est trouvée :

1. Utiliser les images visuelles déjà obtenues.
2. Attendre l’image de secours lancée en parallèle.
3. Compléter avec `images_de_secours`.
4. Dédupliquer.
5. Limiter à :
   - 3 images si un code modèle est connu,
   - 1 image sinon.

### 21.8. Résultat

Remplir :

```text
titre
marque_trouvee
url_finale
image_principale
images
nb_images
prix
devise
dispo
sku
gtin
description
specs
site_marque
type_image
requete_image
origine
fichier_image
confiance
statut
```

### 21.9. Téléchargement d’image

Seulement si :

- `search_images=True`,
- `telecharger=True`,
- une image existe.

Pour une seule image :

- Télécharger dans `dossier_images`.
- Nom basé sur la référence.

Pour toutes les images :

- Télécharger dans un sous-dossier produit.
- Nommer les fichiers avec référence et ligne.

### 21.10. Statut

Statuts possibles :

```text
✅ complete
✅ information + images
⚠️ image only (product page not found)
⚠️ information without image
⚠️ generic image (product not found)
⚠️ ... · similar image
⚠️ ... · match needs verification
⚠️ listing page — ...
❌ nothing found — ...
❌ erreur : ...
⚠️ ignored — search disabled
```

---

## 22. Score de confiance

Calculer un score de 0 à 100.

Points :

```text
Titre                     +15
Image principale          +20
Prix                      +10
Description                +5
Caractéristiques           +5
GTIN                      +10
Correspondance exacte     +25
Correspondance proche     +12
Correspondance générique   +2
Type fiche                +15
Type proche                +3
Domaine connu              +5
Page listing              -15
```

Plafonner entre 0 et 100.

Une ligne à confiance 0 doit être retentée jusqu’à 3 fois.

---

## 23. Prévisualisation

`build_preview(...)` doit lire le fichier résultat avec `openpyxl`.

### 23.1. Entrées

```text
output_path
source_path
images_dir
sheet_name
summary
duration_seconds
```

### 23.2. Colonnes prioritaires

Ordre des colonnes de prévisualisation :

```text
Reference
Designation
Titre
Statut
Confiance
Type d'image
Nb images
URL finale
```

Puis toutes les autres colonnes dans leur ordre d’origine.

### 23.3. Lignes

- Lire au maximum 20 lignes.
- Sérialiser les valeurs :
  - `None` -> chaîne vide,
  - date/heure -> ISO,
  - nombres/booléens -> valeur native,
  - autres -> chaîne.

### 23.4. Images locales

Associer les images locales aux produits par référence.

- Rechercher récursivement les extensions :
  `jpg`, `jpeg`, `png`, `webp`, `gif`, `bmp`, `avif`.
- Normaliser la référence.
- Comparer le nom du fichier ou du dossier parent.
- Convertir l’image en data URL base64.
- Redimensionner à 640 × 640.
- Conserver le format et le MIME.

### 23.5. Payload

```python
{
    "overview": {
        "original_filename": "",
        "result_filename": "",
        "processed": 0,
        "successful": 0,
        "unsuccessful": 0,
        "with_images": 0,
        "duration_seconds": None,
    },
    "excel": {
        "sheet": "",
        "rows_count": 0,
        "columns": 0,
        "headers": [],
        "rows": [],
        "image_data_urls": [],
    },
    "warnings": [],
}
```

---

## 24. Interface HTML

### 24.1. Structure

La page doit contenir :

- un header avec logo et statut,
- une navigation Application / Résultats / Guide,
- une vue Application,
- une vue Prévisualisation,
- une vue Guide,
- une signature développeur,
- une notification de sauvegarde.

### 24.2. Vue Application

Éléments :

- accueil `Enrich your products`,
- carte d’import,
- zone de dépôt,
- bouton `Choose a file`,
- informations du fichier,
- chips des colonnes reconnues,
- bouton `Run`,
- bouton `Download`,
- carte de progression,
- carte de résumé.

### 24.3. Vue Prévisualisation

Afficher :

- nom du fichier original,
- nom du résultat,
- nombre traité,
- nombre réussi,
- nombre non réussi,
- nombre avec image,
- durée.

Actions :

- Export Excel,
- Ouvrir le dossier d’export,
- Retour.

### 24.4. Vue Guide

Six étapes :

1. Préparer le fichier Excel.
2. Importer le fichier.
3. Configurer le traitement.
4. Exécuter Synora.
5. Comprendre les résultats.
6. Exporter les résultats.

### 24.5. Langue

La page actuelle est en anglais.

Les textes, statuts et boutons doivent rester explicites.

---

## 25. Comportement JavaScript

### 25.1. État

Variables principales :

```text
bridge
imported
startedAt
timer
saveNotificationTimer
runStatus
isRunFinished
previewAvailable
```

États de run :

```text
idle
processing
finished
stopped
error
```

### 25.2. Initialisation

- Initialiser `QWebChannel`.
- Connecter les signaux du bridge.
- Mettre `window.synoraBridge`.
- Mettre `window.synoraReady=true`.
- Afficher la vue Application.
- Désactiver le téléchargement.

### 25.3. Import

Lors de `imported` :

- afficher les informations du fichier,
- afficher les colonnes reconnues,
- activer Run si `valid=True`,
- afficher le message d’erreur sinon.

### 25.4. Run

Créer les options suivantes :

```javascript
{
  sheet: selectedSheet,
  characteristics: true,
  images: true,
  download_images: false,
  download_all_images: false,
  threads: 7,
  cache: true,
  force: false
}
```

Appeler `bridge.run(options)`.

### 25.5. Progression

Calculer :

- pourcentage = processed / total,
- temps écoulé,
- temps restant estimé,
- compteurs succès/erreurs/ignorés.

### 25.6. Fin

Lors de `completed` :

- arrêter le timer,
- afficher le résumé,
- activer ou désactiver Download,
- demander `bridge.loadPreview`.

Lors de `previewReady` :

- remplir les statistiques,
- activer la navigation Résultats,
- basculer vers la vue Prévisualisation.

### 25.7. Erreur

Lors de `error` :

- arrêter le timer,
- masquer la progression,
- afficher l’erreur,
- réactiver Run,
- mettre le run en état erreur.

### 25.8. Sauvegarde

Lors de `saved` :

- afficher une notification pendant 5 secondes,
- afficher le nom du fichier.

---

## 26. Design CSS

### 26.1. Palette

```text
window      #300a24
header      #2c001e
card        #3b1632
card-hover  #4a1e3f
line        #5e2750
text        #ffffff
muted       #c0c0c0
accent      #e95420
accent-hover #f37337
success     #33d17a
danger      #e01b24
```

### 26.2. Mise en page

- Header de 64 px.
- Navigation centrale.
- Contenu principal large 620 px.
- Vue preview large 1100 px.
- Cartes arrondies.
- Ombres légères.
- Boutons orange.
- États disabled visibles.
- Responsive sous 850 px.
- Signature développeur fixée en bas.

### 26.3. Accessibilité

- `aria-current`,
- `aria-controls`,
- `aria-label`,
- focus visible,
- `role=status`,
- `aria-live=polite`.

---

## 27. CLI du moteur

Le moteur doit rester utilisable indépendamment de l’UI.

Arguments :

```text
--input / --excel
--output / --sortie
--sheet / --feuille
--designation
--reference
--brand / --marque
--model / --modele
--url
--threads
--verify-images / --verif-images
--max-images
--max-pages
--limit / --limite
--download / --telecharger
--all-images / --toutes-images
--image-folder / --dossier-images
--force
--no-cache / --sans-cache
--report / --rapport
--zip
--pause
--timeout
--fast / --rapide
--save / --sauvegarde
--quiet / --silencieux
```

Comportement :

- Si une désignation, référence ou URL est donnée : traiter un seul produit.
- Sinon exiger `--input`.
- `--report` génère un rapport HTML.
- `--zip` archive les images.
- `--quiet` désactive les logs console.

---

## 28. Rapport HTML

Créer `rapport.html` contenant :

- date,
- nombre de lignes,
- tableau des produits,
- référence,
- désignation,
- titre trouvé,
- image,
- statut,
- lien vers la page.

Échapper tout contenu HTML.

---

## 29. Archive ZIP

`zipper_images(dossier, zip_path)` doit :

- Parcourir récursivement le dossier.
- Ajouter chaque fichier.
- Conserver les chemins relatifs.
- Utiliser ZIP_DEFLATED.
- Retourner le chemin.
- Retourner une chaîne vide si aucun dossier.

---

## 30. Compilation Windows

### 30.1. `build_windows.bat`

Le script doit :

1. Se placer dans le dossier du script.
2. Choisir l’interpréteur :
   - `PYTHON_EXE`,
   - environnement actif,
   - `.venv`,
   - sinon créer `.venv`.
3. Installer `requirements.txt`.
4. Supprimer les anciens dossiers build/work/dist.
5. Exécuter PyInstaller :

```text
--noconfirm
--clean
--noconsole
--onedir
--name Synora
--icon assets/synora_icon.ico
--distpath build/dist
--workpath build/work
--specpath build
--add-data frontend_gnome;frontend_gnome
--add-data assets;assets
--collect-all curl_cffi
--collect-all ddgs
--hidden-import openpyxl
main.py
```

6. Supprimer les ressources Qt debug.
7. Créer le raccourci bureau.
8. Lancer l’application.

### 30.2. Distribution

Créer :

```text
build/dist/Synora/Synora.exe
build/dist/Synora/_internal/
```

Copier tout le dossier `build/dist/Synora`, pas uniquement l’EXE.

### 30.3. `launch_synora_gnome.bat`

- Si `build/dist/Synora/Synora.exe` existe : le lancer.
- Sinon sélectionner :
  - `PYTHON_EXE`,
  - environnement actif,
  - `C:\SynoraEnv\Scripts\python.exe`,
  - `.venv`,
  - `python`.
- Exécuter `main.py`.
- Définir `QT_QPA_PLATFORM=windows`.

### 30.4. Raccourci

`create_desktop_shortcut.ps1` doit :

- récupérer le bureau Windows,
- créer `Synora.lnk`,
- définir l’EXE comme cible,
- définir le dossier de travail,
- définir l’icône,
- définir la description `Launch Synora`.

---

## 31. Tests obligatoires

Créer `tests/test_synora.py` avec `unittest`.

### Test 1 — Inspection

Créer un fichier Excel avec :

```text
Reference, Designation, Brand, Product URL
A-001, Bluetooth headset, Example, ""
A-002, Wireless mouse, Example, ""
```

Vérifier :

- `valid=True`,
- 2 lignes,
- rôles `ref`,
- rôle `designation`.

### Test 2 — Export

Créer un résultat synthétique.

Vérifier :

- les colonnes supprimées sont absentes,
- `URL finale`,
- `Image principale`,
- `Description`,
- `Caractéristiques`,
- `Confiance`,
- `Statut`,
- le fichier source reste byte-for-byte identique.

### Test 3 — Prévisualisation

Créer 25 lignes.

Vérifier :

- 20 lignes lues,
- colonnes prioritaires,
- résumé,
- durée,
- nombre avec image.

### Test 4 — Image locale

Créer une image `A-001.png`.

Vérifier que la prévisualisation produit une data URL.

### Test 5 — Certificat TLS

Simuler une première exception `CERTIFICATE_VERIFY_FAILED`.

Vérifier :

- deux appels,
- second appel avec `verify=False`.

### Test 6 — Recherche texte avec images désactivées

Simuler `search_images=False`.

Vérifier que la recherche texte est appelée.

### Test 7 — Page exacte rapide

Simuler deux pages concurrentes.

Vérifier que la page exacte est choisie tôt.

### Test 8 — Retry confiance zéro

Créer une ligne avec confiance 0.

Simuler quatre appels.

Vérifier :

- 4 appels,
- 3 retries,
- 1 restant.

### Test 9 — Retry succès

Simuler confiance 0 puis 50.

Vérifier que le retry s’arrête après succès.

### Test 10 — Mode sans réseau

Créer un moteur avec :

```text
characteristics=False
images=False
threads=1
cache=False
```

Vérifier :

- sortie distincte,
- source inchangé,
- 2 lignes traitées.

### Test 11 — Options Colab-like

Vérifier :

- `threads=7`,
- `search_images=True`,
- `telecharger=False`,
- `toutes_images=False`,
- `force=False`,
- `use_cache=True`.

### Test 12 — Arrêt

Créer 50 lignes avec pause.

Lancer le traitement dans un thread.

Demander l’arrêt.

Vérifier :

- thread terminé,
- résumé `stopped=True`.

### Test 13 — Reprise depuis source

Traiter deux fois avec `limit=1`.

Vérifier :

- une ligne à chaque fois,
- source inchangé.

### Test 14 — Nettoyage du cache

Créer `cache/cache.json`.

Appeler `clear_cache`.

Vérifier :

- fichier supprimé,
- cache désactivé.

---

## 32. Critères d’acceptation

La reconstruction est complète seulement si :

1. `python main.py` ouvre Synora.
2. Un fichier `.xlsx` est importable par clic ou drag/drop.
3. Un `.xlsm` est accepté.
4. Les colonnes sont correctement détectées.
5. Une feuille est sélectionnable.
6. Run est désactivé si le fichier est invalide.
7. Run est activé si une désignation ou URL est détectée.
8. La progression est affichée en temps réel.
9. Stop demande un arrêt gracieux.
10. Un fichier enrichi distinct est produit.
11. Le fichier source reste intact.
12. Les lignes déjà traitées ne sont pas réutilisées entre deux runs.
13. Les doublons dans une même exécution utilisent un seul résultat.
14. Les retries de confiance zéro sont exécutés.
15. Le cache est désactivable.
16. Les erreurs réseau ne font pas planter l’UI.
17. Les données runtime sont écrites dans `RUNTIME_ROOT`.
18. La prévisualisation affiche les bonnes statistiques.
19. Save utilise un emplacement choisi par l’utilisateur.
20. Les résultats temporaires sont nettoyés.
21. Tous les tests passent.
22. `build_windows.bat` produit une distribution portable.
23. `build/dist/Synora/Synora.exe` démarre.
24. Les ressources frontend et assets sont présentes dans la distribution.

---

## 33. Règles de qualité

- Aucun secret dans le code.
- Aucun serveur propriétaire.
- Aucun appel API payant.
- Aucun broad catch silencieux.
- Toute erreur visible doit être remontée à l’interface.
- Les erreurs de nettoyage doivent rester best-effort.
- Les chemins doivent être résolus avec `Path`.
- Les données réseau doivent être normalisées.
- Toute sortie doit être déterministe autant que possible.
- Les opérations longues doivent rester hors du thread UI.
- Les ressources Qt doivent être correctement fermées.
- Les dossiers temporaires doivent être nettoyés.
- Le code doit fonctionner sous Windows 64 bits.

---

## 34. Prompt final à donner à un agent de génération

Utilise le texte ci-dessus comme spécification.

Reconstruis intégralement Synora depuis zéro.

Travaille dans un nouveau projet propre.

Respecte exactement :

- l’arborescence,
- les responsabilités des modules,
- les contrats de données,
- les flux réseau,
- les règles de scoring,
- les règles de sécurité,
- l’interface Qt/WebEngine,
- les options de runtime,
- les scripts Windows,
- les tests,
- les critères d’acceptation.

Ne te contente pas d’une maquette.

Implémente toutes les couches :

1. configuration,
2. moteur réseau,
3. moteur Excel,
4. adaptateur Qt,
5. pont WebChannel,
6. interface HTML/CSS/JS,
7. prévisualisation,
8. compilation,
9. tests.

Après l’implémentation :

- lance les tests,
- corrige les erreurs,
- lance l’application,
- vérifie un fichier Excel réel,
- vérifie le mode hors réseau,
- vérifie le stop,
- vérifie la sauvegarde,
- vérifie la compilation Windows,
- rapporte les écarts éventuels.

Ne crée pas de dépendance à une clé API.

Ne modifie jamais le fichier source.

La priorité est la fiabilité, l’honnêteté des correspondances et la portabilité Windows.
