# Formation — plateforme de cours (PWA)

GitHub Pages (racine du dépôt) : index.html, manifest.webmanifest, sw.js, icon-192.png, icon-512.png
Apps Script (2 fichiers) : Code.gs et Seed.gs, puis exécuter setup() et redéployer en « Nouvelle version ».
Dans l'espace administrateur : « Importer le cours MPE », puis « Gérer ce cours » > Documents > ajouter Formation_MPE_Journee_complete.pptx.

Cours Choléra : ajouter aussi SeedCholera.gs dans Apps Script (avec Code.gs mis à jour), redéployer en « Nouvelle version », puis dans l'espace administrateur : « Importer le cours Choléra ». Aucun document à ajouter ensuite.


## Mise à jour : cours par modules (tous les cours)
- Tout cours est organisé en **modules**. Chaque module a la même présentation : **leçons HTML** (lecture obligatoire), **autres ressources facultatives** (PowerPoint, PDF, Word, vidéo, liens), puis **quiz** de fin de module. Bouton « ➕ Ajouter un module » dans la page du cours.
- Les fichiers et liens sont toujours des ressources facultatives ; seules les leçons HTML peuvent être obligatoires. Un ancien cours « simple » est converti en modules à son ouverture par l'administrateur.
- Cours MPE : ajouter SeedMPE.gs dans Apps Script (avec Code.gs mis à jour), redéployer en « Nouvelle version », puis « Importer le cours MPE » dans l'espace administrateur (module 1 : leçon + quiz de 12 questions).
- GitHub Pages : remplacer index.html et sw.js.

## Mise à jour : fiches SIMR à retourner dans la leçon MPE
- La leçon MPE présente toujours chaque maladie en entier (définition de cas, image, prélèvement). Juste après, une **fiche illustrée à retourner** donne les **compléments du guide SIMR** (Bénin, 2019) : conduite à tenir au seuil d'alerte, si l'épidémie est confirmée, définition du guide, précisions de laboratoire, remarques.
- Fiches ajoutées : méningite du nourrisson, mpox, Ebola, Lassa, dengue, typhoïde, chikungunya, diarrhée sanglante ; et les 5 éléments de l'EPI dans « Biosécurité et transport ».
- Apps Script : remplacer **SeedMPE.gs**, redéployer en « Nouvelle version ». Si le cours MPE est déjà importé, supprimer l'ancien cours puis « Importer le cours MPE » de nouveau pour charger la nouvelle leçon.
- fiches_flip_SIMR.html reste disponible seul, comme galerie de révision.
