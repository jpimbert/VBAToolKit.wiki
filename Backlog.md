# Créer un projet
## Créer les dossiers (fait)
### Tester la non-création du projet dans un dossier non accessible en écriture (abandonné)
Trop complexe en VBA de modifier l'objet FileSystem, Il n'y a pas d'attribut en Windows permettant de protéger un dossier en écriture
### Mettre le code de réinitialisation dans TearDown
## Créer le fichier Excel
### Modifier la fonction TestXlaFileCreated de la classe vtkCreateProjectTester
Nom = TestExcelFileCreated

Supprimer les lignes contenant returnValue2
### Nommer le projet dans le fichier Excel
Faire un test
### Activer la référence à l'extension VBA
Mettre le test dans CreateProjectTester
## Importer VBAUnit
### Initialiser un tableau Excel avec la liste des modules VBAUnit (configuration de Test)
### Exporter les modules VBAUnit du projet VBAToolKit vers le dossier Source/VbaUnit du projet en cours de création
La liste doit contenir le nom de chaque module, et le chemin complet du fichier pour import/export
### Importer la configuration de Test (incluant VBAUnit) dans le projet courant (en effaçant les éventuels modules du même nom)
## Créer le repository GIT
On suppose que Git est initialisé lors de l'installation de VBAToolKit

La création du repository est 'git init' puis 'git add' du fichier XLS créé et des modules VBAUnit
### Tester la création du repository Git
### Créer les fichiers logs de Git dans un dossier Logs
### Créer un fichier .gitignore à la racine du projet qui contient Tests/ et GitLogs/
## Supprimer la constante pathTest (fait)

# Problèmes d'architecture
## Gestion des configurations (Test, Production)
## Livraison/Installation de VBAToolKit

# Ajouter un Module
## Type (Module, classe, formulaire), Nom

# Préparer une installation

# Exporter tous les modules d'une configuration
## N'exporter que les modules modifiés
Piste : Utiliser la propriété Saved de VBComponent, et identifier les modules à exporter dans la méthode WorkBook_BeforeSave du fichier Excel contenant le projet
## Git Commit

# Importer les modules d'une configuration

# Ajouter une configuration
## Le nom du projet dans Excel dépend du nom de la configuration
## Le plus simple est de créer une configuration en clonant une configuration existante

# Modifier une configuration

# Activer les références dans le fichier Delivery
Les mêmes références que dans le fichier de projet

# Supprimer un module

# Supprimer une configuration

# Préparer une installation

# Exporter tous les modules d'une configuration
## Git Commit

# Importer les modules d'une configuration

# Créer une classe Tester à partir du Template

# Gérer les tags de version dans les noms de fichiers et constantes internes

# Faire un module de mise à jour automatique ou à la demande

# Ajouter une interface permettant de sélectionner les tests unitaires à exécuter

# Ajouter des fonctions utilitaires, par exemple pour les tests