Les outils ci-dessous sont en téléchargement et d'usage libres

[CodeCleaner](http://www.appspro.com/Utilities/CodeCleaner.htm) : permet de d'importer et d'exporter le code et les formulaires Excel sous forme de fichiers pour pouvoir les gérer sous GitHub.

Installe une _DLL_ dans ProgramFiles qui est un _complément COM_ activé dans Excel et un menu **Clean Project** accessible dans le _menu Outils de l'éditeur VBA_.

Dans l'onglet Options de la boîte de dialogue, il faut choisir Export ou Import.

[CodeDocumentor](http://www.appspro.com/Utilities/Documentor.htm) : établit des statistiques sur le code

Installe un _XLA_ dans ProgramFiles qui est un _complément Excel_ activé et une fonction **DocumentProject** accessible à partir du _ruban Complément d'Excel 2007_.

La sauvegarde du classeur créé ne fonctionne pas en 2007 car la macro essaie de l'enregistrer avec une extension .xlsm alors qu'il ne contient pas de macro.

[MZ-Tools 3](http://www.mztools.com/v3/download.aspx) : Outil de navigation dans le code et de création de documentation sous format XML

Installe une entrée dans le _Menu Démarrer_ pour accéder à la documentation, et une _barre d'outils dans l'éditeur VBA_ pour accéder aux fonctions.

La **documentation XML** peut être exploitée dans un navigateur avec le fichier **sample.xsl** qui se trouve dans le dossier de l'application dans ProgramFiles. Ce fichier peut être transformé en HTML avec la commande `xsltproc -o Doc.html /Users/jpimbert/Desktop/sample.xsl /Users/jpimbert/Desktop/Test.xml`

[VBAUnit](http://www.c2.com/cgi/wiki?VbaUnit) : framework de test unitaire basé sur JUnit.

VBAUnit est fourni comme un ensemble de _modules VBA_. Il nécessite l'installation de _Microsoft Visual Basic for Applications Extensibility_ dans les références de VBA Editor.
Il est préférable de configurer la gestion des erreurs sous VBA Outils->Options->General->Arrêt dans le module de classe.

[Git](http://git-scm.com/download/win) : Le fameux gestionnaire de version

Installé avec tous les outils Unix, permet d'avoir un Git-Bash pour taper les commandes Unix et un Git-Gui pour accéder aux fonctions Git avec un GUI. La méthode préférentielle pour cloner un GitHub sur PC/Windows est le protocole HTTPS. 

[VBADiff](http://www.vbadiff.com/Default.aspx) : a concurrent for VBAToolKit, but not free.

[VBA Project Analyzer](http://www.aivosto.com/project/project.html): A very interesting software for analyze and document VBA Projects. Pro version $500 + VBA PlugIn $150