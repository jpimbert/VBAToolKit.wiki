Lorsque Les modules de VBAUnit sont mis dans un classeur .XLA dans le dossier AddIns de l'utilisateur, il faut cocher la référence VBAUnit dans les outils VBA pour pouvoir y accéder.

La fonction componentsOfCurrentProject du module Utility donne la liste des composants du projet VBAToolKit pour l'instant. Il faudra modifier cette fonction pour que le projet courant soit évalué à l'exécution.
Lorsqu'on exécute du code dans le projet VBAUnit, le projet VBA par défaut est VBAUnit.