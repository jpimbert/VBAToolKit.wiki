1. **Problème : lors de l’ouverture du fichier .xslm**
 
> Excel a rencontré des erreurs pendant l'enregistrement , mais a toutefois pu effectuer un enregistrement minimal du fichier sous c:\........\appdata\Roaming\Microsoft\excel\XL2C0a.Xlsb

**Le fichier est endommager**

Solution :
Crée une nouvelle fichier et copier toutes les fonctions et les méthodes .

***

2. ** Lors du premier lancement des tests , après la création d'un nouveau projet vba** 

> Erreur de compilation :Type défini par l'utilisateur non défini

==> Vérifier l'activation de la référence > Microsoft Visual Basic for applications Extensibility 5.3

***


# workbooks and git :


Prb 1 : we can't commit an open workbook , we must close it before commit changes .


Sol 1 :


***

## Use "dir" command 
when we assign a command line that contains a dir , the compiler takes on the last assignment consideration and not the var.
exemple :

```

 S1 = Dir(path1 , vbdirectory)
 S2 = Dir(path2 , vbdirectory)

Do While S1 <> ""
Debug.Print S1
loop

result : S2 files name
`

Normally , we will run through S1 , but, the function does the course of the last directory that use the "dir" command. 
 ```

***

problem : when we create a local repository we use shell commands . every command will create 2 processus that will be related with folders and don't allow tests to delete it , processus nammed "conhost.exe" , "cmd.exe"


solution : 
`Shell("cmd.exe /k  TASKKILL /IM cmd.exe")` 

***

problem : When Shell commands are included in VBA Unit Tests, these tests crashes with a VBA error

workaround : `Application.Wait (Now + TimeValue("0:00:01"))` after the Shell Command call.