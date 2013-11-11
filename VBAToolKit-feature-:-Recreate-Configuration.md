VBAToolKit is able to recreate the Excel file corresponding to a configuration.  

#### What it does (from a user point of view)

A configuration is described by a name, a path, and a number of modules.  

When asked to recreate a configuration, VBAToolKit creates an Excel file :  

* containing all the modules described in the configuration

* whose `VBProject` object has the name of the configuration.

* whose name is the same than in the indicated path

* whose file type is consistent with the extension indicated in the path (for example, a `.xlam` configuration will be recreated as an Excel add-in)

The recreation of configurations is accessible via a form that can be viewed by clicking the according button in the VBAToolKit ToolBar ![Recreate Configuration Icon](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/RecreateConfigurationToolBarIcon.png).  
It is possible to create either a single configuration, either every configuration except the one selected. This is handy when we don't want to recreate the DEV configuration we are working on.  
![Empty Recreate Configuration User Form](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/RecreateConfigurationUserForm.png)  
It is impossible to recreate a configuration corresponding to an open Excel workbook.


#### How it does it (from a programmer point of view)

VBAToolKit gets all the information needed via the `vtkConfigurationManager` object corresponding to the given project.

The `vtkRecreateConfiguration` function creates a `Workbook` object, fills it with the relevant data (modules, project title, etc), and saves it at the indicated path, with the relevant fileformat.

The filetypes corresponding to the extensions are :

	xlsx -> xlOpenXMLWorkbook
	xltx -> xlOpenXMLTemplate
	xltm -> xlOpenXMLTemplateMacroEnabled
	xlsm -> xlOpenXMLWorkbookMacroEnabled
	xlam -> xlOpenXMLAddIn
	xla  -> xlAddIn
	xls  -> xlExcel8

NB : There is currently an issue with the xla format, that should be corrected soon.