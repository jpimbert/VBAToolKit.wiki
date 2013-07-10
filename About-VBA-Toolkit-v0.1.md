VBAToolkit is an open-source framework aiming to ease the development of quality VBA code.  
It is designed to be used as a tool on the developer's machine to create and manage a VBA project.  
  
Its features include :  
  
**Automatic management of modules**  
Currently, its main feature is to ease the separate management of the modules in a VBA project.  
In a classic VBA project, the source code of a module is not available separately : all modules are included in the same file. This process makes common development practices such as consistent versioning difficult to implement.  
VBAToolkit aims to solve this problem via the intelligent and automatic use of the import/export functions to store and manipulate modules separately.

**Allowing versioning**  
As modules are stored separately, consistent versioning is made possible. 
Though, VBATookit does not integrate any versioning system ; using a third party software such as Git in the project directory is the way.

**Facilitating Test Driven Development**  
VBAToolkit integrates the open-source unit-testing VBAUnit framework to encourage and facilitate Test Driven Development, an healthy development method.

**Convenient interface**  
A toolbar in Excel provides easy access to these features.
