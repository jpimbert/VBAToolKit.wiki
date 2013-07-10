When you create a new VBA project via VBAToolkit, the project directory has specific subfolders.

**Project**  
In this directory, you will find two Excel workbooks :  
- the workbook containing the code of the VBA project itself.  
- the workbook used for developing the project — typically with all the test modules. This workbook has a sheet that keeps track of the project modules activated in both the workbooks.  
  
**Source**  
* _**Source/VBAUnit**_ : This directory contains the source code of the open-source unit-testing VBAUnit module. This module is used in the TDD (Test Driven Development) approach VBAToolKit aims to promote.  
* _**Source/ConfTest**_ : This directory contains the source code used for test purposes (e.g. tester modules)  
* _**Source/ConfProd**_ : This directory contains the source code of the actual application.  
  
**Tests**  
This directory is used for test purposes : this is where we will create dummy files and such.  
  
**Templates**
This directory contains files that will be used as templates by the testing code (Excel Sheet formatted a certain way, DataBase, text file, etc).