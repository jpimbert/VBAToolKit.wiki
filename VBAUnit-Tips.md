### VBAUnit in its own VBA Project

**It's impossible**

Due to strict dependance relation between VBA projects, it's impossible to not include VBAUnit into the project under test. Tests classes needs to call VBAUnit, and ClassLister in VBAUnit calls Tests classes. 

**Workaround** It is certainly possible to create a TestProject including Tester classes and VBAUnit modules to separate the project under test and the test project 

### Test Excel workbooks containing macros

When VBAUnit is running into VBA IDE, if Excel workbooks containing macros are opened, the test is longer because VBA IDE displays the code panes of the opened Excel workbook. Solution: close all code panes from the Excel templates used for test.