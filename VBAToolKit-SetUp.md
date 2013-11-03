#### Software to install
To install VBAToolKit you'll need:

1. VBAToolkit (mandatory)
2. Git (recommended)
3. MZTools 3.0 (optionnal)

Other third part tools may interest you. See [Third Part Tools](https://github.com/jpimbert/VBAToolKit/wiki/Third-part-toolbox)

***

### Git
VBA Toolkit promotes the use of *Git* for versioning.  
Its use is not mandatory to work with VBAToolKit, but it is recommended. If Git is setup on your computer, VBAToolkit will initialize a git repository when you create a new project. If Git is not setup, VBAToolkit will just create the project without initializing the Git repository.
You can download the executable Setup file from http://git-scm.com/download/win

When setting up Git, choose one of the option `Run Git from the Windows Command Prompt` or `Run Git and included Unix tools from the Windows Command Prompt` if you want VBAToolKit to nicely interact with Git. The safer option is to choose `Run Git from the Windows Command Prompt`. You could also install [Cygwin](http://www.cygwin.com) on your PC to get full capabilities of Unix tools from the Windows Command Prompt.

![Configuring Git environment](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/Git-Setup-1.png)

VBA language and VBA projects are not cross platform. Choose the `Checkout as-is, Commit as-is` option.

![Configuring Git Line ending conversion](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/Git-Setup-2.png)

***

### MZTools 3.0
*MZTools 3.0 for VBA* is a free Add-In for the VBA IDE that provides useful features for writing VBA code.
Its use is not mandatory to work with VBAToolKit, it is just an option you could consider.
You can download the executable Setup file from http://www.mztools.com/v3/download.aspx

![MZTools Toolbar](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/TooBar-MZ-Tool.png)

***

### VBA Toolkit (for Office 2007-2010)
1. Download the [last stable version of VBAToolKit](https://github.com/jpimbert/VBAToolKit/raw/publication/Delivery/VBAToolKit.xlam). ![Xlam icon](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/Xlam.png)

2. Move _VBAToolKit.xlam_ in the relevant Microsoft Add-Ins folder. For WinXP: _C:/Documents and Settings/\<UserName\>/Application Data/Microsoft/AddIns_ if you want VBAToolkit to be available for your user account or _C:/Program Files/Microsoft Office/\<OfficeVersion\>/Library_ if you want VBAToolkit to be available to every user on the system (you'll need to have admin rights). For Windows 7: _C:/Users/\<UserName\>/AppData/Roaming/Microsoft/AddIns_ if you want VBAToolkit to be available for your user account or _C:/Program Files (x86)/Microsoft Office/\<OfficeVersion\>/Library_ if you want VBAToolkit to be available to every user on the system (you'll need to have admin rights).  
Replace \<UserName\> by the session name of the user and \<OfficeVersion\> by the internal name of your Office version : _Office11_ for Office 2003, _Office12_ for Office 2007 and _Office14_ for Office 2010.

3. Open Excel and click on the Office Button at the top left of the Excel Windows, Then Click on **Excel Options** on the popup window to Open the Excel Options Window

4. For **Excel 2007** or **Excel 2010**, go to the Macro Parameters and authorize the Access to VBA Model Object ![Excel Macro Parameters](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/Param-Excel-1.png)

4. Select Add-Ins then select **Manage Excel Add-Ins** and press **Go** ![Excel Add-Ins](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/ExcelAddIns.png)

5. In the Add-In window you just opened, check the box near _VBAToolKit_ to install it and use it with Excel ![Install VBAToolKit](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/InstallAddIn.png)

6. Now you can see the VBAToolKit Toolbar in Visual Basic Editor ![VBAToolKit Toolbar](https://raw.github.com/jpimbert/VBAToolKit/publication/Documentation/Images/VBAToolKitToolBar.png) 