## Install Access Add-In
1. Download the Access add-in [AccUnitLoader](https://github.com/AccessCodeLib/AccUnit/blob/main/access-add-in/AccUnitLoader.accda) and the [VBS install script](https://github.com/AccessCodeLib/AccUnit/blob/main/access-add-in/AccUnitLoader_Install.vbs) from [access-add-in folder](https://github.com/AccessCodeLib/AccUnit/tree/main/access-add-in) or from [last release](https://github.com/AccessCodeLib/AccUnit/releases/latest) into the same folder.
2. Start AccUnitLoader_Install.vbs and follow the instructions of the script
3. Open Access and install the Access add-in with the Add-In Manager (Ribbon: Database Tools -> Add-Ins -> Add-In Manager)
4. Open the add-in and extract AccUnit dll files (button "Export dll files from add-in")
5. (optional but recommended) Set reference to AccUnit.tlb
6. Insert AccUnit factory module in your application

Video: [Installation steps](https://accunit.access-codelib.net/videos/install/AccUnitLoader_Install.mp4)

### Requirements
* The folder `%appdata%\Microsoft\AddIns` must be set as a trusted location

