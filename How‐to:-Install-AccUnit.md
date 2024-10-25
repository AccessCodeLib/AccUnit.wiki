## Install Access Add-In
1. Download the Access add-in [AccUnitLoader](https://github.com/AccessCodeLib/AccUnit/blob/main/access-add-in/AccUnitLoader.accda) and the [VBS install script](https://github.com/AccessCodeLib/AccUnit/blob/main/access-add-in/AccUnitLoader_Install.vbs) from [access-add-in folder](https://github.com/AccessCodeLib/AccUnit/tree/main/access-add-in) or from [last release](https://github.com/AccessCodeLib/AccUnit/releases/latest) into the same folder.
2. Start AccUnitLoader_Install.vbs and follow the instructions of the script
3. Open Access and install the Access add-in with the Add-In Manager (Ribbon: Database Tools -> Add-Ins -> Add-In Manager)
4. Open the add-in and extract AccUnit dll files (button "Export dll files from add-in")
5. (optional but recommended) Set reference to AccUnit.tlb
6. Insert AccUnit factory module in your application

Video: [Installation steps](https://accunit.access-codelib.net/videos/install/AccUnitLoader_Install.mp4)

## Install Excel Add-In
1. Download the Excel add-in [AccUnitLoader](https://github.com/AccessCodeLib/AccUnit/blob/main/excel-add-in/AccUnitLoader.accda) and the [VBS install script](https://github.com/AccessCodeLib/AccUnit/blob/main/excel-add-in/AccUnitLoader_Install.vbs) from [excel-add-in folder](https://github.com/AccessCodeLib/AccUnit/tree/main/excel-add-in) or from [last release](https://github.com/AccessCodeLib/AccUnit/releases/latest) into the same folder.
2. Start AccUnitLoader_Install.vbs and follow the instructions of the script
3. Open Excel and install the Access add-in with the Add-In Manager (Ribbon: Developer -> Excel Add-Ins -> Install add-in file from %appdata%\Microsoft\Add-Ins or File -> Options -> Add-ins -> Excel Add-ins)
4. Select new ribbon tab _AccUnit_ and open _Configuration_
5. (optional) select target folder for AccUnit dll files
6. Extract AccUnit dll files (button "Export dll files to directory")
7. (optional but recommended) Set reference to AccUnit.tlb
8. Insert AccUnit factory module in your application

## Requirements
* The folder `%appdata%\Microsoft\AddIns` must be set as a trusted location
* Start AccUnit TestSuite from immediate window requires .NET Framework 3.5
* AccUnit VBE Add-In requires .NET Framework 4.8

