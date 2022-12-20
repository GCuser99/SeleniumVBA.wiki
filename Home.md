Welcome to the SeleniumVBA wiki! This page is under construction....

***

### Contents

1. [Getting Started](https://github.com/GCuser99/SeleniumVBA/wiki#getting-started)
2. [Object Instantiation](https://github.com/GCuser99/SeleniumVBA/wiki#object-instantiation)
3. [Webpage Navigation](https://github.com/GCuser99/SeleniumVBA/wiki#webpage-navigation)
4. [Element Selection Methods](https://github.com/GCuser99/SeleniumVBA/wiki#element-selection-methods)
5. [Capabilities](https://github.com/GCuser99/SeleniumVBA/wiki#Capabilities)
6. [Data Capture](https://github.com/GCuser99/SeleniumVBA/wiki#data-capture)
7. [Authentication](https://github.com/GCuser99/SeleniumVBA/wiki#authentication)
8. [Working with ActionChains](https://github.com/GCuser99/SeleniumVBA/wiki#working-with-actionchains)
9. [Appendix: Object Model Overview](https://github.com/GCuser99/SeleniumVBA/wiki/Object-Model-Overview)

***

### Getting Started
SeleniumVBA can be used to automate the Google Chrome, MS Edge, and Firefox web browsers in MS Windows from MS Office applications.
Three components are needed to use SeleniumVBA – the SeleniumVBA Add-in from this GitHub repository, at least one installed web browser, and the Selenium WebDriver(s) corresponding to the installed web browser(s).

**SeleniumVBA Add-in**. To install SeleniumVBA, download [SeleniumVBA.xlam](https://github.com/GCuser99/SeleniumVBA/tree/main/dist) Excel Add-in (or [SeleniumVBA.accdb](https://github.com/GCuser99/SeleniumVBA/tree/main/dist) if using with MS Access) to a local file path of your choice. That is all that is required from the SeleniumVBA GitHub repository. The Add-in consists of the SeleniumVBA code base of class and standard modules, and a set of test* modules that the user can run to learn how to use SeleniumVBA through example.

**Web Browser(s)**. One or more of the web browser(s) that the user intends to automate must be installed and working on your Windows system.

**Selenium WebDriver(s)**. The SeleniumVBA wrapper is an HTTP client of the Selenium WebDriver server. SeleniumVBA sends commands programmatically issued by the user to a local WebDriver server, which in turn controls the corresponding web browser.

<img src="https://user-images.githubusercontent.com/26237126/208716782-ecab305e-50ed-4786-9bc4-efe07a564553.png" width=40% height=40%>

As such, SeleniumVBA requires that Selenium WebDriver(s) corresponding to each web browser that the user intends to automate, be installed on your system in a location known to SeleniumVBA. While not necessary (see Auto-Check-and-Install below), WebDrivers for each browser can be downloaded from the following sources:

- [Firefox Gecko Driver](https://github.com/mozilla/geckodriver/releases)
- [Google Chrome Driver](https://chromedriver.chromium.org/downloads)
- [MS Edge Driver](https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver)
- [Selenium IE Driver](https://www.selenium.dev/downloads/)

**WebDriver-Browser Version Alignment**. It is important that a compatible version of the WebDriver be installed for any given browser version using compatibility rules published by each WebDriver supplier. For Chrome and Edge browsers for example, at least the first part of the version number must match between WebDriver and browser. Since the installed browser version changes frequently, so must the installed WebDriver change to stay aligned with the browser for automation to work properly.

**Auto-Check-and-Install**. The installation of the Selenium WebDriver(s) can be performed manually by downloading from their respective sources above, or more conveniently, the user can let SeleniumVBA manage version alignment automatically, in the background, which is the default mode of operation out-of-the-box. 

To let SeleniumVBA manage driver/browser version alignment automatically, open SeleniumVBA.xlam (or SeleniumVBA.accdb) and run some of the subroutines in the "test" Standard modules. When any one of the StartChrome, StartEdge, StartFirefox, or StartIE methods are invoked, SeleniumVBA will detect if the Selenium WebDriver exists and is up-to-date, and if not, will automatically download the appropriate WebDriver to the default location (currently the user's Download folder but that is easily configurable).

If the user wishes to turn off the auto-check-and-align feature and manage browser/driver version alignment manually (not recommended) then the user can set the following flag in the SeleniumVBA WebDriver class from True to False:
```vba
Private Const CheckDriverBrowserVersionAlignment = False
```
Also, the user can programmatically invoke WebDriver updates via the WebDriverManager class, as shown in the following code snippet.
```vba
Dim mngr As New WebDriverManager

Debug.Print mngr.AlignEdgeDriverWithBrowser()
Debug.Print mngr.AlignChromeDriverWithBrowser()
Debug.Print mngr.AlignFirefoxDriverWithBrowser()
Debug.Print mngr.AlignIEDriverWithBrowser()
```

***

### Object Instantiation
under construction

***

### Webpage Navigation
under construction

***

### Element Selection Methods
under construction

***

### Capabilities

***

under construction

***

### Data Capture
under construction

***

### Authentication
under construction

***

### Working with ActionChains
under construction