Attribute VB_Name = "Example"
Option Explicit

'https://club.excelhome.net/thread-1616347-1-1.html
Sub Test()
'   初始化
    Dim objBrowser As New clsEdge, Browser_name As String

    'Call objBrowser.start("""C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"" --remote-debugging-pipe --user-data-dir=""C:\ChromeDebugProfile"" --enable-automation")
    Call objBrowser.start
    Call objBrowser.attach("")
    
'   导航
    Call objBrowser.navigate("https://club.excelhome.net/thread-1616347-1-1.html")

'   等待页面加载完成
    Call objBrowser.waitCompletion
    
'   运行JS代码，获取页面元素或执行相关操作
    Call objBrowser.jsEval("document.querySelector(""#ak_rate > i"").click();")
    Call objBrowser.waitCompletion
    Call objBrowser.jsEval("document.querySelector(""#score5"").value=2")
    Call objBrowser.jsEval("document.querySelector(""#rateform > p > button"").click()")
    Call objBrowser.waitCompletion
    objBrowser.jsEval ("alert('Automation Completed')")
'   自动关闭浏览器
    Call objBrowser.closeBrowser

End Sub

