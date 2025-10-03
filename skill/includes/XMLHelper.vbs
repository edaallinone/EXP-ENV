Class XMLHelper
Private xmlDoc
Private xmlError

' 类初始化
Private Sub Class_Initialize()
Set xmlDoc = CreateObject("MSXML2.DOMDocument")
xmlDoc.async = False
xmlDoc.validateOnParse = False
xmlDoc.preserveWhiteSpace = False
Set xmlError = CreateObject("Scripting.Dictionary")
End Sub

' 类销毁
Private Sub Class_Terminate()
Set xmlDoc = Nothing
Set xmlError = Nothing
End Sub

' ================ XML加载与保存 ================

' 从文件加载XML
Public Function LoadFromFile(filePath)
xmlDoc.Load filePath
If xmlDoc.parseError.errorCode <> 0 Then
StoreParseError
LoadFromFile = False
Else
LoadFromFile = True
End If
End Function

' 从字符串加载XML
Public Function LoadFromString(xmlString)
xmlDoc.LoadXML xmlString
If xmlDoc.parseError.errorCode <> 0 Then
StoreParseError
LoadFromString = False
Else
LoadFromString = True
End If
End Function

' 保存到文件
Public Function SaveToFile(filePath)
On Error Resume Next
xmlDoc.Save filePath
If Err.Number <> 0 Then
SaveToFile = False
Else
SaveToFile = True
End If
On Error GoTo 0
End Function

' 获取XML字符串
Public Function GetXmlString()
GetXmlString = xmlDoc.xml
End Function

' ================ 错误处理 ================

' 存储解析错误
Private Sub StoreParseError()
	With xmlDoc.parseError
		xmlError.Add "ErrorCode", .errorCode
		xmlError.Add "Reason", .reason
		xmlError.Add "Line", .line
		xmlError.Add "LinePos", .linepos
		xmlError.Add "SrcText", .srcText
		xmlError.Add "URL", .url
	End With
End Sub

' 获取最后错误
Public Function GetLastError()
	Set GetLastError = xmlError
End Function

' 检查是否有错误
Public Function HasError()
	HasError = (xmlError.Count > 0)
End Function

' ================ 节点查询 ================

' 通过XPath查询单个节点
Public Function SelectSingleNode(xpath)
	Set SelectSingleNode = xmlDoc.SelectSingleNode(xpath)
End Function

' 通过XPath查询节点集合
Public Function SelectNodes(xpath)
Set SelectNodes = xmlDoc.SelectNodes(xpath)
End Function

' 获取根节点
Public Function GetRootNode()
Set GetRootNode = xmlDoc.documentElement
End Function

' ================ 节点操作 ================

' 创建新节点
Public Function CreateNode(name,nodeType)
' nodeType: 1-ELEMENT, 2-ATTRIBUTE, 3-TEXT, 4-CDATA, 8-COMMENT
Set CreateNode = xmlDoc.CreateNode(nodeType, name, "")
End Function

' 添加子节点
Public Sub AppendChild(parentNode, childNode)
parentNode.appendChild childNode
End Sub

' 移除节点
Public Sub RemoveNode(node)
node.parentNode.removeChild node
End Sub

' 替换节点
Public Sub ReplaceNode(oldNode, newNode)
oldNode.parentNode.replaceChild newNode, oldNode
End Sub

' ================ 属性操作 ================

' 获取属性值
Public Function GetAttribute(node, attrName)
GetAttribute = node.getAttribute(attrName)
End Function

' 设置属性值
Public Sub SetAttribute(node, attrName, attrValue)
node.setAttribute attrName, attrValue
End Sub

' 移除属性
Public Sub RemoveAttribute(node, attrName)
node.removeAttribute attrName
End Sub

' ================ 文本操作 ================

' 获取节点文本
Public Function GetText(node)
GetText = node.text
End Function

' 设置节点文本
Public Sub SetText(node, textValue)
node.text = textValue
End Sub

' ================ 命名空间操作 ================

' 设置默认命名空间
Public Sub SetDefaultNamespace(namespaceURI)
xmlDoc.documentElement.setAttribute "xmlns", namespaceURI
End Sub

' 添加命名空间
Public Sub AddNamespace(prefix, namespaceURI)
xmlDoc.documentElement.setAttribute "xmlns:" & prefix, namespaceURI
End Sub

' ================ 实用方法 ================

' 格式化XML（添加缩进）
Public Sub FormatXml()
Dim writer, reader
Set writer = CreateObject("MSXML2.MXXMLWriter")
Set reader = CreateObject("MSXML2.SAXXMLReader")

writer.indent = True
writer.standalone = False
writer.encoding = "UTF-8"

Set reader.contentHandler = writer
Set reader.dtdHandler = writer
Set reader.errorHandler = writer

reader.parse xmlDoc
xmlDoc.LoadXML writer.output
End Sub

' 验证XML（根据XSD）
Public Function ValidateWithXSD(xsdFilePath)
Dim xsdDoc
Set xsdDoc = CreateObject("MSXML2.DOMDocument")
xsdDoc.async = False
xsdDoc.validateOnParse = False

If Not xsdDoc.Load(xsdFilePath) Then
StoreParseError
ValidateWithXSD = False
Exit Function
End If

xmlDoc.schemas = xsdDoc
xmlDoc.validateOnParse = True

If Not xmlDoc.Validate Then
StoreParseError
ValidateWithXSD = False
Else
ValidateWithXSD = True
End If
End Function

' 转换XML（使用XSLT）
Public Function TransformWithXSL(xslFilePath)
Dim xslDoc
Set xslDoc = CreateObject("MSXML2.DOMDocument")
xslDoc.async = False

If Not xslDoc.Load(xslFilePath) Then
StoreParseError
TransformWithXSL = ""
Exit Function
End If

TransformWithXSL = xmlDoc.transformNode(xslDoc)
End Function
End Class