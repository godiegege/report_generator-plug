' 只在临时工作簿中追加；缓存根目录由运行脚本改为本次验证目录。
' 三个探针都直接调用私有释放函数，覆盖会话缓存失效的三种形态。
Public Function ReviewMissingEmbeddedCache() As String
    ' 缓存文件被清理（会话缓存仍指向它）：必须重新释放，不能返回不存在的旧路径
    Dim firstPath As String
    Dim nextPath As String
    Dim fileSystem As Object

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    firstPath = MaterializeEmbeddedBridgeScript(True)
    If Len(firstPath) = 0 Then Err.Raise 5, , "无法创建隔离缓存"
    fileSystem.DeleteFile firstPath
    nextPath = MaterializeEmbeddedBridgeScript()
    ReviewMissingEmbeddedCache = "returnedPath=" & CStr(Len(nextPath) > 0) & _
        "; fileExists=" & CStr(fileSystem.FileExists(nextPath)) & _
        "; sizeOk=" & CStr(FileLen(nextPath) = modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES)
End Function

Public Function ReviewTruncatedEmbeddedCache() As String
    ' 缓存文件被截断：字节数不符必须重新释放，不能返回半截脚本
    Dim firstPath As String
    Dim nextPath As String
    Dim fileSystem As Object
    Dim output As Object

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    firstPath = MaterializeEmbeddedBridgeScript(True)
    If Len(firstPath) = 0 Then Err.Raise 5, , "无法创建隔离缓存"
    Set output = fileSystem.CreateTextFile(firstPath, True, False)
    output.Write "truncated"
    output.Close
    nextPath = MaterializeEmbeddedBridgeScript()
    ReviewTruncatedEmbeddedCache = "returnedPath=" & CStr(Len(nextPath) > 0) & _
        "; fileExists=" & CStr(fileSystem.FileExists(nextPath)) & _
        "; sizeOk=" & CStr(FileLen(nextPath) = modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES)
End Function

Public Function ReviewChangedEmbeddedCache() As String
    ' 等长内容替换：本轮仍只校验字节数，记录现状，不属于本次修复范围
    Dim firstPath As String
    Dim nextPath As String
    Dim fileSystem As Object
    Dim output As Object
    Dim inputFile As Object

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    firstPath = MaterializeEmbeddedBridgeScript(True)
    If Len(firstPath) = 0 Then Err.Raise 5, , "无法创建隔离缓存"
    Set output = fileSystem.CreateTextFile(firstPath, True, False)
    output.Write String$(modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES, "x")
    output.Close
    nextPath = MaterializeEmbeddedBridgeScript()
    Set inputFile = fileSystem.OpenTextFile(nextPath, 1)
    ReviewChangedEmbeddedCache = "sameLength=" & _
        CStr(FileLen(nextPath) = modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES) & _
        "; corruptedContentReused=" & CStr(inputFile.Read(1) = "x")
    inputFile.Close
    firstPath = MaterializeEmbeddedBridgeScript(True)
End Function
