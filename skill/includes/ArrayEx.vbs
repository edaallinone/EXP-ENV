Class ArrayEx
    Private arr
    Private isFixedSize
    
    ' 类初始化
    Private Sub Class_Initialize()
        ReDim arr(-1) ' 初始化为空数组
        isFixedSize = False
    End Sub
    
    ' 类销毁
    Private Sub Class_Terminate()
        SafeErase arr
    End Sub
    
    ' ================ 基本属性 ================
    
    ' 设置/获取数组
    Public Property Let Array(arrayData)
        If IsArray(arrayData) Then
            arr = arrayData
        Else
            ReDim arr(0)
            arr(0) = arrayData
        End If
    End Property
    
    Public Property Get Array()
        Array = arr
    End Property
    
    ' 获取数组长度
    Public Property Get Length()
        On Error Resume Next
        Length = UBound(arr) - LBound(arr) + 1
        If Err.Number <> 0 Then Length = 0
        On Error GoTo 0
    End Property
    
    ' 获取下界
    Public Property Get LowerBound()
        On Error Resume Next
        LowerBound = LBound(arr)
        If Err.Number <> 0 Then LowerBound = 0
        On Error GoTo 0
    End Property
    
    ' 获取上界
    Public Property Get UpperBound()
        On Error Resume Next
        UpperBound = UBound(arr)
        If Err.Number <> 0 Then UpperBound = -1
        On Error GoTo 0
    End Property
    
    ' 设置/获取是否为固定大小
    Public Property Let FixedSize(value)
        isFixedSize = value
    End Property
    
    Public Property Get FixedSize()
        FixedSize = isFixedSize
    End Property
    
    ' ================ 基本操作 ================
    
    ' 获取元素
    Public Property Get Item(index)
        If index >= LBound(arr) And index <= UBound(arr) Then
            Item = arr(index)
        Else
            Err.Raise 9, "ArrayEx.Item", "下标越界"
        End If
    End Property
    
    ' 设置元素
    Public Property Let Item(index, value)
        If index >= LBound(arr) And index <= UBound(arr) Then
            arr(index) = value
        Else
            Err.Raise 9, "ArrayEx.Item", "下标越界"
        End If
    End Property
    
    ' 添加元素
    Public Sub Add(value)
        If isFixedSize Then
            Err.Raise 17, "ArrayEx.Add", "固定大小的数组"
        Else
            If Length = 0 Then
                ReDim arr(0)
            Else
                ReDim Preserve arr(UBound(arr) + 1)
            End If
            arr(UBound(arr)) = value
        End If
    End Sub
    
    ' 插入元素
    Public Sub Insert(index, value)
        If isFixedSize Then
            Err.Raise 17, "ArrayEx.Insert", "固定大小的数组"
        Else
            If index < LBound(arr) Or index > UBound(arr) + 1 Then
                Err.Raise 9, "ArrayEx.Insert", "下标越界"
            End If
            
            ReDim Preserve arr(UBound(arr) + 1)
            
            Dim i
            For i = UBound(arr) To index + 1 Step -1
                arr(i) = arr(i - 1)
            Next
            
            arr(index) = value
        End If
    End Sub
    
    ' 删除元素
    Public Sub Remove(index)
        If isFixedSize Then
            Err.Raise 17, "ArrayEx.Remove", "固定大小的数组"
        Else
            If index < LBound(arr) Or index > UBound(arr) Then
                Err.Raise 9, "ArrayEx.Remove", "下标越界"
            End If
            
            Dim i
            For i = index To UBound(arr) - 1
                arr(i) = arr(i + 1)
            Next
            
            If UBound(arr) > LBound(arr) Then
                ReDim Preserve arr(UBound(arr) - 1)
            Else
                SafeErase arr
                ReDim arr(-1)
            End If
        End If
    End Sub
    
    ' 清空数组
    Public Sub Clear()
        If isFixedSize Then
            Dim i
            For i = LBound(arr) To UBound(arr)
                arr(i) = Empty
            Next
        Else
            SafeErase arr
            ReDim arr(-1)
        End If
    End Sub
    
    ' ================ 查找与排序 ================
    
    ' 查找元素索引
    Public Function IndexOf(value, startIndex)
        If IsEmpty(startIndex) Then startIndex = LBound(arr)
        
        Dim i
        For i = startIndex To UBound(arr)
            If IsObject(value) And IsObject(arr(i)) Then
                If value Is arr(i) Then
                    IndexOf = i
                    Exit Function
                End If
            ElseIf arr(i) = value Then
                IndexOf = i
                Exit Function
            End If
        Next
        
        IndexOf = -1
    End Function
    
    ' 查找最后出现的索引
    Public Function LastIndexOf(value, startIndex)
        If IsEmpty(startIndex) Then startIndex = UBound(arr)
        
        Dim i
        For i = startIndex To LBound(arr) Step -1
            If IsObject(value) And IsObject(arr(i)) Then
                If value Is arr(i) Then
                    LastIndexOf = i
                    Exit Function
                End If
            ElseIf arr(i) = value Then
                LastIndexOf = i
                Exit Function
            End If
        Next
        
        LastIndexOf = -1
    End Function
    
    ' 是否包含元素
    Public Function Contains(value)
        Contains = (IndexOf(value) >= 0)
    End Function
    
    ' 排序数组(快速排序实现)
    Public Sub Sort(compareFunction)
        If Length > 1 Then
            QuickSort LBound(arr), UBound(arr), compareFunction
        End If
    End Sub
    
    ' 反转数组
    Public Sub Reverse()
        Dim i, j, temp
        i = LBound(arr)
        j = UBound(arr)
        
        Do While i < j
            temp = arr(i)
            arr(i) = arr(j)
            arr(j) = temp
            i = i + 1
            j = j - 1
        Loop
    End Sub
    
    ' ================ 转换与组合 ================
    
    ' 连接数组
    Public Function Concat(otherArray)
        Dim result(), i, newIndex
        ReDim result((UBound(arr) - LBound(arr)) + (UBound(otherArray) - LBound(otherArray)) + 1)
        
        newIndex = LBound(result)
        For i = LBound(arr) To UBound(arr)
            result(newIndex) = arr(i)
            newIndex = newIndex + 1
        Next
        
        For i = LBound(otherArray) To UBound(otherArray)
            result(newIndex) = otherArray(i)
            newIndex = newIndex + 1
        Next
        
        Concat = result
    End Function
    
    ' 切片数组
    Public Function Slice(startIndex, endIndex)
        If IsEmpty(endIndex) Then endIndex = UBound(arr)
        
        If startIndex < LBound(arr) Then startIndex = LBound(arr)
        If endIndex > UBound(arr) Then endIndex = UBound(arr)
        
        Dim result(), i, newIndex
        ReDim result(endIndex - startIndex)
        
        newIndex = 0
        For i = startIndex To endIndex
            result(newIndex) = arr(i)
            newIndex = newIndex + 1
        Next
        
        Slice = result
    End Function
    
    ' 转换为字符串
    Public Function ToString(delimiter)
        If IsEmpty(delimiter) Then delimiter = ", "
        
        Dim result, i
        result = ""
        
        For i = LBound(arr) To UBound(arr)
            If i > LBound(arr) Then result = result & delimiter
            result = result & CStr(arr(i))
        Next
        
        ToString = result
    End Function
    
    ' ================ 高阶函数 ================
    
    ' 过滤数组
    Public Function Filter(callbackFunction)
        Dim result(), i, newIndex
        ReDim result(UBound(arr) - LBound(arr))
        
        newIndex = LBound(result)
        For i = LBound(arr) To UBound(arr)
            If GetRef(callbackFunction)(arr(i), i) Then
                result(newIndex) = arr(i)
                newIndex = newIndex + 1
            End If
        Next
        
        If newIndex > LBound(result) Then
            ReDim Preserve result(newIndex-LBound(result) - 1)
        Else
            ReDim result(-1)
        End If
        
        Filter = result
    End Function
    
    ' 映射数组
    Public Function Map(callbackFunction)
        Dim result(), i
        ReDim result(UBound(arr) - LBound(arr))
        
        For i = LBound(arr) To UBound(arr)
            result(i) = GetRef(callbackFunction)(arr(i), i)
        Next
        
        Map = result
    End Function
    
    ' 遍历数组
    Public Sub ForEach(callbackFunction)
        Dim i
        For i = LBound(arr) To UBound(arr)
            'GetRef(callbackFunction) arr(i), i
			Dim callback : Set callback = GetRef(callbackFunction)
			callback arr(i), i
        Next
    End Sub
    
    ' 归约数组
    Public Function Reduce(callbackFunction, initialValue)
        Dim accumulator, i
        If Not IsEmpty(initialValue) Then
            accumulator = initialValue
            i = LBound(arr)
        Else
            If Length = 0 Then
                Err.Raise 5, "ArrayEx.Reduce", "空数组没有初始值"
            End If
            accumulator = arr(LBound(arr))
            i = LBound(arr) + 1
        End If
        
        For i = i To UBound(arr)
            accumulator = GetRef(callbackFunction)(accumulator, arr(i), i)
        Next
        
        Reduce = accumulator
    End Function
    
    ' ================ 私有方法 ================
    
    ' 快速排序实现
    Private Sub QuickSort(left, right, compareFunction)
        Dim pivot, i, j, temp
        i = left
        j = right
        
        pivot = arr((left + right) \ 2)
        
        Do While i <= j
            If compareFunction = -1 Then
                ' 默认比较
                Do While arr(i) < pivot
                    i = i + 1
                Loop
                Do While arr(j) > pivot
                    j = j - 1
                Loop
            Else
                ' 使用自定义比较函数
                Do While GetRef(compareFunction)(arr(i), pivot) < 0
                    i = i + 1
                Loop
                Do While GetRef(compareFunction)(arr(j), pivot) > 0
                    j = j - 1
                Loop
            End If
            
            If i <= j Then
                temp = arr(i)
                arr(i) = arr(j)
                arr(j) = temp
                i = i + 1
                j = j - 1
            End If
        Loop
        
        If left < j Then QuickSort left, j, compareFunction
        If i < right Then QuickSort i, right, compareFunction
    End Sub
    
    ' 安全清理数组
    Private Sub SafeErase(ByRef arr)
        If Not IsArray(arr) Then
            arr = Empty
            Exit Sub
        End If
        
        On Error Resume Next
        ReDim Preserve arr(0)
        If Err.Number = 0 Then
            arr = Empty
        Else
            Err.Clear
            Erase arr
        End If
        On Error Goto 0
    End Sub
End Class