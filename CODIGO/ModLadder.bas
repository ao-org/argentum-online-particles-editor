Attribute VB_Name = "ModLadder"
Public IndiceData(0 To 10000) As Indice


Public Type Indice
 IndexGrh As Long
End Type
Option Explicit
Public Function LoadGrhData() As Boolean
On Error GoTo ErrorHandler
    Dim Grh As Long
    Dim Frame As Long
    Dim grhCount As Long
    Dim handle As Long
    Dim fileVersion As Long
    
    'Open files
    handle = FreeFile()
    Open DirInits & "Graficos.ind" For Binary Access Read As handle
    Seek #1, 1
    
    'Get file version
    Get handle, , fileVersion
    
    'Get number of grhs
    Get handle, , grhCount
    
    'Resize arrays
    ReDim GrhData(1 To grhCount) As GrhData
    GraficosTotales = grhCount

    
    While Not EOF(handle)
        Get handle, , Grh
        With GrhData(Grh)
            'Get number of frames
            Get handle, , .NumFrames
            If .NumFrames < 0 Then
                GoTo ErrorHandler
            End If
            ReDim .Frames(1 To GrhData(Grh).NumFrames)
            
            If .NumFrames > 1 Then
                'Read a animation GRH set
                For Frame = 1 To .NumFrames
                    Get handle, , .Frames(Frame)
                    If .Frames(Frame) <= 0 Or .Frames(Frame) > grhCount Then
                        GoTo ErrorHandler
                    End If
                Next Frame
                
                Get handle, , .speed
                
                If .speed < 0 Then
                    GoTo ErrorHandler
                End If
                
                'Compute width and height
                .pixelHeight = GrhData(.Frames(1)).pixelHeight
                If .pixelHeight < 0 Then
                    GoTo ErrorHandler
                End If
                
                .pixelWidth = GrhData(.Frames(1)).pixelWidth
                If .pixelWidth < 0 Then
                    GoTo ErrorHandler
                End If
                
                .TileWidth = GrhData(.Frames(1)).TileWidth
                If .TileWidth < 0 Then
                    GoTo ErrorHandler
                End If
                
                .TileHeight = GrhData(.Frames(1)).TileHeight
                If .TileHeight < 0 Then
                    GoTo ErrorHandler
                End If
            Else
                'Read in normal GRH data
                Get handle, , .FileNum
                If .FileNum <= 0 Then
                    GoTo ErrorHandler
                End If
                
                Get handle, , GrhData(Grh).sX
                If .sX < 0 Then
                    GoTo ErrorHandler
                End If
                
                Get handle, , .sY
                If .sY < 0 Then
                    GoTo ErrorHandler
                End If
                
                Get handle, , .pixelWidth
                If .pixelWidth <= 0 Then
                    GoTo ErrorHandler
                End If
                
                Get handle, , .pixelHeight
                If .pixelHeight <= 0 Then
                    GoTo ErrorHandler
                End If
                
                'Compute width and height
                .TileWidth = .pixelWidth / 32
                .TileHeight = .pixelHeight / 32
                
                .Frames(1) = Grh
            End If
        End With
    Wend
    
    Close handle
    
    LoadGrhData = True
Exit Function

ErrorHandler:
    LoadGrhData = False
End Function

Public Function General_Char_Particle_Create(ByVal ParticulaInd As Long, ByVal char_index As Integer, Optional ByVal particle_life As Long = 0) As Long
    On Error GoTo General_Char_Particle_Create_Err

    Dim Rgb_List(0 To 3) As Long

    Rgb_List(0) = BuildParticleColor(StreamData(ParticulaInd).colortint(0))
    Rgb_List(1) = BuildParticleColor(StreamData(ParticulaInd).colortint(1))
    Rgb_List(2) = BuildParticleColor(StreamData(ParticulaInd).colortint(2))
    Rgb_List(3) = BuildParticleColor(StreamData(ParticulaInd).colortint(3))
    Exit Function

General_Char_Particle_Create_Err:
    Call ReportEditorError(Err.Number, Err.Description, "ModLadder.General_Char_Particle_Create")
End Function

Public Function General_Particle_Create(ByVal ParticulaInd As Long, ByVal x As Integer, ByVal y As Integer, Optional ByVal particle_life As Long = 0) As Long
    On Error GoTo General_Particle_Create_Err

    Dim Rgb_List(0 To 3) As Long

    Rgb_List(0) = BuildParticleColor(StreamData(ParticulaInd).colortint(0))
    Rgb_List(1) = BuildParticleColor(StreamData(ParticulaInd).colortint(1))
    Rgb_List(2) = BuildParticleColor(StreamData(ParticulaInd).colortint(2))
    Rgb_List(3) = BuildParticleColor(StreamData(ParticulaInd).colortint(3))

    General_Particle_Create = engine.Particle_Group_Create(x, y, StreamData(ParticulaInd).grh_list, Rgb_List(), StreamData(ParticulaInd).NumOfParticles, ParticulaInd, _
        StreamData(ParticulaInd).AlphaBlend, IIf(particle_life = 0, StreamData(ParticulaInd).life_counter, particle_life), StreamData(ParticulaInd).speed, , StreamData(ParticulaInd).x1, StreamData(ParticulaInd).y1, StreamData(ParticulaInd).angle, _
        StreamData(ParticulaInd).vecx1, StreamData(ParticulaInd).vecx2, StreamData(ParticulaInd).vecy1, StreamData(ParticulaInd).vecy2, _
        StreamData(ParticulaInd).life1, StreamData(ParticulaInd).life2, StreamData(ParticulaInd).friction, StreamData(ParticulaInd).spin_speedL, _
        StreamData(ParticulaInd).gravity, StreamData(ParticulaInd).grav_strength, StreamData(ParticulaInd).bounce_strength, StreamData(ParticulaInd).x2, _
        StreamData(ParticulaInd).y2, StreamData(ParticulaInd).XMove, StreamData(ParticulaInd).move_x1, StreamData(ParticulaInd).move_x2, StreamData(ParticulaInd).move_y1, _
        StreamData(ParticulaInd).move_y2, StreamData(ParticulaInd).YMove, StreamData(ParticulaInd).spin_speedH, StreamData(ParticulaInd).spin, StreamData(ParticulaInd).grh_resize, StreamData(ParticulaInd).grh_resizex, StreamData(ParticulaInd).grh_resizey)
    If General_Particle_Create <> 0 Then
        Call engine.Particle_Group_Set_Fade(General_Particle_Create, StreamFade(ParticulaInd).fade_in, StreamFade(ParticulaInd).fade_out)
    End If
    Exit Function

General_Particle_Create_Err:
    Call ReportEditorError(Err.Number, Err.Description, "ModLadder.General_Particle_Create")
End Function

Public Sub General_Var_Write(ByVal file As String, ByVal Main As String, ByVal var As String, ByVal value As String)
'*****************************************************************
'Author: Aaron Perkins
'Last Modify Date: 10/07/2002
'Writes a var to a text file
'*****************************************************************
    writeprivateprofilestring Main, var, value, file
End Sub

Public Function General_Var_Get(ByVal file As String, ByVal Main As String, ByVal var As String) As String
'*****************************************************************
'Author: Aaron Perkins
'Last Modify Date: 10/07/2002
'Get a var to from a text file
'*****************************************************************
    Dim L As Long
    Dim Char As String
    Dim sSpaces As String 'Input that the program will retrieve
    Dim szReturn As String 'Default value if the string is not found
    
    szReturn = ""
    
    sSpaces = Space$(5000)
    
    getprivateprofilestring Main, var, szReturn, sSpaces, Len(sSpaces), file
    
    General_Var_Get = RTrim$(sSpaces)
    General_Var_Get = Left$(General_Var_Get, Len(General_Var_Get) - 1)
End Function
Public Sub CargarParticulas()
'*************************************
'Coded by OneZero (onezero_ss@hotmail.com)
'Last Modified: 6/4/03
'Loads the Particles.ini file to the ComboBox
'Edited by Juan Martín Sotuyo Dodero to add speed and life
'*************************************
    Dim loopc As Long
    Dim i As Long
    Dim GrhListing As String
    Dim TempSet As String
    Dim ColorSet As Long
    Dim temp As Integer
    Dim StreamFile As String
    StreamFile = App.Path & "\..\recursos\INIT\Particles.ini"

    TotalStreams = Val(General_Var_Get(StreamFile, "INIT", "Total"))
    
    'resize StreamData array
    
    
    'fill StreamData array with info from Particles.ini
    For loopc = 1 To TotalStreams
        StreamData(loopc).Name = General_Var_Get(StreamFile, Val(loopc), "Name")
        StreamData(loopc).NumOfParticles = General_Var_Get(StreamFile, Val(loopc), "NumOfParticles")
        StreamData(loopc).x1 = General_Var_Get(StreamFile, Val(loopc), "X1")
        StreamData(loopc).y1 = General_Var_Get(StreamFile, Val(loopc), "Y1")
        StreamData(loopc).x2 = General_Var_Get(StreamFile, Val(loopc), "X2")
        StreamData(loopc).y2 = General_Var_Get(StreamFile, Val(loopc), "Y2")
        StreamData(loopc).angle = General_Var_Get(StreamFile, Val(loopc), "Angle")
        StreamData(loopc).vecx1 = General_Var_Get(StreamFile, Val(loopc), "VecX1")
        StreamData(loopc).vecx2 = General_Var_Get(StreamFile, Val(loopc), "VecX2")
        StreamData(loopc).vecy1 = General_Var_Get(StreamFile, Val(loopc), "VecY1")
        StreamData(loopc).vecy2 = General_Var_Get(StreamFile, Val(loopc), "VecY2")
        StreamData(loopc).life1 = General_Var_Get(StreamFile, Val(loopc), "Life1")
        StreamData(loopc).life2 = General_Var_Get(StreamFile, Val(loopc), "Life2")
        StreamData(loopc).friction = General_Var_Get(StreamFile, Val(loopc), "Friction")
        StreamData(loopc).spin = General_Var_Get(StreamFile, Val(loopc), "Spin")
        StreamData(loopc).spin_speedL = General_Var_Get(StreamFile, Val(loopc), "Spin_SpeedL")
        StreamData(loopc).spin_speedH = General_Var_Get(StreamFile, Val(loopc), "Spin_SpeedH")
        StreamData(loopc).AlphaBlend = General_Var_Get(StreamFile, Val(loopc), "AlphaBlend")
        StreamData(loopc).gravity = General_Var_Get(StreamFile, Val(loopc), "Gravity")
        StreamData(loopc).grav_strength = General_Var_Get(StreamFile, Val(loopc), "Grav_Strength")
        StreamData(loopc).bounce_strength = General_Var_Get(StreamFile, Val(loopc), "Bounce_Strength")
        StreamData(loopc).XMove = General_Var_Get(StreamFile, Val(loopc), "XMove")
        StreamData(loopc).YMove = General_Var_Get(StreamFile, Val(loopc), "YMove")
        StreamData(loopc).move_x1 = General_Var_Get(StreamFile, Val(loopc), "move_x1")
        StreamData(loopc).move_x2 = General_Var_Get(StreamFile, Val(loopc), "move_x2")
        StreamData(loopc).move_y1 = General_Var_Get(StreamFile, Val(loopc), "move_y1")
        StreamData(loopc).move_y2 = General_Var_Get(StreamFile, Val(loopc), "move_y2")
        StreamData(loopc).life_counter = General_Var_Get(StreamFile, Val(loopc), "life_counter")
        StreamData(loopc).speed = Val(General_Var_Get(StreamFile, Val(loopc), "Speed"))
        StreamData(loopc).NumGrhs = General_Var_Get(StreamFile, Val(loopc), "NumGrhs")
        temp = General_Var_Get(StreamFile, Val(loopc), "resize")
        StreamData(loopc).grh_resize = IIf((temp = -1), True, False)
        StreamData(loopc).grh_resizex = General_Var_Get(StreamFile, Val(loopc), "rx")
        StreamData(loopc).grh_resizey = General_Var_Get(StreamFile, Val(loopc), "ry")
        
        ReDim StreamData(loopc).grh_list(1 To StreamData(loopc).NumGrhs)
        GrhListing = General_Var_Get(StreamFile, Val(loopc), "Grh_List")
        
        For i = 1 To StreamData(loopc).NumGrhs
            StreamData(loopc).grh_list(i) = General_Field_Read(str(i), GrhListing, ",")
        Next i
        StreamData(loopc).grh_list(i - 1) = StreamData(loopc).grh_list(i - 1)
        
        For ColorSet = 1 To 4
            TempSet = General_Var_Get(StreamFile, Val(loopc), "ColorSet" & ColorSet)
            StreamData(loopc).colortint(ColorSet - 1).r = General_Field_Read(1, TempSet, ",")
            StreamData(loopc).colortint(ColorSet - 1).g = General_Field_Read(2, TempSet, ",")
            StreamData(loopc).colortint(ColorSet - 1).b = General_Field_Read(3, TempSet, ",")
        Next ColorSet
        
        
        frmMain.lstStreamType.AddItem loopc & " - " & StreamData(loopc).Name
    Next loopc
    
    'set list box index to 1st item
    frmMain.lstStreamType.ListIndex = 0
        
End Sub

Public Sub CargarParticulasBinary()
    On Error GoTo CargarParticulasBinary_Err

    Dim streamIndex    As Long
    Dim fileHandle     As Integer
    Dim streamFile     As String
    Dim blockSignature As Long
    Dim blockVersion   As Integer
    Dim blockCount     As Integer

    streamFile = DirInits & PARTICLES_FILE_NAME

    fileHandle = FreeFile()
    Open streamFile For Binary Access Read As #fileHandle

    Get #fileHandle, , TotalStreams
    For streamIndex = 1 To TotalStreams
        Get #fileHandle, , StreamData(streamIndex)
        Call frmMain.lstStreamType.AddItem(streamIndex & " - " & StreamData(streamIndex).Name)
    Next streamIndex

    'Archivo sin bloque de desvanecimiento (formato viejo): todas las particulas quedan con fade 0
    Erase StreamFade

    If Loc(fileHandle) < LOF(fileHandle) Then
        Get #fileHandle, , blockSignature
        If blockSignature = FADE_BLOCK_SIGNATURE Then
            Get #fileHandle, , blockVersion
            If blockVersion = FADE_BLOCK_VERSION Then
                Get #fileHandle, , blockCount
                For streamIndex = 1 To blockCount
                    If streamIndex > TotalStreams Then Exit For
                    Get #fileHandle, , StreamFade(streamIndex)
                Next streamIndex
            End If
        End If
    End If

    Close #fileHandle
    fileHandle = 0

    If TotalStreams > 0 Then frmMain.lstStreamType.ListIndex = 0
    Exit Sub

CargarParticulasBinary_Err:
    If fileHandle <> 0 Then Close #fileHandle
    Call ReportEditorError(Err.Number, Err.Description, "ModLadder.CargarParticulasBinary")
End Sub

Public Function General_Field_Read(ByVal field_pos As Long, ByVal Text As String, ByVal delimiter As String) As String
'*****************************************************************
'Author: Juan Martín Sotuyo Dodero
'Last Modify Date: 11/15/2004
'Gets a field from a delimited string
'*****************************************************************
    Dim i As Long
    Dim LastPos As Long
    Dim CurrentPos As Long
    
    LastPos = 0
    CurrentPos = 0
    
    For i = 1 To field_pos
        LastPos = CurrentPos
        CurrentPos = InStr(LastPos + 1, Text, delimiter, vbBinaryCompare)
    Next i
    
    If CurrentPos = 0 Then
        General_Field_Read = Mid$(Text, LastPos + 1, Len(Text) - LastPos)
    Else
        General_Field_Read = Mid$(Text, LastPos + 1, CurrentPos - LastPos - 1)
    End If
End Function

Public Function General_File_Exists(ByVal file_path As String, ByVal file_type As VbFileAttribute) As Boolean
'*****************************************************************
'Author: Aaron Perkins
'Last Modify Date: 10/07/2002
'Checks to see if a file exists
'*****************************************************************
    If Dir(file_path, file_type) = "" Then
        General_File_Exists = False
    Else
        General_File_Exists = True
    End If
End Function


Public Function IsValidWholeNumber(ByVal inputText As String, ByVal minValue As Double, ByVal maxValue As Double) As Boolean
    On Error GoTo IsValidWholeNumber_Err

    Dim parsedValue As Double

    If Not IsNumeric(inputText) Then Exit Function

    parsedValue = CDbl(inputText)
    If parsedValue <> Fix(parsedValue) Then Exit Function
    If parsedValue < minValue Or parsedValue > maxValue Then Exit Function

    IsValidWholeNumber = True
    Exit Function

IsValidWholeNumber_Err:
    'Un texto que no se puede convertir es simplemente invalido
    IsValidWholeNumber = False
End Function

Public Function IsValidDecimalNumber(ByVal inputText As String, ByVal minValue As Double, ByVal maxValue As Double) As Boolean
    On Error GoTo IsValidDecimalNumber_Err

    Dim parsedValue As Double

    If Not IsNumeric(inputText) Then Exit Function

    parsedValue = CDbl(inputText)
    If parsedValue < minValue Or parsedValue > maxValue Then Exit Function

    IsValidDecimalNumber = True
    Exit Function

IsValidDecimalNumber_Err:
    'Un texto que no se puede convertir es simplemente invalido
    IsValidDecimalNumber = False
End Function


Public Function BuildParticleColor(ByRef colorSet As RGB) As Long
    On Error GoTo BuildParticleColor_Err

    'Mismo orden de canales que el cliente: el azul guardado se dibuja como rojo y viceversa
    BuildParticleColor = ARGB(colorSet.b, colorSet.g, colorSet.r, PARTICLE_ALPHA_OPAQUE)
    Exit Function

BuildParticleColor_Err:
    Call ReportEditorError(Err.Number, Err.Description, "ModLadder.BuildParticleColor")
End Function

Public Function ApplyColorAlpha(ByVal colorValue As Long, ByVal alphaValue As Byte) As Long
    On Error GoTo ApplyColorAlpha_Err

    'Reemplaza el byte alto (alfa) respetando el signo del Long
    If alphaValue > 127 Then
        ApplyColorAlpha = (colorValue And &HFFFFFF) Or ((CLng(alphaValue) - 128) * &H1000000) Or &H80000000
    Else
        ApplyColorAlpha = (colorValue And &HFFFFFF) Or (CLng(alphaValue) * &H1000000)
    End If
    Exit Function

ApplyColorAlpha_Err:
    'Se usa en cada frame: ante un error se devuelve el color sin cambios, sin avisos
    ApplyColorAlpha = colorValue
End Function


Public Function ScaleColorBrightness(ByVal colorValue As Long, ByVal brightness As Byte) As Long
    On Error GoTo ScaleColorBrightness_Err

    Dim redValue   As Long
    Dim greenValue As Long
    Dim blueValue  As Long

    redValue = (colorValue And &HFF0000) \ &H10000
    greenValue = (colorValue And &HFF00&) \ &H100&
    blueValue = colorValue And &HFF&

    ScaleColorBrightness = ARGB(redValue * brightness \ PARTICLE_ALPHA_OPAQUE, _
                                greenValue * brightness \ PARTICLE_ALPHA_OPAQUE, _
                                blueValue * brightness \ PARTICLE_ALPHA_OPAQUE, _
                                PARTICLE_ALPHA_OPAQUE)
    Exit Function

ScaleColorBrightness_Err:
    'Se usa en cada frame: ante un error se devuelve el color sin cambios, sin avisos
    ScaleColorBrightness = colorValue
End Function

Public Function CalculateFadeAlpha(ByVal lifeTotal As Long, ByVal aliveCounter As Long, ByVal fadeInPercent As Byte, ByVal fadeOutPercent As Byte) As Byte
    On Error GoTo CalculateFadeAlpha_Err

    Dim remainingPercent As Single
    Dim elapsedPercent   As Single
    Dim fadeFactor       As Single

    CalculateFadeAlpha = PARTICLE_ALPHA_OPAQUE
    If fadeInPercent = 0 And fadeOutPercent = 0 Then Exit Function
    If lifeTotal <= 0 Then Exit Function
    If aliveCounter < 0 Then aliveCounter = 0

    remainingPercent = aliveCounter * MAX_FADE_PERCENT / lifeTotal
    elapsedPercent = MAX_FADE_PERCENT - remainingPercent
    fadeFactor = 1

    If fadeInPercent > 0 And elapsedPercent < fadeInPercent Then
        fadeFactor = elapsedPercent / fadeInPercent
    ElseIf fadeOutPercent > 0 And remainingPercent < fadeOutPercent Then
        fadeFactor = remainingPercent / fadeOutPercent
    End If

    CalculateFadeAlpha = CByte(fadeFactor * PARTICLE_ALPHA_OPAQUE)
    Exit Function

CalculateFadeAlpha_Err:
    'Se usa en cada frame: ante un error la particula se dibuja opaca, sin avisos
    CalculateFadeAlpha = PARTICLE_ALPHA_OPAQUE
End Function

Public Sub CargarIndices()

    Dim loopc As Long
    Dim i As Long
    Dim GrhListing As String
    Dim TempSet As String
    Dim ColorSet As Long
    Dim TotalIndices As Long
    Dim IndiceFile As String
    IndiceFile = App.Path & "\indices.ini"

    TotalIndices = Val(General_Var_Get(IndiceFile, "INIT", "CANTIDAD"))
    Dim sortedGrhs() As Long

    'fill StreamData array with info from Particles.ini
    If TotalIndices > 0 Then
        ReDim sortedGrhs(1 To TotalIndices) As Long

        For loopc = 1 To TotalIndices
            IndiceData(loopc).IndexGrh = General_Var_Get(IndiceFile, "INDICES", Val(loopc))
            sortedGrhs(loopc) = Val(IndiceData(loopc).IndexGrh)
        Next loopc

        Call SortLongArray(sortedGrhs, 1, TotalIndices)

        For loopc = 1 To TotalIndices
            Call frmMain.lstGrhs.AddItem(CStr(sortedGrhs(loopc)))
        Next loopc
    End If
    
    'set list box index to 1st item
    frmMain.lstStreamType.ListIndex = 0
        
End Sub

Public Sub SortLongArray(ByRef values() As Long, ByVal lowIndex As Long, ByVal highIndex As Long)

    Dim leftIndex  As Long
    Dim rightIndex As Long
    Dim pivotValue As Long
    Dim swapValue  As Long

    If lowIndex >= highIndex Then Exit Sub

    leftIndex = lowIndex
    rightIndex = highIndex
    pivotValue = values((lowIndex + highIndex) \ 2)

    Do While leftIndex <= rightIndex
        Do While values(leftIndex) < pivotValue
            leftIndex = leftIndex + 1
        Loop
        Do While values(rightIndex) > pivotValue
            rightIndex = rightIndex - 1
        Loop
        If leftIndex <= rightIndex Then
            swapValue = values(leftIndex)
            values(leftIndex) = values(rightIndex)
            values(rightIndex) = swapValue
            leftIndex = leftIndex + 1
            rightIndex = rightIndex - 1
        End If
    Loop

    If lowIndex < rightIndex Then Call SortLongArray(values, lowIndex, rightIndex)
    If leftIndex < highIndex Then Call SortLongArray(values, leftIndex, highIndex)

End Sub
