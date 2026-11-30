Attribute VB_Name = "Mod_Declaraciones"
Option Explicit
Public MostrarBody As Boolean
Public ParticulasCentradas As Boolean
Public DataChanged As Boolean
Public CurStreamFile As String
Public GraficosTotales As Long

Public userX As Integer
Public userY As Integer

Public Fondo As Byte

Public DirGraficos As String
Public DirInits As String

Rem Particle Groups
Public Const MAX_STREAMS           As Integer = 500
Public Const PARTICLES_FILE_NAME   As String = "Particles.ind"
Public Const TEMP_FILE_EXTENSION   As String = ".tmp"
Public Const BACKUP_FILE_EXTENSION As String = ".bak"
Public Const FIRST_COLOR_SET_INDEX As Long = 0
Public Const LAST_COLOR_SET_INDEX  As Long = 3
Public Const COLOR_CHANNEL_MAX     As Long = 255

Public Const MIN_FRICTION          As Double = 1
Public Const MIN_PARTICLE_COUNT    As Double = 1
Public Const MAX_PARTICLE_COUNT    As Double = 300
Public Const LONG_MIN_VALUE        As Double = -2147483648#
Public Const LONG_MAX_VALUE        As Double = 2147483647#
Public Const INTEGER_MIN_VALUE     As Double = -32768#
Public Const INTEGER_MAX_VALUE     As Double = 32767#
Public Const SINGLE_MIN_VALUE      As Double = -3.402823E+38
Public Const SINGLE_MAX_VALUE      As Double = 3.402823E+38
Public Const COLOR_INVALID_INPUT   As Long = &HC0C0FF

Public Const PARTICLE_ALPHA_OPAQUE       As Byte = 255
Public Const SPIN_SPEED_DIVISOR          As Single = 5
Public Const FULL_ROTATION_DEGREES       As Single = 360
Public Const MIN_LIVE_PARTICLES_IN_GROUP As Integer = 2

Public Const FADE_BLOCK_SIGNATURE        As Long = &H45444146
Public Const FADE_BLOCK_VERSION          As Integer = 1
Public Const MIN_FADE_PERCENT            As Double = 0
Public Const MAX_FADE_PERCENT            As Double = 100

Public Const MILLISECONDS_PER_SECOND     As Double = 1000
Public Const PREVIEW_TARGET_FPS          As Double = 60
Public Const PREVIEW_FRAME_TIME_MS       As Double = MILLISECONDS_PER_SECOND / PREVIEW_TARGET_FPS
Public Const FRAME_SLEEP_MARGIN_MS       As Double = 2
Public Const TIMER_RESOLUTION_MS         As Long = 1

Public Const MINIMIZED_SLEEP_MS          As Long = 10
Public Const SCREEN_QUAD_WIDTH           As Single = 800
Public Const SCREEN_QUAD_HEIGHT          As Single = 600

Public TotalStreams As Integer
Public StreamData(1 To MAX_STREAMS) As Stream
Public StreamFade(1 To MAX_STREAMS) As StreamFadeData

'RGB Type
Public Type RGB
    r As Long
    g As Long
    b As Long
End Type

Public Type Stream
    Name As String
    NumOfParticles As Long
    NumGrhs As Long
    id As Long
    x1 As Long
    y1 As Long
    x2 As Long
    y2 As Long
    angle As Long
    vecx1 As Long
    vecx2 As Long
    vecy1 As Long
    vecy2 As Long
    life1 As Long
    life2 As Long
    friction As Long
    spin As Byte
    spin_speedL As Single
    spin_speedH As Single
    AlphaBlend As Byte
    gravity As Byte
    grav_strength As Long
    bounce_strength As Long
    XMove As Byte
    YMove As Byte
    move_x1 As Long
    move_x2 As Long
    move_y1 As Long
    move_y2 As Long
    grh_list() As Long
    colortint(0 To 3) As RGB
    speed As Single
    life_counter As Long
    grh_resize As Boolean
    grh_resizex As Integer
    grh_resizey As Integer
End Type


'Desvanecimiento de cada particula, en porcentaje de su vida. Se guarda en un bloque aparte al final de Particles.ind
Public Type StreamFadeData
    fade_in  As Byte
    fade_out As Byte
End Type

''
'The main timer of the game.
Public MainTimer As New clsTimer







Public NoRes As Boolean 'no cambiar la resolucion









Public Connected As Boolean 'True when connected to server
Public DownloadingMap As Boolean 'Currently downloading a map from server
Public UserMap As Integer

'Control
Public prgRun As Boolean 'When true the program ends

Public IPdelServidor As String
Public PuertoDelServidor As String

'
'********** FUNCIONES API ***********
'

Public Declare Function GetTickCount Lib "kernel32" () As Long

'para escribir y leer variables
Public Declare Function writeprivateprofilestring Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationname As String, ByVal lpKeyname As Any, ByVal lpString As String, ByVal lpFileName As String) As Long
Public Declare Function getprivateprofilestring Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationname As String, ByVal lpKeyname As Any, ByVal lpdefault As String, ByVal lpreturnedstring As String, ByVal nsize As Long, ByVal lpFileName As String) As Long

'Teclado
Public Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Public Declare Function GetAsyncKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer

Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function timeBeginPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long
Public Declare Function timeEndPeriod Lib "winmm.dll" (ByVal uPeriod As Long) As Long

'Para ejecutar el Internet Explorer para el manual
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

'Lista de cabezas
Public Type tIndiceCabeza
    Head(1 To 4) As Integer
End Type

Public Type tIndiceCuerpo
    Body(1 To 4) As Integer
    HeadOffsetX As Integer
    HeadOffsetY As Integer
End Type

Public Type tIndiceFx
    Animacion As Integer
    OffsetX As Integer
    OffsetY As Integer
End Type
