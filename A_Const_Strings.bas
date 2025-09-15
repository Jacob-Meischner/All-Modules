Attribute VB_Name = "A_Const_Strings"
Public Const PTC As String = "PTC"
Public Const PEC As String = "PEC"
Public Const NTC As String = "NTC"
Public Const NEC As String = "NEC"
Public Const pathPTC As String = "Path-PTC"
Public Const pathPEC As String = "Path-PEC"
Public Const pathNTC As String = "Path-NTC"
Public Const pathNEC As String = "Path-NEC"
Public Const amrPTC As String = "AMR-PTC"
Public Const amrPEC As String = "AMR-PEC"
Public Const amrNTC As String = "AMR-NTC"
Public Const amrNEC As String = "AMR-NEC"
Public Const sampleSTRG As String = "Sample Name"
Public Const targetSTRG As String = "Target Name"
Public Const crtSTRG As String = "Crt"
Public Const crtSDSTRG As String = "Crt SD"
Public Const cqconfSTRG As String = "Cq Conf"
Public Const roxSTRG As String = "ROX Signal"
Public isExit As Boolean
     'RERUN SHEET NAMES/PATHS
Public Property Get rrFilePath() As String
    rrFilePath = "X:\Resulting\Open Array\Wound\" & MonthName(Month(Now)) & " " & Year(Date) & " - Wound Rerun Sheet.xlsx"
End Property
Public Property Get rrFileName() As String
    rrFileName = MonthName(Month(Now)) & " " & Year(Date) & " - Wound Rerun Sheet.xlsx"
End Property
     'RACKING EXCEL FILES
Property Get LigoExportsPath() As String
     LigoExportsPath = "X:\(17) Wound OpenArray\(1) Wound OpenArray - Ligo Exports"
End Property
     '384 FILE LOCATION
Property Get File384Path() As String
     File384Path = "D:\Users\INSTR-ADMIN.REDITUSLABS\Desktop\384-Well"
End Property
     'QUANTSTUDIO RUN FILES - TO BE ANALYZED
Property Get RunFilePath() As String
     RunFilePath = "X:\Exports\Wound OpenArray"    '"C:\Users\j.meischner\Desktop\Wound Test Files\"       'Open QS run files to be analyzed
End Property
     'RESULT FILE LOCATION PATHS
Property Get AnalysisResultsPath() As String
     AnalysisResultsPath = "X:\Analysis Results\"            'Ligo Result File Path
End Property
Property Get DuplicateResultFileLoc() As String
     DuplicateResultFileLoc = "X:\Resulting\Open Array\Wound\Duplicate LigoExports Files\"      'duplicate ligo exports file
End Property

