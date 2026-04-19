Option Explicit

' =========================
' VARIABLES GLOBALES SESSION
' =========================
Public conn As Object
Public currentUserID As Integer
Public currentUserNom As String
Public currentUserRole As String
Public isAuthenticated As Boolean

' =========================
' CONNEXION DB
' =========================
Sub ConnectDB()

    Set conn = CreateObject("ADODB.Connection")
    
    conn.ConnectionString = "Driver={PostgreSQL Unicode};" & _
                            "Server=localhost;" & _
                            "Port=5432;" & _
                            "Database=logistique;" & _
                            "Uid=postgres;" & _
                            "Pwd=1234;"
    
    conn.Open

End Sub

' =========================
' HASH SIMPLE (OPTIONNEL)
' =========================
Function HashPassword(pwd As String) As String
    '  Version simple (pour production utiliser SHA256 via API)
    HashPassword = pwd
End Function

' =========================
' LOGIN UTILISATEUR
' =========================
Function LoginUser(email As String, password As String) As Boolean

    Dim rs As Object
    Dim sql As String
    
    Set rs = CreateObject("ADODB.Recordset")
    
    sql = "SELECT id, nom, role FROM logistique.utilisateurs " & _
          "WHERE email = '" & email & "' " & _
          "AND mot_de_passe = '" & HashPassword(password) & "'"
    
    rs.Open sql, conn
    
    If Not rs.EOF Then
        
        currentUserID = rs.Fields("id").Value
        currentUserNom = rs.Fields("nom").Value
        currentUserRole = rs.Fields("role").Value
        isAuthenticated = True
        
        MsgBox "Bienvenue " & currentUserNom & " (" & currentUserRole & ")", vbInformation
        
        LoginUser = True
        
        Call LogAction("Connexion utilisateur : " & currentUserNom)
        
    Else
        MsgBox "Email ou mot de passe incorrect", vbCritical
        LoginUser = False
    End If
    
    rs.Close

End Function

' =========================
' LOGOUT
' =========================
Sub LogoutUser()

    If isAuthenticated = True Then
        Call LogAction("Déconnexion utilisateur : " & currentUserNom)
    End If

    currentUserID = 0
    currentUserNom = ""
    currentUserRole = ""
    isAuthenticated = False
    
    MsgBox "Déconnecté", vbInformation

End Sub

' =========================
' CREER UTILISATEUR
' =========================
Sub CreateUser(nom As String, email As String, password As String, role As String)

    Dim sql As String
    
    sql = "INSERT INTO logistique.utilisateurs (nom, email, mot_de_passe, role) VALUES (" & _
          "'" & nom & "', '" & email & "', '" & HashPassword(password) & "', '" & role & "')"
    
    conn.Execute sql
    
    MsgBox "Utilisateur créé !"

End Sub

' =========================
' VERIFICATION ROLE (SECURITE)
' =========================
Function CheckAccess(requiredRole As String) As Boolean

    If isAuthenticated = False Then
        MsgBox "Veuillez vous connecter", vbExclamation
        CheckAccess = False
        Exit Function
    End If
    
    If currentUserRole <> requiredRole Then
        MsgBox "Accès refusé !", vbCritical
        CheckAccess = False
    Else
        CheckAccess = True
    End If

End Function

' =========================
' AUDIT LOG
' =========================
Sub LogAction(actionUser As String)

    Dim sql As String
    
    sql = "INSERT INTO logistique.audit_logs (utilisateur_id, action) VALUES (" & _
          currentUserID & ", '" & actionUser & "')"
    
    conn.Execute sql

End Sub

' =========================
' INTERFACE LOGIN (EXCEL)
' =========================
Sub InterfaceLogin()

    Dim email As String
    Dim password As String
    
    Call ConnectDB
    
    email = InputBox("Email :")
    password = InputBox("Mot de passe :")
    
    If LoginUser(email, password) = True Then
        Sheets("Dashboard").Activate
    End If

End Sub

' =========================
' PROTECTION ACTION (EXEMPLE)
' =========================
Sub AjouterProduitSecure()

    If CheckAccess("admin") = False Then Exit Sub
    
    Dim sql As String
    
    sql = "INSERT INTO logistique.produits (nom, categorie_id, poids, valeur, code_hs) VALUES (" & _
          "'Laptop Pro', 1, 2.0, 1500, '8471')"
    
    conn.Execute sql
    
    Call LogAction("Ajout produit")
    
    MsgBox "Produit ajouté !"

End Sub

' =========================
' AUTO LOGIN AU DEMARRAGE
' =========================
Sub AutoStart()

    Call InterfaceLogin

End Sub
