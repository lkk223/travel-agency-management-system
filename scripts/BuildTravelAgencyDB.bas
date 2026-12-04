' ===========================================================================
' TravelAgency Database Auto-Builder for Microsoft Access (VBA)
' ===========================================================================
' HOW TO RUN:
'   1. Create a new blank database in Microsoft Access (e.g. TravelAgency.accdb)
'   2. Press Alt + F11 to open VBA Editor
'   3. Click Insert -> Module
'   4. Paste ALL code from this file into the Module
'   5. Press F5 (or click the green Run arrow) to execute BuildTravelAgencyDB
'   6. After seeing 'Done!', close VBA Editor and press F5 in Access to refresh
' ===========================================================================
Option Compare Database
Option Explicit

Private Sub SetProp(obj As Object, propName As String, propType As Long, propVal As Variant)
    On Error Resume Next
    obj.Properties(propName) = propVal
    If Err.Number <> 0 Then
        Err.Clear
        obj.Properties.Append obj.CreateProperty(propName, propType, propVal)
    End If
    On Error GoTo 0
End Sub

Public Sub BuildTravelAgencyDB()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim rel As DAO.Relation
    Dim qdf As DAO.QueryDef
    Set db = CurrentDb

    ' Clean up existing objects if re-running
    On Error Resume Next
    Dim qNames As Variant, q As Variant
    qNames = Array("_BookingsWithTotal", "_ClientCertificateSource", "Q01_ToursByCountry", _
                   "Q02_VIPOrHighPriceBookings", "Q03_BookingsByCountrySummary", _
                   "Q04_RevenueCrosstabByRegionGender", "Q05_BookingCostCalculation", _
                   "Q06_ToursByCountryParam", "Q07_DuplicateClients", _
                   "Q08_ClientsWithoutBookings", "Q09_MakeVIPClientsTable", "Q10_UpdateEuropeTourPrices")
    For Each q In qNames
        db.QueryDefs.Delete CStr(q)
    Next q
    db.Relations.Delete "FK_Bookings_Clients"
    db.Relations.Delete "FK_Bookings_Tours"
    db.Relations.Delete "FK_Tours_Countries"
    db.TableDefs.Delete "VIPClientsArchive"
    db.TableDefs.Delete "Bookings"
    db.TableDefs.Delete "Tours"
    db.TableDefs.Delete "Clients"
    db.TableDefs.Delete "Countries"
    On Error GoTo 0

    ' ---------------------------------------------------------
    ' 1. CREATE TABLES (with PK, Required Fields, Data Types)
    ' ---------------------------------------------------------
    db.Execute "CREATE TABLE Countries (" & _
               "CountryID COUNTER CONSTRAINT PK_Countries PRIMARY KEY, " & _
               "CountryName TEXT(80) NOT NULL, " & _
               "Region TEXT(50) NOT NULL, " & _
               "VisaRequired YESNO);", dbFailOnError

    db.Execute "CREATE TABLE Clients (" & _
               "ClientID COUNTER CONSTRAINT PK_Clients PRIMARY KEY, " & _
               "FullName TEXT(100) NOT NULL, " & _
               "Gender TEXT(10) NOT NULL, " & _
               "BirthDate DATETIME NOT NULL, " & _
               "Phone TEXT(30), " & _
               "Email TEXT(100) NOT NULL, " & _
               "IsVIP YESNO);", dbFailOnError

    db.Execute "CREATE TABLE Tours (" & _
               "TourID COUNTER CONSTRAINT PK_Tours PRIMARY KEY, " & _
               "TourName TEXT(120) NOT NULL, " & _
               "CountryID LONG NOT NULL, " & _
               "PriceUSD CURRENCY NOT NULL, " & _
               "DurationDays LONG NOT NULL, " & _
               "IsActive YESNO);", dbFailOnError

    db.Execute "CREATE TABLE Bookings (" & _
               "BookingID COUNTER CONSTRAINT PK_Bookings PRIMARY KEY, " & _
               "ClientID LONG NOT NULL, " & _
               "TourID LONG NOT NULL, " & _
               "BookingDate DATETIME NOT NULL, " & _
               "TravelersCount LONG NOT NULL, " & _
               "IsPaid YESNO);", dbFailOnError

    db.TableDefs.Refresh

    ' ---------------------------------------------------------
    ' 2. CONFIGURE LOOKUP COMBO BOXES & DATE VALIDATION RULES
    ' ---------------------------------------------------------
    ' Clients: Gender fixed value list & BirthDate <= Date()
    Set tdf = db.TableDefs("Clients")
    Set fld = tdf.Fields("Gender")
    SetProp fld, "DisplayControl", dbInteger, 111 ' acComboBox
    SetProp fld, "RowSourceType", dbText, "Value List"
    SetProp fld, "RowSource", dbText, """Male"";""Female"""
    SetProp fld, "LimitToList", dbBoolean, True
    Set fld = tdf.Fields("BirthDate")
    fld.ValidationRule = "<=Date()"
    fld.ValidationText = "Birth date cannot be later than today."
    SetProp fld, "Format", dbText, "Short Date"

    ' Tours: CountryID lookup from Countries
    Set tdf = db.TableDefs("Tours")
    Set fld = tdf.Fields("CountryID")
    SetProp fld, "DisplayControl", dbInteger, 111
    SetProp fld, "RowSourceType", dbText, "Table/Query"
    SetProp fld, "RowSource", dbText, "SELECT CountryID, CountryName FROM Countries ORDER BY CountryName;"
    SetProp fld, "BoundColumn", dbInteger, 1
    SetProp fld, "ColumnCount", dbInteger, 2
    SetProp fld, "ColumnWidths", dbText, "0cm;4cm"
    SetProp fld, "LimitToList", dbBoolean, True

    ' Bookings: ClientID & TourID lookups, BookingDate <= Date()
    Set tdf = db.TableDefs("Bookings")
    Set fld = tdf.Fields("ClientID")
    SetProp fld, "DisplayControl", dbInteger, 111
    SetProp fld, "RowSourceType", dbText, "Table/Query"
    SetProp fld, "RowSource", dbText, "SELECT ClientID, FullName FROM Clients ORDER BY FullName;"
    SetProp fld, "BoundColumn", dbInteger, 1
    SetProp fld, "ColumnCount", dbInteger, 2
    SetProp fld, "ColumnWidths", dbText, "0cm;5cm"
    SetProp fld, "LimitToList", dbBoolean, True

    Set fld = tdf.Fields("TourID")
    SetProp fld, "DisplayControl", dbInteger, 111
    SetProp fld, "RowSourceType", dbText, "Table/Query"
    SetProp fld, "RowSource", dbText, "SELECT TourID, TourName FROM Tours ORDER BY TourName;"
    SetProp fld, "BoundColumn", dbInteger, 1
    SetProp fld, "ColumnCount", dbInteger, 2
    SetProp fld, "ColumnWidths", dbText, "0cm;5cm"
    SetProp fld, "LimitToList", dbBoolean, True

    Set fld = tdf.Fields("BookingDate")
    fld.ValidationRule = "<=Date()"
    fld.ValidationText = "Booking date cannot be later than today."
    SetProp fld, "Format", dbText, "Short Date"

    ' ---------------------------------------------------------
    ' 3. CREATE RELATIONSHIPS (Referential Integrity Enforced)
    ' ---------------------------------------------------------
    Set rel = db.CreateRelation("FK_Tours_Countries", "Countries", "Tours", dbRelationUpdateCascade)
    Set fld = rel.CreateField("CountryID")
    fld.ForeignName = "CountryID"
    rel.Fields.Append fld
    db.Relations.Append rel

    Set rel = db.CreateRelation("FK_Bookings_Clients", "Clients", "Bookings", dbRelationUpdateCascade)
    Set fld = rel.CreateField("ClientID")
    fld.ForeignName = "ClientID"
    rel.Fields.Append fld
    db.Relations.Append rel

    Set rel = db.CreateRelation("FK_Bookings_Tours", "Tours", "Bookings", dbRelationUpdateCascade)
    Set fld = rel.CreateField("TourID")
    fld.ForeignName = "TourID"
    rel.Fields.Append fld
    db.Relations.Append rel

    ' ---------------------------------------------------------
    ' 4. INSERT SAMPLE DATA
    ' ---------------------------------------------------------
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (1, 'Italy', 'Europe', True);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (2, 'Japan', 'Asia', True);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (3, 'France', 'Europe', True);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (4, 'Thailand', 'Asia', False);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (5, 'Spain', 'Europe', True);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (6, 'Turkey', 'Europe', False);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (7, 'Canada', 'North America', True);", dbFailOnError
    db.Execute "INSERT INTO Countries (CountryID, CountryName, Region, VisaRequired) VALUES (8, 'Egypt', 'Africa', True);", dbFailOnError

    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (1, 'Emily Johnson', 'Female', #1992-04-15#, '+1-555-0101', 'emily.j@example.com', True);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (2, 'Michael Smith', 'Male', #1988-09-22#, '+1-555-0102', 'm.smith@example.com', False);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (3, 'Sophia Brown', 'Female', #1995-11-03#, '+1-555-0103', 'sophia.b@example.com', True);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (4, 'Daniel Wilson', 'Male', #1985-01-30#, '+1-555-0104', 'd.wilson@example.com', False);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (5, 'Olivia Davis', 'Female', #1998-06-18#, '+1-555-0105', 'olivia.d@example.com', True);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (6, 'James Miller', 'Male', #1990-07-25#, '+1-555-0106', 'j.miller@example.com', False);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (7, 'Emily Johnson', 'Female', #1994-03-10#, '+1-555-0107', 'emily.johnson2@example.com', False);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (8, 'Lucas Anderson', 'Male', #1991-12-05#, '+1-555-0108', 'l.anderson@example.com', True);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (9, 'Chloe Martinez', 'Female', #1997-08-14#, '+1-555-0109', 'chloe.m@example.com', False);", dbFailOnError
    db.Execute "INSERT INTO Clients (ClientID, FullName, Gender, BirthDate, Phone, Email, IsVIP) VALUES (10, 'Ethan Taylor', 'Male', #1989-02-20#, '+1-555-0110', 'ethan.t@example.com', False);", dbFailOnError

    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (1, 'Rome & Venice Classic', 1, 1450.0, 7, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (2, 'Tokyo & Kyoto Express', 2, 2200.0, 9, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (3, 'Paris Romantic Getaway', 3, 1600.0, 5, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (4, 'Phuket Beach Escape', 4, 850.0, 6, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (5, 'Barcelona Art & Food', 5, 1300.0, 6, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (6, 'Istanbul Heritage Week', 6, 950.0, 7, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (7, 'Canadian Rockies Trek', 7, 1950.0, 8, True);", dbFailOnError
    db.Execute "INSERT INTO Tours (TourID, TourName, CountryID, PriceUSD, DurationDays, IsActive) VALUES (8, 'Cairo & Nile Cruise', 8, 1100.0, 7, False);", dbFailOnError

    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (1, 1, 1, #2026-01-12#, 2, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (2, 2, 4, #2026-01-20#, 1, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (3, 3, 2, #2026-02-05#, 2, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (4, 4, 6, #2026-02-18#, 3, False);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (5, 5, 3, #2026-03-10#, 2, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (6, 1, 2, #2026-04-02#, 1, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (7, 6, 5, #2026-04-15#, 2, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (8, 7, 4, #2026-05-08#, 2, False);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (9, 8, 7, #2026-06-11#, 2, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (10, 3, 1, #2026-07-19#, 1, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (11, 5, 5, #2026-08-24#, 3, True);", dbFailOnError
    db.Execute "INSERT INTO Bookings (BookingID, ClientID, TourID, BookingDate, TravelersCount, IsPaid) VALUES (12, 2, 3, #2026-09-14#, 2, True);", dbFailOnError

    ' ---------------------------------------------------------
    ' 5. CREATE ALL 12 QUERIES (2 Intermediate + 10 Required)
    ' ---------------------------------------------------------
    ' Intermediate Query (Helper for Crosstab & Grouped Report)
    Set qdf = db.CreateQueryDef("_BookingsWithTotal", "SELECT Bookings.BookingID, Clients.FullName, Clients.Gender, Clients.IsVIP," & vbCrLf & _
        "       Countries.CountryName, Countries.Region, Tours.TourName," & vbCrLf & _
        "       Bookings.BookingDate, Tours.PriceUSD, Bookings.TravelersCount," & vbCrLf & _
        "       ([Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS TotalPrice," & vbCrLf & _
        "       Bookings.IsPaid" & vbCrLf & _
        "FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)" & vbCrLf & _
        "INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)" & vbCrLf & _
        "INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID;")

    ' Intermediate Query (Parameter Source for Single-Record Certificate Report)
    Set qdf = db.CreateQueryDef("_ClientCertificateSource", "SELECT Clients.ClientID, Clients.FullName, Clients.Gender, Clients.Email," & vbCrLf & _
        "       Clients.IsVIP, Tours.TourName, Countries.CountryName, Bookings.BookingDate" & vbCrLf & _
        "FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)" & vbCrLf & _
        "INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)" & vbCrLf & _
        "INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID" & vbCrLf & _
        "WHERE Clients.ClientID = [Enter Client ID];")

    ' 1. Select Query: Data from Multiple Tables
    Set qdf = db.CreateQueryDef("Q01_ToursByCountry", "SELECT Countries.CountryName, Countries.Region, Tours.TourName," & vbCrLf & _
        "       Tours.PriceUSD, Tours.DurationDays, Countries.VisaRequired" & vbCrLf & _
        "FROM Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID" & vbCrLf & _
        "ORDER BY Countries.CountryName, Tours.TourName;")

    ' 2. Select Query: Logical Operators (AND / OR) in Criteria
    Set qdf = db.CreateQueryDef("Q02_VIPOrHighPriceBookings", "SELECT Clients.FullName, Clients.IsVIP, Tours.TourName, Countries.Region," & vbCrLf & _
        "       Tours.PriceUSD, Bookings.BookingDate" & vbCrLf & _
        "FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)" & vbCrLf & _
        "INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)" & vbCrLf & _
        "INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID" & vbCrLf & _
        "WHERE (Clients.IsVIP = True AND Tours.PriceUSD >= 1200)" & vbCrLf & _
        "   OR (Countries.Region = 'Asia' AND Bookings.IsPaid = True);")

    ' 3. Select Query: Grouping & Aggregation
    Set qdf = db.CreateQueryDef("Q03_BookingsByCountrySummary", "SELECT Countries.CountryName," & vbCrLf & _
        "       Count(Bookings.BookingID) AS TotalBookings," & vbCrLf & _
        "       Sum(Bookings.TravelersCount) AS TotalTravelers," & vbCrLf & _
        "       Avg(Tours.PriceUSD) AS AvgTourPrice" & vbCrLf & _
        "FROM (Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)" & vbCrLf & _
        "INNER JOIN Bookings ON Tours.TourID = Bookings.TourID" & vbCrLf & _
        "GROUP BY Countries.CountryName" & vbCrLf & _
        "ORDER BY Count(Bookings.BookingID) DESC;")

    ' 4. Crosstab Query (Uses Intermediate Query _BookingsWithTotal)
    Set qdf = db.CreateQueryDef("Q04_RevenueCrosstabByRegionGender", "TRANSFORM Sum([_BookingsWithTotal].[TotalPrice]) AS SumOfTotalPrice" & vbCrLf & _
        "SELECT [_BookingsWithTotal].[Region]," & vbCrLf & _
        "       Sum([_BookingsWithTotal].[TotalPrice]) AS TotalRevenue" & vbCrLf & _
        "FROM [_BookingsWithTotal]" & vbCrLf & _
        "GROUP BY [_BookingsWithTotal].[Region]" & vbCrLf & _
        "PIVOT [_BookingsWithTotal].[Gender];")

    ' 5. Query with Calculations (Subtotal & 10% VIP Discount)
    Set qdf = db.CreateQueryDef("Q05_BookingCostCalculation", "SELECT Bookings.BookingID, Clients.FullName, Clients.IsVIP, Tours.TourName," & vbCrLf & _
        "       Tours.PriceUSD, Bookings.TravelersCount," & vbCrLf & _
        "       ([Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS SubtotalUSD," & vbCrLf & _
        "       IIf([Clients].[IsVIP]=True, Round([Tours].[PriceUSD]*[Bookings].[TravelersCount]*0.9, 2)," & vbCrLf & _
        "           [Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS FinalAmountUSD" & vbCrLf & _
        "FROM (Clients INNER JOIN Bookings ON Clients.ClientID = Bookings.ClientID)" & vbCrLf & _
        "INNER JOIN Tours ON Tours.TourID = Bookings.TourID;")

    ' 6. Parameter Query (Prompts User for Country Name)
    Set qdf = db.CreateQueryDef("Q06_ToursByCountryParam", "SELECT Countries.CountryName, Tours.TourName, Tours.PriceUSD, Tours.DurationDays" & vbCrLf & _
        "FROM Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID" & vbCrLf & _
        "WHERE Countries.CountryName = [Enter Country Name];")

    ' 7. Find Duplicates Query (Clients with Same FullName)
    Set qdf = db.CreateQueryDef("Q07_DuplicateClients", "SELECT Clients.FullName, Clients.ClientID, Clients.BirthDate, Clients.Email" & vbCrLf & _
        "FROM Clients" & vbCrLf & _
        "WHERE Clients.FullName In (" & vbCrLf & _
        "    SELECT Tmp.FullName FROM Clients AS Tmp" & vbCrLf & _
        "    GROUP BY Tmp.FullName HAVING Count(*) > 1" & vbCrLf & _
        ")" & vbCrLf & _
        "ORDER BY Clients.FullName;")

    ' 8. Find Unmatched Query (Clients with No Bookings)
    Set qdf = db.CreateQueryDef("Q08_ClientsWithoutBookings", "SELECT Clients.ClientID, Clients.FullName, Clients.Email, Clients.Phone" & vbCrLf & _
        "FROM Clients LEFT JOIN Bookings ON Clients.ClientID = Bookings.ClientID" & vbCrLf & _
        "WHERE Bookings.ClientID Is Null;")

    ' 9. Make-Table Query (Creates VIPClientsArchive Table)
    Set qdf = db.CreateQueryDef("Q09_MakeVIPClientsTable", "SELECT Clients.ClientID, Clients.FullName, Clients.Gender, Clients.Email, Clients.Phone" & vbCrLf & _
        "INTO VIPClientsArchive" & vbCrLf & _
        "FROM Clients" & vbCrLf & _
        "WHERE Clients.IsVIP = True;")

    ' 10. Update Query (Increases Active Europe Tour Prices by 5%)
    Set qdf = db.CreateQueryDef("Q10_UpdateEuropeTourPrices", "UPDATE Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID" & vbCrLf & _
        "SET Tours.PriceUSD = Round([Tours].[PriceUSD]*1.05, 2)" & vbCrLf & _
        "WHERE Countries.Region = 'Europe' AND Tours.IsActive = True;")

    Application.RefreshDatabaseWindow
    MsgBox "Done! All 4 tables, relationships, sample data, and 12 queries have been created!", vbInformation, "TravelAgency Builder"
End Sub