-- =========================================================
-- TravelAgency Microsoft Access SQL Queries (All 12)
-- =========================================================

-- [_BookingsWithTotal] - Intermediate Query (Helper for Crosstab & Grouped Report)
SELECT Bookings.BookingID, Clients.FullName, Clients.Gender, Clients.IsVIP,
       Countries.CountryName, Countries.Region, Tours.TourName,
       Bookings.BookingDate, Tours.PriceUSD, Bookings.TravelersCount,
       ([Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS TotalPrice,
       Bookings.IsPaid
FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)
INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)
INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID;

-- [_ClientCertificateSource] - Intermediate Query (Parameter Source for Single-Record Certificate Report)
SELECT Clients.ClientID, Clients.FullName, Clients.Gender, Clients.Email,
       Clients.IsVIP, Tours.TourName, Countries.CountryName, Bookings.BookingDate
FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)
INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)
INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID
WHERE Clients.ClientID = [Enter Client ID];

-- [Q01_ToursByCountry] - 1. Select Query: Data from Multiple Tables
SELECT Countries.CountryName, Countries.Region, Tours.TourName,
       Tours.PriceUSD, Tours.DurationDays, Countries.VisaRequired
FROM Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID
ORDER BY Countries.CountryName, Tours.TourName;

-- [Q02_VIPOrHighPriceBookings] - 2. Select Query: Logical Operators (AND / OR) in Criteria
SELECT Clients.FullName, Clients.IsVIP, Tours.TourName, Countries.Region,
       Tours.PriceUSD, Bookings.BookingDate
FROM ((Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)
INNER JOIN Bookings ON Tours.TourID = Bookings.TourID)
INNER JOIN Clients ON Clients.ClientID = Bookings.ClientID
WHERE (Clients.IsVIP = True AND Tours.PriceUSD >= 1200)
   OR (Countries.Region = 'Asia' AND Bookings.IsPaid = True);

-- [Q03_BookingsByCountrySummary] - 3. Select Query: Grouping & Aggregation
SELECT Countries.CountryName,
       Count(Bookings.BookingID) AS TotalBookings,
       Sum(Bookings.TravelersCount) AS TotalTravelers,
       Avg(Tours.PriceUSD) AS AvgTourPrice
FROM (Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID)
INNER JOIN Bookings ON Tours.TourID = Bookings.TourID
GROUP BY Countries.CountryName
ORDER BY Count(Bookings.BookingID) DESC;

-- [Q04_RevenueCrosstabByRegionGender] - 4. Crosstab Query (Uses Intermediate Query _BookingsWithTotal)
TRANSFORM Sum([_BookingsWithTotal].[TotalPrice]) AS SumOfTotalPrice
SELECT [_BookingsWithTotal].[Region],
       Sum([_BookingsWithTotal].[TotalPrice]) AS TotalRevenue
FROM [_BookingsWithTotal]
GROUP BY [_BookingsWithTotal].[Region]
PIVOT [_BookingsWithTotal].[Gender];

-- [Q05_BookingCostCalculation] - 5. Query with Calculations (Subtotal & 10% VIP Discount)
SELECT Bookings.BookingID, Clients.FullName, Clients.IsVIP, Tours.TourName,
       Tours.PriceUSD, Bookings.TravelersCount,
       ([Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS SubtotalUSD,
       IIf([Clients].[IsVIP]=True, Round([Tours].[PriceUSD]*[Bookings].[TravelersCount]*0.9, 2),
           [Tours].[PriceUSD]*[Bookings].[TravelersCount]) AS FinalAmountUSD
FROM (Clients INNER JOIN Bookings ON Clients.ClientID = Bookings.ClientID)
INNER JOIN Tours ON Tours.TourID = Bookings.TourID;

-- [Q06_ToursByCountryParam] - 6. Parameter Query (Prompts User for Country Name)
SELECT Countries.CountryName, Tours.TourName, Tours.PriceUSD, Tours.DurationDays
FROM Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID
WHERE Countries.CountryName = [Enter Country Name];

-- [Q07_DuplicateClients] - 7. Find Duplicates Query (Clients with Same FullName)
SELECT Clients.FullName, Clients.ClientID, Clients.BirthDate, Clients.Email
FROM Clients
WHERE Clients.FullName In (
    SELECT Tmp.FullName FROM Clients AS Tmp
    GROUP BY Tmp.FullName HAVING Count(*) > 1
)
ORDER BY Clients.FullName;

-- [Q08_ClientsWithoutBookings] - 8. Find Unmatched Query (Clients with No Bookings)
SELECT Clients.ClientID, Clients.FullName, Clients.Email, Clients.Phone
FROM Clients LEFT JOIN Bookings ON Clients.ClientID = Bookings.ClientID
WHERE Bookings.ClientID Is Null;

-- [Q09_MakeVIPClientsTable] - 9. Make-Table Query (Creates VIPClientsArchive Table)
SELECT Clients.ClientID, Clients.FullName, Clients.Gender, Clients.Email, Clients.Phone
INTO VIPClientsArchive
FROM Clients
WHERE Clients.IsVIP = True;

-- [Q10_UpdateEuropeTourPrices] - 10. Update Query (Increases Active Europe Tour Prices by 5%)
UPDATE Countries INNER JOIN Tours ON Countries.CountryID = Tours.CountryID
SET Tours.PriceUSD = Round([Tours].[PriceUSD]*1.05, 2)
WHERE Countries.Region = 'Europe' AND Tours.IsActive = True;

