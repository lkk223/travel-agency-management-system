# Travel Agency Management System (Microsoft Access)

A relational desktop database application built with **Microsoft Access** for managing travel destinations, clients, tour packages, and customer bookings.

## Repository Structure

```text
.
├── TravelAgency.accdb            # Finished Microsoft Access database application
├── sql/
│   └── queries.sql               # All 12 Access SQL queries (2 helper + 10 core)
├── scripts/
│   └── BuildTravelAgencyDB.bas   # VBA module to recreate tables, relations, sample data & queries
├── data/
│   ├── Countries.xlsx            # Sample destination data
│   ├── Clients.xlsx              # Sample client records
│   ├── Tours.xlsx                # Sample tour packages
│   └── Bookings.xlsx             # Sample booking records
├── .gitignore
└── README.md
```

## Database Schema

The database is normalized into 4 related tables with enforced **Referential Integrity**:

| Table | Primary Key | Foreign Keys | Key Features |
| :--- | :--- | :--- | :--- |
| `Countries` | `CountryID` | — | Stores destination countries, regions, and `VisaRequired` (Yes/No boolean) |
| `Clients` | `ClientID` | — | Fixed value list (`Gender`: Male/Female), date validation (`BirthDate <= Date()`), `IsVIP` toggle |
| `Tours` | `TourID` | `CountryID` → `Countries` | Lookup combo box for country, pricing (`PriceUSD`), duration, and active status |
| `Bookings` | `BookingID` | `ClientID` → `Clients`, `TourID` → `Tours` | Lookup combo boxes for client & tour, date validation (`BookingDate <= Date()`), `IsPaid` toggle |

## Implemented Queries

| Query Name | Type | Description |
| :--- | :--- | :--- |
| `_BookingsWithTotal` | Helper Query | Joins all 4 tables and computes booking `TotalPrice` for downstream reporting & crosstab |
| `_ClientCertificateSource` | Helper Query | Parameterized data source (`[Enter Client ID]`) for single-client certificates |
| `Q01_ToursByCountry` | Select (Multi-Table) | Lists tours alongside country, region, price, duration, and visa requirements |
| `Q02_VIPOrHighPriceBookings` | Select (Logical `AND`/`OR`) | Filters VIP high-value bookings or paid bookings in Asia |
| `Q03_BookingsByCountrySummary` | Select (Grouping) | Aggregates total bookings, travelers, and average tour price per country |
| `Q04_RevenueCrosstabByRegionGender` | Crosstab | Summarizes total booking revenue by region (rows) and client gender (columns) |
| `Q05_BookingCostCalculation` | Calculated | Computes subtotal and 10% VIP-discounted final amount |
| `Q06_ToursByCountryParam` | Parameter | Prompts user for a country name (`[Enter Country Name]`) and lists matching tours |
| `Q07_DuplicateClients` | Find Duplicates | Identifies client records sharing the same `FullName` |
| `Q08_ClientsWithoutBookings` | Find Unmatched | Lists registered clients who have not yet made a booking |
| `Q09_MakeVIPClientsTable` | Make-Table | Exports all VIP clients into a standalone `VIPClientsArchive` table |
| `Q10_UpdateEuropeTourPrices` | Update | Increases prices of active European tours by 5% |

## Forms & Reports

* **Navigation Hub (`MainMenuForm`)**: Startup menu with buttons to launch all forms, queries, reports, and close the application.
* **Data Entry Forms**: `CountriesForm`, `ToursForm`, `BookingsForm`, and `ClientsForm` (with a read-only `BookingsSubform`). Primary keys are hidden and date inputs are validated (`<=Date()`).
* **Grouped Summary Report (`BookingsSummaryReport`)**: Grouped by country with running list numbering (`=1`, Over All) and calculated totals.
* **Parameterized Certificate (`ClientCertificateReport`)**: Prompts for `[Enter Client ID]` and generates an appreciation certificate for that client.

## How to Open & Use

1. Download `TravelAgency.accdb` on a Windows machine with **Microsoft Access** installed.
2. Double-click `TravelAgency.accdb` to launch directly into `MainMenuForm` (the Navigation Pane is hidden by default for end-user mode, with no password set).
3. To inspect or edit underlying tables, queries, forms, and reports, **hold down the `Shift` key while double-clicking** the file (or press `F11` after opening).
