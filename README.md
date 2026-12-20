# Hotel Booking Dashboard

An Excel workbook that turns a hotel's booking records into a small analytics pack: a raw data sheet, a sheet of pivot tables that answer three business questions, and a one-page dashboard of charts.

The project is a spreadsheet exercise end to end: prepare the export, derive the fields the questions need, answer them with pivot tables, then present the answers as charts.

## What is in the repo

| File | What it is |
| --- | --- |
| `hotel_booking.xlsx` | The whole project: data, pivot tables and dashboard |

## The data sheet

`hotel_booking` holds 16,383 bookings and 50 columns: 34 fields from the original booking records plus 16 calculated columns.

- All 16,383 rows are Resort Hotel bookings, so the workbook is a single-hotel extract.
- Arrival years: 2015 (5,432 bookings), 2016 (6,607), 2017 (4,344).
- Guests come from 87 countries. The largest markets are Portugal (9,612), the United Kingdom (1,954), Spain (1,497), Ireland (747) and Germany (423).
- 65.6% of the bookings were cancelled (10,749 of 16,383).
- The `Revenue per Booking` column adds up to 8,279,734.59 across the whole file.

### Source columns (34)

| Group | Columns |
| --- | --- |
| Booking | `Booking_1d`, `is_canceled`, `lead_time`, `booking_changes`, `days_in_waiting_list` |
| Arrival and stay | `arrival_date_year`, `arrival_date_month`, `arrival_date_week_number`, `arrival_date_day_of_month`, `stays_in_weekend_nights`, `stays_in_week_nights` |
| Guests | `adults`, `children`, `babies`, `is_repeated_guest`, `previous_cancellations`, `previous_bookings_not_canceled` |
| Room and board | `meal`, `reserved_room_type`, `assigned_room_type`, `deposit_type`, `required_car_parking_spaces`, `total_of_special_requests` |
| Channel | `country`, `market_segment`, `distribution_channel`, `agent`, `company`, `customer_type` |
| Price and status | `adr`, `reservation_status`, `reservation_status_date` |
| Guest details | `name`, `email`, `phone-number`, `credit_card` |

### Calculated columns (16)

| Column | How it is built |
| --- | --- |
| `Arrival_Date` | `DATE(year, month, day)` |
| `Total Stay Nights` | weekend nights + week nights |
| `Guest Type` | Single / Couple / Family from the adult count |
| `Arrival date` | `DATEVALUE(day & month & year)` |
| `Payment Risk` | deposit type "No Deposit" gives High Risk, anything else Low Risk |
| `Total Guests` | adults + children + babies |
| `Revenue per Booking` | `adr` x total stay nights |
| `Booking Status` | `reservation_status` "Check-Out" gives Not Cancelled, otherwise Cancelled |
| `Lead Time Category` | 90+ days Long, 30-89 days Medium, under 30 days Short |
| `Guest Nationality Type` | Portugal gives Local, everything else International |
| `Cancellation History Status` | previous cancellations above zero gives YES, otherwise NO |
| `Revenue Per Guest` | revenue per booking / total guests |
| `Booking Directness` | no agent and no company gives Direct, otherwise Agent/Company |

## The pivot table sheet

`Pivot Table` holds six pivot tables over the data sheet. The three named ones:

1. **Which hotel generates the highest revenue?** Resort Hotel, 8,279,734.59. The extract holds one hotel, so this pivot confirms the total rather than comparing properties.
2. **Which market segment has the highest cancellation rate?** Online TA 77.9%, Groups 71.9%, Complementary 62.7%, Direct 45.2%, Offline TA/TO 44.9%, Corporate 34.2%, against 65.6% overall. Bookings that come through online travel agents cancel almost twice as often as corporate bookings.
3. **Which month has the highest number of bookings?** July with 2,609 bookings, then August with 2,549, against a January low of 447.

The other three pivots break bookings down by country (PRT 9,612, GBR 1,954, ESP 1,497, IRL 747, DEU 423), split revenue by booking status (5,736,028.76 cancelled against 2,543,705.83 not cancelled), and count bookings by month.

## The dashboard sheet

`Dashboard` is one page built on the pivots, with slicers to filter it:

- Monthly Booking Trend
- Revenue by Guest Type
- Cancellation Rate by Market Segment
- Top 5 Countries by Bookings
- headline cards for total bookings and total revenue

## How to open it

1. Open `hotel_booking.xlsx` in Excel (2021 or Microsoft 365) or LibreOffice Calc.
2. The pivot tables and charts live on their own sheets. After changing anything on the data sheet, use Data -> Refresh All so the pivots pick it up.
3. The slicers need Excel; LibreOffice draws the charts but not the slicer controls.
4. The `agent` column is resolved with `XLOOKUP`, so Excel 2021/365 is needed. Older Excel shows `#NAME?` in that column, and the workbook still opens.

## Data quality notes

- The four guest-detail columns (`name`, `email`, `phone-number`, `credit_card`) are set to `REDACTED` in this public copy. The sheet structure, the pivot tables and the dashboard are untouched, and no analysis uses those fields.
- `Arrival_Date` is empty for every row: it calls `DATE()` with the month stored as text ("July"), which returns `#VALUE!`. The `Arrival date` column uses `DATEVALUE()` and works, and it is the date column the pivots use.
- `Booking Status` values are stored with a leading space (" Cancelled"), which matters when filtering or matching on that column.
- 7 rows have no `Revenue Per Guest` because their guest count is zero.
- `Booking Directness` holds 0 for 16,310 rows and "Agent/Company" for 73, so the pivot built on it splits almost everything into one bucket. Recalculating that column in Excel fills in the Direct / Agent labels.
