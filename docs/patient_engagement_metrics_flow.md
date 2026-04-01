# Patient Engagement (Short Notes)

## 1) Headline metrics ka source
Patient Engagement sheet ke top 3 numbers isi exact SQL logic se aate hain:

```sql
SELECT
    COUNT(DISTINCT patient_id) AS patients_outreached,
    COUNT(DISTINCT CASE WHEN call_status = 'connected' THEN patient_id END) AS connected,
    COUNT(DISTINCT CASE WHEN call_reason = 'visited' THEN patient_id END) AS completed,
    COUNT(DISTINCT CASE WHEN call_reason = 'booking' THEN patient_id END) AS bookings
FROM call_history ch
WHERE (ch.created_at AT TIME ZONE 'Asia/Kolkata')::date BETWEEN start_date AND end_date;
```

## 2) Sheet me kya show hota hai
- `Unique Patient Outreach` = `patients_outreached`
- `Total Patient Educated (Connected)` = `connected`
- `Not Connected` = `patients_outreached - connected`

`Total Opportunities` row hata diya gaya hai.

## 3) Actionable section ka logic (same as current script)
- Har actionable ke liye latest patient row li jati hai.
- `Unique Patients Outreached by Actionable` = unique patient count
- `Unique Patients Educated (Connected)` = connected unique patients
- `Not Connected` = outreach - connected
- Connected breakup:
  - `Completed` (visited)
  - `Bookings` (booking)
  - `Follow Up`
  - `Not Interested`
- `Care Impact Rate` = `(Completed + Bookings) / Connected`
- `Total Pending Opportunities` pending rules se calculate hota hai.

## 4) Kaunsi sheets pe apply hota hai
- `Patient Engagement`
- `Patient Engagement Combined`
- `Patient Engagement ARF`

