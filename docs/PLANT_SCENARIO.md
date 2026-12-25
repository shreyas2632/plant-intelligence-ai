# Plant scenario

PH01 is a fictional solid-dose plant with 150 employees. It makes five generic tablets in 10 x 10 blister cartons.

| Product | Route | Batch, tablets | Film coated |
|---|---|---|---|
| Metformin HCl Tablets 500 mg | Wet Granulation | 645,000 | Yes |
| Paracetamol Tablets 500 mg | Wet Granulation | 700,000 | No |
| Amlodipine Tablets 5 mg | Direct Compression | 1,000,000 | No |
| Atorvastatin Tablets 20 mg | Wet Granulation | 1,000,000 | Yes |
| Losartan Potassium Tablets 50 mg | Direct Compression | 1,000,000 | Yes |

**Process:** dispensing, granulation, drying, blending, compression, coating, packing, testing, release, dispatch. Direct compression products skip granulation and drying. Uncoated products skip coating.

**Equipment:** 30 assets. These are 2 dispensing booths, 2 granulators, 2 dryers, 2 blenders, 3 presses, 2 coaters, 3 blister lines, 4 air handlers, 2 chillers, 2 air compressors, a water system, a boiler, a generator and 3 laboratory instruments.

**Working time:** three shifts, Monday 06:00 to Sunday 06:00. Closed on Sundays, listed holidays and 25 to 31 March each year for shutdown.

# Assumptions to check before relying on them

- Prices, pay, utility rates, machine ratings, failure rates and yields are invented. They were chosen to be plausible, not taken from a real plant.
- Formulas are illustrative and must never be used to make a medicine.
- Limits such as assay 95 to 105% and dissolution of at least 80% are typical in style. They are not copied from a pharmacopoeia or a registered product.
- Employee pay rises once a year. Maintenance labour is paid through payroll, so order cost covers parts and outside service only.
- Conversion cost is shared between batches by machine run hours in the month the batch started.

# Limitations

- The plant starts on 1 April 2024 with raw material stock but no finished stock or work in progress. The first two weeks are a ramp-up, so leave April 2024 out of trends.
- Batches are scheduled one after another without filling small gaps, so machines show slightly more idle time than an optimised plant.
- Tax, bank accounts and a general ledger are not modelled.
- Batch records are simplified. GMP, EU GMP, 21 CFR Part 11 and ALCOA+ shaped the fields, such as who did what, when, limits, reasons for change and signed decisions. The data does not show compliance with any of them.
- Only one plant is modelled. Five plants would need new settings and shared codes.
- Most machines have spare capacity: blenders sit idle about 80% of working time and presses about 47%. Packaging is the bottleneck.
- Finished tablets are tested only after packing. Many plants also test bulk tablets first.
- Some breakdown and changeover hours are counted in quarter hours, so hours can differ slightly from the exact start and end times.
- Wear is a single number behind each machine. Real failures are messier, so a model will score better here than on a real plant.
