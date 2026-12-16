# Data Quality and Sample Findings

## Dataset checks

- **144** source rows.
- **144** distinct order IDs; no duplicate order IDs found.
- All dates parse successfully and fall within 2025.
- Units sold, unit price and unit cost are positive for every row.
- Unit cost does not exceed unit price in this sample.
- Four consistent regions and four consistent product categories.
- No personal or real customer information is included.

## Calculated sample results

| Metric | Value |
|---|---:|
| Orders | 144 |
| Units sold | 1,224 |
| Revenue | ₹2,906,826 |
| Total cost | ₹1,661,043 |
| Profit | ₹1,245,783 |
| Profit margin | 42.86% |

## Observations

- **West** is the highest-revenue region in the sample at ₹818,226.
- **Furniture** is the highest-revenue category in the sample at ₹1,719,148.
- The sample's overall profit margin is approximately 42.86%.

## Interpretation note

These are calculated from the fictional sample file in this repository. They are not claims about a real business. The dataset is small and patterned for a learning project; findings should be described as illustrative rather than statistically representative.
