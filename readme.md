# Data Checking Portal for Sleep Diary 

A web application designed to parse and validate sleep diaries, calculate sleep parameters, and summarize compliance data and individual averages. 

## Usage 

1. **Upload File:** Drag and drop or browse your local directory for your sleep diary Excel file that matches the compatible data structure below.
2. **Review & Edit Table:** Toggle the editing lock to correct invalid data entries in the interactive table if necessary. 
3. **Summarize Dashboard Data:** Filter by **Participant ID** to view dynamic metrics, including completion rates, weekly summaries, and compliance indicators. 

## Data Structure 

The file must provide the first 10 columns in the order specified below. Any extra columns will be ignored.

| Column # | Column Name | Description / Acceptable Formats |
| :--- | :--- | :--- |
| 1 | **Participant ID** | Unique identifier for the participant. |
| 2 | **Date** | Acceptable formats include `yyyy-MM-dd`, `dd/MM/yyyy`, or Excel serial date. |
| 3 | **Time On Bed** | Time getting into bed (`HH:mm` or `hh:mm a`). |
| 4 | **Sleep Time** | Time trying to fall asleep (`HH:mm` or `hh:mm a`). |
| 5 | **Sleep Onset Latency (SOL)** | Time took to fall asleep (in minutes). |
| 6 | **Number of awakenings (NOA)** | Number of times waking up between the time you first fell asleep and your final awakening. |
| 7 | **Wake after sleep onset (WASO)** | Total duration of the awakenings (in minutes). |
| 8 | **Wake Time** | Time of the final awakening (`HH:mm` or `hh:mm a`). |
| 9 | **Time Out Of Bed** | Time of getting out of bed (`HH:mm` or `hh:mm a`). |
| 10 | **Sleep Quality (SQ)** | Subjective rating of sleep quality. |

## Core Features 

### Sleep Parameters Calculator
The following sleep parameters will be calculated in the table: 

* **Total Sleep Time (TST)** - The total amount of time actually spent asleep.  
  * $\text{TST} = (\text{Wake Time} - \text{Sleep Time}) - \text{SOL} - \text{WASO}$
  * **Valid range:** $0 < \text{TST} \le 960\text{ mins (i.e. 16 hours)}$ 

* **Time in Bed (TIB)** – The total amount of time spent in bed. 
  * $\text{TIB} = \text{Time Out Of Bed} - \text{Time On Bed}$  
  * **Valid range:** $0 < \text{TIB} \le 960\text{ mins (i.e. 16 hours); TIB} \ge \text{TST}$

* **Sleep Efficiency (SE)** - The percentage of time in bed actually spent sleeping.  
  * $\text{SE} = \text{TST} \div \text{TIB}$  
  * **Valid range:** $0 < \text{SE} \le 1$  

* **Midsleep Time (MST)** - The time of the midpoint of the period spent staying in bed.  
  * $\text{MST} = \text{Time Out Of Bed} - (\text{TIB} \div 2)$

### Longitudinal Participant Dashboard
Generates compliance data and aggregates individual averages after filtering by a specific participant:

* **Completion Rate** — Percentage of tracked days that contain valid records. 
* **Start Date** — The date of the earliest record.
* **Expected End Date** — Expected end dates tracking forward 4 or 8 weeks from the start date.
* **Missed Days** — Number of days in the middle where no data entry exists.
* **Invalid Entries** — Number of entries with invalid TST, TIB, or SE. 
* **Duplicate Entries** — Number of entries that are duplicated on the same date.