#!/bin/bash
# Double-click to run the pipeline once: decisions, intake, checks and fixes, master database. The schedule also uses this file.
cd "$(dirname "$0")" || exit 2
mkdir -p logs
command -v caffeinate >/dev/null && caffeinate -is -w $$ >/dev/null 2>&1 &      # keeps the Mac awake until this run is over, and not a minute longer
gap() { python3 -c 'import time; print(int(time.time() - time.monotonic()))'; }; G=$(gap)      # the second clock stands still while the Mac sleeps, so the gap grows by the time slept
export PLANT_RUN="$$-$(date +%s)"; echo "START $PLANT_RUN $(date '+%Y-%m-%d %H:%M:%S')" >> logs/run_times.txt
{
  python3 code/decide.py apply                                       # answers from the Excel form
  python3 code/connect.py run                                        # links to source systems; all off until a person approves one
  [ -d feed ] && python3 code/feed.py run                            # the plant's files of yesterday; off in settings/feed.json
  python3 code/intake.py run
  python3 code/check.py run; B=$?
  python3 code/load.py run; C=$?
  python3 code/ai.py ask                                             # only new problems; AI suggests, a person decides
  if [ "$C" -eq 0 ]; then python3 code/mis.py run; python3 code/finance.py run; fi     # the MIS and finance workbooks; a fault here changes nothing else
  python3 code/decide.py form                                        # a fresh form with what is still open
  if [ "$B" -ne 0 ] || [ "$C" -ne 0 ]; then python3 code/intake.py run; fi     # tell n8n that something failed
  if [ "$C" -eq 0 ] && [ -f ml/run.py ]; then python3 ml/run.py daily; fi          # forecasts, analysis and report; a fault here never touches the master database
  if [ "$C" -eq 0 ]; then python3 code/esg.py run; fi                # safety report and ESG report
  if [ "$C" -eq 0 ]; then python3 code/dept.py run; fi               # one file each for operations, procurement and sales
  if [ "$C" -eq 0 ]; then python3 code/plan.py run; fi               # action list, profit, money lost, cash, what if and decisions
  if [ "$C" -eq 0 ]; then python3 code/aop.py run; fi                # the Annual Operating Plan of the next year, until it is approved
  if [ "$C" -eq 0 ]; then python3 code/summary.py run; fi            # one page for the morning, once for each new data day
  if [ "$C" -eq 0 ]; then python3 code/review.py run; fi             # weekly, monthly, quarterly and yearly review packs, once for each finished period
  if [ "$C" -eq 0 ]; then python3 code/audit.py run; fi              # the files for the auditor, once for each closed month
  if [ "$C" -eq 0 ]; then python3 code/powerbi.py run; fi           # the tables that the Power BI dashboards read
  if [ "$C" -eq 0 ]; then python3 code/powerbi_view.py; fi           # the same dashboards as one web page
  if [ "$C" -eq 0 ]; then python3 code/ask_data.py run; fi           # the safe copy for the assistant, after 60 questions with known answers
  if [ "$C" -eq 0 ]; then python3 code/tables.py run; fi             # the clean data and the master data as tables that open in Excel
  python3 code/backup.py run                                         # once a week: one zip, opened again and read back
  python3 code/register.py run                                       # the list of all datasets
  python3 code/monitor.py run                                        # the monitoring page; always, so that a failed step is seen
} 2>&1 | tee -a logs/schedule_output.txt
S=$(( $(gap) - G )); [ "$S" -gt 60 ] && echo "SLEPT $PLANT_RUN $S" >> logs/run_times.txt
echo "END $PLANT_RUN $(date '+%Y-%m-%d %H:%M:%S')" >> logs/run_times.txt
