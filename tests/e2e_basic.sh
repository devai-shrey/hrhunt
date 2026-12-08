#!/bin/zsh
# API checks that don't call claude for hunting. Usage: tests/e2e_basic.sh
B=localhost:7777; ok=0; bad=0
check() { if [ "$2" = "$3" ]; then ok=$((ok+1)); echo "  ok   $1"; else bad=$((bad+1)); echo "  FAIL $1 (got $2, want $3)"; fi; }
code() { curl -s -o /dev/null -w "%{http_code}" "$@"; }
j() { python3 -c "import json,sys;d=json.load(sys.stdin);print($1)"; }

RES=$(ls data/resumes/*.pdf | head -1)
echo "onboard (resume + goal with 2 places)"
R=$(curl -s -F "file=@$RES;filename=resume.pdf" -F "goal=ML engineer in Berlin and Munich" $B/api/onboard)
PID=$(echo $R | j "d['person_id']"); N=$(echo $R | j "len(d['campaign_ids'])"); CID=$(echo $R | j "d['campaign_ids'][0]")
check "person created" $([ -n "$PID" ] && echo y) y
check "2 job areas from goal" $N 2
curl -s $B/api/person/$PID | j "d['name'], d['email'], d['experience']"
curl -s $B/api/tree | j "[c['name'] for p in d['people'] if p['id']=='$PID' for c in p['campaigns']]"

echo "person + job area edits"
check "update person" "$(curl -s -XPOST $B/api/person/$PID -H 'Content-Type: application/json' -d '{"name":"E2E Test Person"}' | j "d['name']")" "E2E Test Person"
check "add area x2 (comma)" $(curl -s -XPOST $B/api/person/$PID/campaign -H 'Content-Type: application/json' -d '{"title":"Data Scientist","location":"Dubai, Riyadh"}' | j "len(d['ids'])") 2
check "duplicate area reused" $(curl -s -XPOST $B/api/person/$PID/campaign -H 'Content-Type: application/json' -d '{"title":"data scientist","location":"dubai"}' | j "len(d['ids'])") 1
check "area title required" $(code -XPOST $B/api/person/$PID/campaign -H 'Content-Type: application/json' -d '{"location":"x"}') 400
check "update area" $(curl -s -XPOST $B/api/campaign/$CID -H 'Content-Type: application/json' -d '{"notes":"senior","default_count":7}' | j "d['campaign']['default_count']") 7

echo "errors"
check "404 person" $(code $B/api/person/nope) 404
check "404 area" $(code $B/api/campaign/nope) 404
check "send w/o ids" $(code -XPOST $B/api/campaign/$CID/send -H 'Content-Type: application/json' -d '{}') 400
curl -s -XPOST $B/api/person/$PID -H 'Content-Type: application/json' -d '{"email":""}' >/dev/null
check "hunt blocked when profile incomplete" $(code -XPOST $B/api/campaign/$CID/hunt -H 'Content-Type: application/json' -d '{"count":2}') 400
curl -s -XPOST $B/api/person/$PID -H 'Content-Type: application/json' -d '{"email":"test@example.com"}' >/dev/null

echo "leads: edit / skip / delete"
sqlite3 data/hrhunter.db "insert into leads(person_id,campaign_id,company,contact_name,email,subject,body,status,source_url,found_at) values('$PID','$CID','Acme','Jane Doe','jane@acme.test','s','b','found','https://x.test','now')"
LID=$(sqlite3 data/hrhunter.db "select id from leads where email='jane@acme.test'")
check "edit pitch" $(curl -s -XPOST $B/api/lead/$LID -H 'Content-Type: application/json' -d '{"subject":"New subject"}' | j "d['ok']") True
check "pitch saved" "$(sqlite3 data/hrhunter.db "select subject from leads where id=$LID")" "New subject"
curl -s -XPOST $B/api/lead/$LID -H 'Content-Type: application/json' -d '{"status":"skipped"}' >/dev/null
check "skip" $(sqlite3 data/hrhunter.db "select status from leads where id=$LID") skipped
check "delete lead" $(code -XDELETE $B/api/lead/$LID) 200

echo "excel"
check "excel download" $(code $B/api/excel) 200
.venv/bin/python -c "
import openpyxl; wb=openpyxl.load_workbook('data/outreach.xlsx'); print('  sheets:', wb.sheetnames, {s: wb[s].max_row-1 for s in wb.sheetnames})"

echo $PID > tests/.e2e_person; echo $CID > tests/.e2e_campaign
echo "passed $ok, failed $bad"
