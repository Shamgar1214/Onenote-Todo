#!/usr/bin/env bash
# End-to-end run against dev/mock-graph.mjs. See README "Testing locally".
C=$(cat /tmp/cookie); H="Cookie: session=$C"; B=http://127.0.0.1:8791; J='content-type: application/json'
show(){ curl -s -H "$H" $B/api/pages/p1 | python3 -c "import json,sys;[print('  ',('x' if i['done'] else ' '),i['heading'],'|',i['text'],'(unsent)' if i['unsent'] else '','CONFLICT:'+i['conflictText'] if i['conflictText'] else '') for i in json.load(sys.stdin)['items']]"; }
onenote(){ curl -s http://127.0.0.1:8799/_state | python3 -c "import json,sys,re;b=json.load(sys.stdin)['body'];print('  ',re.sub(r' (id|data-id)=\"[^\"]*\"','',b))"; }
curl -s -H "$H" -X POST $B/api/sync >/dev/null; echo "1) first pull"; show
ids=($(curl -s -H "$H" $B/api/pages/p1 | python3 -c "import json,sys;print(' '.join(i['id'] for i in json.load(sys.stdin)['items']))"))
echo "2) four app edits at the same moment"
K=$(curl -s -H "$H" -H 'content-type: image/png' --data-binary @/tmp/ink.png $B/api/ink | python3 -c "import json,sys;print(json.load(sys.stdin)['key'])")
curl -s -H "$H" -H "$J" -X PATCH $B/api/items/${ids[0]} -d '{"done":true}' >/dev/null &
curl -s -H "$H" -H "$J" -X PATCH $B/api/items/${ids[2]} -d '{"text":"Order furnace filters (16x25)"}' >/dev/null &
curl -s -H "$H" -H "$J" -X POST $B/api/items -d '{"id":"22222222-2222-4222-8222-222222222222","pageId":"p1","text":"Pick up dry cleaning","heading":"To do"}' >/dev/null &
curl -s -H "$H" -H "$J" -X POST $B/api/items -d "{\"id\":\"33333333-3333-4333-8333-333333333333\",\"pageId\":\"p1\",\"text\":\"Call Mom\",\"heading\":\"Added Dec 5\",\"inkKey\":\"$K\"}" >/dev/null &
wait; sleep 5; echo "   OneNote:"; onenote; echo "   App:"; show
echo "   cron-style sync to sweep anything left:"; curl -s -H "$H" -X POST $B/api/sync >/dev/null; onenote
echo "3) edits in OneNote: uncheck dentist, add one, reword filters"
curl -s -X POST http://127.0.0.1:8799/_edit -H "$J" -d "$(curl -s http://127.0.0.1:8799/_state | python3 -c "
import json,sys;b=json.load(sys.stdin)['body']
b=b.replace('data-tag=\"to-do:completed\" data-id','data-tag=\"to-do\" data-id',1)
b=b.replace('Order furnace filters (16x25)','Order 2 furnace filters')
b=b.replace('</h2>','</h2><p data-tag=\"to-do\">Book oil change</p>',1)
print(json.dumps({'body':b}))")" >/dev/null
curl -s -H "$H" -X POST $B/api/sync >/dev/null; show
echo "4) conflict: both sides edit 'Pick up dry cleaning'"
curl -s -X POST http://127.0.0.1:8799/_edit -H "$J" -d "$(curl -s http://127.0.0.1:8799/_state | python3 -c "
import json,sys;b=json.load(sys.stdin)['body'];print(json.dumps({'body':b.replace('Pick up dry cleaning','Pick up dry cleaning Tue')}))")" >/dev/null
curl -s -H "$H" -H "$J" -X PATCH $B/api/items/22222222-2222-4222-8222-222222222222 -d '{"text":"Pick up dry cleaning and shoes"}' >/dev/null; sleep 3
curl -s -H "$H" -X POST $B/api/sync >/dev/null; show; echo "   OneNote:"; onenote
echo "5) use mine on the conflict"
curl -s -H "$H" -H "$J" -X PATCH $B/api/items/22222222-2222-4222-8222-222222222222 -d '{"text":"Pick up dry cleaning and shoes","dismissConflict":true}' >/dev/null; sleep 3; show; onenote
echo "6) delete a to-do in OneNote"
curl -s -X POST http://127.0.0.1:8799/_edit -H "$J" -d "$(curl -s http://127.0.0.1:8799/_state | python3 -c "
import json,sys,re;b=json.load(sys.stdin)['body'];print(json.dumps({'body':re.sub(r'<p[^>]*>Book oil change</p>','',b)}))")" >/dev/null
curl -s -H "$H" -X POST $B/api/sync >/dev/null; show
echo "log:"; curl -s -H "$H" $B/api/state | python3 -c "import json,sys;[print('  ',l['kind'],l['detail']) for l in json.load(sys.stdin)['log'][:10]]"
echo "patches: $(curl -s http://127.0.0.1:8799/_state | python3 -c "import json,sys;print(len(json.load(sys.stdin)['patches']))")"
