"""Build icons/icons.js: a curated Lucide (ISC) + Phosphor (MIT) subset as inline SVG, loaded on demand.
usage: python src/build_icons.py <lucide-static/package> <phosphor-core/package>"""
import os,re,sys,json
L,P=sys.argv[1],sys.argv[2]; ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LU='''activity alarm-clock arrow-right arrow-up-right award badge-check bell book-open brain briefcase building-2 calendar calendar-check calendar-clock
check circle-check circle-x circle-alert circle-help clipboard-check clipboard-list clock compass dollar-sign euro pound-sterling file-text file-check files
flag flask-conical gauge globe graduation-cap hand-heart handshake heart heart-pulse hospital house image inbox info key landmark layers layout-grid
lightbulb link list-checks lock mail map map-pin megaphone message-circle message-square mic monitor moon newspaper package pen-tool phone pill play
presentation puzzle quote rocket route scale search send settings share-2 shield shield-check smartphone sparkles star stethoscope sun syringe target
thermometer thumbs-up timer trending-up trending-down trophy user user-check users video wallet workflow zap eye ear microscope dna baby bed accessibility
smile frown meh cloud-rain battery-low coffee glasses school store truck factory leaf gavel ban refresh-cw repeat filter sliders-horizontal milestone
signpost waypoints network git-branch box boxes receipt calculator banknote piggy-bank hourglass clipboard-pen notebook-pen pencil palette camera film
clapperboard headphones tv at-sign hash rss wifi laptop mouse-pointer-click hand footprints dumbbell salad bike plane car bus triangle-alert chart-column
chart-line chart-pie chart-bar chart-gantt kanban scroll-text hand-helping user-round users-round venus mars cross bandage droplet ambulance'''.split()
PH='''heartbeat brain pill stethoscope first-aid first-aid-kit hospital syringe users user users-three chart-bar chart-line chart-pie target lightbulb rocket
calendar calendar-check clock megaphone envelope chat-circle chat-teardrop-text globe map-pin shield-check check-circle warning info question x-circle
arrow-right trend-up trend-down trophy star sparkle handshake hand-heart briefcase buildings house graduation-cap book-open newspaper file-text
clipboard-text list-checks flag flask microscope dna eye ear baby bed smiley smiley-sad smiley-meh money currency-gbp currency-eur currency-dollar wallet
piggy-bank calculator gear sliders funnel path signpost tree-structure graph stack cube package truck factory leaf scales gavel lock key phone
device-mobile laptop desktop video-camera camera microphone play presentation-chart puzzle-piece quotes compass lightning sun moon cloud-rain
thermometer timer hourglass alarm bell link share-network magnifying-glass pencil palette film-strip headphones television at hash rss wifi-high
cursor-click hand footprints barbell bicycle airplane train car bus coffee eyeglasses gender-female gender-male wheelchair pulse virus bandaids
tooth drop heart seal-check medal person person-simple-walk chats lifebuoy strategy kanban'''.split()
out={}; miss=[]
for n in LU:
    f=os.path.join(L,'icons',n+'.svg')
    if not os.path.exists(f): miss.append('lucide:'+n); continue
    s=open(f).read(); inner=re.sub(r'\s+',' ',re.search(r'<svg[^>]*>(.*)</svg>',s,re.S).group(1)).strip().replace('> <','><')
    out['lucide:'+n]=inner
for n in PH:
    f=os.path.join(P,'assets','regular',n+'.svg')
    if not os.path.exists(f): miss.append('phosphor:'+n); continue
    s=open(f).read(); inner=re.sub(r'\s+',' ',re.search(r'<svg[^>]*>(.*)</svg>',s,re.S).group(1)).strip().replace('> <','><')
    inner=re.sub(r'<rect width="256" height="256" fill="none"\s*/>','',inner)
    out['phosphor:'+n]=inner
js=('/*! Icons for Health Companions studio. Lucide (ISC; portions from Feather, MIT) https://lucide.dev/license '
    'and Phosphor Icons (MIT) https://github.com/phosphor-icons/core/blob/main/LICENSE. See icons/LICENSES.md. */\n'
    'HC.icons('+json.dumps(out,separators=(',',':'))+');\n')
open(os.path.join(ROOT,'icons','icons.js'),'w').write(js)
open(os.path.join(ROOT,'icons','LICENSES.md'),'w').write('# Icon licences\n\n## Lucide (ISC)\n\n'+open(os.path.join(L,'LICENSE')).read()+'\n\n## Phosphor Icons (MIT)\n\n'+open(os.path.join(P,'LICENSE')).read())
print(len(out),'icons',len(js),'bytes; missing:',miss)
