# by Ophir Lifshitz
# January 30, 2025
# turns TB/Extras packet into individual question JSONs for use with MODAQ's "Add Question" system

# requirements:
# 1. jq (command-line JSON processor)
# 2. packet structure:
#  questions must be numbered sequentially like any normal packet
#  section headers "Tossups" and "Bonuses" like any normal packet
#  all directives (e.g. "Do not read to Team A.") must follow the question number,
#    i.e. as part of the tossup or the bonus lead-in
# 3. convert the packet to JSON using YAPP, then apply this script

TBpacketjsonfile = "~/Downloads/T.json"
< $TBpacketjsonfile jq -c '.tossups[] | {tossups: [.]}' | nl | while read i line; do
TEAM=$(echo "$line" | sed -n 's/.*Do not read to \([^.]*\).*/\1/p' | sed 's/ /-/g');
echo "$line" > "TB-Tossup-$i-$TEAM.json";
done;
< $TBpacketjsonfile jq -c '.bonuses[] | {tossups:[], bonuses: [.]}' | nl | while read i line; do
TEAM=$(echo "$line" | sed -n 's/.*Do not read to \([^.]*\).*/\1/p' | sed 's/ /-/g');
echo "$line" > "TB-Bonus-$i-$TEAM.json";
done