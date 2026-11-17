# -*- coding: utf-8 -*-
"""
Script to generate the Gujarat Police F-12 Company Shift & Duty Roster Excel workbook.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

RAW_DATA = """	 	-	શ્રી આર જે યોગી સાહેબ 	એફ -૧૨ કંપની કમાન્ડરશ્રી	હક્ક રજા
૧	WPC 	૧૭૧૨	વંદના જસુભાઇ 	કંપની મેજર 	
૨	WPC 	૨૦૦૨૭	કોમલ દિનેશભાઈ	મદદનીશ  મેજર	
૩	ASI 	૨૩૦૭	ભૂપતરાય ઊમિયાશંકર 	કંપની રાયટર હેડ	
૪	WPC 	૧૮૭૩	શ્વેતા પ્રતિક	કંપની રાયટર પો. કો. 	
૫	WPC 	૧૧૪૧	રૂપાકુમારી પરમાત્માભાઇ	કંપની કમ્પ્યુટર ઓપરેટર 	
૬	WPC 	૧૫૩	અર્ચનાબેન મનુભાઇ 	સી-શાખા	
૭	WPC 	૨૦૦૩૦	સુમિતાબેન રસિકભાઈ 	સી-શાખા	
૮	WPC 	૨૦૯	દિશા જગદીશભાઇ 	સી-શાખા	PSO CM સાહેબ શ્રી
૯	WPC 	૨૦૬૧	આશા અશ્વિનકુમાર	આઇ-શાખા	
૧૦	WPC 	૧૧૫૩	ભાગ્યશ્રી નવનીતભાઈ	A1 બ્રાન્ચ સી.પી ઓફિસ	
૧૧	WPC 	૧૯૧૭	મિનલ જીતેંદ્રભાઇ	A2 બ્રાન્ચ સી.પી ઓફિસ	
૧૨	WPC 	૨૭૬૬	પાયલબેન વિનોદભાઇ  	D3 બ્રાન્ચ સી.પી ઓફિસ	
૧૩	WPC 	૨૫૫૧	યોગીતાબહેન જયંતિલાલ 	ઈ- પેમેંટ ખાતે 	
૧૪	WPC 	૨૫૦૯	 મનિષાબા ધર્મેન્દ્રસિંહ	MPF શાખા સી.પી.ઓ 	
૧૫	WPC 	૨૬૮૨	કાનન ગોવિંદભાઈ 	કંટ્રોલ રૂમ સી.પી.ઓફિસ	
૧૬	WPC 	૧૭૫૬	કિંજલબેન રમેશભાઇ 	સી.પી. ઓફીસ(  ફેસ રિડીગ )	
૧૭	WPC 	૬૨૯	હેતલ ધિરુભાઈ	ડી સી પી કંટ્રોલ ૧૧૨	
૧૮	ASI 	૨૫૨૭	હસમુખભાઈ કાલીદાસ	સીપીઓફિસ (PSI શ્રી બિલ્ડિંગ નાઓની ની મદદમાં)	
૧૯	WPC	૨૭૦૯	આશા વિનુભાઇ 	CCTV કામગીરી માટે	કે. રજા
૨૦	WPC	૨૦૮૨	રમિલાબેન હડમતભાઈ	CCTV કામગીરી માટે	
૨૧	WPC 	૨૪૩૬	નેહલ  દેવજીભાઇ	CCTV કામગીરી માટે	
૨૨	WPC	૨૫૪૮	ગૃપા જયંતિભાઈ	CCTV કામગીરી માટે	
૨૩	WPC	૧૩૫૪	 બિનલબા રોનકસિંહ 	સાઇબર ક્રાઇમ બ્રાન્ચ	
૨૪	WPC 	૨૫૩૩	અવની કનૈયાલાલ	DCP ભારતીબેન  પંડ્યા સાહેબ - ઓર્ડલી	
૨૫	WPC 	૧૭૪૯	હેતલ અજમલભાઇ 	DCP ઝોન ૧ સાહેબ શ્રી - ઓર્ડલી	
૨૬	WPC 	૨૦૦૯૦	હિનાબા હરપાલસિંહ  	DCP ઝોન ૭ સાહેબ શ્રી - ઓર્ડલી	
૨૭	ASI 	૨૫૨૨	રાજેંન્દ્રસિંહ શંકરસિંહ 	ક્રાઇમ બ્રાન્ચ	કે. રજા
૨૮	WPC 	૧૩૯૪	સીમા ભરતભાઈ	ક્રાઇમ બ્રાન્ચ	
૨૯	AHC	૮૪૦	લક્ષ્મણ ભાઇ જયરામભાઇ 	ક્રાઇમ બ્રાન્ચ	
૩૦	WPC 	૨૪૬૭	વર્ષા બળદેવભાઈ	એસ.સી.આર.બી.ગાંધીનગર	
૩૧	WPC 	૨૦૦૦	સંગીતા નરશીભાઈ	બી.ડી.ડી.એસ	
૩૨	WPC 	૨૦૧૧૦	ધૃતિબેન ભુપતભાઇ 	બી.ડી.ડી.એસ	
૩૩	WPC 	૧૯૬૧	વૈશાલી રમેશભાઇ	ગ્રોસરી સ્ટોર	
૩૪	ASI 	૨૧૧૫	દશરથસિંહ તખતસિંહ	HQ ગેટ નં- ૨ 	ગેર હાજર વર્ધી
૩૫	ASI 	૨૪૦૧	શરદ દત્તારામ 	વેલ્ફેલ હોસ્પિટલ ખાતે 	
૩૬	WPC 	૨૬૬	રાધિકા નાનજીભાઈ 	મેટ્રો બંદોબસ્ત	
૩૭	WPC 	૨૦૬૬	ચેતના અંકિતકુમાર 	મેટ્રો બંદોબસ્ત	ગેર હાજર વર્ધી
૩૮	WPC 	૨૪૭૪	પ્રજ્ઞા ઈશ્વરભાઈ	મેટ્રો બંદોબસ્ત	
૩૯	WLR	૬૮૯	દિપિકા દાંનસિહ 	મેટ્રો બંદોબસ્ત	
૪૦	WPC 	૨૫૯૯	વનિતા નિતિનકુમાર 	મેટ્રો બંદોબસ્ત	
૪૧	WPC 	૨૯૯૫	શિવાની સંજયકુમાર	મેટ્રો બંદોબસ્ત	
૪૨	WPC 	૨૬૪૩	દિપિકા શંભુભાઇ	મેટ્રો બંદોબસ્ત	
૪૩	WLR	૯૭૭	જયશ્રી તુલશીભાઈ	મેટ્રો બંદોબસ્ત	
૪૪	WLR 	૮૮૪	નિશા જગદિશભાઈ	મેટ્રો બંદોબસ્ત	
૪૫	WPC 	૨૦૦૨૫	સંગીતા વેલજીભાઈ	મેટ્રો બંદોબસ્ત	રજા થી ગેરહાજર
૪૬	WPC 	૨૯૯૬	નિકિતા મુળજીભાઈ	મેટ્રો બંદોબસ્ત	
૪૭	WPC 	૧૬૫૧	મનિષા નાથાભાઈ	મેટ્રો બંદોબસ્ત	
૪૮	WPC 	૧૮૭૯	દક્ષા ભુરજીભાઈ	C.M. સાહેબ શ્રી P.S.O.	કે. રજા
૪૯	WPC 	૨૪૯૦	કાજલ વાલાભાઈ 	સીપી ઓફિસ (સ્વાગત કક્ષ) - ૧૪:૦૦થી ૨૧:૦૦	
૫૦	ALR	૮૧૬	ધવલકુમાર નરેન્દ્રભાઇ	એ.આર.પટેલ જજ સાહેબ શ્રી - એસ્કોર્ટ 	
૫૧	AHC	૨૨૯૩	નિલેશકુમાર હરીભાઇ 	એ.આર.પટેલ જજ સાહેબ શ્રી - એમ્બ્યુલંસ	
૫૨	AHC	૬૯૫	શૌકતભાઇ સુલતાનભાઇ	સેશન્સકોર્ટ  ભદ્ર લાલદારવાજા ગાર્ડ ઈન્ચાર્જ	
૫૩	WPC 	૨૪૫૨	દક્ષા ટીસાભાઇ	કલેક્ટર કચેરી 	
૫૪	WPC 	૨૦૧૧૪	રેખા ભીખાભાઈ 	કલેક્ટર કચેરી 	કે. રજા
૫૫	WPC 	૨૧૩૧	મંજુલા પુરાભાઈ	ગેમ્સ ખાતે 	
૫૬	WPC	૨૪૩૭	કાજલ પ્રવિણભાઇ 	ગેમ્સ ખાતે 	
૫૭	WPC	૨૫૧૨	સેજલ વનાભાઈ	માળ બંદોબસ્ત 	
૫૮	WPC 	૨૦૦૨૬	બંસરી અશોકભાઈ	માળ બંદોબસ્ત 	
૫૯	WPC 	૨૦૦૫૮	હેતલ પ્રકાશભાઇ	પી.એસ.ઓ. શ્રીમતી નકુલ શર્મા	
૬૦	WPC	૨૪૮૬	રચના મેરુભાઇ 	GPO 	
૬૧	WPC 	૧૯૫૧	રંજન કાલિદાસ 	GPO 	
૬૨	WPC	૧૨૬૧	તૃષા રાજુભાઈ 	GPO 	
૬૩	WPC 	૧૫૯૬	રીટા વસંતભાઈ	GPO 	
૬૪	WPC	૨૪૬૩	અસ્મિતા દેવજીભાઈ 	RBI બંદોબસ્ત 	
૬૫	WPC	૨૪૭૨	અનિતા ઠાકરશીભાઈ 	RBI બંદોબસ્ત 	
૬૬	WPC 	૨૪૬૪	કિરણ ધનજીભાઈ 	RBI બંદોબસ્ત 	
૬૭	WPC	૨૪૪૧	પાયલ ભુદરભાઇ 	RBI બંદોબસ્ત 	
૬૮	WPC	૨૫૦૭	રિંકુ ભુપતભાઈ	RBI બંદોબસ્ત સ્ટાફ ગેટ	
૬૯	WPC	૨૫૪૭	ધર્મિષ્ઠા મોનજીભાઇ	RBI બંદોબસ્ત સ્ટાફ ગેટ	
૭૦	WPC	૨૬૯૭	પ્રિયંકાબા ભીખુભા 	RBI બંદોબસ્ત  મેઈન ગેટ 	
૭૧	WPC 	૨૦૦૮૬	જાગૃતિ ભુપતભાઈ	RBI બંદોબસ્ત  મેઈન ગેટ 	
૭૨	WPC	૨૫૭૧	જલક નવલસિંહ	SOG સરદારનગર ૮થી૧૨/ નાઈટ	
૭૩	WPC 	૨૫૨૯	શિલ્પા પુંજાભાઈ	SOG સરદારનગર ૮થી૧૨/ નાઈટ	
૭૪	WPC 	૨૦૦૮૯	રીધ્ધી ધીરૂભાઇ 	SOG સરદારનગર ૧૨ થી ૨૦:૦૦	
૭૫	WPC 	૨૦૦૮૭	કાજલ ભરતભાઇ 	SOG સરદારનગર ૧૨ થી ૨૦:૦૦	
૭૬	WPC	૨૦૧૩૦	કૈલાસ હરભીમભાઇ 	SOG સરદારનગર નાઈટ હાજર 	
૭૭	WPC	૨૦૦૯૧	નિશા તળશીભાઇ	SOG સરદારનગર નાઈટ હાજર 	
૭૮	WPC 	૨૪૧૮	વિલાસ બાવાભાઇ 	સેન્ટ્રલ બેન્ક ૮ થી ૧૨ / નાઈટ 	
૭૯	WPC 	૨૪૫૬	દક્ષા હિંમતભાઇ	સેન્ટ્રલ બેન્ક ૮ થી ૧૨ / નાઈટ 	
૮૦	WPC	૨૪૪૩	કોમલ રાજાભાઈ	સેન્ટ્રલ બેન્ક ૧૨ થી ૨૦	
૮૧	WLR	૧૦૩૦	વર્ષા હીરાભાઇ 	સેન્ટ્રલ બેન્ક ૧૨ થી ૨૦	
૮૨	WPC 	૨૦૦૮૫	હિરલ નાનભા	સેન્ટ્રલ બેન્ક નાઈટ હાજર 	
૮૩	WPC 	૨૦૦૦૯	લક્ષ્મી ચેલાભાઇ	સેન્ટ્રલ બેન્ક નાઈટ હાજર 	
૮૪	WPC	૨૦૧૧૨	આરતી મુકેશભાઇ	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ ૮ થી ૧૨ / નાઈટ	
૮૫	WPC 	૨૫૭	રેખાબેન હીરાભાઇ	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ ૮ થી ૧૨ / નાઈટ	
૮૬	WPC 	૨૭૧૮	કૈલાસ  વરસંગજી	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ ૧૨ થી ૨૦	
૮૭	WPC	૨૦૦૬૧	દર્શી મહેશભાઈ	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ ૧૨ થી ૨૦	
૮૮	WPC	૨૪૭૮	શ્રધ્ધા ભોળાભાઈ	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ નાઈટ હાજર	
૮૯	WPC 	૨૦૦૬૦	સેજલ કાનજીભાઇ	ઇંડિયન ઓવર્સીસ બેન્ક ગાર્ડ નાઈટ હાજર	
૯૦	WPC	૨૦૦૫૯	કાજલ પ્રવિણભાઇ 	દેના બેન્ક ૮ થી ૧૨ /નાઈટ 	
૯૧	WPC 	૨૪૮૯	અલ્પા ભાનુભાઈ 	દેના બેન્ક ૮ થી ૧૨ /નાઈટ 	
૯૨	WPC 	૧૫૮૨	કોમલ બેચરભાઇ	દેના બેન્ક ૧૨ થી ૨૦	
૯૩	WLR	૨૪૫૧	મીરાબેન જગદીશભાઈ 	દેના બેન્ક ૧૨ થી ૨૦	
૯૪	WPC 	૧૯૨૯	ઈરમબાનુ ઈશાકઅલી	દેના બેન્ક  નાઈટ હાજર	
૯૫	WPC 	૨૦૦૨૪	વિરલ પ્રતાપગીરી	દેના બેન્ક  નાઈટ હાજર	
૯૬	WPC 	૨૯૯૭	કાજલ લાલાભાઈ 	બાપુનગર ડેટા ચુંટણી ગાર્ડ ૮ થી ૧૨ /નાઈટ	
૯૭	WPC	૨૪૮૭	વૈશાલી હરજીભાઈ	બાપુનગર ડેટા ચુંટણી ગાર્ડ ૮ થી ૧૨ /નાઈટ	
૯૮	WPC 	૨૦૧૧૫	ઉષા સુખાભાઈ	બાપુનગર ડેટા ચૂંટણી ગાર્ડ ૧૨ થી ૨૦ 	
૯૯	WPC	૨૪૭૩	અનીતા વેલજીભાઈ 	બાપુનગર ડેટા ચૂંટણી ગાર્ડ ૧૨ થી ૨૦ 	
૧૦૦	WPC 	૨૦૦૮૮	રશ્મી પુનાજી 	બાપુનગર ડેટા ચૂંટણી ગાર્ડ નાઈટ હાજર	
૧૦૧	WLR	૧૧૯૦	બીનાબહેન ચીનેશ   	બાપુનગર ડેટા ચૂંટણી ગાર્ડ નાઈટ હાજર	
૧૦૨	WPC 	૧૮૦૬	કંચન ચતુરસિંહ 	ન્યુ HDFC બેન્ક ગાર્ડ ૮ થી ૧૨/નાઈટ 	
૧૦૩	WPC 	૨૪૬૫	સુમિતા દિપસંગભાઈ	ન્યુ HDFC બેન્ક ગાર્ડ ૮ થી ૧૨/નાઈટ 	
૧૦૪	WPC	૨૫૪૦	આશા ભીખાભાઈ 	ન્યુ HDFC બેન્ક ગાર્ડ ૮ થી ૧૨/નાઈટ 	
૧૦૫	WPC 	૨૦૧૨૯	પૂનમ પ્રતાપસિહ 	ન્યુ HDFC બેન્ક ગાર્ડ ૧૨ થી ૨૦:૦૦ 	
૧૦૬	WPC	૨૦૦૦૮	ઉષા ભરતભાઈ	ન્યુ HDFC બેન્ક ગાર્ડ ૧૨ થી ૨૦:૦૦ 	
૧૦૭	WPC 	૨૫૪૧	કાજલ ધનજીભાઈ	ન્યુ HDFC બેન્ક ગાર્ડ ૧૨ થી  ૨૦:૦૦ 	
૧૦૮	WPC 	૨૫૦૮	રંજન વનાભાઈ 	ન્યુ HDFC બેન્ક ગાર્ડ નાઈટ હાજર	
૧૦૯	WPC 	૨૫૫૯	અલ્પા પોપટભાઇ 	ન્યુ HDFC બેન્ક ગાર્ડ નાઈટ હાજર	
૧૧૦	WPC 	૨૭૫૭	પૂજા રાયસંગ ભાઈ	ન્યુ HDFC બેન્ક ગાર્ડ નાઈટ હાજર	
૧૧૧	WPC 	૫૪૦	ભગવતી સોમાભાઈ 	ડોક્યુમેંટ વેરિફિકેશન 	
૧૧૨	WPC	૧૬૧૨	ગીતાબેન મનજીભાઇ	ડોક્યુમેંટ વેરિફિકેશન 	
૧૧૩	WPC 	૧૦૪૧	દિવ્યા રમણભાઈ 	 પી.એમ. કેવડિયા બંદોબસ્ત 	
૧૧૪	WPC 	૨૩૫૮	કોમલ મનુભાઈ	 પી.એમ. કેવડિયા બંદોબસ્ત 	
૧૧૫	WPC 	૨૯૯૧	મમતાબેન ખાટાભાઇ 	હાઈકોર્ટ બંદોબસ્ત	
૧૧૬	WPC	૨૭૧૧	ભારતી માવજીભાઈ 	હાઈકોર્ટ બંદોબસ્ત	
૧૧૭	WPC	૨૫૨૬	કોમલ ધનજીભાઈ	કે. રજા	
૧૧૮	WPC 	૨૬૪૫	વૈશાલી કાંતિલાલ	કે. રજા	
૧૧૯	WPC 	૨૦૦૬૨	ધરતી અશોકભાઈ	કે. રજા	
૧૨૦	WLR	૧૩૦૧	નિધી ગિરીશભાઈ	ગેર હાજર વર્ધી	
૧૨૧	WPC 	૨૦૧૧૬	સોનલ સામતભાઈ	ગેર હાજર વર્ધી	
૧૨૨	WPC 	૨૮૪૫	આરોહી વાઘજીભાઈ 	રજા થી ગેરહાજર	
૧૨૩	WLR	૬૩૦	મિતલ અરવિંદભાઈ	રજા થી ગેરહાજર	
૧૨૪	WPC	૨૪૩૧	ચેતના ધનજીભાઈ	મેટરનીટી લિવ 	
૧૨૫	WPC	૨૭૭૧	યાચના ગોવિંદભાઇ  	મેટરનીટી લિવ 	
૧૨૬	WPC	૨૦૦૯૨	અનુ અમ્રુતભાઇ 	મેટરનીટી લિવ 	
૧૨૭	WPC	૨૯૨૧	શિલ્પાબેન ભલાભાઈ 	મેટરનીટી લિવ 	
૧૨૮	WPC 	૨૭૫૮	આરતી સુરેશભાઈ	મેટરનીટી લિવ 	
૧૨૯	WPC 	૨૪૩૩	પાયલ વલ્લભભાઇ	મેડિકલ લિવ 	
૧૩૦	WPC	૨૯૯૪	નીકિતા ભરતભાઈ 	અર્ધ પગારી રજા 	"""

def determine_shift_and_status(duty: str, remarks: str):
    """Classifies the shift timing, duty location category, and attendance status."""
    duty = duty.strip()
    remarks = remarks.strip()
    
    # Check leaves and absence first
    if remarks:
        if "હક્ક રજા" in remarks:
            return "રજા (On Leave)", "હક્ક રજા (Earned Leave)", "રજા / Leave"
        if "કે. રજા" in remarks:
            return "રજા (On Leave)", "કેઝ્યુઅલ રજા (Casual Leave)", "રજા / Leave"
        if "મેટરનીટી લિવ" in remarks:
            return "રજા (On Leave)", "પ્રસૂતિ રજા (Maternity Leave)", "રજા / Leave"
        if "મેડિકલ લિવ" in remarks:
            return "રજા (On Leave)", "તબીબી રજા (Medical Leave)", "રજા / Leave"
        if "અર્ધ પગારી રજા" in remarks:
            return "રજા (On Leave)", "અર્ધ પગારી રજા (Half Pay Leave)", "રજા / Leave"
        if "ગેર હાજર વર્ધી" in remarks:
            return "ગેરહાજર (Absent)", "ગેરહાજર વર્ધી નોંધાયેલ", "ગેરહાજર / Absent"
        if "રજા થી ગેરહાજર" in remarks:
            return "ગેરહાજર (Absent)", "રજા પૂર્ણ છતાં ગેરહાજર", "ગેરહાજર / Absent"

    # Also check if duty column itself has leave text (rows 117-130)
    if "કે. રજા" in duty:
        return "રજા (On Leave)", "કેઝ્યુઅલ રજા (Casual Leave)", "રજા / Leave"
    if "ગેર હાજર વર્ધી" in duty:
        return "ગેરહાજર (Absent)", "ગેરહાજર વર્ધી નોંધાયેલ", "ગેરહાજર / Absent"
    if "રજા થી ગેરહાજર" in duty:
        return "ગેરહાજર (Absent)", "રજા પૂર્ણ છતાં ગેરહાજર", "ગેરહાજર / Absent"
    if "મેટરનીટી લિવ" in duty:
        return "રજા (On Leave)", "પ્રસૂતિ રજા (Maternity Leave)", "રજા / Leave"
    if "મેડિકલ લિવ" in duty:
        return "રજા (On Leave)", "તબીબી રજા (Medical Leave)", "રજા / Leave"
    if "અર્ધ પગારી રજા" in duty:
        return "રજા (On Leave)", "અર્ધ પગારી રજા (Half Pay Leave)", "રજા / Leave"

    # Shift timing determination based on duty post
    if "૮થી૧૨/ નાઈટ" in duty or "૮ થી ૧૨ / નાઈટ" in duty or "૮ થી ૧૨ /નાઈટ" in duty or "૮ થી ૧૨/નાઈટ" in duty:
        return "સવાર અને રાત્રિ સ્પ્લિટ (Morning & Night)", "૦૮:૦૦ થી ૧૨:૦૦ & રાત્રિ", "હાજર / On Duty"
    if "૧૨ થી ૨૦" in duty or "૧૨ થી ૨૦:૦૦" in duty or "૧૨ થી  ૨૦:૦૦" in duty:
        return "બપોર શિફ્ટ (Afternoon Shift)", "૧૨:૦૦ થી ૨૦:૦૦", "હાજર / On Duty"
    if "નાઈટ હાજર" in duty:
        return "રાત્રિ શિફ્ટ (Night Shift)", "૨૦:૦૦ થી સવાર (Night)", "હાજર / On Duty"
    if "૧૪:૦૦થી ૨૧:૦૦" in duty:
        return "સાંજ શિફ્ટ (Evening Shift)", "૧૪:૦૦ થી ૨૧:૦૦", "હાજર / On Duty"
    if "બંદોબસ્ત" in duty:
        return "બંદોબસ્ત ડ્યુટી (Bandobast Shift)", "જનરલ બંદોબસ્ત સમય", "હાજર / On Duty"
    
    # Standard office / administrative / special duty
    return "જનરલ ડે શિફ્ટ (General Day Shift)", "૧૦:૩૦ થી ૧૮:૦૦", "હાજર / On Duty"


def parse_rows():
    rows = []
    lines = RAW_DATA.strip().split("\n")
    for line in lines:
        parts = [p.strip() for p in line.split("\t")]
        if not parts:
            continue
        
        # Ensure 5 parts (sr, rank, badge, name, duty, remarks)
        sr = parts[0] if len(parts) > 0 else ""
        rank = parts[1] if len(parts) > 1 else ""
        badge = parts[2] if len(parts) > 2 else ""
        name = parts[3] if len(parts) > 3 else ""
        duty = parts[4] if len(parts) > 4 else ""
        remarks = parts[5] if len(parts) > 5 else ""

        if not sr and "શ્રી આર જે યોગી" in name:
            sr = "કમાન્ડર"
            rank = "કંપની કમાન્ડર"

        shift_name, shift_time, status = determine_shift_and_status(duty, remarks)

        rows.append({
            "sr": sr,
            "rank": rank,
            "badge": badge,
            "name": name,
            "duty": duty,
            "shift_name": shift_name,
            "shift_time": shift_time,
            "status": status,
            "remarks": remarks,
        })
    return rows


def build_roster_workbook(rows, output_path: Path):
    wb = openpyxl.Workbook()

    # Sheet 1: Master Duty Roster
    ws = wb.active
    ws.title = "ડ્યુટી પત્રક (Duty Roster)"
    ws.views.sheetView[0].showGridLines = True

    # Color definitions
    NAVY = "1B365D"
    SLATE = "2C3E50"
    WHITE = "FFFFFF"
    GRAY_LIGHT = "F8F9FA"
    BORDER_CLR = "D0D5DD"
    GREEN_FILL = "E8F8F5"
    RED_FILL = "FDEDEC"
    YELLOW_FILL = "FEF9E7"
    ORANGE_FILL = "FBEEE6"

    # Main Header Banner
    ws.merge_cells("A1:I1")
    title1 = ws["A1"]
    title1.value = "અમદાવાદ શહેર પોલીસ મુખ્યાલય — એફ-૧૨ કંપની"
    title1.font = Font(name="Calibri", size=15, bold=True, color=WHITE)
    title1.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    title1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:I2")
    title2 = ws["A2"]
    title2.value = "પોલીસ કર્મચારીઓનું દૈનિક ડ્યુટી તથા શિફ્ટ ફાળવણી પત્રક — તારીખ: ૨૮-૧૦-૨૦૨૬"
    title2.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    title2.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
    title2.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 25

    # Column Headers
    headers = [
        "અ.નં.\n(Sr. No.)",
        "હોદ્દો\n(Rank)",
        "બકલ નં.\n(Badge No.)",
        "પોલીસ કર્મચારીનું નામ\n(Employee Name)",
        "નોકરી / ફરજનું સ્થળ\n(Duty Post / Assignment)",
        "શિફ્ટ પ્રકાર\n(Shift Type)",
        "શિફ્ટ સમયગાળો\n(Shift Timings)",
        "હાજરી સ્થિતિ\n(Duty Status)",
        "રિમાર્ક્સ\n(Remarks)"
    ]

    ws.row_dimensions[4].height = 32
    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color="34495E", end_color="34495E", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    # Populate Data Rows
    current_row = 5
    for r in rows:
        ws.cell(row=current_row, column=1, value=r["sr"]).alignment = Alignment(horizontal="center")
        ws.cell(row=current_row, column=2, value=r["rank"]).alignment = Alignment(horizontal="center")
        ws.cell(row=current_row, column=3, value=r["badge"]).alignment = Alignment(horizontal="center")
        ws.cell(row=current_row, column=4, value=r["name"])
        ws.cell(row=current_row, column=5, value=r["duty"])
        ws.cell(row=current_row, column=6, value=r["shift_name"])
        ws.cell(row=current_row, column=7, value=r["shift_time"]).alignment = Alignment(horizontal="center")
        
        status_cell = ws.cell(row=current_row, column=8, value=r["status"])
        status_cell.alignment = Alignment(horizontal="center")
        
        # Color coding by status
        if "On Duty" in r["status"]:
            status_cell.fill = PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")
            status_cell.font = Font(bold=True, color="1E8449")
        elif "Leave" in r["status"]:
            status_cell.fill = PatternFill(start_color=YELLOW_FILL, end_color=YELLOW_FILL, fill_type="solid")
            status_cell.font = Font(bold=True, color="B7950B")
        elif "Absent" in r["status"]:
            status_cell.fill = PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")
            status_cell.font = Font(bold=True, color="922B21")

        ws.cell(row=current_row, column=9, value=r["remarks"])

        for col in range(1, 10):
            ws.cell(row=current_row, column=col).border = thin_border

        ws.row_dimensions[current_row].height = 20
        current_row += 1

    # Auto-fit columns
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = cell.value
            if val and cell.row > 2:
                first_line = str(val).split("\n")[0]
                max_len = max(max_len, len(first_line))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 38
    ws.column_dimensions["F"].width = 28
    ws.column_dimensions["G"].width = 24
    ws.column_dimensions["H"].width = 18
    ws.column_dimensions["I"].width = 22

    # Sheet 2: Summary Dashboard
    ws_summary = wb.create_sheet(title="હાજરી સમરી (Summary)")
    ws_summary.views.sheetView[0].showGridLines = True

    ws_summary.merge_cells("A1:E1")
    s_title = ws_summary["A1"]
    s_title.value = "એફ-૧૨ કંપની — દૈનિક ડ્યુટી તથા હાજરી સમરી (૨૮-૧૦-૨૦૨૬)"
    s_title.font = Font(name="Calibri", size=13, bold=True, color=WHITE)
    s_title.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    s_title.alignment = Alignment(horizontal="center", vertical="center")
    ws_summary.row_dimensions[1].height = 30

    # Calculate statistics
    total_staff = len(rows)
    on_duty = len([r for r in rows if "On Duty" in r["status"]])
    on_leave = len([r for r in rows if "Leave" in r["status"]])
    absent = len([r for r in rows if "Absent" in r["status"]])

    summary_kpis = [
        ("કુલ પોલીસ કર્મચારી (Total Personnel)", total_staff),
        ("હાજર કર્મચારીઓ (On Duty)", on_duty),
        ("રજા પર કર્મચારીઓ (On Approved Leave)", on_leave),
        ("ગેરહાજર / ગેરહાજર વર્ધી (Absent / Absent Report)", absent),
    ]

    ws_summary["A3"] = "હાજરી વિગતો (Attendance Overview)"
    ws_summary["A3"].font = Font(size=11, bold=True, color=SLATE)

    for i, (kpi_name, kpi_val) in enumerate(summary_kpis, start=4):
        ws_summary.cell(row=i, column=1, value=kpi_name).font = Font(bold=True)
        ws_summary.cell(row=i, column=2, value=kpi_val).alignment = Alignment(horizontal="center")
        ws_summary.cell(row=i, column=1).border = thin_border
        ws_summary.cell(row=i, column=2).border = thin_border

    # Shift breakdown table
    ws_summary["A10"] = "શિફ્ટવાર કર્મચારી વિતરણ (Shift-wise Distribution)"
    ws_summary["A10"].font = Font(size=11, bold=True, color=SLATE)

    shift_counts = {}
    for r in rows:
        shift_counts[r["shift_name"]] = shift_counts.get(r["shift_name"], 0) + 1

    ws_summary.cell(row=11, column=1, value="શિફ્ટ પ્રકાર (Shift Category)").font = Font(bold=True, color=WHITE)
    ws_summary.cell(row=11, column=1).fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
    ws_summary.cell(row=11, column=2, value="સંખ્યા (Count)").font = Font(bold=True, color=WHITE)
    ws_summary.cell(row=11, column=2).fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
    ws_summary.cell(row=11, column=2).alignment = Alignment(horizontal="center")

    s_row = 12
    for s_name, s_count in sorted(shift_counts.items(), key=lambda x: x[1], reverse=True):
        ws_summary.cell(row=s_row, column=1, value=s_name)
        ws_summary.cell(row=s_row, column=2, value=s_count).alignment = Alignment(horizontal="center")
        ws_summary.cell(row=s_row, column=1).border = thin_border
        ws_summary.cell(row=s_row, column=2).border = thin_border
        s_row += 1

    ws_summary.column_dimensions["A"].width = 45
    ws_summary.column_dimensions["B"].width = 18

    # Save workbook
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Successfully generated Excel Duty Roster at: {output_path.resolve()}")


if __name__ == "__main__":
    rows = parse_rows()
    target_path = Path(r"c:\Users\DELL\Desktop\12\data\f12_nominal_roster_28_10_2026.xlsx")
    build_roster_workbook(rows, target_path)

    # Also save a copy inside data/samples/ for instant agent testing
    sample_copy = Path(r"c:\Users\DELL\Desktop\12\data\samples\f12_nominal_roster_28_10_2026.xlsx")
    build_roster_workbook(rows, sample_copy)
