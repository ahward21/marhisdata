Akteherkenning v29.713 · Betrouwbaarheid van naamkoppelingen

Draai Patch > Canonieke namen en rollabels berekenen opnieuw.
Een passende initiaal of extra initiaal krijgt Middel. Dat geldt ook
zonder aktecontext. Eén letterbewerking in een volledig naamdeel kan
Hoog krijgen als de beginletter en de overige naamdelen gelijk zijn.
Bij een even sterke of sterkere rechtstreeks waargenomen kandidaat
blijft de beoordeling maximaal Middel. Aktecontext kan een beoordeling
per vermelding ondersteunen. De beoordeling verandert de eindnaam niet.

Akteherkenning v29.712 · Aktecontext per vermelding

Draai Patch > Canonieke namen en rollabels berekenen opnieuw.
Per canonieke eindnaam verzamelt de patch de personen, schepen en
schippers uit alle akten met Canonieke_gelijk_aan_opgeschoonde_naam=Y.
Elke N-vermelding wordt vanuit de eigen akte getoetst aan die
verzameling. De eigen akte en de onderzochte persoon leveren geen
bewijs voor zichzelf. Procedurele rollen blijven uitgesloten.

Aktecontext=Y betekent dat een N-vermelding gedeelde context heeft met
minstens één andere Y-akte van dezelfde eindnaam. De Y-vermeldingen
leveren de referenties en krijgen zelf geen positieve contexttoets.
De contexttoets beoordeelt de al toegekende eindnaam per vermelding.

Akteherkenning v29.711 · Sneller filteren in Analyse van akte

De filterselectie laadt alleen inventaris- en aktenummers. Teksten en
steekwoorddetails worden geladen bij het openen van de gekozen akte.
Bij vrij zoeken blijft de Nederlandse tekst worden doorzocht.

Akteherkenning v29.710 · Filter op reisroute

Kies bij Analyse van akte voor Reisroute ingevuld: Alle, Ja (Y)
of Nee (N). Lege reisroutes en ontbrekende of verouderde
AI-analyses vallen onder Nee. Dit werkt op opgeslagen analyses.

Akteherkenning v29.709 · Openstaande akten in het dashboard

Klik in het Dashboard op een processtap om de openstaande akten te
bekijken. De lijst toont inventaris- en aktenummer. Klik in een geopend
project op het aktenummer om de akteanalyse te openen. Met Terug naar
dashboard ga je terug naar dezelfde lijst.

LM Studio · niet-maritiem gebruikt dezelfde selectie als Alle
inventarisnummers in Lokale AI-analyse, met bescherming van bestaande
succesvolle analyses. Ook een geslaagde analyse van een andere AI
telt als afgehandeld. Het dashboard toont hoeveel akten dat betreft.

Akteherkenning v29.708 · Splitskandidaten afvinken

Kies Hoeft niet gesplitst in de proeflijst of in de schaar nadat je
de akte hebt gecontroleerd. De akte verdwijnt uit de open lijst en
de batch slaat haar over. De beoordeling blijft in de projectdatabase
staan. Als de brontekst wijzigt, kan de akte opnieuw kandidaat worden.

Gebruik Toon akten die niet gesplitst hoeven te worden en daarna
Terug naar kandidaten om een beoordeling ongedaan te maken.

Akteherkenning v29.707 · Kandidaten in één batch splitsen en analyseren

Open Proef · splitsen na AI-samenvatting en kies Alle kandidaten
automatisch splitsen en analyseren. Het inventarisfilter bepaalt welke
kandidaten worden verwerkt. Een leeg filter omvat alle inventarissen.
De batch bewaart een back-up per splitsing en heranalyseert de nieuwe
delen meteen. Bij twijfel blijft de kandidaat in de proeflijst staan.

De balk telt afgehandelde kandidaten. Daaronder zie je de actieve
akte, de huidige stap, de heranalyse per deel en het resultaat per
kandidaat. Stop na deze akte voorkomt dat de volgende kandidaat start.
Werk de projectbrede naamkoppeling desgewenst aan het einde bij.

Akteherkenning v29.706 · JPG-nummers en scanovergang in de schaar

Achter iedere herleidbare HTR-regel staat het JPG-nummer. Een blauwe
regel markeert een nieuw JPG. Dezelfde nummers worden met de
genummerde HTR aan DeepSeek meegegeven.

Bij een opening bovenaan een nieuw JPG schuift de schaar over korte
scanruis op datzelfde JPG terug tot aan de scanovergang. Voorbeeld:
een folionummer met losse HTR-fragmenten vóór de notarisformule.
Inhoudelijke voorafgaande regels houden hun plaats. Onzeker
gekoppelde regels krijgen een streepje in de JPG-kolom.

Akteherkenning v29.705 · Kantlijn meenemen bij de schaar

Bij een knip aan het begin van een nieuwe fysieke scan zoekt de schaar
naar een korte kantlijn of een paginanummer in een apart tekstblok vóór
de inhoudelijke opening. Als de regels overeenkomen met de opgeslagen
HTR, schuift het knippunt vóór die kantlijn. De tekst en scan gaan mee
naar de nieuwe akte. De controle werkt bij lokale en AI-voorstellen en
bij het opslaan met de schaar. Een gewone korte regel blijft staan.

Voor oudere splitsingen kun je Scankoppelingen herstellen gebruiken.
Die knop corrigeert ook de tekst en opgeslagen knip als de kantlijn
eenduidig kan worden herleid. In dat geval bewaart het programma een
back-up en laat het zien dat de betrokken analyses moeten worden
bijgewerkt. Als alleen de JPG-lijst is gecorrigeerd, blijft de analyse
actueel.

Akteherkenning v29.704 · JPG-lijst en pagina's na splitsing

Analyse, Toon op JPG en paginanavigatie gebruiken bij gesplitste akten
de koppelingen in deed_pages. De herstelknop controleert ook HTR met
overgeslagen regels en herhaalde slotformules rond het opgeslagen
knippunt. Voor afgeleide analyses blijft de inhoudshash hetzelfde.

Open Patches > Proef · splitsen na AI-samenvatting. Vul het
inventarisnummer en de al gesplitste hoofdakte in en kies
Scankoppelingen herstellen. Staat de laatste scan nog onterecht bij een
akte? Met Laatste scan loskoppelen kun je hem na controle expliciet
weghalen uit alleen die akte. De scan, HTR en analyses blijven bewaard.

Akteherkenning v29.703 · JPG-koppelingen van de schaar

De schaar bewaart per aktedeel de eigen gekoppelde pagina's, JPG-lijst
en bestandskop. Bij een eenduidige HTR-overeenkomst valt een scan waarop
alleen de volgende akte staat uit de vorige akte. Een scan met tekst van
beide akten blijft bij beide beschikbaar. Bij onduidelijke HTR blijven
de mogelijke bronpagina's behouden.

Voor eerder met de schaar gesplitste akten kies je Patches > Proef ·
splitsen na AI-samenvatting. Vul het inventarisnummer en het hele
aktenummer in en klik op Scankoppelingen herstellen. Dit beperkt zich
tot die akte en haar al gesplitste delen. De bestaande tekst, knippen en
AI-analyse blijven behouden. De JPG-viewer gebruikt voor deze akten de
pagina's uit de database.

Akteherkenning v29.702 · AI-knipvoorstel bij de splitsproef

Open een kandidaat in de schaar en kies Laat AI de knipregel zoeken.
DeepSeek krijgt de bestaande samenvatting en de volledige genummerde
HTR van die akte. De knop werkt ook als de lokale regels geen knip
vinden. Het voorstel vermeldt de knipregel en de reden en zet de
schaar klaar. Bij een onzekere uitkomst blijft de huidige selectie staan.

Controleer de regel en klik op Splitsen en heranalyse starten.
Daarna worden de bevestigde aktedelen meteen opnieuw geanalyseerd.
De analyse gebruikt de opgeslagen delen, zodat een handmatige
correctie van de knip ook in de samenvatting en entiteiten doorwerkt.

De lokale knipregels herkennen nu ook een nieuwe notarisformule met
een nieuw verzoek na een afsluitende handtekening, zelfs zonder datum.

Akteherkenning v29.701 · Proef splitsen na AI-samenvatting

Start deze proefversie met een aparte kopie van het project. Kies bij
Patches de knop Proef · splitsen na AI-samenvatting en vul bijvoorbeeld
inventaris 2708 of 2709 in. De lijst gebruikt actuele AI-samenvattingen
van hoofdakten. Zij toont het meervoud akten/acten/aktes/actes en ook
een losse vermelding van een tweede akte.

Bekijk de voorgestelde HTR-regel in de schaar. Een samenvatting kan
ook naar oudere akten verwijzen. Een voorstel is alleen aangemerkt
als precies het verwachte aantal sterke HTR-grenzen is gevonden.
Bij onduidelijkheid kun je in de schaar zelf een regel kiezen.
De proef wijzigt de database pas na Splitsing opslaan en bevestigen.
De knip moet eenduidig op een werkelijke HTR-regel terug te vinden zijn.
Bestaande subakten blijven behouden. De schaar bewaart een momentopname.

De proef leest de datum per nieuw deel uit de eigen opening. De heranalyse
draait alleen voor de gesplitste delen en doet taalanalyse, vertaling waar
nodig, steekwoorden, AI-samenvatting met entiteiten, wrakcontrole bij
maritieme delen, scheepscategorie en actetypen. De proef gebruikt DeepSeek
voor AI-analyse van ieder nieuw deel. De voortgang en eventuele fouten
staan in het proefvenster. Draai de projectbrede naamkoppelingspatch
desgewenst als laatste opnieuw.

Akteherkenning v29.700 · Naamkolommen zichtbaar in rapporten

Kies in het Rapportagecentrum Personen, Naamkoppeling per vermelding
of Schepen en schippers. Onder Kolommen staat Naamkolommen tonen.
Opgeslagen rapportindelingen en kopieën krijgen de naamkolommen
bij het openen toegevoegd. Sla de indeling op na eigen wijzigingen.
Bij een ingedikt rapport kun je de naamvelden kiezen onder Indikken.

In Schepen en schippers komen de betrouwbaarheidsvelden van de
gekoppelde persoonsvermelding. De bestaande schipperkoppelstatus
beschrijft de koppeling tussen schipper en persoon in de akte.
Naamkoppeling per vermelding heeft ook een popup bij de eindnaam.

Een melding boven het rapport geeft aan of de naamkoppelingspatch
nog berekend of bijgewerkt moet worden. Een actuele uitvoering uit
v29.699 levert de gegevens meteen voor de nieuwe rapportweergave.

Akteherkenning v29.699 · Aktecontext en betrouwbaarheid per naamvermelding

Draai Patch > Canonieke namen en rollabels berekenen opnieuw. De nieuwe
velden staan in Personen, Naamkoppeling per vermelding en in de popup
bij de canonieke naam. De gegevens staan in person_name_results.

Canonieke_gelijk_aan_historische_naam vergelijkt de eindnaam met de
bronspelling. Canonieke_gelijk_aan_opgeschoonde_naam gebruikt de bestaande
opgeschoonde vorm, zichtbaar als Historische_naam_opgeschoond. Beide
opdrachten vergelijken hoofdletterongevoelig en negeren overtollige
spaties. Leestekens en andere spellingverschillen blijven meetellen.

Zie de wijziging in v29.712 bovenaan voor de actuele werkwijze van Aktecontext.

Naamkoppeling_betrouwbaarheid bevat de groepen Hoog, Middel, Laag
en Zelfstandig. Hoog staat voor de gelijke volledige opgeschoonde
naam of voldoende onderscheidende context in aparte akten in
combinatie met een sterke spellingsovereenkomst. Middel wijst op
een passende kleine spellingafwijking of minder sterk contextbewijs.
Laag omvat bijvoorbeeld onvolledige vormen met beperkte steun of
concurrerende opties. Zelfstandig geeft aan dat er geen bevestigde
koppeling met een andere naamvorm is. Deze groepen beschrijven het
bewijs voor de naamkoppeling. Een gelijke naamvorm kan bij meer dan
één historische persoon voorkomen.

Voor Kùzu is de betrouwbaarheidsklasse beschikbaar per vermelding,
naast de bronspelling, de opgeschoonde vorm en de naam vóór aktecontext
(Canonieke_naam_voor_aktecontext). Het detailrapport bevat ook Akte_UID.
Gebruik binnen een project inventarisnummer, Akte_UID en persoonsnummer
als sleutel van de vermelding. Gebruik bij ontbrekende Akte_UID het
aktenummer. Daarmee kan een import
bijvoorbeeld alleen Hoog gebruiken voor het samenvoegen van vermeldingen
en de andere vermeldingen afzonderlijk bewaren. De Kùzu-import zelf
maakt geen deel uit van deze versie.

Akteherkenning v29.697 · Inventarisperiode bij Aktencontrole

Onder Beginbestand staan de Van- en Tot-waarden uit het inventarisregister.
Dit werkt ook in zoekresultaten en bij het projectbrede taalfilter.
De periode komt uit het register en is onafhankelijk van de aktedatum.

Akteherkenning v29.696 · Canonieke namen en rollabels op het dashboard

Het procesoverzicht van het dashboard toont de status van deze patch,
het aantal opgeslagen persoonsvermeldingen en canonieke namen en de
datum en tijd van de laatste geslaagde uitvoering. Bij gewijzigde
brongegevens verschijnt Opnieuw uitvoeren. Voor de weergave van een
eerdere uitvoering hoeft de patch niet opnieuw te draaien.

Akteherkenning v29.695 · Toevoegen via PAGE/XML en IIIF-statistieken

Stel onder Bronnen de PAGE/XML-map in en klik op Instellingen opslaan.
De JPG-map kan bij Amsterdam IIIF leeg blijven. Toevoegen of opnieuw
laden gebruikt de opgeslagen PAGE/XML-map. Als de inventariscode in
imageFilename nog afwijkt, wordt de XML-bestandsnaam gebruikt.

Akten > Statistieken telt per inventaris akten, unieke ingelezen
XML-bestanden en unieke IIIF-scanposities met een asset-ID. XML zonder
IIIF toont ingelezen bestanden zonder gevonden koppeling. De bron van
het IIIF-aantal staat boven de tabel.

Akteherkenning v29.694 · Inventaris volledig verwijderen

Open het project en ga naar Projecten > Projectbeheer > Eén inventarisnummer
beheren. Vul het nummer in en kies Volledig uit project verwijderen.
Bevestig door het inventarisnummer nogmaals te typen.

De actie wist projectpagina’s, akten, correcties, analyses, naamkoppelingen
en gearchiveerde analyserijen van die inventaris in één transactie.
De JPG/PAGE-XML-bronbestanden en het officiële inventarisregister
blijven beschikbaar. Gebruik Toevoegen of opnieuw laden om nieuwe
bronbestanden voor het inventarisnummer in te laden.

Akteherkenning v29.693 · Naamkoppeling per vermelding op oudere SQLite-versies

De rapportquery selecteert de passende analyse zonder een verwijzing
naar de buitenste query in ORDER BY. Dit voorkomt de foutmelding
"no such column: d.content_hash" in de rapportweergave en Excel-export.
Voor deze wijziging hoeft de naamkoppelingspatch niet opnieuw te draaien.

Akteherkenning v29.692 · Personenrapporten volgen de aktebron

Personen, Naamkoppeling per vermelding en hun Excel-export tonen de
actuele nummers uit de aktetabel. Bij meerdere bronvermeldingen krijgt
een passende teksthash voorrang. Voor canonieke namen wordt de
oorspronkelijke persoonsnaam met de bronvermelding vergeleken.
De historische bronrijen blijven in de projectdatabase bewaard.

Akteherkenning v29.691 · Aktenummers in beide personenrapporten

De rapportweergave en Excel-export halen het actuele nummer uit de
aktetabel op. Voor tijdelijke nummers kan de ingesloten permanente
akte-ID ook worden gebruikt als de aparte UID ontbreekt. Als een
dubbele rij het opslagherstel blokkeert, bepaalt de rapportquery het
nummer alsnog. De naamkoppelingspatch leest dezelfde actuele nummers.

Akteherkenning v29.690 · Herstel aktenummers in personenrapporten

Bij het openen van een bestaand project worden achtergebleven tijdelijke
aktenummers hersteld voor zover de permanente akte-ID eenduidig gekoppeld
is. Bij een conflict blijven de bronvermeldingen bewaard. Personen en
Naamkoppeling per vermelding tonen alleen nummers van bestaande akten.
Voor een actuele naamkoppeling na het herstel kies je Patch > Canonieke
namen en rollabels berekenen. De akten zelf hoeven niet herberekend.

Akteherkenning v29.689 · Woordcoördinaten bij Steekwoorden op JPG

Draai de steekwoordenanalyse opnieuw voor het bestaande inventarisnummer
of het hele project. Hiervoor is geen herimport van akten nodig. Met
bruikbare PAGE Word-polygonen bewaart project.db alleen de woorden die
horen bij getoonde trefwoorden of bestaande AI-entiteiten. De viewer
gebruikt de opgeslagen woordpolygonen ook zonder de oorspronkelijke XML.

Open Bronnen als de XML-map ontbreekt of is verplaatst. De viewer toont
hoeveel markeringen op woord- of regelniveau zijn getekend. Wanneer de
XML alleen TextLine bevat, zijn exacte woordpolygonen niet beschikbaar.

Akteherkenning v29.688 · Patch-knop in de bovenste balk

Hetzelfde Patch-menu is beschikbaar naast Akten in de bovenste balk en
in Aktencontrole. Vanuit Pagina’s kun je de patches direct uitvoeren.

Akteherkenning v29.687 · Laatste uitvoering in het projectdashboard

Het procesoverzicht toont per stap de laatste opgeslagen datum en tijd, in
de lokale tijd van de browser. Een streepje betekent dat geen datum bekend is.
De datum geldt voor de laatst opgeslagen uitvoering of beoordeling binnen het
project. De balk en status tonen hoeveel werk voor het project is voltooid.
Voor datum-, scheepscategorie- en aktetypepatches en bronimport vult de datum
zich na de eerstvolgende uitvoering. Voor bestaande analysegegevens gebruikt
het dashboard de reeds opgeslagen tijdstempels.

Akteherkenning v29.686 · Meerdere scheepsnamen en schippers

De patch Scheepscategorie schrijft per akte Multiple_ship_names en
Multiple_skippers. Y betekent meer dan één unieke naam. N betekent
nul of één. Bij nog niet verwerkte akten blijven de velden leeg.
Analyse van akte en de werkbank tonen beide velden en kunnen ook
filteren op Exact één. In Aktenoverzicht en Naamkoppeling per
vermelding staan de velden standaard, bij de overige akterapporten
zijn ze via de kolomkiezer toe te voegen. De Excel-export volgt de
rapportkolommen. Draai de patch Scheepscategorie opnieuw per project.

Akteherkenning v29.685 · Meer aktegegevens in Naamkoppeling per vermelding

Na Maritiem staan Akte_hoofdgroep, Akte_type_genormaliseerd,
Aantal_unieke_scheepsnamen en Aantal_unieke_schippers. De kolommen
gebruiken de opgeslagen aktegegevens, ook in de Excel-export.
De naamkoppelingspatch hoeft hiervoor niet opnieuw te draaien.

Akteherkenning v29.684 · Aktegegevens bij naamkoppeling per vermelding

Na Observaties_per_naamvorm staan Scheepscategorie, Type_contract en
Maritiem. Type_contract toont het genormaliseerde aktetype, met het
AI-aktetype en daarna de aktesoort uit de steekwoordenanalyse als
terugval. Maritiem toont het Y/N-oordeel uit de steekwoordenanalyse,
of blijft leeg zolang een oordeel ontbreekt. De velden staan ook in
de Excel-export. De naamkoppelingspatch hoeft hiervoor niet opnieuw
te worden uitgevoerd.

Akteherkenning v29.683 · Kolomvolgorde Naamkoppeling per vermelding

Naamkoppeling_na_beoordeling staat direct na Canonieke_initialen_eindnaam.
Koppeling_zeldzame_naamvorm en Toelichting_zeldzame_naamvorm staan
helemaal achteraan. Dezelfde standaardvolgorde geldt voor Excel.
Met Standaard herstellen en daarna Opslaan kun je een eigen indeling
terugzetten naar deze volgorde. De naamkoppelingspatch hoeft hiervoor
niet opnieuw te worden uitgevoerd.

Akteherkenning v29.682 · Snellere Excel-export van rapporten

Het rapportagecentrum schrijft Excel regel voor regel. De export
behoudt alle geselecteerde resultaten, filters, kolomvolgorde en
opmaak. Het rapport Personen reconstrueert vindplaatsen in de
transcriptie alleen wanneer de gekozen kolommen of instellingen die
nodig hebben. Het gaat om de exportknop in het rapportagecentrum.

Akteherkenning v29.681 · Naamkoppeling via gedeelde aktecontext

De naamkoppelingspatch vergelijkt als laatste de voorlopige eindnamen
met gelijke canonieke initialen. Bij gedeelde personen, een scheepsnaam
of een combinatie van schip en schipper én Y in filter 1 of filter 2
neemt B de canonieke naam A over. Hoofdrollen notaris, getuige en
ondertekenaar dragen geen contextbewijs bij.

A is de naam met meer vermeldingen, bij gelijke aantallen volgt
alfabetische volgorde. Als B meerdere goedgekeurde A-namen heeft,
wordt de hoogst gerangschikte directe kandidaat gebruikt. Doorlopende
goedgekeurde koppelingen volgen hun uiteindelijke eindnaam. De
toelichting bewaart de gevolgde stappen en de gedeelde kenmerken.

De status in Naamkoppeling_na_beoordeling is Gekoppeld via aktecontext.
De patch telt observaties en rollen opnieuw en werkt schipperkoppelingen
bij. Draai de naamkoppelingspatch opnieuw in het project.

Akteherkenning v29.680 · Eén letter verschil tussen canonieke eindnamen

Na de bestaande naamkoppeling vergelijkt de patch ook de eindnamen.
Gelijke volledige voornamen en hetzelfde tussenvoegsel zijn vereist.
De achternaam mag één toegevoegde, weggelaten of vervangen letter hebben.
Een kleinere groep wordt gekoppeld aan een unieke grotere groep. Bij
gelijkwaardige of meerdere sterkere kandidaten blijft de groep apart.
De patch volgt geen ketens van naamvarianten. De toelichting vermeldt
de oude en nieuwe eindnaam. Observaties en initialen worden na deze
stap berekend. Draai de naamkoppelingspatch opnieuw per project.

Akteherkenning v29.679 · Wildcardzoeken en aanspreektitels

Gebruik * in een rapportfilter voor nul of meer tekens. Zoek bijvoorbeeld
op joan de n*le in de kolom met de canonieke eindnaam. Hoofdletters maken
geen verschil. De Excel-export volgt dezelfde filters.

Draai de naamkoppelingspatch opnieuw om aanspreektitels zoals Sr., S:r
en Sieur aan het begin van een naam uit de vergelijking te halen. Ook
het voorstuk Ste F D'e: wordt verwijderd als het direct voor zo'n
aanspreektitel staat. De oorspronkelijke naam blijft bewaard in
Historische_naam_origineel.

Akteherkenning v29.678 · Observaties en initialen per canonieke eindnaam

Voer de naamkoppelingspatch opnieuw uit per project. Na het koppelen van
de zeldzame naamvormen slaat de patch Observaties_per_canonieke_naam en
Canonieke_initialen_eindnaam op. Elke persoonsvermelding telt één keer
mee voor de eindnaam in het hele project. Het totaal blijft projectbreed
als je het rapport filtert op een inventarisnummer. De initialen volgen
de eindnaam, bijvoorbeeld j.d.n. bij Joan de Nieuffille.

De velden staan in Naamkoppeling per vermelding direct na de eindnaam en
zijn ook beschikbaar in Personen en de Excel-export. Bij een eigen
kolomindeling kun je de velden aanzetten via Kolommen.

Akteherkenning v29.677 · Kolomvolgorde Naamkoppeling per vermelding

In alle projecten staan standaard direct na Persoonsnummer de velden
Canonieke_naam_inclusief_zeldzame_naamvormen, Koppeling_zeldzame_naamvorm,
Toelichting_zeldzame_naamvorm en Observaties_per_naamvorm. Dezelfde
volgorde geldt voor de Excel-export. Met Standaard herstellen zet je een
eerder opgeslagen eigen kolomindeling terug naar deze volgorde. Klik
daarna op Opslaan om de standaardvolgorde in dat project te bewaren.

Akteherkenning v29.676 · Aktepop-ups naast elkaar vergelijken

Wijs in het rapport een inventarisnummer aan om de bijbehorende akte
te bekijken. In de personenlijst van de pop-up worden notarissen,
getuigen en ondertekenaars op basis van hun rollen weggelaten.
Klik op een inventarisnummer of op Vastzetten in de pop-up om die
open te houden. Herhaal dit voor een andere akte. De pop-ups krijgen
waar mogelijk een plek naast elkaar. Sleep de titelbalk om ze te
verplaatsen. Met × sluit je één pop-up.

Akteherkenning v29.675 · Van rapport naar akteanalyse

Klik in het rapport op een aktenummer om Analyse van akte te openen.
Met Terug naar rapport ga je terug naar dezelfde tabel en scrollpositie.
Wijs een inventarisnummer aan voor de samenvatting, personen, schepen,
schippers en locaties van de akte op die regel. Klik om de pop-up open
te houden. De app haalt de gegevens pas op wanneer je de pop-up opent.
Bij gegroepeerde resultaten werken de links als er op zowel inventarisnummer
als aktenummer is gegroepeerd.

Akteherkenning v29.674 · Sneller voorbeeld van het rapport Personen

Het voorbeeld zoekt vindplaatsen in de HTR-tekst voor de maximaal 500
getoonde regels. Als een filter, sortering of groepering een vindplaatsveld
gebruikt, worden de benodigde vindplaatsen vóór de selectie berekend.
De Excel-export verwerkt het volledige rapport.

v29.673 · Wildcards bij resterende naamvarianten

De naamkoppelingspatch vergelijkt vermeldingen met Geen kandidaat met
bestaande eindnamen die minstens twee keer voorkomen. Voornamen en
tussenvoegsel moeten overeenkomen na normalisatie. Vaste letters aan het
begin en bij het einde van de achternaam vinden mogelijke kandidaten.
De volgorde van de letters binnen de wildcard en de afstand tussen de
volledige achternamen bepalen samen de score. De toelichting bewaart het
patroon en de lettervergelijking. Bij twijfel blijft Geen kandidaat staan.

v29.672 · Korte databaseopslag tijdens de steekwoordenanalyse

De parallelle analyse verwerkt de tekst en XML vóór de schrijftransactie.
Resultaten en woordcoördinaten worden per akte samen opgeslagen. Bij een
tijdelijk SQLite-slot probeert de analyse de opslag van dezelfde akte opnieuw.

v29.671 · Woordcoördinaten van gevonden steekwoorden

De steekwoordenanalyse bewaart rechtstreeks in project.db alleen de
woordpolygonen van gevonden steekwoorden die op de scan zijn teruggevonden.
De export van een deelbare project.db vult bestaande analyses aan vanuit
beschikbare PAGE/XML of een eerdere export met woordcoördinaten.
Zonder beschikbare woordpolygonen toont de viewer de regelmarkering.

v29.670 · Woordmarkeringen zonder losse XML

Download aan de kant van de verzender opnieuw een deelbare project.db terwijl
de PAGE/XML-bron beschikbaar is. De export bewaart de aanwezige woordpolygonen
en de beeldafmetingen. Steekwoorden op JPG gebruikt de opgeslagen polygonen
voor afzonderlijke woorden en aaneengesloten woordgroepen. Waar de bron geen
woordpolygonen heeft, gebruikt de viewer de bewaarde regelcoördinaten.

v29.669 · Canonieke naam zichtbaar in het rapport Personen

De kolom Canonieke naam komt direct na Historische naam. Bij het openen van
een oudere kolomindeling voegt de app de kolom ook toe. De kolomkiezer blijft
alle beschikbare kolommen tonen, inclusief de verborgen kolommen.

v29.668 · Naamdetails van personen en schippers

Wijs een canonieke naam aan in Analyse van akte, in het rapport Personen of
in het rapport Schepen en schippers. Klik op de naam om het venster open te
houden. De pop-up hoort bij een individuele vermelding en gebruikt de
bestaande naamkoppelingen. Het Excel-rapport Personen bevat ook de canonieke
naam als kolom.

v29.667 · Deelbare projectdatabase

Open het bestaande project en kies onder Projecten bij het actieve project
'Download deelbare project.db'. De kopie bevat projectmetadata en gecontroleerde
IIIF-koppelingen voor de Amsterdamse toegang 5075. Als er links ontbreken,
worden ze waar mogelijk vanuit de ingestelde centrale scandatabase aangevuld.
Als een koppeling daarna nog ontbreekt, meldt de download dat met voorbeelden.

De ontvanger gebruikt v29.667 of nieuwer, plaatst alleen project.db in een
eigen submap van projecten en opent die via Projecten. Voor de scanbeelden
is internet nodig. Steekwoorden op JPG gebruikt opgeslagen regelcoördinaten
en kan ook zonder de oorspronkelijke XML- en JPG-mappen markeren. Waar
PAGE/XML beschikbaar is blijft precisie op woordniveau mogelijk.

v29.666 · Uitleg bij de canonieke schippersnaam

Wijs onder Schippers in Analyse van akte de canonieke naam aan. Het venster
toont de reden voor de koppeling, de gekoppelde persoonsvermelding, de stappen
van de naamkoppeling en de historische naamvormen met aantallen in het project.
Klik op de naam om het venster open te houden. Sluit het met × of Escape.

v29.665 · Filter op scheepscategorie in Analyse van akte

Vink in Analyse van akte onder Scheepscategorie een of meer letters aan
en klik op Filter. A en C toont de akten uit beide categorieën. Het filter
werkt samen met de overige filters en geldt ook voor Vorige en Volgende.
Met geen letters aangevinkt staat het categoriefilter uit.

v29.664 · Schippers koppelen aan canonieke persoonsnamen

Open een project en kies Patch > Canonieke namen en rollabels berekenen.
De actie verwerkt alle opgeslagen AI-persoonsvermeldingen en schippers in
dat project. Voor schippers vergelijkt ze binnen dezelfde akte de historische
en moderne naam. Spellingvarianten, afkortingen, initialen en een nautische rol
helpen bij de vergelijking. Bij twijfel blijft de canonieke naam leeg en toont
de status Te controleren de kandidaten in de toelichting.
Tijdens het rekenen toont de bovenbalk de actieve stap, de verstreken tijd
en bij de lettervergelijking het aantal doorlopen naamparen. Na afloop toont
dezelfde balk het aantal opgeslagen vermeldingen en eindnamen.

In de projectdatabase koppelen inventarisnummer en aktenummer de akte in
deeds aan de persoonsvermeldingen in deed_ai_persons. Het persoonsnummer
binnen de akte koppelt de bronvermelding aan person_name_results, waarin
de historische naam, uitkomsten per ronde, eindnaam en eindstatus staan.
De eindnaam (Canonieke_naam_inclusief_zeldzame_naamvormen) koppelt de
vermelding aan person_name_roles. Die tabel bevat maximaal vier rollabels
per eindnaam, elk met het aantal vermeldingen. Dezelfde eindnaam kan
vermeldingen uit meerdere akten bundelen.
De frequentieverdeling, lettervergelijking en uitvoeringssamenvatting worden eveneens opgeslagen.
De schipperkoppeling wordt per inventaris, akte en schippernummer opgeslagen
in skipper_name_links, met het gekoppelde persoonsnummer, de eindnaam, status
en toelichting. Deze zijn zichtbaar onder Schippers in de akteanalyse en in
het rapport Schepen en schippers (ook in Excel). Schippers zonder gekoppeld
schip staan ook in het rapport.

Bekijk onder Rapporten de overzichten Naamkoppeling per vermelding en Rollen
per canonieke naam (projectbreed). Beide zijn te exporteren naar Excel.
Bij gewijzigde bronvermeldingen of schippers is herberekening nodig.
De vorige uitkomst blijft leesbaar tot een nieuwe run succesvol is opgeslagen.
De actie gebruikt de meegeleverde naamkoppelingsregels en werkt lokaal.

v29.575: uitgebreide IIIF-hover hersteld; covering index pages(id,scan) toegevoegd voor snellere volledige paginalijst.
v29.379: JPG standaard via centrale amsterdam_scans.sqlite/Amsterdam IIIF; lokale JPG-map expliciet kiesbaar; XML-map onafhankelijk instelbaar.
Akteherkenning v29.273 - LM_FULL_DEED_EXACT_FALLBACK

Gebaseerd op v29.269.
- Eerst altijd de volledige akte met compacte prompt.
- Alleen bij LM Studio context-overflow: fallback naar de ingestelde chunkgrootte (bijv. 1000 tekens).
- Een fallback-request bevat uitsluitend de compacte instructie plus die ene chunk; nooit de volledige akte of eerdere chunks.
- Geen automatische verkleining onder de ingestelde chunkgrootte.
- Type, samenvatting, datum, personen en locaties worden per chunk verzameld; geen extra slotrequest met 6000 tekens.
- Single database-writer, retries/backoff en timingmetingen uit v29.268/v29.269 blijven behouden.

LM Studio-opmerking: Context Length 8192 in combinatie met Max Concurrent 12 kan de effectieve context per gelijktijdige sequence sterk beperken. Bij contextfouten ondanks 1000 tekens: verhoog Context Length of verlaag Max Concurrent in LM Studio.


v29.273: diagnostische uitsplitsing LM-requests: hoofdanalyse, JSON-reparatie en extra/herhaal. Geen wijziging aan analyse-inhoud of database-writer.


v29.273
- Automatische vrije lokale webpoort vanaf 8766.
- Meerdere Akteherkenning-sessies kunnen gelijktijdig draaien voor afzonderlijke projectdatabases.
- LM Studio-analyse uit v29.272 is inhoudelijk ongewijzigd.


v29.422: AI-splitsingscontrole tijdens expliciete inventaris-herberekening. Alleen lokaal verdachte afgewezen beginpunten gaan met een klein tekstvenster naar DeepSeek Flash; resultaten worden op fingerprint gecachet en er wordt nog niet automatisch geknipt.


v29.424: verouderde AI-grenskandidaten worden na elke expliciete inventaris-herberekening verwijderd als de lokale analyse de grens inmiddels correct heeft geaccepteerd. Geldige huidige fingerprints behouden hun AI-cache.

v29.424 AI-selectie: akten met minder dan 5 fysieke pagina’s worden niet naar AI-grenscontrole gestuurd. Voor langere akten alleen kandidaat bij afsluiting -> lege/eenwoord-ruis/witruimte -> substantieel nieuw tekstblok; reeds correct herkende Begin-grenzen blijven uitgesloten.


v29.429 AI-selectie: nieuwe onafhankelijke detectieregel voor akten van 5+ pagina's: substantiele tekst na een afsluiting, met daartussen lege/eenwoord-ruis, wordt AI-kandidaat ook als GEEN beginpatroon is herkend. Reeds geaccepteerde aktegrenzen blijven uitgesloten. Console logt elke kandidaat als AI-KANDIDAAT met reden.

v29.429 Handmatig splitsen: UNIQUE global_akte_id opgelost. Alle gewijzigde splitdelen automatisch opnieuw door steekwoorden; alleen Maritiem=Y opnieuw naar DeepSeek.


v29.429 Veilig handmatig splitsen: bestaande subakten worden nooit verwijderd of overschreven. Nieuwe splitdelen krijgen het eerstvolgende vrije decimale aktenummer; bij elk onverwacht nummerconflict wordt de hele transactie afgebroken.


v29.527: Aktekandidaten met minder dan 5 woorden worden bij herberekenen niet meer als zelfstandige akte opgeslagen. 5 woorden en meer blijft toegestaan.


v29.575: PAGELOAD-diagnostiek opgesplitst in DB-connect, SQL execute, fetchall, dict-conversie, DB-close en JSON-encode; browserconsole meet fetch/JSON apart.


v29.579
- Datumherkenning: Jurij/Jurii/Juri/Jury wordt als HTR-variant van Julij (juli) gelezen.
- Daardoor wordt bijvoorbeeld '11 Jurij 1636. Compareerde' als dag 11, maand 7, jaar 1636 meegenomen in de bewijsmatrix.
- Analyse-cacheversie verhoogd zodat bestaande pagina-analyses opnieuw volgens deze regel worden berekend.
- Sterke combinatie vorige pagina eindigt met afsluiter + nieuw paginabegin + datum + Compareerde kan daardoor als harde aktegrens worden geaccepteerd.


v29.579: dag, maand en jaar tellen onafhankelijk in de beginmatrix. Een niet-herkende maand blokkeert dag/jaar niet; datumcache opnieuw opgebouwd.


v29.607: knop Nieuwe/verouderde steekwoordenanalyse versneld: voorcontrole en selectie gebruiken lichte read-only DB-connectie en bulkvergelijking in RAM in plaats van N+1 SQL-queries.
