Imports System.Xml.Linq

Partial Public Module DemoCatalog
    Private Function GetFormulaExamples() As List(Of DemoDefinition)
        Return New List(Of DemoDefinition) From {
            New DemoDefinition With {
                .Id = "formula_001",
                .Category = DemoCategory.Formula,
                .Title = "Eindeutige Werte sortieren",
                .Tags = {"formel", "eindeutig", "sortieren", "text", "formula2"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Beispiel mit EINDEUTIG und SORTIEREN.
Es werden nur eindeutige Werte aus Spalte A sortiert wiedergegeben.
Die zweite Formel (D1) ist mit Überschrift.
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=SORTIEREN(EINDEUTIG(A2:.A999))

=VSTAPELN(A1;SORTIEREN(EINDEUTIG(A2:.A999)))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_002",
                .Category = DemoCategory.Formula,
                .Title = "Zahlen ""richtig"" sortieren",
                .Tags = {"formel", "zahl", "sortieren", "text", "formula2"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Zahlen die als Text vorliegen (3.10.20) richtig sortieren.
Es soll also nicht 12.52.63 vor 2.11.74 einsortiert werden sondern in der richtigen Reihenfolge.
Die zweite Formel (G1) ist mit Überschriften.
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=SORTIERENNACH(A2:.B999;--TEXTVOR(A2:.A999;".");1;--TEIL(TEXTNACH(A2:.A999;".");1;2);1)

=VSTAPELN(A1:B1;SORTIERENNACH(A2:.B999;--TEXTVOR(A2:.A999;".");1;--TEIL(TEXTNACH(A2:.A999;".");1;2);1))

=LET(w;A2:.A999;x;A2:.B999;y;--TEXTVOR(w;".");z;--TEIL(TEXTNACH(w;".");1;2);SORTIERENNACH(x;y;1;z;1))

=LET(w;A2:.A999;x;A2:.B999;y;--TEXTVOR(w;".");z;--TEIL(TEXTNACH(w;".");1;2);VSTAPELN(A1:B1;SORTIERENNACH(x;y;1;z;1)))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_003",
                .Category = DemoCategory.Formula,
                .Title = "Kalender erstellen",
                .Tags = {"formel", "zahl", "kalender", "bedingte formatierung", "datum"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Es wird ein Blockkalender erstellt (6 Zeilen und 7 Spalten).
Einmal nur der Kalender, dann mit Tagen als Überschrift und schließlich noch mit Monat als Überschrift.
Jahr und Monat kann jeweils aus "Daten - Gültigkeit - Liste" ausgewählt werden.
Markiert werden Feiertage, Besondere Tage, Wochenenden und der aktuelle Tag.
Bundeseinheitliche Feiertage in I2:I10.
Das färben (Schrift und Hintergrund) geht auch über die Bedingte Formatiereung:
Schrift grau und kursiv, wenn nicht im aktuellen Monat - Formel: =MONAT(I23)<>$F$2 und dann entsprechend formatieren.
Feiertage/Besondere Tage - Formel: =ISTZAHL(VERGLEICH(I23;$Q$2:$Q$10;0)) und dann entsprechend formatieren.
Heutiger Tag - Formel: =I23=HEUTE() und dann entsprechend formatieren.
Wochenenden - Formel: =WOCHENTAG(I23;2)>5 und dann entsprechend formatieren.
Adressen anpassen und anwenden auf den jeweiligen Kalenderbereich.
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(Jahr;$B$1;Monat;$B$2;Erster;DATUM(Jahr;Monat;1);Start;Erster-WOCHENTAG(Erster;2)+1;SEQUENZ(6;7;Start;1))

=LET(Jahr;$B$1;Monat;$B$2;Erster;DATUM(Jahr;Monat;1);Start;Erster-WOCHENTAG(Erster;2)+1;VSTAPELN(TEXT(SEQUENZ(1;7;2;1);"TTT");SEQUENZ(6;7;Start;1)))

=LET(Jahr;$B$1;Monat;$B$2;Erster;DATUM(Jahr;Monat;1);Start;Erster-WOCHENTAG(Erster;2)+1;VSTAPELN(HSTAPELN(TEXT(Erster;"MMMM JJJJ");"";"";"";"";"";"");TEXT(SEQUENZ(1;7;2;1);"TTT");SEQUENZ(6;7;Start;1)))

=LET(Jahr;$B$1;Ostersonntag;RUNDEN((TAG(MINUTE(Jahr/38)/2+55)&".4."&Jahr)/7;0)*7-6;Daten;VSTAPELN(DATUM(Jahr;{1;5;10;12;12};{1;1;3;25;26});Ostersonntag+{-2;1;39;50});Namen;{"Neujahr";"Tag der Arbeit";"Tag der Deutschen Einheit";"1. Weihnachtstag";"2. Weihnachtstag";"Karfreitag";"Ostermontag";"Christi Himmelfahrt";"Pfingstmontag"};SORTIERENNACH(HSTAPELN(Daten;Namen);Daten))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_004",
                .Category = DemoCategory.Formula,
                .Title = "Kreuztabelle aus Liste erste 3 Buchstaben",
                .Tags = {"formel", "text", "kreuztabelle", "intelligente tabelle", "liste"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Liste (A2:A15) wird eine Kreuztabelle erstellt.
Grundlage sind die ersten 3 gleichen Buchstaben.
Einmal bezogen auf einfache Werte (Spalte C).
Und dann auf eine "intelligente Tabelle" (Spalte A).
Formeln in E1, M1 und U1.
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(t;Demo_Formel_4[Wert];u;LINKS(t;3);v;EINDEUTIG(u);w;MAX(MAP(v;LAMBDA(x;SUMME(--(u=x)))));VSTAPELN("Pos"&SEQUENZ(;w);MATRIXERSTELLEN(ZEILEN(v);w;LAMBDA(y;z;WENNFEHLER(INDEX(FILTER(t;u=INDEX(v;y));z);"")))))

=LET(m;Demo_Formel_4[Wert];k;EINDEUTIG(LINKS(m;3));n;MAX(MAP(k;LAMBDA(x;SUMME(--(LINKS(m;3)=x)))));VSTAPELN("Pos"&SEQUENZ(;n);MATRIXERSTELLEN(ZEILEN(k);n;LAMBDA(z;p;WENNFEHLER(INDEX(FILTER(m;LINKS(m;3)=INDEX(k;z));p);"")))))

=LET(t;$A$2:.$A$999;u;LINKS(t;3);v;EINDEUTIG(u);w;MAX(MAP(v;LAMBDA(x;SUMME(--(u=x)))));VSTAPELN("Pos"&SEQUENZ(;w);MATRIXERSTELLEN(ZEILEN(v);w;LAMBDA(y;z;WENNFEHLER(INDEX(FILTER(t;u=INDEX(v;y));z);"")))))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_005",
                .Category = DemoCategory.Formula,
                .Title = "Datumbrereich in Liste auflösen",
                .Tags = {"formel", "ferien", "Datum", "intelligente tabelle", "liste"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Liste (A2:A6 - Ferientermine 2027 in Baden Württemberg) wird eine laufende Liste erstellt.

Formeln in E2 und H1 (diese ist mit Überschrift).
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(v;FBW[Von];b;FBW[Bis];n;b-v+1;m;MAX(n);d;ZUSPALTE(WENN(SEQUENZ(m;;0)<=MTRANS(n-1);MTRANS(v)+SEQUENZ(m;;0);NV());3;WAHR);HSTAPELN(d;TEXT(d;"TTTT")))

=VSTAPELN({"Datum"."Tag"};LET(v;FBW[Von];b;FBW[Bis];n;b-v+1;m;MAX(n);d;ZUSPALTE(WENN(SEQUENZ(m;;0)<=MTRANS(n-1);MTRANS(v)+SEQUENZ(m;;0);NV());3;WAHR);HSTAPELN(d;TEXT(d;"TTTT"))))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_006",
                .Category = DemoCategory.Formula,
                .Title = "Primzahlen auflisten - Von Bis",
                .Tags = {"formel", "primzahlen", "start", "ende", "zahlen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Liste (B2:C5) werden die Primzahlen aufgelistet.

Aufgeteilt, da mit einer Spill-Formel - je nach Größe der vorgegebenen Zahlen - die Berechnung schnell zu umfangreich wird.

Formeln in E2, F2, G2, H2, J1 und K1.
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(Z;SEQUENZ(C2-B2+1;;B2);t;SEQUENZ(1;MAX(Z));FILTER(Z;(Z>1)*(MMULT(--(REST(Z;t)=0);MTRANS(t^0))=2)))
=LET(Z;SEQUENZ(C3-B3+1;;B3);t;SEQUENZ(1;MAX(Z));FILTER(Z;(Z>1)*(MMULT(--(REST(Z;t)=0);MTRANS(t^0))=2)))
=LET(Z;SEQUENZ(C4-B4+1;;B4);t;SEQUENZ(1;MAX(Z));FILTER(Z;(Z>1)*(MMULT(--(REST(Z;t)=0);MTRANS(t^0))=2)))
=LET(Z;SEQUENZ(C5-B5+1;;B5);t;SEQUENZ(1;MAX(Z));FILTER(Z;(Z>1)*(MMULT(--(REST(Z;t)=0);MTRANS(t^0))=2)))

=VSTAPELN("Gestapelt 1";VSTAPELN(E2#;F2#;G2#))

=VSTAPELN("Gestapelt 2";ZUSPALTE(E2:.G999;1;WAHR))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_007",
                .Category = DemoCategory.Formula,
                .Title = "Filtern bestimmter Tage aus Liste mit Datum",
                .Tags = {"formel", "filter", "datum", "liste", "zahlen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Liste (A2:C368 - Geburtstagsliste) werden vorgegebene Tage aufgelistet.
Formel_aus_einer_Geburtstagsliste_oder_anderen_Listen_mit_Datum_bestimmte_Tage_ausgeben_FILTER.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

Formeln in E2:H2, J2:M2, O2:R2, T1:W1.
In X1 ist eine Liste der Tage (Daten Gültigkeit).
Die Zellen in E2, G2, J2, L2, O2, Q2 sind "Benutzerdefiniertes Format". Je nach Aufbau der Formel gibt man 0 bis 6 oder 1 bis 7 ein.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=FILTER(C2:.C999;REST(C2:.C999;7)=E1;"----")
=LET(x;FILTER(C2:.C999;REST(C2:.C999;7)=E1;"----");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))
=FILTER(Tabelle1[Geburtsdatum];REST(Tabelle1[Geburtsdatum];7)=G1;"----")
=LET(x;FILTER(Tabelle1[Geburtsdatum];REST(Tabelle1[Geburtsdatum];7)=G1;"----");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))

=FILTER(C2:.C999;TEXT(C2:.C999;"tttt")=TEXT(J1;"tttt");"---")
=LET(x;FILTER(C2:.C999;TEXT(C2:.C999;"tttt")=TEXT(J1;"tttt");"---");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))
=FILTER(Tabelle1[Geburtsdatum];TEXT(Tabelle1[Geburtsdatum];"tttt")=TEXT(L1;"tttt");"---")
=LET(x;FILTER(Tabelle1[Geburtsdatum];TEXT(Tabelle1[Geburtsdatum];"tttt")=TEXT(L1;"tttt");"---");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))

=FILTER(C2:.C999;WOCHENTAG(C2:.C999;1)=O1;"----")
=LET(x;FILTER(C2:.C999;WOCHENTAG(C2:.C999;1)=O1;"----");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))
=FILTER(Tabelle1[Geburtsdatum];WOCHENTAG(Tabelle1[Geburtsdatum];1)=Q1;"----")
=LET(x;FILTER(Tabelle1[Geburtsdatum];WOCHENTAG(Tabelle1[Geburtsdatum];1)=Q1;"----");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1))

=VSTAPELN(X1;FILTER(C2:.C999;TEXT(C2:.C999;"tttt")=TEXT(X1;"tttt");"---"))
=VSTAPELN(X1;LET(x;FILTER(C2:.C999;TEXT(C2:.C999;"tttt")=TEXT(X1;"tttt");"---");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1)))
=VSTAPELN(X1;FILTER(Tabelle1[Geburtsdatum];TEXT(Tabelle1[Geburtsdatum];"tttt")=TEXT(X1;"tttt");"---"))
=VSTAPELN(X1;LET(x;FILTER(Tabelle1[Geburtsdatum];TEXT(Tabelle1[Geburtsdatum];"tttt")=TEXT(X1;"tttt");"---");SORTIERENNACH(x;MONAT(x)*100+TAG(x);1)))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_008",
                .Category = DemoCategory.Formula,
                .Title = "Aus Jahr und KW - Woche Von Bis in einer Zelle(n) darstellen",
                .Tags = {"formel", "kw", "datum", "woche", "zahlen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus Jahr und KW wird eine Woche in einer Zelle erstellt - z. B.:
KW 34 - 17.08.2026 - 23.08.2026
Formel_KW_Jahr_Datum_Woche_Von_Bis_in_einer_Zelle_ausgeben_mit_KW_am_Anfang.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

Formeln in I1, K1, M1.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=VSTAPELN("Jahr A2 - KW B2";TEXT(7*KÜRZEN((2&-1&-$A$2)/7+C2)-5;"TT.MM.JJJJ - ")&TEXT(7*KÜRZEN((2&-1&-$A$2)/7+C2)+1;"TT.MM.JJJJ"))
=LET(k;SEQUENZ($C$2);z;7*KÜRZEN((2&-1&-$A$2)/7+k);e;WENN($E$2;z-1;WENN($F$2;z;z+1));VSTAPELN("Jahr "&$A$2&" - KW bis "&$C$2;"KW "&k&" - "&TEXT(z-5;"TT.MM.JJJJ - ")&TEXT(e;"TT.MM.JJJJ")))
=VSTAPELN("Woche - Heute";LET(x;ISOKALENDERWOCHE(HEUTE());y;JAHR(HEUTE());z;7*KÜRZEN((2&-1&-y)/7+x);"KW "&x&" - "&TEXT(z-5;"TT.MM.JJJJ - ")&TEXT(z+1;"TT.MM.JJJJ")))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_009",
                .Category = DemoCategory.Formula,
                .Title = "Zwei Spalten in eine Spalte zusammenfassen",
                .Tags = {"formel", "spalte", "spalten", "kundennummer", "produktnummer"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Spalte A (Kundennummer) und Spalte B (Produktnummer) werden in eine Spalte zusammengefasst. Dabei werden zu jeder Kundennummer (in Spalte D nur die EINDEUTIGEN) alle Produkte ausgegeben.
Über die Bedingte Formatierung werden die Kundennummern in Spalte D und E farbig dargestellt (Formel =REST(ZEILE(A2)-2;20)=0).
Aus_zwei_Spalten_mit_Ueberschrift_EINE_Spalte_Namen_und_Produkte_untereinander.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

Formeln in D1 und E1.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(q;FILTER(A2:.A999;A2:.A999<>"");r;FILTER(B2:.B999;B2:.B999<>"");s;ZEILEN(q);t;ZEILEN(r);u;1+t;v;s*u;w;SEQUENZ(v);x;QUOTIENT(w-1;u)+1;y;REST(w-1;u);z;WENN(y=0;TEXT(INDEX(q;x);"@");INDEX(r;y));VSTAPELN({"Ausgabe"};z))
=LET(q;EINDEUTIG(FILTER(A2:.A999;A2:.A999<>""));r;FILTER(B2:.B999;B2:.B999<>"");s;ZEILEN(q);t;ZEILEN(r);u;1+t;v;s*u;w;SEQUENZ(v);x;QUOTIENT(w-1;u)+1;y;REST(w-1;u);z;WENN(y=0;TEXT(INDEX(q;x);"@");INDEX(r;y));VSTAPELN({"Ausgabe EINDEUTIG"};z))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0010",
                .Category = DemoCategory.Formula,
                .Title = "Datum umwandeln",
                .Tags = {"formel", "datum", "utc", "mez", "mesz", "vba", "power query"},
                .Description = TextBlock(
    <text>
        <![CDATA[
March 6 2020 8:00:12 AM
February 28 2020 11:17:26 AM
January 24 2020 3:22:44 PM
December 30 2023 1:38 PM
November 22 2024 7:29 AM
8/31/2025 8:15:57 AM
4/24/2022 9:31:16 AM
9/24/2026 9:31:16 PM
2026-11-22T14:30:00Z
2026-08-12T14:30:00Z

Diese Daten werden umgewandelt. Auch UTC nach MEZ/MESZ.
VBA_Power_Query_Formel_Datum_umwandeln.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\Demo_VBA_PQ_Formel

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

Formeln in C1, E1, H1, K2 und K3.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=VSTAPELN("Daten";MAP(DatenENUS[#Daten];LAMBDA(x;LET(a;TEXTTEILEN(GLÄTTEN(x);" ");n;SPALTEN(a);ds;INDEX(a;1;1);ts;INDEX(a;1;n-1);ap;INDEX(a;1;n);dp;WENN(ISTZAHL(SUCHEN("/";ds));TEXTTEILEN(ds;"/");"");dt;WENN(ISTZAHL(SUCHEN("/";ds));DATUM(--INDEX(dp;1;3);--INDEX(dp;1;1);--INDEX(dp;1;2));DATUM(--INDEX(a;1;3);XVERGLEICH(INDEX(a;1;1);{"January"."February"."March"."April"."May"."June"."July"."August"."September"."October"."November"."December"});--INDEX(a;1;2)));tp;TEXTTEILEN(ts;":");tm;ZEIT(REST(--INDEX(tp;1;1);12)+12*(ap="PM");--INDEX(tp;1;2);WENNFEHLER(--INDEX(tp;1;3);0));dt+tm))))
=LET(z;WEGLASSEN(C1#;1);VSTAPELN({"Datum"."Uhrzeit"};HSTAPELN(GANZZAHL(z);REST(z;1))))
=VSTAPELN({"Datum"."Uhrzeit"};LET(z;MAP(DatenENUS[#Daten];LAMBDA(x;LET(a;TEXTTEILEN(GLÄTTEN(x);" ");n;SPALTEN(a);ds;INDEX(a;1;1);ts;INDEX(a;1;n-1);ap;INDEX(a;1;n);dp;WENN(ISTZAHL(SUCHEN("/";ds));TEXTTEILEN(ds;"/");"");dt;WENN(ISTZAHL(SUCHEN("/";ds));DATUM(--INDEX(dp;1;3);--INDEX(dp;1;1);--INDEX(dp;1;2));DATUM(--INDEX(a;1;3);XVERGLEICH(INDEX(a;1;1);{"January"."February"."March"."April"."May"."June"."July"."August"."September"."October"."November"."December"});--INDEX(a;1;2)));tp;TEXTTEILEN(ts;":");tm;ZEIT(REST(--INDEX(tp;1;1);12)+12*(ap="PM");--INDEX(tp;1;2);WENNFEHLER(--INDEX(tp;1;3);0));dt+tm)));HSTAPELN(GANZZAHL(z);REST(z;1))))
=LET(v;A10;w;WERT(WECHSELN(TEIL(v;1;19);"T";" "));x;DATUM(JAHR(w);3;31-WOCHENTAG(DATUM(JAHR(w);3;31)+1));y;DATUM(JAHR(w);10;31-WOCHENTAG(DATUM(JAHR(w);10;31)+1));z;1+ WENN(UND(w>=x;w<y);1;0);w+z/24)
=LET(v;A11;w;WERT(WECHSELN(TEIL(v;1;19);"T";" "));x;DATUM(JAHR(w);3;31-WOCHENTAG(DATUM(JAHR(w);3;31)+1));y;DATUM(JAHR(w);10;31-WOCHENTAG(DATUM(JAHR(w);10;31)+1));z;1+ WENN(UND(w>=x;w<y);1;0);w+z/24)
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0011",
                .Category = DemoCategory.Formula,
                .Title = "Langer Text in Zellen aufteilen...",
                .Tags = {"auftrennen", "text", "aufteilen", "formel", "regex", "vba", "power query"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Lange Texte in Zellen werden nach vorgegebener Anzahl von Zeichen aufgetrennt.
Nicht mitten im Wort.
Verschiedene Möglichkeiten (in Spalten, Zeilen, Blöcken...).
Mit RegEx, Power Query, Formeln und VBA (UDF und Sub).

RegEx_Power_Query_Formel_VBA_Text_auftrennen.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(x;A2:.A999;lg;$D$1;WENNNV(WEGLASSEN(REDUCE("";x;LAMBDA(A;txt;VSTAPELN(A;LET(w;TEXTTEILEN(GLÄTTEN(txt);" ");erg;REDUCE("";w;LAMBDA(acc;z;LET(V;TEXTTEILEN(acc;"♦");lst;INDEX(V;1;SPALTEN(V));WENN(acc="";z;WENN(LÄNGE(lst)+1+LÄNGE(z)<=lg;acc&" "&z;acc&"♦"&z)))));TEXTTEILEN(erg;"♦")))));1);""))

=LET(txt;GLÄTTEN(A2);lg;$C$1;w;TEXTTEILEN(txt;" ");erg;REDUCE("";w;LAMBDA(A;z;LET(V;TEXTTEILEN(A;"♦");letzte;INDEX(V;1;SPALTEN(V));WENN(A="";z;WENN(LÄNGE(letzte)+1+LÄNGE(z)<=lg;A&" "&z;A&"♦"&z)))));MTRANS(TEXTTEILEN(erg;"♦")))
=LET(x;A2:.A999;lg;C1;WEGLASSEN(REDUCE("";x;LAMBDA(A;txt;VSTAPELN(A;LET(w;TEXTTEILEN(GLÄTTEN(txt);" ");erg;REDUCE("";w;LAMBDA(acc;z;LET(V;TEXTTEILEN(acc;"♦");lst;INDEX(V;1;SPALTEN(V));WENN(acc="";z;WENN(LÄNGE(lst)+1+LÄNGE(z)<=lg;acc&" "&z;acc&"♦"&z)))));MTRANS(TEXTTEILEN(erg;"♦"))))));1))
=LET(x;A2:.A999;lg;$C$1;WENNNV(WEGLASSEN(REDUCE("";x;LAMBDA(A;txt;HSTAPELN(A;MTRANS(LET(w;TEXTTEILEN(GLÄTTEN(txt);" ");erg;REDUCE("";w;LAMBDA(acc;z;LET(V;TEXTTEILEN(acc;"♦");lst;INDEX(V;1;SPALTEN(V));WENN(acc="";z;WENN(LÄNGE(lst)+1+LÄNGE(z)<=lg;acc&" "&z;acc&"♦"&z)))));TEXTTEILEN(erg;"♦"))))));;1);""))

=MTRANS(fncTextSplit(A2;25))
=LET(x;A2:.A999;WEGLASSEN(REDUCE("";x;LAMBDA(A;T;VSTAPELN(A;MTRANS(fncTextSplit(T;$C$1)))));1))
=fncTexteSplit(A2;C1)
=fncTextSplit(A2;25)
=fncTexteSplitZ(A2:A14;C1)
=LET(x;A2:A14;WENNNV(WEGLASSEN(REDUCE("";x;LAMBDA(A;T;HSTAPELN(A;MTRANS(fncTextSplit(T;$C$1)))));;1);""))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0012",
                .Category = DemoCategory.Formula,
                .Title = "Werte aus Spalten in einer Spalte ausgeben...",
                .Tags = {"auftrennen", "text", "aufteilen", "formel", "m-code", "vba", "power query"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Daten aus Spalten (im Beispiel A:F) werden in eine Spalte zusammengeführt.
Mit Power Query und Formeln gelöst. Aktualisierung der Power Query Abfragen mit VBA.

PQ_Power_Query_Formeln_mehrere_Spalten_in_EINE_Spalte.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);s;XVERGLEICH(WAHR;INDEX($A:$K;k+1;0)<>"";0;-1);d;INDEX($A:$K;k+1;1):INDEX($A:$K;z;s);ZUSPALTE(d;1;WAHR)))

=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);s;XVERGLEICH(WAHR;INDEX($A:$K;k+1;0)<>"";0;-1);d;INDEX($A:$K;k+1;1):INDEX($A:$K;z;s);ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";ZUSPALTE(A1:.K999;;WAHR))

=VSTAPELN("Liste";ZUSPALTE(A1:.K999))

=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);d;INDEX($A:$F;k+1;1):INDEX($A:$F;z;SPALTEN($A:$F));ZUSPALTE(d;1;WAHR)))

=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);d;INDEX($A:$F;k+1;1):INDEX($A:$F;z;SPALTEN($A:$F));ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);s;ANZAHL2(INDEX($1:$1048576;k+1;0));d;INDEX($1:$1048576;k+1;1):INDEX($1:$1048576;z;s);ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";LET(k;0;z;ANZAHL2($A:$A);s;ANZAHL2(INDEX($1:$1048576;k+1;0));d;INDEX($1:$1048576;k+1;1):INDEX($1:$1048576;z;s);ZUSPALTE(d;1;WAHR)))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);s;XVERGLEICH(WAHR;INDEX($A:$K;k+1;0)<>"";0;-1);d;INDEX($A:$K;k+1;1):INDEX($A:$K;z;s);ZUSPALTE(d;1;WAHR)))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);s;XVERGLEICH(WAHR;INDEX($A:$K;k+1;0)<>"";0;-1);d;INDEX($A:$K;k+1;1):INDEX($A:$K;z;s);ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";ZUSPALTE(A2:.K999;;WAHR))

=VSTAPELN("Liste";ZUSPALTE(A2:.K999))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);d;INDEX($A:$F;k+1;1):INDEX($A:$F;z;SPALTEN($A:$F));ZUSPALTE(d;1;WAHR)))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);d;INDEX($A:$F;k+1;1):INDEX($A:$F;z;SPALTEN($A:$F));ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);s;ANZAHL2(INDEX($1:$1048576;k+1;0));d;INDEX($1:$1048576;k+1;1):INDEX($1:$1048576;z;s);ZUSPALTE(d;1;FALSCH)))

=VSTAPELN("Liste";LET(k;1;z;ANZAHL2($A:$A);s;ANZAHL2(INDEX($1:$1048576;k+1;0));d;INDEX($1:$1048576;k+1;1):INDEX($1:$1048576;z;s);ZUSPALTE(d;1;WAHR)))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0013",
                .Category = DemoCategory.Formula,
                .Title = "Geburtstagsliste nach Monaten...",
                .Tags = {"geburtstag", "liste", "datum", "formel", "m-code", "vba", "power query", "pivot"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Eine Geburtstagsliste wird mit Formeln erweitert.
Anschließend mit einer Pivot und einem Datenschnitt (Mehrfachauswahl möglich) nach Monaten gefiltert.

Power_Query_Pivot_mit_Formel_Geburtstagsliste_Monate.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=TEXT(B2;"TTTT")
=TEXT(DATUM(JAHR(HEUTE());MONAT(B2);TAG(B2));"TTTT")
=DATEDIF(B2;HEUTE();"y")
=WENN(DATUM(JAHR(HEUTE());MONAT(B2);TAG(B2))<HEUTE();DATUM(JAHR(HEUTE())+1;MONAT(B2);TAG(B2));DATUM(JAHR(HEUTE());MONAT(B2);TAG(B2)))
=DATEDIF(HEUTE();F2;"d")
=WENNFEHLER(LET(sel;MONAT(FILTER(J3:.J999;ISTZAHL(J3:.J999)));allm;SEQUENZ(12);m;FILTER(allm;ISTZAHL(VERGLEICH(allm;sel;0)));n;ZEILEN(m);WENN(n=1;"Geburtstagsliste "&TEXT(DATUM(2000;INDEX(m;1);1);"MMMM");LET(prev;VSTAPELN(-1;WEGLASSEN(m;-1));nxt;VSTAPELN(WEGLASSEN(m;1);13);starts;FILTER(m;m-prev>1);ends;FILTER(m;nxt-m>1);g;ZEILEN(starts);parts;MAP(starts;ends;LAMBDA(a;b;WENN(a=b;TEXT(DATUM(2000;a;1);"MMMM");WENN(ODER(g=1;g>=3);"von ";"")&TEXT(DATUM(2000;a;1);"MMMM")&" bis "&TEXT(DATUM(2000;b;1);"MMMM"))));"Geburtstagsliste "&WENN(g=1;INDEX(parts;1);WENN(g=2;INDEX(parts;1)&" und "&INDEX(parts;2);TEXTVERKETTEN(", ";WAHR;ÜBERNEHMEN(parts;g-1))&" und "&INDEX(parts;g))))));"Geburtstagsliste")

=WENNFEHLER(LET(sel;MONAT(FILTER(E3:.E999;ISTZAHL(E3:.E999)));allm;SEQUENZ(12);m;FILTER(allm;ISTZAHL(VERGLEICH(allm;sel;0)));n;ZEILEN(m);WENN(n=1;"Geburtstagsliste "&TEXT(DATUM(2000;INDEX(m;1);1);"MMMM");LET(prev;VSTAPELN(-1;WEGLASSEN(m;-1));nxt;VSTAPELN(WEGLASSEN(m;1);13);starts;FILTER(m;m-prev>1);ends;FILTER(m;nxt-m>1);g;ZEILEN(starts);parts;MAP(starts;ends;LAMBDA(a;b;WENN(a=b;TEXT(DATUM(2000;a;1);"MMMM");WENN(ODER(g=1;g>=3);"von ";"")&TEXT(DATUM(2000;a;1);"MMMM")&" bis "&TEXT(DATUM(2000;b;1);"MMMM"))));"Geburtstagsliste "&WENN(g=1;INDEX(parts;1);WENN(g=2;INDEX(parts;1)&" und "&INDEX(parts;2);TEXTVERKETTEN(", ";WAHR;ÜBERNEHMEN(parts;g-1))&" und "&INDEX(parts;g))))));"Geburtstagsliste")
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0014",
                .Category = DemoCategory.Formula,
                .Title = "Text auftrennen - Zahlen vervollständigen...",
                .Tags = {"text", "liste", "aufteilen", "formel", "trennen", "vervollständigen", "zahlen"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Strings (hier A2:A7) werden aufgeteilt und wenn vorhanden (r4-7) werden die Zahlen vervollständigt.
Steht am Ende z. B. nur r3 passiert nichts.
Formeln zum "ziehen" und "Spill-Formeln".
Die Formeln in B11:Bx und D10 sind über LAMBDA - siehe Namens-Manager.

String_aufteilen_Zahlen_vervollstaendigen.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(t;A2;p;TEXTNACH(t;"r");v;TEXTTEILEN(p;"-");WENN(SPALTEN(v)=1;t;TEXTVOR(t;"r")&"r"&TEXTVERKETTEN(",";;SEQUENZ(;--INDEX(v;1;2)---INDEX(v;1;1)+1;--INDEX(v;1;1)))))

=rWahl(A2)

=VSTAPELN(A1;NACHZEILE(A2:.A999;LAMBDA(t;LET(p;TEXTNACH(t;"r");v;TEXTTEILEN(p;"-");WENN(SPALTEN(v)=1;t;TEXTVOR(t;"r")&"r"&TEXTVERKETTEN(",";;SEQUENZ(;--INDEX(v;1;2)---INDEX(v;1;1)+1;--INDEX(v;1;1))))))))

=VSTAPELN(A1;NACHZEILE(A2:A7;LAMBDA(t;rWahl(t))))

=VSTAPELN(A1;NACHZEILE(A2:.A999;LAMBDA(t;LET(p;TEXTNACH(t;"r");v;TEXTTEILEN(p;"-");a;--INDEX(v;1;1);e;--INDEX(v;1;2);WENN(SPALTEN(v)=1;t;TEXTVOR(t;"r")&"r"&TEXTVERKETTEN(",";;SEQUENZ(;e-a+1;a)))))))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0015",
                .Category = DemoCategory.Formula,
                .Title = "Längste Reihe positiver Zahlen...",
                .Tags = {"zahl", "positiv", "reihe", "formel", "let", "längste"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus einer Reihe von Zahlen wird die längste positive Zahlenreihe gesucht.
Ausgegeben werden - welche Zahl, Länge, Start, Ende und Summe.
Auch mehrere gleiche Zahlenreihen sind berücksichtigt.

PQ_Formel_Laengste_Reihe_positive_Zahlen.xlsx

Formeln in C5, F5, J5 und P5.

Auch mit Power Query gelöst.

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(q;Tabelle1[Zahlen];r;ANZAHL(q);s;SCAN(0;SEQUENZ(r);LAMBDA(t;u;LET(v;INDEX(q;u);w;WENN(u=1;0;INDEX(q;u-1));WENN(v>0;WENN(UND(u>1;v=w);t+1;1);0))));x;MAX(s);y;VERGLEICH(x;s;0);z;INDEX(q;y);VSTAPELN(HSTAPELN("Länge";"Summe");HSTAPELN(x;z*x)))

=LET(q;Tabelle1[Zahlen];r;ANZAHL(q);s;SCAN(0;SEQUENZ(r);LAMBDA(t;u;LET(v;INDEX(q;u);w;WENN(u=1;0;INDEX(q;u-1));WENN(v>0;WENN(UND(u>1;v=w);t+1;1);0))));x;MAX(s);y;VERGLEICH(x;s;0);z;INDEX(q;y);VSTAPELN(HSTAPELN("Zahl";"Länge";"Summe");HSTAPELN(z;x;z*x)))

=LET(q;Tabelle1[Zahlen];r;ANZAHL(q);s;SCAN(0;SEQUENZ(r);LAMBDA(t;u;LET(v;INDEX(q;u);w;WENN(u=1;0;INDEX(q;u-1));WENN(v>0;WENN(UND(u>1;v=w);t+1;1);0))));x;MAX(s);y;VERGLEICH(x;s;0);z;INDEX(q;y);VSTAPELN(HSTAPELN("Zahl";"Länge";"Start";"Ende";"Summe");HSTAPELN(z;x;y-x+1;y;z*x)))

=LET(q;Tabelle1[Zahlen];r;ANZAHL(q);s;SCAN(0;SEQUENZ(r);LAMBDA(t;u;LET(v;INDEX(q;u);w;WENN(u=1;0;INDEX(q;u-1));WENN(v>0;WENN(UND(u>1;v=w);t+1;1);0))));x;MAX(s);y;FILTER(SEQUENZ(r);s=x);z;INDEX(q;y);VSTAPELN(HSTAPELN("Zahl";"Länge";"Start";"Ende";"Summe");HSTAPELN(z;x+0*y;y-x+1;y;z*x)))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0016",
                .Category = DemoCategory.Formula,
                .Title = "Variationen mit Datum...",
                .Tags = {"tag", "datum", "februar", "formel", "monat", "jahr"},
                .Description = TextBlock(
    <text>
        <![CDATA[
15 Tabellenblätter - Variationen mit Datum.
Erstes Tabellenblatt "Übersicht" mit Erklärungen.

Formel_Variationen_mit_Datum.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Es sind viele Formeln.
Bitte in die Beispieldatei schauen.
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0017",
                .Category = DemoCategory.Formula,
                .Title = "Zahlenfolgen - Von Fibonacci bis zur eigenen Folge...",
                .Tags = {"fibonacci", "zahlenfolge", "tribonacci", "formel", "startwerte", "gewichtung"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Von Fibonacci und Lucas bis zu Tribonacci und gewichteten Zahlenfolgen:
Diese Demo zeigt, wie sich mathematische Zahlenfolgen mit modernen Excel-Formeln (LET/LAMBDA/MAP/REDUCE),
VBA und Power Query berechnen lassen. Mit frei wählbaren Startwerten, Gewichtungen und interaktiver Auswahl.

Formeln in A1, B1, D1, F1, H1, I1, K1, M1 und O1.

Auch in VBA und Power Query gelöst.

Fibonacci_and_More.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=VSTAPELN("Fibonacci 1";LET(n;15;fib;LAMBDA(selbst;k;WENN(k<=2;1;selbst(selbst;k-1)+selbst(selbst;k-2)));MAP(SEQUENZ(n);LAMBDA(k;fib(fib;k)))))

=VSTAPELN("Fibonacci 0";LET(n;15;fib;LAMBDA(selbst;k;WENN(k<2;k;selbst(selbst;k-1)+selbst(selbst;k-2)));MAP(SEQUENZ(n;;0);LAMBDA(k;fib(fib;k)))))

=VSTAPELN("Lucas Zahlen";LET(n;15;start1;2;start2;1;step;1;folge;LAMBDA(selbst;k;WENN(k=1;start1;WENN(k=2;start2;selbst(selbst;k-step)+selbst(selbst;k-step-1))));MAP(SEQUENZ(n;1;1;step);LAMBDA(k;folge(folge;k)))))

=VSTAPELN("Misc_1";LET(n;15;start1;0;start2;1;start3;2;operation;LAMBDA(a;b;c;a+b+c);folge;LAMBDA(selbst;k;WENN(k=1;start1;WENN(k=2;start2;WENN(k=3;start3;operation(selbst(selbst;k-1);selbst(selbst;k-2);selbst(selbst;k-3))))));MAP(SEQUENZ(n);LAMBDA(k;folge(folge;k)))))

=VSTAPELN("Misc_2";LET(n;15;start;{0;1;1};m;ZEILEN(start);operation;LAMBDA(v;SUMME(v));folge;LAMBDA(selbst;k;WENN(k<=m;INDEX(start;k);operation(MAP(SEQUENZ(m;1;k-1;-1);LAMBDA(i;selbst(selbst;i))))));MAP(SEQUENZ(n);LAMBDA(k;folge(folge;k)))))

=VSTAPELN("Misc_3";LET(n;15;start;{2;1};m;ZEILEN(start);operation;LAMBDA(v;SUMME(v));folge;LAMBDA(selbst;k;WENN(k<=m;INDEX(start;k);operation(MAP(SEQUENZ(m;1;k-1;-1);LAMBDA(i;selbst(selbst;i))))));MAP(SEQUENZ(n);LAMBDA(k;folge(folge;k)))))

=VSTAPELN("Mit Gewichtung";LET(n;15;start;{0;1;1};weights;{1;2;1};m;ZEILEN(start);operation;LAMBDA(v;SUMME(v*weights));folge;LAMBDA(selbst;k;WENN(k<=m;INDEX(start;k);operation(MAP(SEQUENZ(m;1;k-1;-1);LAMBDA(i;selbst(selbst;i))))));MAP(SEQUENZ(n);LAMBDA(k;folge(folge;k)))))

=LET(n;15;start;{0;1;1};weights;{1;1;1};m;ZEILEN(start);trenn;"|";zustand;TEXTVERKETTEN(trenn;WAHR;start);folge;SCAN(zustand;SEQUENZ(n-m);LAMBDA(a;k;LET(v;--TEXTTEILEN(a;;trenn);neu;SUMME(v*weights);TEXTVERKETTEN(trenn;WAHR;VSTAPELN(WEGLASSEN(v;1);neu)))));VSTAPELN("Tribonacci/SCAN/MAP";start;MAP(folge;LAMBDA(x;--TEXTNACH(x;trenn;-1)))))

=LET(n;15;start;{0;1;1};weights;{1;1;1};m;ZEILEN(start);folge;REDUCE(start;SEQUENZ(n-m);LAMBDA(a;k;LET(v;INDEX(a;SEQUENZ(m;1;ZEILEN(a);-1));neu;SUMME(v*weights);VSTAPELN(a;neu))));VSTAPELN("Tribonacci/REDUCE";folge))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0018",
                .Category = DemoCategory.Formula,
                .Title = "Kalender - lang und quer - erstellen...",
                .Tags = {"kalender", "formeln", "let", "sequenz", "bundesland", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Jahreskalender für alle 16 Bundesländer mit gesetzlichen Feiertagen, ISO-Kalenderwochen, Schaltjahren und zwei Ansichten.
Gelöst mit Formeln, VBA und Power Query.

Kalender_Formel_VBA_Power_Query.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(
 j;Vorgaben!$A$2;
 land;Vorgaben!$B$2;
 a;REST(j;19);
 b;GANZZAHL(j/100);
 c;REST(j;100);
 d;GANZZAHL(b/4);
 e;REST(b;4);
 f;GANZZAHL((b+8)/25);
 g;GANZZAHL((b-f+1)/3);
 h;REST(19*a+b-d-g+15;30);
 i;GANZZAHL(c/4);
 k;REST(c;4);
 l;REST(32+2*e+2*i-h-k;7);
 m;GANZZAHL((a+11*h+22*l)/451);
 om;GANZZAHL((h+l-7*m+114)/31);
 ot;REST(h+l-7*m+114;31)+1;
 ostern;DATUM(j;om;ot);
 namen;$H$2:$H$21;
 daten;VSTAPELN(
  DATUM(j;1;1);
  DATUM(j;1;6);
  DATUM(j;3;8);
  ostern-2;
  ostern;
  ostern+1;
  DATUM(j;5;1);
  ostern+39;
  ostern+49;
  ostern+50;
  ostern+60;
  DATUM(j;8;8);
  DATUM(j;8;15);
  DATUM(j;9;20);
  DATUM(j;10;3);
  DATUM(j;10;31);
  DATUM(j;11;1);
  DATUM(j;11;22)-REST(WOCHENTAG(DATUM(j;11;22);2)-3;7);
  DATUM(j;12;25);
  DATUM(j;12;26)
 );
 nr;SEQUENZ(20);
 art;WENN(ISTZAHL(XVERGLEICH(nr;{4;5;6;8;9;10;11;18}));"Beweglich";"Fest");
 matrix;$I$2:$X$21;
 gueltig;MAP(nr;LAMBDA(z;
  LET(anz;SUMME(INDEX(matrix;z;0));
   WENN(anz=16;"Bundesweit";
    WENN(anz=0;"Regionaler Sonderfall";"Regional"))
  )
 ));
 gesetzlich;INDEX(matrix;0;XVERGLEICH(land;$I$1:$X$1));
 HSTAPELN(
  namen;
  daten;
  TEXT(daten;"TTTT");
  art;
  gueltig;
  gesetzlich
 )
)

=LET(
 j;Vorgaben!$A$2;
 tage;DATUM(j+1;1;1)-DATUM(j;1;1);
 datum;SEQUENZ(tage;;DATUM(j;1;1));
 wt;WOCHENTAG(datum;2);
 kw;WENN(Vorgaben!$D$2;ISOKALENDERWOCHE(datum);WENN(datum;"";""));
 ftDatum;Feiertage!$B$2:$B$21;
 ftName;Feiertage!$A$2:$A$21;
 ftGilt;Feiertage!$F$2:$F$21;
 feiertag;MAP(datum;LAMBDA(d;
  WENNFEHLER(
   INDEX(ftName;XVERGLEICH(1;(ftDatum=d)*(ftGilt=1);0));
   ""
  )
 ));
 typ;WENN(feiertag<>"";"Feiertag";
     WENN(wt=6;"Samstag";
      WENN(wt=7;"Sonntag";"Werktag")));
 HSTAPELN(
  datum;
  TEXT(datum;"TTTT");
  kw;
  feiertag;
  typ
 )
)

=MTRANS(Formel_Kalender_Lang!A2#)
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0019",
                .Category = DemoCategory.Formula,
                .Title = "Freitext - PNR-Nummern auslesen...",
                .Tags = {"text", "formeln", "let", "sequenz", "regex", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Aus Freitext sollen unterschiedlich viele PNR-Nummern in dynamische Spalten PNR1, PNR2, … ausgegeben werden.
Gelöst mit Formeln, Regex, VBA und Power Query.

Demo_Regex_Formel_PQ_VBA.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=WEGLASSEN(REDUCE("";A2:.A999;LAMBDA(x;y;WENNFEHLER(VSTAPELN(x;WEGLASSEN(TEXTTEILEN(y;",");;-1));"")));1)

=WEGLASSEN(REDUCE("";FILTER(A2:.A999;A2:.A999<>"");LAMBDA(x;y;VSTAPELN(x;TEXTTEILEN(REGEXERSETZEN(y;", [^,]+$";"");", ";;1))));1)

=WEGLASSEN(REDUCE("";A2:.A999;LAMBDA(x;y;VSTAPELN(x;TEXTTEILEN(REGEXERSETZEN(y;", [^,]+$";"");", ";;1))));1)

=WEGLASSEN(REDUCE("";FILTER(A2:.A999;A2:.A999<>"");LAMBDA(x;y;VSTAPELN(x;TEXTTEILEN(TEXTVOR(y;", ";-1);", ";;1))));1)

=TEXTTEILEN(TEXTVERKETTEN(ZEICHEN(10);WAHR;TEXTVOR(FILTER(A2:.A999;A2:.A999<>"");", ";-1));", ";ZEICHEN(10);WAHR)

=LET(
 d;FILTER(A2:A999;A2:A999<>"");
 muster;"(?i)PNRNummer_\d+";
 z;MAP(d;LAMBDA(x;WENNFEHLER(TEXTVERKETTEN("♦";WAHR;REGEXEXTRAHIEREN(x;muster;1));"")));
 b;MAX(MAP(z;LAMBDA(x;WENN(x="";0;SPALTEN(TEXTTEILEN(x;"♦"))))));
 WENN(b=0;"Keine Treffer";
  VSTAPELN(
   "PNR"&SEQUENZ(1;b);
   MATRIXERSTELLEN(ZEILEN(d);b;
    LAMBDA(r;s;
     WENNFEHLER(
      TEXTVOR(TEXTNACH("♦"&ZEILENWAHL(z;r)&"♦";"♦";s);"♦");
      ""
     )
    )
   )
  )
 )
)

=LET(
 d;FILTER(A2:A999;A2:A999<>"");
 z;MAP(d;LAMBDA(x;
  LET(
   t;TEXTTEILEN(x;",");
   WENN(SPALTEN(t)>1;
    TEXTVERKETTEN("♦";FALSCH;GLÄTTEN(WEGLASSEN(t;;-1)));
    ""
   )
  )
 ));
 b;MAX(MAP(z;LAMBDA(x;
  WENN(x="";0;SPALTEN(TEXTTEILEN(x;"♦")))
 )));
 WENN(b=0;"Keine Werte";
  VSTAPELN(
   "PNR"&SEQUENZ(1;b);
   MATRIXERSTELLEN(ZEILEN(d);b;
    LAMBDA(r;s;
     WENNFEHLER(
      TEXTVOR(TEXTNACH("♦"&ZEILENWAHL(z;r)&"♦";"♦";s);"♦");
      ""
     )
    )
   )
  )
 )
)

=LET(
 d;FILTER(A2:A999;A2:A999<>"");
 muster;"(?i)^\s*PNRNummer_\d+(?:\s*,\s*PNRNummer_\d+)*";
 z;MAP(d;LAMBDA(x;
  WENNFEHLER(
   TEXTVERKETTEN("♦";WAHR;
    REGEXEXTRAHIEREN(
     REGEXEXTRAHIEREN(x;muster);
     "(?i)PNRNummer_\d+";1
    )
   );"")
 ));
 b;MAX(MAP(z;LAMBDA(x;
  WENN(x="";0;SPALTEN(TEXTTEILEN(x;"♦")))
 )));
 WENN(b=0;"Keine Treffer";
  VSTAPELN(
   "PNR"&SEQUENZ(1;b);
   MATRIXERSTELLEN(ZEILEN(d);b;
    LAMBDA(r;s;
     WENNFEHLER(
      TEXTVOR(TEXTNACH("♦"&ZEILENWAHL(z;r)&"♦";"♦";s);"♦");
      ""
     )
    )
   )
  )
 )
)
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0020",
                .Category = DemoCategory.Formula,
                .Title = "Zerlegung, Normalisierung und Plausibilität - Kennzeichen...",
                .Tags = {"kennzeichen", "formeln", "let", "sequenz", "lambda", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Vier Wege zur Zerlegung, Normalisierung und Plausibilitätsprüfung deutscher Kfz-Kennzeichen.
Gelöst mit Formeln, Regex, VBA und Power Query.

RegEx_PQ_Formel_VBA_Kennzeichen_Demo.xlsb

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(
k;tblKennzeichen[Kennzeichen];
kopf;HSTAPELN("Eingabe";"Bezirk";"Buchstaben";"Nummer";"Zusatz";"Von";"Bis";"Normalisiert";"Status";"Diagnose");
abc;"ABCDEFGHIJKLMNOPQRSTUVWXYZ";
ziff;"0123456789";
nur;LAMBDA(t;zeichen;UND(LÄNGE(t)>0;SUMME(--ISTZAHL(SUCHEN(TEIL(t;SEQUENZ(MAX(1;LÄNGE(t)));1);zeichen)))=LÄNGE(t)));
leer;HSTAPELN("";"";"";"";"";"";"");
REDUCE(kopf;k;LAMBDA(a;x;
LET(
roh;GROSS(GLÄTTEN(WECHSELN(SÄUBERN(x);ZEICHEN(160);" ")));
slash;LÄNGE(roh)-LÄNGE(WECHSELN(roh;"/";""));
st;WENN(slash=1;TEXTVOR(roh;"/");roh);
en;WENN(slash=1;GLÄTTEN(TEXTNACH(roh;"/"));"");
von;WENN(slash=1;RECHTS(GLÄTTEN(st);2);"");
bis;en;
sf;UND(slash=1;LÄNGE(von)=2;LÄNGE(bis)=2;nur(von;ziff);nur(bis;ziff);WENNFEHLER(WERT(von)>=1;FALSCH);WENNFEHLER(WERT(von)<=12;FALSCH);WENNFEHLER(WERT(bis)>=1;FALSCH);WENNFEHLER(WERT(bis)<=12;FALSCH));
basis;WENN(slash=0;roh;WENN(sf;GLÄTTEN(LINKS(GLÄTTEN(st);LÄNGE(GLÄTTEN(st))-2));""));
ende;RECHTS(basis;1);
zus;WENN(ODER(ende="E";ende="H");ende;"");
ohne;WENN(zus<>"";GLÄTTEN(LINKS(basis;LÄNGE(basis)-1));basis);
zz;TEIL(ohne;SEQUENZ(MAX(1;LÄNGE(ohne)));1);
pos;WENNFEHLER(XVERGLEICH(WAHR;ISTZAHL(SUCHEN(zz;ziff));0);0);
bt;WENN(pos>0;LINKS(ohne;pos-1);"");
nr;WENN(pos>0;GLÄTTEN(TEIL(ohne;pos;999));"");
grp;WENNFEHLER(TEXTTEILEN(GLÄTTEN(WECHSELN(bt;"-";" "));" ";;WAHR);"");
anz;SPALTEN(grp);
kompakt;WECHSELN(WECHSELN(bt;" ";"");"-";"");
bez;WENN(anz=2;INDEX(grp;1;1);WENN(UND(anz=1;LÄNGE(kompakt)>=2);LINKS(kompakt;MIN(3;LÄNGE(kompakt)-1));""));
bst;WENN(anz=2;INDEX(grp;1;2);WENN(UND(anz=1;LÄNGE(kompakt)>=2);TEIL(kompakt;LÄNGE(bez)+1;99);""));
bOK;UND(LÄNGE(bez)>=1;LÄNGE(bez)<=3;nur(bez;abc));
gOK;UND(LÄNGE(bst)>=1;LÄNGE(bst)<=2;nur(bst;abc));
nOK;UND(LÄNGE(nr)>=1;LÄNGE(nr)<=4;nur(nr;ziff));
zeichenOK;IDENTISCH(WECHSELN(WECHSELN(ohne;" ";"");"-";"");kompakt&nr);
trennerOK;UND(
ISTFEHLER(SUCHEN("--";ohne));
ISTFEHLER(SUCHEN("- -";ohne));
ISTFEHLER(SUCHEN("-";nr));
anz>=1;anz<=2
);
struktur;UND(bOK;gOK;nOK;zeichenOK;trennerOK;ODER(slash=0;sf));
norm;WENN(struktur;bez&"-"&bst&" "&nr&zus&WENN(slash=1;" "&von&"/"&bis;"");"");
nn;WENN(struktur;WERT(nr);0);
vn;WENN(sf;WERT(von);0);
bn;WENN(sf;WERT(bis);0);
monate;WENN(sf;bn-vn+1;0);
laenge;LÄNGE(bez&bst&nr&zus);
mehr;UND(struktur;anz=1;LÄNGE(kompakt)>=3;LÄNGE(kompakt)<=4);
fNummer;UND(struktur;nn=0);
fLaenge;UND(struktur;laenge>8);
fSaison;UND(struktur;sf;bn<vn);
fKurz;UND(struktur;sf;bn>=vn;monate<2);
fLang;UND(struktur;sf;monate>11);
fNorm;UND(struktur;NICHT(IDENTISCH(x;norm)));
fehler;TEXTVERKETTEN(" | ";WAHR;
WENN(fNummer;"Nummer ist 0";"");
WENN(fLaenge;"Mehr als 8 Zeichen";"");
WENN(fSaison;"Saisonende vor Saisonbeginn";"");
WENN(fKurz;"Saison kürzer als 2 Monate";"");
WENN(fLang;"Saison länger als 11 Monate";"");
WENN(mehr;"Aufteilung möglicherweise mehrdeutig";"")
);
status;WENN(NICHT(struktur);"Kein Treffer";WENN(fehler<>"";"Prüfen";WENN(fNorm;"Normalisiert";"OK")));
diagnose;WENN(NICHT(struktur);"Struktur nicht erkannt";WENN(fehler<>"";fehler;WENN(fNorm;"Schreibweise vereinheitlicht";"Keine Auffälligkeiten")));
VSTAPELN(a;HSTAPELN(x;WENN(struktur;bez;"");WENN(struktur;bst;"");WENN(struktur;nr;"");WENN(struktur;zus;"");WENN(struktur;von;"");WENN(struktur;bis;"");norm;status;diagnose))
))))
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0021",
                .Category = DemoCategory.Formula,
                .Title = "Monatsauswertung - Formeln, Power Query und Power Pivot...",
                .Tags = {"monatsauswertung", "formeln", "let", "tag", "stunden", "varianten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Monatsauswertung von Mitarbeiterbuchungen.
Gelöst mit Formeln, Pivot und Power Query.

Demo_Power_Query_Formeln_Gruppieren.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
=LET(
    Pers;tblDaten[Pers.-Nr.];
    Name;tblDaten[Mitarbeiter];
    PNr;SORTIEREN(EINDEUTIG(Pers));
    HSTAPELN(PNr;XVERWEIS(PNr;Pers;Name))
)

=LET(
    Pers;tblDaten[Pers.-Nr.];
    Datum;tblDaten[Datum];
    Std;tblDaten[Std. Menge];
    Kombi;EINDEUTIG(HSTAPELN(Pers;Datum));
    Stunden;SUMMEWENNS(Std;
        Pers;SPALTENWAHL(Kombi;1);
        Datum;SPALTENWAHL(Kombi;2));
    HSTAPELN(Kombi;Stunden)
)

=LET(
    Pers;tblDaten[Pers.-Nr.];
    Name;tblDaten[Mitarbeiter];
    Datum;tblDaten[Datum];
    Std;tblDaten[Std. Menge];
    Lohnart;tblDaten[Lohnart Bezeichnung];
    PNr;SORTIEREN(EINDEUTIG(Pers));
    MA;XVERWEIS(PNr;Pers;Name);
    MonatsStd;SUMMEWENNS(Std;Pers;PNr);
    Tage8;MAP(PNr;LAMBDA(p;
        LET(
            Tage;EINDEUTIG(FILTER(Datum;Pers=p));
            SUMME(--(SUMMEWENNS(Std;Pers;p;Datum;Tage)>=8))
        )
    ));
    Urlaub;MAP(PNr;LAMBDA(p;
        LET(
            Tage;EINDEUTIG(FILTER(Datum;Pers=p));
            SUMME(--(ZÄHLENWENNS(Pers;p;Datum;Tage;Lohnart;"Urlaub")>0))
        )
    ));
    Krank;MAP(PNr;LAMBDA(p;
        LET(
            Tage;EINDEUTIG(FILTER(Datum;Pers=p));
            SUMME(--(ZÄHLENWENNS(Pers;p;Datum;Tage;Lohnart;"Krankheitstage")>0))
        )
    ));
    VSTAPELN(
        {"Pers.-Nr."."Mitarbeiter"."Anzahl Monatsstunden"."Anzahl Tage ≥8h"."Anzahl-Url.-Tage"."Anzahl-Kranktage"};
        HSTAPELN(PNr;MA;MonatsStd;Tage8;Urlaub;Krank)
    )
)

=LET(
    Pers;tblDaten[Pers.-Nr.];
    Name;tblDaten[Mitarbeiter];
    Datum;tblDaten[Datum];
    Std;tblDaten[Std. Menge];
    Lohnart;tblDaten[Lohnart Bezeichnung];
    VSTAPELN(
        {"Pers.-Nr."."Mitarbeiter"."Datum"."Tagesstunden"."Urlaubsbuchungen"."Krankheitsbuchungen"};
        GRUPPIERENNACH(
            HSTAPELN(Pers;Name;Datum);
            HSTAPELN(Std;--(Lohnart="Urlaub");--(Lohnart="Krankheitstage"));
            SUMME;0;0
        )
    )
)

=LET(
    Daten;WEGLASSEN(A2#;1);
    Std;SPALTENWAHL(Daten;4);
    VSTAPELN(
        {"Pers.-Nr."."Mitarbeiter"."Datum"."Tagesstunden"."Tag ≥8h"."Urlaubstag"."Krankheitstag"};
        HSTAPELN(
            SPALTENWAHL(Daten;1;2;3);
            Std;
            --(Std>=8);
            --(SPALTENWAHL(Daten;5)>0);
            --(SPALTENWAHL(Daten;6)>0)
        )
    )
)

=LET(
    Daten;WEGLASSEN(H2#;1);
    VSTAPELN(
        {"Pers.-Nr."."Mitarbeiter"."Anzahl Monatsstunden"."Anzahl Tage ≥8h"."Anzahl-Url.-Tage"."Anzahl-Kranktage"};
        GRUPPIERENNACH(
            SPALTENWAHL(Daten;1;2);
            SPALTENWAHL(Daten;4;5;6;7);
            SUMME;0;0;1
        )
    )
)

=LET(
    Pers;tblDaten[Pers.-Nr.];
    Name;tblDaten[Mitarbeiter];
    Datum;tblDaten[Datum];
    Std;tblDaten[Std. Menge];
    Lohnart;tblDaten[Lohnart Bezeichnung];
    GruppeTag;GRUPPIERENNACH(
        HSTAPELN(Pers;Name;Datum);
        HSTAPELN(Std;--(Lohnart="Urlaub");--(Lohnart="Krankheitstage"));
        SUMME;0;0
    );
    GruppeMonat;GRUPPIERENNACH(
        SPALTENWAHL(GruppeTag;1;2);
        HSTAPELN(
            SPALTENWAHL(GruppeTag;4);
            --(SPALTENWAHL(GruppeTag;4)>=8);
            --(SPALTENWAHL(GruppeTag;5)>0);
            --(SPALTENWAHL(GruppeTag;6)>0)
        );
        SUMME;0;0;1
    );
    VSTAPELN(
        {"Pers.-Nr."."Mitarbeiter"."Anzahl Monatsstunden"."Anzahl Tage ≥8h"."Anzahl-Url.-Tage"."Anzahl-Kranktage"};
        GruppeMonat
    )
)
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0022",
                .Category = DemoCategory.Formula,
                .Title = "GRUPPIERENNACH & PIVOTMIT - Auswertungen...",
                .Tags = {"gruppierennach", "pivotmit", "let", "pivot", "stunden", "tage", "telefonlisten"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Von einfachen Gruppierungen bis zur frei konfigurierbaren Kreuztabelle:
16 Formelblätter und zwei klassische PivotTables zeigen verschiedene Wege zur Auswertung derselben fiktiven Telefoniedaten.

Demo_GRUPPIERENNACH_PIVOTMIT_Telefonliste.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Da es 16 Formelblätter sind:
Würde den Rahmen sprengen und keinen Sinn machen.
Formeln bitte der Beispieldatei entnehmen. ;-)
        ]]>
    </code>
        )
            },
            New DemoDefinition With {
                .Id = "formula_0023",
                .Category = DemoCategory.Formula,
                .Title = "Der Lauf der Sonne - vom Sonnenaufgang zum ganzen Jahr...",
                .Tags = {"sonnenaufgang", "sonnenuntergang", "zeitumstellung", "tageslänge", "nachtlänge", "jehresverlauf", "dämmerung"},
                .Description = TextBlock(
    <text>
        <![CDATA[
Dargestellt wird z. B.:
- Sonnenaufgang, Sonnenuntergang und Sonnenhöchststand
- Tages- und Nachtlängen im Jahresverlauf
- Bürgerliche, nautische und astronomische Dämmerung
- Polartag und Polarnacht
- Auswirkungen der Zeitumstellung
- Identische Sonnenauf- und Sonnenuntergangszeiten
- Lichtphasen als Diagramm und Heatmap

Sonnenlauf_Demo.xlsx

Beim Klick auf "Demo erzeugen" wird das mitgelieferte ZIP-Archiv in folgenden Ordner entpackt:
%TEMP%\Excel-VSTO-Toolbox\

Ein bereits vorhandener Demo-Ordner wird vorher gelöscht.
Anschließend wird die enthaltene Excel-Arbeitsmappe geöffnet.

!!!!!!!!WICHTIG!!!!!!!!
Falls eine Datei aus dem Demo-Ordner noch geöffnet ist, kann der
vorhandene Ordner nicht gelöscht und das Beispiel nicht erneut
bereitgestellt werden.
!!!!!!!!WICHTIG!!!!!!!!
        ]]>
    </text>
        ),
.CodeText = TextBlock(
    <code>
        <![CDATA[
Da es über 10 Formelblätter sind:
Würde den Rahmen sprengen und keinen Sinn machen.
Formeln bitte der Beispieldatei entnehmen. ;-)
        ]]>
    </code>
        )
            }
        }
    End Function

End Module

