# System Audytu Bezpieczeństwa IT: Detekcja "Kont Zombie"

![VBA](https://img.shields.io/badge/Language-VBA-blue)
![Excel](https://img.shields.io/badge/Tool-Microsoft_Excel-green)
![Big Data](https://img.shields.io/badge/Concept-Big_Data_Processing-lightgrey)
![Dataset](https://img.shields.io/badge/Dataset-Kaggle-blue)

## Opis Projektu
Projekt stanowi zautomatyzowany system audytu bezpieczeństwa, którego celem jest identyfikacja incydentów typu "Zombie Accounts" – sytuacji, w których zwolnieni pracownicy nadal logują się do infrastruktury sieciowej firmy. Narzędzie wykorzystuje zaawansowane mechanizmy VBA do przeprowadzenia procesu ETL, integrując dane kadrowe (HR) z masowymi logami serwerowymi działu IT.

W projekcie celowo zrezygnowano z syntetycznych, sztucznie generowanych zbiorów na rzecz pracy z surowymi, rzeczywistymi danymi z platformy Kaggle, co pozwoliło na odzwierciedlenie prawdziwych problemów z jakością i wolumenem danych w środowisku biznesowym.

## Zbiór Danych i Wyzwania Techniczne
Zasadniczym problemem biznesowym był brak wspólnego klucza głównego (Primary Key) pomiędzy systemem HR a infrastrukturą IT oraz gigantyczny rozmiar danych wejściowych.
* **Dane HR:** Wyodrębniona lista pracowników ze statusem zwolnienia.
* **Dane IT (Logi Apache):** Rzeczywisty zbiór logów serwerowych z Kaggle o rozmiarze około 3 GB, zawierający miliony wierszy.

Plik wejściowy z logami całkowicie przekraczał fizyczne limity programu Microsoft Excel (limit 1 miliona wierszy), co wymusiło zastosowanie zaawansowanych metod inżynierii danych i optymalizacji pamięci operacyjnej.

## Architektura Rozwiązania i Proces ETL

System opiera się na dwóch głównych filarach optymalizacyjnych:

1. **Wirtualna struktura słownikowa:**
   Wykorzystano obiekt `Scripting.Dictionary` do załadowania wygenerowanej tabeli mapującej (Adresy IP połączone z datami ustania stosunku pracy) bezpośrednio do pamięci RAM. Zapewniło to złożoność obliczeniową wyszukiwania na poziomie O(1), co jest krytyczne przy przetwarzaniu milionów rekordów.

2. **Odczyt Strumieniowy:**
   Aby ominąć ograniczenia pamięciowe i interfejsu graficznego Excela, zastosowano bibliotekę `FileSystemObject`. Plik z logami jest otwierany i skanowany w tle, linijka po linijce. System na bieżąco parsuje tekst (wyciągając adresy IP oraz znaczniki czasu), porównuje je ze słownikiem w pamięci, a następnie zwalnia zasoby.

## Wyniki Audytu
Silnik analityczny skutecznie przetworzył pełen zbiór danych, krzyżując logikę biznesową z surowymi logami sieciowymi. W wyniku działania skryptu zidentyfikowano **2817 potwierdzonych incydentów** logowania po dacie zwolnienia pracownika.

Narzędzie jest w pełni zautomatyzowane – końcowym efektem działania kodu jest wygenerowanie estetycznego, sformatowanego i pokolorowanego raportu incydentów (wraz ze znormalizowanymi datami), gotowego do przekazania zespołowi Cyber Security.

## Struktura Repozytorium
* `ETL_Zombie_Accounts_Detector.xlsm` - Główny plik aplikacji ze zintegrowanymi makrami.
* `silnik_audytowy.vba` - Wyodrębniony kod źródłowy w formacie tekstowym do podglądu z poziomu przeglądarki.
* `sample_access.log` - Niewielki wycinek logów z Kaggle umożliwiający testowe uruchomienie systemu bez konieczności pobierania pełnego pliku 3 GB.

## Jak Uruchomić
1. Pobierz plik `.xlsm` oraz wycinek logów `.log`.
2. Otwórz plik w programie Excel i zezwól na uruchamianie zawartości makr (żółty pasek ostrzeżeń).
3. Przed uruchomieniem skryptu `Audit_WeryfikujDostepZombie`, w kodzie VBA zaktualizuj zmienną `sciezkaPliku` tak, aby wskazywała lokalizację pobranego pliku z logami na Twoim dysku.
4. Uruchom proces i sprawdź nowo wygenerowaną zakładkę `Raport_Incydenty`.