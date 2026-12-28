I need a script (add files to the repo, keep current files intact) that would periodically read a source range and dump the values to a target sheet.

Add a menu item "Interfejs" -> "Ustawienia odczytywania danych". In the panel:

--*--
Button:
Aktualizuj dane za bieżący okres (OKRES)

ON / OFF toggle. Switching to ON sets up a time trigger. OFF removes it.

Text fields:
Zakres indeksów,
Zakres wartości,
(Both must point to a one-column range in the sheet and be of the same size.)

Selectable date and time:
Data pierwszej próby odczytania danych za kolejny miesiąc.

Text below:
Dane za kolejny okres zostaną pobrane DATA. Próba będzie ponawiana do codzinnie do skutku lub do końca miesiąca.
--*--

When the script is ON it should query data on the selected date and time. Read KEYS from Zakres indeksów and VALUES from Zakres wartości. Match row by row. Write everything into "Dane zebrane" sheet. It should have three headers in A1:C1: Okres, Indeks asortymentu, Wartość. If missing add the headers. Add all data after last data in the sheet. For Okres use first date of the queried (current) month. KEYS go into Indeks asortymentu and VALUES into Wartość.

IF the source is empty (literally empty or containing nothing but empty text, zeroes or errors) or not exsisting etc., fail the read and schedule another one 24hrs later (reference planned time). Surrender another attempt if it would happen on a different month.

The button in the panel triggers a read for the current month. Works essentially the same, but if an entry exists (same KEY and Okres), update it instead of appending a new one.