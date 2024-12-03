## Installazione e Uso della funzione 'Classi'

Questa pagina wiki fornisce una guida dettagliata su come installare e utilizzare la macro "Classi". La macro è progettata per analizzare un set di dati numerici e generare una tabella di frequenza con statistiche descrittive. 

**Prerequisiti:**

* Microsoft Excel 
* Accesso al repository GitHub: [Excel-Sturges](https://github.com/im4nust/Excel_Sturges.git)

**Passaggi di Installazione:**

1. **Clonare il Repository:** Inizia clonando il repository GitHub che contiene il codice della macro. 

2. **Aprire il File della Macro:** Dopo aver clonato il repository, apri un nuovo file Excel e importa il modulo Classi.bas contenente il codice VBA. Questo file contiene la funzione `Classi` che esegue l'analisi e la classificazione dei dati.

3. **Importare la Funzione in Excel:**
    * Apri un nuovo foglio di calcolo Excel.
    * Premi `ALT + F11` per aprire l'editor VBA.
    * Nel menu, seleziona  `Inserisci` > `Modulo`.
    * Copia e incolla il codice della macro dal file clonato nel modulo VBA appena creato.
 In alternativa:
    * Importa il modulo direttamente dal menu `File` > `Importa` e seleziona `Classi.bas` nella cartella di progetto clonata.


4. **Utilizzo della Macro:**
    * Torna al foglio di calcolo Excel.
    * Seleziona l'intervallo di celle contenente i dati numerici che desideri analizzare.
    * In una cella vuota, digita la seguente formula: `=Classi(intervallo_dati)`, sostituendo "intervallo_dati" con il riferimento all'intervallo di celle selezionato.
    * Premi `Invio`.

**Risultati:**

La macro genererà una tabella con le seguenti informazioni:

* Classi `k`: Il numero di classi calcolato in base al numero di dati.
* Intervalli: Gli estremi inferiore (`Da`) e superiore (`A`) di ciascun intervallo di classe.
* Numerosità: Il numero di dati che rientrano in ciascun intervallo.
* Percentuale: La percentuale di dati in ciascun intervallo rispetto al totale.

Oltre alla tabella di frequenza, la macro calcolerà e visualizzerà anche le seguenti statistiche descrittive:

* Numerosità del campione
* Minimo
* Massimo
* Media
* Scostamento (deviazione standard)
* Varianza

**Note Importanti:**

* Assicurati che i dati di input siano numerici. La macro potrebbe restituire errori se l'intervallo di celle contiene testo o altri tipi di dati non numerici.
* Il numero di classi `k` viene calcolato automaticamente dalla macro utilizzando la regola di Sturges. 
* Puoi personalizzare il codice della macro per modificare il metodo di calcolo di `k` o per aggiungere altre funzionalità.

**Esempio:**

Se l'intervallo di dati è `A1:A100`, la formula per utilizzare la macro sarebbe: `=Classi(A1:A100)`.

Questa guida fornisce una panoramica generale dell'installazione e dell'utilizzo della macro "Classi". Per informazioni più dettagliate, consulta il codice sorgente e la documentazione del repository GitHub.

![esempio](images/example.png)
