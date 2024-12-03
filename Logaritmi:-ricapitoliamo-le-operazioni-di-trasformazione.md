---
Esiste un'equivalenza tra due formule che si possono impiegare per questa operazione di determinazione del numero di classi ideale. La prima sfrutta le operazioni sui logaritmi per ottenere un valore preciso. La seconda approssima ad un valore numerico le operazioni di trasformazione dei logaritmi. In entrambi i casi la formula fornisce un numero valido per la determinazione delle classi. Nel codice viene commentato uno dei due approcci, ma viene comunque lasciata disponibile la formula nel caso la si voglia usare. 

### Prima formula:
```vba
k = WorksheetFunction.RoundUp(1 + WorksheetFunction.Log10(N) / WorksheetFunction.Log10(2), 0)
```

In questa formula, si utilizza il logaritmo in base 10 del numero di dati \(N\) diviso per il logaritmo in base 10 di 2. Questo è essenzialmente il calcolo del logaritmo in base 2 di \(N\), poiché la conversione tra logaritmi di basi differenti si effettua tramite la formula:

$$
\log_b(x) = \frac{\log_c(x)}{\log_c(b)}
$$

dove \(c\) è una base arbitraria (in questo caso, 10). Quindi:

$$
\log_2(N) = \frac{\log_{10}(N)}{\log_{10}(2)}
$$

La costante: \( \log_{10}(2) ~ 0.3010 \)


### Seconda formula:
```vba
k = WorksheetFunction.RoundUp(1 + 3.322 * WorksheetFunction.Log10(N), 0)
```

In questa formula, viene moltiplicato il logaritmo in base 10 di \(N\) per la costante 3.322, che è un'approssimazione di \( \frac{1}{\log_{10}(2)} \). Poiché:

$$
\frac{1}{\log_{10}(2)} \approx 3.322
$$

il prodotto di \( 3.322 \) e \( \log_{10}(N) \) è equivalente al calcolo del logaritmo in base 2 di \(N\) (come visto nella prima formula). Quindi:

$$
3.322 \cdot \log_{10}(N) \approx \log_2(N)
$$

### Conclusione:
Le due formule sono equivalenti perché entrambe calcolano lo stesso valore per \(k\), ma con approcci leggermente diversi per ottenere il logaritmo in base 2 di \(N\):

- La prima formula divide il logaritmo in base 10 di \(N\) per \( \log_{10}(2) \) per ottenere il logaritmo in base 2.
- La seconda formula moltiplica il logaritmo in base 10 di \(N\) per 3.322, che è l'inverso di \( \log_{10}(2) \).

Entrambe le formule producono lo stesso risultato per \(k\), quindi sono equivalenti.

---
