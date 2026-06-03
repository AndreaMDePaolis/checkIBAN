# Funzione Power Query M per verificare un IBAN

Questa repository contiene una funzione **Power Query M** che verifica se un **IBAN** è formalmente valido usando l'algoritmo **MOD-97 (ISO 13616)**.

> **Nota importante**
> La funzione controlla la correttezza **formale** dell'IBAN (struttura e checksum), ma **non** verifica se il conto esiste, se è attivo o se appartiene a uno specifico intestatario.

## Funzione

```powerquery
(iban as nullable text) as nullable logical =>
let
    // 1) Normalizza input
    Clean =
        if iban = null then
            null
        else
            Text.Upper(Text.Remove(iban, {" ", "-"})),

    // 2) Verifica caratteri alfanumerici e lunghezza base IBAN (15..34)
    IsAlphanumeric =
        if Clean = null then
            false
        else
            List.AllTrue(
                List.Transform(
                    Text.ToList(Clean),
                    each
                        let n = Character.ToNumber(_)
                        in
                            (n >= 48 and n <= 57) or (n >= 65 and n <= 90)
                )
            ),

    BasicCheck =
        Clean <> null and
        Text.Length(Clean) >= 15 and
        Text.Length(Clean) <= 34 and
        IsAlphanumeric,

    // 3) Sposta i primi 4 caratteri in fondo
    Rearranged =
        if BasicCheck then
            Text.Range(Clean, 4) & Text.Start(Clean, 4)
        else
            "",

    // 4) Converte ogni carattere in numero (A=10 ... Z=35)
    CharToNum = (c as text) as text =>
        let
            n = Character.ToNumber(c)
        in
            if n >= 48 and n <= 57 then
                c
            else
                Number.ToText(n - 55),

    NumericText =
        if BasicCheck then
            Text.Combine(List.Transform(Text.ToList(Rearranged), each CharToNum(_)), "")
        else
            "",

    // 5) Calcolo MOD 97 incrementale (evita overflow)
    Mod97 = (s as text) as number =>
        List.Accumulate(
            Text.ToList(s),
            0,
            (state, current) => Number.Mod(state * 10 + Number.FromText(current), 97)
        ),

    Result =
        if BasicCheck then
            Mod97(NumericText) = 1
        else
            false
in
    Result
```

## Come usare la funzione

### 1. Creare una query vuota
In Excel Power Query o in Power BI:

- apri **Power Query Editor**
- crea una **query vuota**
- apri **Editor avanzato**
- incolla la funzione
- salva la query con il nome **`fnVerificaIBAN`**

### 2. Usarla su una colonna di tabella
Se la tua tabella contiene una colonna chiamata `IBAN`, puoi aggiungere una colonna booleana con questo codice:

```powerquery
= Table.AddColumn(
    Origine,
    "IBAN_Valido",
    each fnVerificaIBAN([IBAN]),
    type logical
)
```

### 3. Esempio completo

```powerquery
let
    Origine = Excel.CurrentWorkbook(){[Name="Tabella1"]}[Content],
    AggiuntaColonna = Table.AddColumn(
        Origine,
        "IBAN_Valido",
        each fnVerificaIBAN([IBAN]),
        type logical
    )
in
    AggiuntaColonna
```

## Valori restituiti

La funzione restituisce:

- **`true`** se l'IBAN è formalmente valido
- **`false`** se l'IBAN non supera i controlli di base o il checksum MOD-97
- **`false`** anche in caso di input non valido (stringa troppo corta/lunga o caratteri non alfanumerici)

## Cosa controlla

La funzione esegue questi passaggi:

1. rimuove spazi e trattini
2. converte il testo in maiuscolo
3. verifica che la lunghezza sia compresa tra **15 e 34** caratteri
4. verifica che i caratteri siano solo alfanumerici
5. sposta i primi 4 caratteri in fondo
6. converte le lettere in numeri (`A=10`, `B=11`, ..., `Z=35`)
7. calcola il resto modulo 97

L'IBAN è valido se il resto finale è **1**.

## Limiti

Questa implementazione:

- **non** verifica l'esistenza reale del conto
- **non** verifica l'intestatario
- **non** applica la lunghezza specifica per ogni paese (es. `IT = 27`, `DE = 22`, `FR = 27`)

Allego un file Excel d'esempio.

## Licenza

Questo progetto è distribuito con licenza **MIT**. Consulta il file [LICENSE](LICENSE).
