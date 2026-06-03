# Power Query M Function to Validate an IBAN

This repository contains a **Power Query M** function that checks whether an **IBAN** is formally valid using the **MOD-97 (ISO 13616)** algorithm.

> **Important note**
> This function validates the **formal correctness** of an IBAN (structure and checksum), but it **does not** verify whether the bank account actually exists, is active, or belongs to a specific account holder.

## Function

```powerquery
(iban as nullable text) as nullable logical =>
let
    // 1) Normalize input
    Clean =
        if iban = null then
            null
        else
            Text.Upper(Text.Remove(iban, {" ", "-"})),

    // 2) Check alphanumeric characters and generic IBAN length (15..34)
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

    // 3) Move the first 4 characters to the end
    Rearranged =
        if BasicCheck then
            Text.Range(Clean, 4) & Text.Start(Clean, 4)
        else
            "",

    // 4) Convert each character to its numeric representation (A=10 ... Z=35)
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

    // 5) Incremental MOD 97 calculation (avoids overflow)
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

## How to use the function

### 1. Create a blank query
In Excel Power Query or Power BI:

- open **Power Query Editor**
- create a **blank query**
- open **Advanced Editor**
- paste the function
- save the query as **`fnVerificaIBAN`**

### 2. Use it on a table column
If your table contains a column named `IBAN`, you can add a Boolean column with the following code:

```powerquery
= Table.AddColumn(
    Source,
    "IBAN_Valid",
    each fnVerificaIBAN([IBAN]),
    type logical
)
```

### 3. Full example

```powerquery
let
    Source = Excel.CurrentWorkbook(){[Name="Table1"]}[Content],
    AddedColumn = Table.AddColumn(
        Source,
        "IBAN_Valid",
        each fnVerificaIBAN([IBAN]),
        type logical
    )
in
    AddedColumn
```

## Return values

The function returns:

- **`true`** if the IBAN is formally valid
- **`false`** if the IBAN fails the basic checks or the MOD-97 checksum
- **`false`** for invalid input as well (too short/too long, or non-alphanumeric characters)

## What the function checks

The function performs these steps:

1. removes spaces and hyphens
2. converts the text to uppercase
3. checks that the length is between **15 and 34** characters
4. checks that all characters are alphanumeric
5. moves the first 4 characters to the end
6. converts letters to numbers (`A=10`, `B=11`, ..., `Z=35`)
7. calculates the modulo 97 remainder

The IBAN is valid if the final remainder is **1**.

## Limitations

This implementation:

- does **not** verify whether the account actually exists
- does **not** verify the account holder
- does **not** enforce country-specific IBAN lengths (for example, `IT = 27`, `DE = 22`, `FR = 27`)

Attached find a sample Excel file.

## License

This project is licensed under the **MIT License**. See the [LICENSE](LICENSE) file for details.
