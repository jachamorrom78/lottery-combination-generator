# Lottery Combination Generator (VBA)

This repository contains an enhanced version of a **Microsoft Access VBA module** that implements a sophisticated lottery combination generator.  The goal of the module is to help users create optimised bet combinations for various Spanish lottery games (e.g. Primitiva, Euromillones, Bonoloto, Gordo, Eurodreams) by analysing historical draws and applying statistical models.

## Overview

The core logic resides in the file `lottery_module_enhanced.vba`.  It is a self‑contained module that can be imported into an Access database.  Once configured, it computes historical statistics (frequency, recency, streaks, pair/trio co‑occurrences) from previous draws and uses them to score individual numbers.  Depending on the selected mode—**Sencilla** (simple), **Multiple** or **Reducida** (reduced)—it then generates a set of candidate combinations and writes a summary to a text file.  For reduced bets it also guarantees coverage of all `t`‑tuples from a given base list.

### Key Features

| Feature | Description |
|---|---|
| **Parameterised configuration** | Each supported lottery game is defined by a configuration with its name, number of fields, number range, parity/high‑low boundaries and bonus weightings.  The user can initialise a specific game via `InicializarParam` and adjust global parameters such as the type of bet or the number of base numbers. |
| **Statistical analysis** | The module computes the frequency of each number, the interval since its last appearance, streak lengths (consecutive draws in which the number appeared) and counts of number pairs or trios occurring together.  These statistics are normalised and combined into a score for each number. |
| **Probabilistic selection** | In multiple modes the base set of numbers is selected by sorting all available numbers by probability (derived from the statistics).  Weighted random sampling is used to generate unique combinations. |
| **Intelligent simple bets** | Simple bets can optionally be “stratified” so that the number of even/odd and low/high picks follows configured bonus distributions.  A helper resolves feasible allocations across buckets (even‑low, even‑high, odd‑low, odd‑high). |
| **Reduced coverage** | For reduced bets the module takes a base set of numbers and a guarantee level `t`.  It then produces all combinations of size `k` (dependent on the game) such that every `t`‑combination from the base appears in at least one generated bet. |
| **Advanced suggestions** | An optional suggestion engine analyses the distribution of parity and low/high counts across historical draws versus a sliding window of recent draws.  It outputs suggested bonus values and sum ranges, blended according to a configurable weight. |
| **Trace of historical hits** | When enabled, the module appends a trace showing how many winning numbers each generated combination would have matched against historical draws. |

## Usage

1. **Import the module** into your Access database.  It is designed to run in the Access VBA editor.
2. Open the `EjecutarTodo` procedure for a fully configured example.  You can modify:
   - `TipoCombinacion` (`"Sencilla"`, `"Multiple"` or `"Reducida"`).
   - `Numeros_para_apuesta_multiple` to set the pool size for multiple bets.
   - `NumListReducidas` and `GarantiaAciertos` for reduced bets.
   - Toggle probabilistic modes (`UseProbabilisticoMultiple`, `UseProbabilisticoSencilla`) and windowing options.
3. Execute `EjecutarTodo` or call `GenerarCombinacionesProbables` directly to produce the combinations.  Output is written to the file path defined in `SALIDA_TXT`.
4. Use the `EjecutarSugeridorBonosAvanzado` procedure to generate a standalone suggestions file with recommended bonus weights and sum ranges.

## Disclaimer

This module is intended as an educational example of combining statistical analysis with lottery number generation.  **There is no guarantee of winning**, and playing the lottery involves financial risk.  Use responsibly.
