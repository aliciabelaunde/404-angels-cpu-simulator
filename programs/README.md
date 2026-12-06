# Program catalog

These are the 6 programs of the catalog (sheet **Programs**, columns K to P). There is one per topic.
The programs are not inside the VBA code: they live in the cells of the sheet,
and these files keep a copy in the repository.

Line 1 of each file is the name and line 2 is a short description. The catalog list
in the sheet shows both, so you can see what a program does before opening it.

| # | File | What it shows | Watch |
|---|---|---|---|
| 1 | `01_loops_factorial.asm` | Nested loops, the ALU and the flags ZF and CF: `5! = 120 = 78h` at `101h` | CPU |
| 2 | `02_keyboard_echo.asm` | `IN` / `OUT`: every char typed in sheet IO is shown on the LCD 8x1 | IO |
| 3 | `03_page_faults.asm` | Page faults, FIFO, write back and swap: `SUM = 23h` at `1DFh` | Memory |
| 4 | `04_load_store.asm` | `LOAD` / `STORE` with a direct address: READ and WRITE on the control bus. `2Ah` at `102h` | CPU |
| 5 | `05_cache_hits.asm` | 8 reads on one line (1 miss, 7 hits), then 4 reads on different lines (misses) | Cache |
| 6 | `06_flags.asm` | `ADD` and `SUB` setting CF (carry and borrow), SF and ZF | CPU |

## Put a program in the catalog

1. Sheet **Programs**: press **NEW**. A new program opens in the editor.
2. Open the `.asm` file in VS Code, copy everything (Ctrl+A, Ctrl+C), click cell **B15** (line 1 of the editor) and paste (Ctrl+V). Each line goes to its own cell.
3. Press **SAVE**.

## Run a program

1. Sheet **Programs**: write the program number in **H4** and press **OPEN**. The program is copied to the editor (column B), where it can be changed.
2. Press **ASSEMBLE**. Each line shows its address and bytes; lines with errors turn red.
3. Press **LOAD PROGRAM**. The program goes to virtual memory (swap) and the whole computer is reset.
4. Sheet **CPU**: press **STEP** or **RUN**.

## Assembler syntax

```
LABEL:  MNEMONIC operand1, operand2   ; comment
```

- Labels end with `:`. Comments start with `;`. Upper or lower case.
- Numbers: decimal (`12`) or hexadecimal ending in `h` (`0Ch`, `1E0h`).
- `ORG address`: the next byte goes to that address (`ORG 100h` for the data area).
- `DB value, value, ...`: data bytes (0-255).
- Instructions: see `docs/ISA.md`. Memory operands use brackets: `LOAD AX, [N]`, `STORE [1DFh], DX`, `LOAD AX, [BX]`.
