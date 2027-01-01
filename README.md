# VBA Expression Interpreter

A custom **expression parser and interpreter written in VBA**, inspired by familiar Python expression syntax. The project tokenizes input, builds an abstract syntax tree (AST), and evaluates expressions using custom list and dictionary runtime types.

> **Project status:** Experimental / under development. This is an expression interpreter, not a full VBA compiler or a complete Python implementation. Examples describe intended supported syntax in the supplied evaluator; test them against the parser version you publish.

### How it works

<details>
<summary>Click here to view</summary>

```python
# input expression #
[x * 2 for x in range(5 + 5) if x % 2 = 0]
```

printed via `Printer.Prettify()`. class included in `Modules` folder.

```json
Output AST
{
  "type": "listcomp expression",
  "expression": {
    "type": "binary expression",
    "left": {
      "type": "identifier",
      "name": "x"
    },
    "operator": "*",
    "right": {
      "type": "literal",
      "value": 2
    }
  },
  "variables": [
    "x"
  ],
  "iterator": {
    "type": "call expression",
    "callee": {
      "type": "identifier",
      "name": "range"
    },
    "arguments": [
      {
        "type": "binary expression",
        "left": {
          "type": "literal",
          "value": 5
        },
        "operator": "+",
        "right": {
          "type": "literal",
          "value": 5
        }
      }
    ]
  },
  "condition": {
    "type": "binary expression",
    "left": {
      "type": "binary expression",
      "left": {
        "type": "identifier",
        "name": "x"
      },
      "operator": "%",
      "right": {
        "type": "literal",
        "value": 2
      }
    },
    "operator": "=",
    "right": {
      "type": "literal",
      "value": 0
    }
  }
}
```
```python
# Output Result #
[0, 4, 8, 12, 16]
```

</details>

## Contents

- [Features](#features)
- [Requirements](#requirements)
- [Getting started](#getting-started)
- [Quick start](#quick-start)
- [Expression examples](#expression-examples)
- [Operators](#operators)
- [Collections and dictionaries](#collections-and-dictionaries)
- [Architecture](#architecture)
- [Public API](#public-api)
- [Limitations](#limitations)
- [Development roadmap](#development-roadmap)
- [Contributing](#contributing)
- [License](#license)

## Features

The supplied implementation includes:

- **Lexer:** identifiers, numbers, quoted strings, punctuation, operators, brackets, and comprehension keywords.
- **AST-based evaluation:** literals, identifiers, parenthesized expressions, unary/binary/logical expressions, calls, member/index expressions, lists, dictionaries, and comprehensions.
- **List and dictionary literals:** evaluated into custom `Coll` and `Dict` objects.
- **List and dictionary comprehensions:** iterator variables, optional conditions, and unpacking support for compatible list items.
- **Indexing and slicing:** zero-based and negative indexing for lists, plus string/array access and slice expressions.
- **Built-in `range(...)`:** one, two, or three arguments with an exclusive stop value.
- **Selected member calls:** collection and dictionary inspection methods.
- **Diagnostics:** a helper that marks an error position in source text.
- **Optional AST printing:** `EvaluateExpression` accepts a flag to print a formatted AST, provided the `Printer` class is included.

**Not included as a confirmed feature:** arbitrary user-defined functions, general-purpose statement execution, assignments, loops as statements, unrestricted COM member access, or first-class callable values.

## Requirements

- A VBA host, with **Microsoft Excel recommended** for the current code.
- The VBA editor (open with `Alt + F11` in Excel).
- Windows Script Runtime's `Scripting.Dictionary`, instantiated through late binding; no manual reference is required for that component.
- The complete set of project modules, including the parser and AST printer classes referenced by the evaluator.

**Excel-specific dependency:** the current source calls `Application.WorksheetFunction` and `Application.Evaluate`. Running in Access, Word, or another VBA host would require changes.

## Getting started

1. Download or clone this repository.
2. Open an Excel macro-enabled workbook (`.xlsm`).
3. Open the VBA editor with `Alt + F11`.
4. Import the exported `.cls` and `.bas` modules from the repository (`File > Import File`).
5. Confirm that all referenced classes are present, particularly `Parser`, `Printer`, `Evaluator`, `Lexer`, `Lex`, `Coll`, `Dict`, `VariantType`, and `Diagnostics`.
6. Compile the VBA project using **Debug > Compile VBAProject**.
7. Run a test procedure from a standard module.

## Quick start

Create a standard module and run:

```vba
Option Explicit

Public Sub DemoInterpreter()
    Dim engine As New Evaluator
    Dim expression As String
    Dim result As Object

    expression = "2 + 3 * 4"
    Set result = engine.EvaluateExpression(expression)

    Dim Printer As New Printer
    Debug.Print Printer.Prettify(result, 2)
End Sub
```

Expected evaluation for the arithmetic example: `14`.

`EvaluateExpression` returns a `Scripting.Dictionary` containing:

| Key | Meaning |
| --- | --- |
| `expression` | Trimmed input expression |
| `evaluation` | Evaluated result (scalar or object) |

For object-valued results, retrieve the value into an object variable using `Set` rather than printing the object directly.

## Expression examples

The following examples illustrate the expression forms handled by the evaluator. Actual acceptance depends on the parser implementation and its grammar.

### Arithmetic and comparison

```python
1 + 2 * 3
(1 + 2) * 3
10 / 2
10 % 3
5 > 2
5 <= 10
```

The evaluator implements `+`, `-`, `*`, `/`, `\`, `^`, `%`, `=`, `<>`, `<`, `>`, `<=`, and `>=`. Numeric results are frequently converted to VBA `Single`, so this is not Python's arbitrary-precision integer arithmetic.

### Logical expressions

```python
true and false
true or false
not false
(5 > 2) and (3 < 4)
```

`and` and `or` are evaluated with conditional branching in the custom evaluator, so their right-hand operand is skipped when the result is already determined. Unlike Python's `and`/`or`, the current evaluator returns Boolean values.

### List literals and indexing

```python
[10, 20, 30]
[10, 20, 30][0]
[10, 20, 30][-1]
[10, 20, 30][1:3]
[10, 20, 30][::-1]
```

List literals produce a custom `Coll`. The list uses zero-based indexing and supports negative indexes. Slices use an exclusive stop position.

### Dictionary literals and indexing

```python
{"name": "kausar", "language": "VBA"}
{"name": "kausar"}["name"]
```

Dictionary literals produce a custom `Dict`, backed by `Scripting.Dictionary`.

### Built-in range

```python
range(5)
range(2, 8)
range(10, 0, -2)
```

`range(stop)`, `range(start, stop)`, and `range(start, stop, step)` produce a `Coll` of numbers. The stop value is exclusive, and a zero step is rejected.

### List comprehensions

```python
[x * 2 for x in range(5)]
[x for x in range(10) if x % 2 = 0]
```

The evaluator creates temporary iterator variables, evaluates an optional condition, and appends each resulting value to a `Coll`.

### Dictionary comprehensions

```python
{'key' + x: [x * 2] for x in range(5) if x > 2} # use this
```

Dictionary comprehensions evaluate key/value expressions and insert entries into a `Dict`. Duplicate keys currently follow the underlying dictionary's `Add` behavior and raise an error.

### Member method calls

```python
[10, 20, 30].count()
[10, 20, 30].contains(20)
[10, 20, 10].count_of(10)
{"a": 1, "b": 2}.keys()
{"a": 1}.contains_key("a")
```

Only explicitly supported methods are dispatched. General property lookup and arbitrary method calls are not implemented.

## Operators

| Category | Operators | Notes |
| --- | --- | --- |
| Arithmetic | `+`, `-`, `*`, `/`, `\`, `^`, `%` | Includes integer division and modulo |
| Comparison | `=`, `<>`, `<`, `>`, `<=`, `>=` | Boolean comparison results |
| Membership | `in` | Supported against `Coll`, `Dict` keys, and strings |
| Logical | `and`, `or`, `not` | Custom Boolean evaluation |
| Grouping | `(...)` | Parenthesized expressions |
| Indexing | `[...]` | Lists, dictionaries, arrays, strings |
| Slicing | `[start:stop:step]` | Optional bounds and step |
| Calls | `(...)` | Built-in and selected member calls |

The exact precedence and associativity rules are defined by the parser. Consult its implementation for the authoritative grammar.

## Collections and dictionaries

### `Coll` runtime class

The custom `Coll` class uses a dynamically resized `Variant` array. Its public interface includes:

- `Add`, `AddRange`, `Insert`, `InsertRange`
- `Pop`, `Remove`, `RemoveItem`, `Clear`
- `Contains`, `CountOf`, `IndexOf`, `LastIndexOf`
- `Count`, `Capacity`, `ToArray`, `Slice`
- Default `Item(index)` property and `For Each` enumeration

**Interpreter exposure is narrower:** the current member-call evaluator allows `count`, `to_array`, `contains`, `count_of`, `index_of`, and `last_index_of` for `Coll` values. Not every public VBA method is callable from the expression language.

### `Dict` runtime class

The custom `Dict` class wraps a late-bound `Scripting.Dictionary` and exposes:

- `Add`, `AddRange`, `Remove`, `RemoveAll`
- `Count`, `ContainsKey`, `ContainsValue`
- `Keys`, `Values`, `Items`, `GetValueOrDefault`
- `CompareMode`, key renaming, default `Item(key)`, and enumeration

The current expression-language member-call evaluator exposes `count`, `keys`, `values`, `items`, `contains_key`, and `contains_value`.

## Architecture

The expression-processing pipeline is:

1. **Lexer:** converts source characters into `Lex` tokens.
2. **Parser:** consumes tokens and constructs an AST (implementation must be included in the repository).
3. **Evaluator:** recursively interprets AST nodes.
4. **Runtime objects:** `Coll`, `Dict`, and `VariantType` hold expression values.
5. **Diagnostics / Printer:** assist with error reporting and AST inspection.

### Module responsibilities

| Module | Responsibility |
| --- | --- |
| `Lexer` | Tokenization and lexical rules |
| `Lex` | Token type, value, and source position |
| `Parser` | AST construction; referenced dependency |
| `Evaluator` | Expression dispatch and execution |
| `Coll` | Dynamic list implementation |
| `Dict` | Dictionary implementation |
| `VariantType` | Wrapper for scalar and object values |
| `Diagnostics` | Source-position error formatting |
| `Printer` | AST formatting; referenced dependency |

The evaluator recognizes AST node types including `literal`, `identifier`, `call expression`, `member expression`, `paren expression`, `binary expression`, `unary expression`, `logical expression`, `list expression`, `dict expression`, `listcomp expression`, and `dictcomp expression`.

## Public API

### `EvaluateExpression`

```vba
Dim evaluator As New Evaluator
Dim expression As String
Dim output As Object

expression = "1 + 2"
Set output = evaluator.EvaluateExpression(expression, True)
Debug.Print output("evaluation")
```

The optional second argument requests AST printing to the Immediate window using `Printer.Prettify`.

### `EvalExpression`

The evaluator also contains `EvalExpression(expression As String)`, which converts a subset of AST expressions to an Excel formula and calls `Application.Evaluate`.

**Caution:** this is a separate, narrower path. It is not interchangeable with the custom AST evaluator and should not be treated as supporting list/dictionary comprehensions.

## Limitations

This is a work-in-progress interpreter. Known implementation constraints from the reviewed code include:

- **Not a full compiler:** there is no demonstrated bytecode generation, native compilation, or complete statement language.
- **Limited built-ins:** `range` is the only built-in name handled directly in the supplied call evaluator.
- **Limited method dispatch:** method calls are allowlisted by runtime type; unsupported names raise errors.
- **No first-class callables yet:** the proposed `CallableValue`/bound-method refactor is not part of the reviewed evaluator.
- **Numeric precision:** lexer numbers and many arithmetic results use `Single`.
- **Case handling:** the lexer lowercases the entire input before tokenization, including string literals, so original string case is not preserved.
- **Error cleanup:** comprehension variables are removed after successful iteration, but cleanup is not protected by an error handler.
- **Array assumptions:** some array access/slicing paths assume zero-based indexing.
- **Host dependence:** some code uses Excel-specific APIs.
- **Testing:** no automated test suite or verified cross-host compatibility was supplied for review.

Treat all examples as documentation targets until they are verified against the complete exported project.

## Development roadmap

Potential improvements, not promises of implemented functionality:

- [ ] Preserve string literal case in the lexer.
- [ ] Add comprehensive lexer, parser, evaluator, and regression tests.
- [ ] Distinguish dot-member access from computed bracket access in the AST.
- [ ] Introduce first-class callable values and bound methods.
- [ ] Centralize method resolution, invocation, and argument validation.
- [ ] Improve array bounds, empty collection, and slicing edge-case handling.
- [ ] Guarantee temporary variable cleanup after comprehension errors.
- [ ] Add source spans and clearer runtime errors.
- [ ] Document grammar and operator precedence.
- [ ] Reduce Excel-specific dependencies where practical.
- [ ] Publish runnable examples and expected outputs.

## Contributing

I'm not a professional compiler designer, and I don't claim to be an expert in language development. I'm simply a passionate VBA developer who enjoys learning new concepts, experimenting with ideas, and building interesting projects.

I started this project by learning from other developers, studying how programming languages work, and trying to implement those concepts in VBA.

**This project is a learning journey, and I know there's plenty of room for improvement.**

I would love to see other developers contribute their knowledge, ideas, and experience to make this interpreter better, more powerful, and more useful for everyone.

Whether you're experienced in compiler design, familiar with interpreters, or simply interested in VBA, your contributions are welcome!

You can help by:

- 🐛 Finding and fixing bugs.
- 🚀 Adding new features and functionality.
- ⚡ Improving performance and code efficiency.
- 🧠 Suggesting better parsing and evaluation techniques.
- 🛠️ Refactoring and improving the existing architecture.
- 📝 Improving documentation and examples.
- 🧪 Writing tests and identifying edge cases.
- 💡 Sharing ideas and suggestions for future improvements.

**Feel free to open an issue, suggest improvements, or submit a pull request.**

I'm always happy to learn from other developers, and I believe we can make this project much better by working together.

**Let's learn, build, and improve this project together! ❤️**
1. The expression that caused the issue.
2. Expected and actual behavior.
3. The error message and VBA host/version.
4. A minimal reproduction, if possible.

For changes to parsing or evaluation, please include tests for precedence, nested calls, objects versus scalars, empty inputs, and invalid syntax.

## License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details.

## Acknowledgments

Developed as a VBA language-processing and interpreter project, drawing inspiration from expression syntax and comprehension concepts found in Python. It is not affiliated with those language projects.
