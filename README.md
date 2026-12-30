# Microsoft Tasks CLI

Command-line tool for manipulating Microsoft To Do/Tasks.

## Policies

- No AI/LLM use of any kind.
- No bigotry of any kind.

## Usage

```
dotnet run -- [options]
```
```
MicrosoftTasksCLI [options]
```

## Options

- `--config <config>`

  Path to configuration file [] (required).

- `--lists`

  Action: show all lists.

- `--tasks`

  Action: show all To Dos/Tasks in a list.

- `--include-creation-date`

  With `--tasks`, include the creation date when available. Console output adds
  `(created 2024-01-15)` and Markdown adds `[created:: 2024-01-15]` to the task line.

- `--create-task`

  Action: create a new To Do/Task.

- `--list <list>`

  Specify the name or ID of a task list [] (required).

- `--key <key>`

  Specify the substring to match an existing task [] (required).

- `--name <name>`

  Specify the name of a task [] (required).

- `--body <body>`

  Specify the body of a task [] (required).

- `--important`

  Specify that the task is important [] (required).

- `--complete`

  Specify that the task is completed [] (required).

- `--output <Console|Markdown>`

  Specify the output format (default: Console).
