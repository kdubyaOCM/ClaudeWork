# CLAUDE.md

Guidelines and context for AI assistants working in this repository.

## Repository Overview

**ClaudeWork** is a general-purpose workspace repository owned by `kdubyaOCM`. It serves as a collaborative development environment for Claude and Claude Code sessions. The repository is intentionally minimal and is designed to be built upon as needed.

- **Owner:** kdubyaOCM (kieran@memorylane.digital)
- **Remote:** GitHub via `kdubyaOCM/ClaudeWork`
- **Default branch:** `main`

## Current State

This is a greenfield workspace. There is currently:

- No application code, framework, or language chosen
- No build system, package manager, or dependency files
- No tests, linting, or formatting configuration
- No CI/CD pipeline
- No Docker or containerization setup
- No `.gitignore` file

When adding a project to this workspace, set up the appropriate tooling (`.gitignore`, linter config, dependency manifest, etc.) as part of the first meaningful commit.

## Repository Structure

```
ClaudeWork/
├── CLAUDE.md          # This file - AI assistant guidelines
└── README.md          # Project description
```

## Git Conventions

### Branching

- The default branch is `main`
- Feature branches use the pattern: `claude/<description>-<sessionId>`
- Always develop on the designated feature branch, never push directly to `main`

### Commits

- Commits are GPG-signed using SSH keys
- Write clear, descriptive commit messages
- Use imperative mood in commit subject lines (e.g., "Add feature" not "Added feature")
- Keep the subject line under 72 characters
- Add a blank line between subject and body when additional context is needed

### Pushing

- Always use `git push -u origin <branch-name>`
- Branch names must start with `claude/` and end with the matching session ID
- On network failures, retry up to 4 times with exponential backoff (2s, 4s, 8s, 16s)

## Development Guidelines

### When Starting a New Project

1. Choose the appropriate language and framework for the task
2. Initialize the package/dependency manager (e.g., `npm init`, `cargo init`, `go mod init`)
3. Add a `.gitignore` appropriate for the chosen stack
4. Set up linting and formatting from the start
5. Add a test framework and write tests alongside implementation
6. Update this `CLAUDE.md` with project-specific conventions

### Code Quality

- Prefer simple, readable code over clever abstractions
- Don't over-engineer; only build what's needed for the current task
- Validate inputs at system boundaries (user input, external APIs)
- Avoid introducing security vulnerabilities (XSS, SQL injection, command injection, etc.)
- Keep dependencies minimal and well-justified

### File Organization

- Group related files together in clearly named directories
- Use consistent naming conventions within the chosen language/framework
- Keep configuration files at the repository root
- Place source code under a `src/` directory (or language-appropriate equivalent)

## Notes for AI Assistants

- Read existing code before proposing changes
- Don't add features, refactoring, or improvements beyond what's requested
- Don't add comments, docstrings, or type annotations to code you didn't change
- When creating new files, check that the parent directory exists first
- Prefer editing existing files over creating new ones
- Update this `CLAUDE.md` when project structure or conventions change significantly
