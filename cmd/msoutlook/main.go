package main

import (
	"fmt"
	"math"
	"os"
	"strconv"
	"strings"
	"time"

	"github.com/t128n/msoutlook-mcp/internal/config"
	"github.com/t128n/msoutlook-mcp/internal/constants"
	"github.com/t128n/msoutlook-mcp/internal/setup"
	"github.com/t128n/msoutlook-mcp/internal/tools"
	"github.com/t128n/msoutlook-mcp/internal/utils"
)

func parseScalar(next string) any {
	if next == "true" {
		return true
	}
	if next == "false" {
		return false
	}
	if number, ok := jsNumber(next); ok {
		return number
	}
	return next
}

func jsNumber(value string) (float64, bool) {
	trimmed := strings.TrimSpace(value)
	if trimmed == "" {
		return 0, true
	}
	if trimmed == "Infinity" || trimmed == "+Infinity" {
		return math.Inf(1), true
	}
	if trimmed == "-Infinity" {
		return math.Inf(-1), true
	}
	if strings.HasPrefix(trimmed, "0x") || strings.HasPrefix(trimmed, "0X") {
		if n, err := strconv.ParseInt(trimmed[2:], 16, 64); err == nil {
			return float64(n), true
		}
		return 0, false
	}
	if f, err := strconv.ParseFloat(trimmed, 64); err == nil {
		if math.IsNaN(f) {
			return 0, false
		}
		return f, true
	}
	return 0, false
}

func parseArgs(args []string) (command string, hasCommand bool, params map[string]any) {
	params = map[string]any{}
	if len(args) == 0 {
		return "", false, params
	}
	command = args[0]
	hasCommand = true
	for i := 1; i < len(args); i++ {
		arg := args[i]
		if strings.HasPrefix(arg, "--") {
			key := arg[2:]
			if i+1 < len(args) && !strings.HasPrefix(args[i+1], "--") {
				params[key] = parseScalar(args[i+1])
				i++
			} else {
				params[key] = true
			}
		} else if i == 1 {
			params["query"] = arg
			params["entry_id"] = arg
		}
	}
	return command, hasCommand, params
}

func truthy(value any) bool {
	switch v := value.(type) {
	case nil:
		return false
	case bool:
		return v
	case string:
		return v != ""
	case float64:
		return v != 0 && !math.IsNaN(v)
	case int:
		return v != 0
	default:
		return true
	}
}

func run(argv []string) int {
	command, hasCommand, params := parseArgs(argv)
	paths := config.DefaultPaths()
	guardrails := config.GuardrailsFromPaths(paths)
	toolContext := tools.ToolContext{
		Guardrails: guardrails,
		Paths:      paths,
		Version:    constants.Version,
		Now:        time.Now,
	}
	registry := tools.CreateTools(toolContext)

	if !hasCommand || command == "help" || command == "--help" || command == "-h" {
		fmt.Print("msoutlook CLI - Microsoft Outlook MCP & Tool Interface\n\n")
		fmt.Println("Available Commands / Tools:")
		fmt.Printf("  %-24s %s\n", "setup", "Ensure config exists, sign in if needed, and print MCP client config")
		for _, entry := range registry.List() {
			short := strings.SplitN(entry.Description, ".", 2)[0]
			fmt.Printf("  %-24s %s\n", entry.Name, short)
		}
		fmt.Println("\nUsage: msoutlook <command> [--key value]")
		return 0
	}

	if command == "setup" {
		if err := setup.RunSetup(setup.SetupOptions{
			Force:    truthy(params["force"]),
			Paths:    &paths,
			Registry: registry,
		}); err != nil {
			fmt.Fprintln(os.Stderr, err)
			return 1
		}
		return 0
	}

	toolName := command
	if !registry.Has(command) {
		toolName = "outlook_" + command
	}
	if !registry.Has(toolName) {
		fmt.Fprintf(os.Stderr, "Unknown command: \"%s\". Run \"msoutlook\" to list available commands.\n", command)
		return 1
	}
	result := registry.Call(toolName, params)
	if result.IsError {
		fmt.Fprintln(os.Stderr, utils.JSONStringify(result.Data, "  "))
		return 1
	}
	fmt.Println(utils.JSONStringify(result.Data, "  "))
	return 0
}

func main() {
	os.Exit(run(os.Args[1:]))
}
