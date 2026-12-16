package main

import (
	"fmt"
	"os"

	"github.com/t128n/msoutlook-mcp/internal/server"
	"github.com/t128n/msoutlook-mcp/internal/setup"
	"github.com/t128n/msoutlook-mcp/internal/utils"
)

func main() {
	if len(os.Args) > 1 && os.Args[1] == "setup" {
		force := false
		for _, arg := range os.Args[2:] {
			if arg == "--force" {
				force = true
			}
		}
		if err := setup.RunSetup(setup.SetupOptions{Force: force}); err != nil {
			utils.Error("main", fmt.Sprintf("Failed to start Outlook MCP server: %v", err))
			os.Exit(1)
		}
		return
	}
	outlookServer := server.NewOutlookServer()
	if err := outlookServer.StartStdin(); err != nil {
		utils.Error("main", fmt.Sprintf("Failed to start Outlook MCP server: %v", err))
		os.Exit(1)
	}
}
