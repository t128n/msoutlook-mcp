package tools

import "github.com/t128n/msoutlook-mcp/internal/config"

func sendAllowed(guardrails *config.Guardrails) *ToolResponse {
	check, err := guardrails.CanSend()
	if err != nil {
		panic(err)
	}
	if check.OK {
		return nil
	}
	response := Fail(check.Code, check.Message)
	return &response
}

func confirmRequired(tool string) ToolResponse {
	return FailNoMessage("CONFIRM_REQUIRED", map[string]any{
		"hint": "Call " + tool + " with confirm=true. It changes Outlook state.",
	})
}
