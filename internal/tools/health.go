package tools

import (
	"errors"
	"fmt"
	"time"

	"github.com/t128n/msoutlook-mcp/internal/api"
	"github.com/t128n/msoutlook-mcp/internal/auth"
	"github.com/t128n/msoutlook-mcp/internal/config"
)

func configErrorResponse(err error) ToolResponse {
	var configErr *config.ConfigError
	if errors.As(err, &configErr) && configErr.Hint != "" {
		return Fail("CONFIG_ERROR", err.Error(), map[string]any{"hint": configErr.Hint})
	}
	return Fail("CONFIG_ERROR", err.Error())
}

func HealthTools(ctx ToolContext) []ToolDefinition {
	return []ToolDefinition{
		Tool(
			"health_check",
			"Server diagnostic: Outlook web session state, active guardrails, and token status.",
			SchemaObject(map[string]any{}, nil),
			func(args map[string]any) ToolResponse {
				guardrailsStatus, err := ctx.Guardrails.Status()
				if err != nil {
					panic(err)
				}
				hasSession := auth.HasSessionState()
				outlookInfo := auth.ExtractOutlookServiceToken(nil)
				graphInfo := auth.ExtractGraphToken(nil)
				now := time.Now()
				outlookValid := outlookInfo != nil && outlookInfo.Expiry.After(now)
				graphMailValid := graphInfo != nil && graphInfo.Expiry.After(now) && auth.HasGraphMailScopes(graphInfo.Token)
				var tokenInfo *auth.TokenInfo
				if outlookValid {
					tokenInfo = outlookInfo
				} else if graphMailValid {
					tokenInfo = graphInfo
				} else if outlookInfo != nil {
					tokenInfo = outlookInfo
				} else {
					tokenInfo = graphInfo
				}
				tokenValid := outlookValid || graphMailValid
				var tokenExpiry any
				if tokenInfo != nil {
					tokenExpiry = auth.ISOString(tokenInfo.Expiry)
				}
				status := "AUTH_REQUIRED"
				if tokenValid {
					status = "OK"
				} else if hasSession {
					status = "NEEDS_REFRESH"
				}
				return OK(map[string]any{
					"version":         ctx.Version,
					"platform":        fmt.Sprintf("%s %s", config.CurrentPlatform(), config.CurrentArch()),
					"session_present": hasSession,
					"token_valid":     tokenValid,
					"token_expiry":    tokenExpiry,
					"guardrails": map[string]any{
						"allow_send_direct": guardrailsStatus.AllowSendDirect,
						"policy":            guardrailsStatus.Policy,
					},
					"status": status,
				})
			},
		),
		Tool(
			"guardrails_status",
			"Current guardrails configuration: sending switch and policies.",
			SchemaObject(map[string]any{}, nil),
			func(args map[string]any) ToolResponse {
				status, err := ctx.Guardrails.Status()
				if err != nil {
					panic(err)
				}
				return OK(map[string]any{
					"allow_send_direct": status.AllowSendDirect,
					"policy":            status.Policy,
				})
			},
		),
		Tool(
			"set_allow_send",
			"Enable or disable the allow_send send switch in config.json. Requires confirm=true.",
			SchemaObject(map[string]any{
				"enabled": BooleanProp("new allow_send value"),
				"confirm": BooleanProp("must be true to change the send switch", map[string]any{"default": false}),
			}, []string{"enabled"}),
			func(args map[string]any) ToolResponse {
				rawEnabled, exists := args["enabled"]
				if !exists || rawEnabled == nil {
					panic(&ToolArgumentError{Message: "enabled is required and must be true or false"})
				}
				enabled := Boolean(args, "enabled", false)
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("set_allow_send")
				}
				cfg, err := config.LoadConfig(ctx.Paths)
				if err != nil {
					return configErrorResponse(err)
				}
				cfg.AllowSend = enabled
				if err := config.SaveConfig(ctx.Paths, cfg); err != nil {
					return configErrorResponse(err)
				}
				guardrails := ctx.Guardrails
				if guardrails == nil {
					guardrails = config.NewGuardrails(cfg)
				}
				guardrails.SetAllowSend(enabled)
				status, err := guardrails.Status()
				if err != nil {
					return configErrorResponse(err)
				}
				return OK(map[string]any{
					"ok":                true,
					"allow_send_direct": status.AllowSendDirect,
					"policy":            status.Policy,
				})
			},
		),
		Tool(
			"whoami",
			"Current Outlook user identity, email, and unread mail count.",
			SchemaObject(map[string]any{}, nil),
			func(args map[string]any) ToolResponse {
				res := api.WhoAmI()
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(res.Value)
			},
		),
	}
}
