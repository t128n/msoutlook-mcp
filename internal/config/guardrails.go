package config

import "sync"

type GuardrailsStatus struct {
	AllowSendDirect bool   `json:"allow_send_direct"`
	Policy          string `json:"policy"`
}

type SendCheck struct {
	OK      bool
	Code    string
	Message string
}

// Guardrails reads config.json at check time so edits take effect without restart.
type Guardrails struct {
	mu     sync.RWMutex
	static *Config
	load   func() (Config, error)
}

func NewGuardrails(cfg Config) *Guardrails {
	return &Guardrails{static: &cfg}
}

func GuardrailsFromPaths(paths AppPaths) *Guardrails {
	return &Guardrails{load: func() (Config, error) { return LoadConfig(paths) }}
}

func (g *Guardrails) config() (Config, error) {
	g.mu.RLock()
	if g.static != nil {
		cfg := *g.static
		g.mu.RUnlock()
		return cfg, nil
	}
	load := g.load
	g.mu.RUnlock()
	return load()
}

// SetAllowSend updates an in-memory guardrails copy. Guardrails backed by
// config paths already reflect the saved config on disk.
func (g *Guardrails) SetAllowSend(enabled bool) {
	g.mu.Lock()
	defer g.mu.Unlock()
	if g.static != nil {
		g.static.AllowSend = enabled
	}
}

func (g *Guardrails) Status() (GuardrailsStatus, error) {
	cfg, err := g.config()
	if err != nil {
		return GuardrailsStatus{}, err
	}
	return GuardrailsStatus{
		AllowSendDirect: cfg.AllowSend,
		Policy:          "create_draft never sends. Sending requires allow_send=true in config.json and confirm=true.",
	}, nil
}

func (g *Guardrails) CanSend() (SendCheck, error) {
	cfg, err := g.config()
	if err != nil {
		return SendCheck{}, err
	}
	if cfg.AllowSend {
		return SendCheck{OK: true}, nil
	}
	return SendCheck{
		OK:   false,
		Code: "ALLOW_SEND_DISABLED",
		Message: "Sending is disabled. The draft is still saved; review it in Outlook and click Send, " +
			"or enable sending by setting allow_send: true in config.json.",
	}, nil
}
