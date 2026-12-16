package main

import (
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"sort"
	"strings"

	"github.com/t128n/msoutlook-mcp/internal/config"
	"github.com/t128n/msoutlook-mcp/internal/constants"
	"github.com/t128n/msoutlook-mcp/internal/diagnostics"
	"github.com/t128n/msoutlook-mcp/internal/events"
	"github.com/t128n/msoutlook-mcp/internal/tools"
	"time"
)

var nonCodeLangs = map[string]bool{
	"bash": true, "sh": true, "shell": true, "text": true, "output": true,
	"console": true, "pseudocode": true, "mermaid": true,
}

var envVars = []string{
	"OUTLOOK_EVENTS",
	"OUTLOOK_EVENTS_INTERVAL_MS",
	"OUTLOOK_BROWSER",
	"MSOUTLOOK_MCP_HOME",
	"LOG_LEVEL",
}

var mcpResources = []string{"outlook://status"}

type finding struct {
	check   string
	file    string
	message string
}

func main() {
	root, err := os.Getwd()
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	docsDir := filepath.Join(root, "docs")
	updateURLs := false
	for _, arg := range os.Args[1:] {
		if arg == "--update-urls" {
			updateURLs = true
		}
	}
	files := walkDocs(docsDir)
	surface, err := getPublicSurface(root)
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	findings := make([]finding, 0)
	findings = append(findings, checkExamples(root, docsDir, files)...)
	findings = append(findings, checkCoverage(root, docsDir, surface)...)
	findings = append(findings, checkCrossLinks(root, docsDir, files, surface)...)
	findings = append(findings, checkLinks(root, docsDir, files)...)
	findings = append(findings, checkToolDocsDrift(root, docsDir, surface)...)
	findings = append(findings, checkRedirects(root, docsDir, files, updateURLs)...)

	if len(findings) > 0 {
		for _, f := range findings {
			fmt.Fprintf(os.Stderr, "[%s] %s: %s\n", f.check, f.file, f.message)
		}
		fmt.Fprintf(os.Stderr, "\nDocs check failed with %d finding(s).\n", len(findings))
		os.Exit(1)
	}
	fmt.Printf("Docs check passed (%d pages, %d public items).\n", len(files), len(surface.all))
}

func walkDocs(dir string) []string {
	rootDocsDir := dir
	_ = rootDocsDir
	out := make([]string, 0)
	docsRoot := filepath.Join(filepath.Dir(dir), "docs")
	// filepath.Dir(dir) may be root; normalize using base.
	docsRoot = dir
	var walk func(current string)
	walk = func(current string) {
		entries, err := os.ReadDir(current)
		if err != nil {
			return
		}
		for _, entry := range entries {
			full := filepath.Join(current, entry.Name())
			if entry.IsDir() {
				if entry.Name() == "release-notes" || (current == docsRoot && entry.Name() == "agents") {
					continue
				}
				walk(full)
			} else if strings.HasSuffix(entry.Name(), ".md") && entry.Name() != "release.md" {
				out = append(out, full)
			}
		}
	}
	walk(dir)
	sort.Strings(out)
	return out
}

func relTo(root, filePath string) string {
	rel, err := filepath.Rel(root, filePath)
	if err != nil {
		return filePath
	}
	return filepath.ToSlash(rel)
}

var frontmatterPattern = regexp.MustCompile(`(?s)^---\r?\n.*?\r?\n---(?:\r?\n|$)`)
var nonNewlinePattern = regexp.MustCompile(`[^\r\n]`)

func stripFrontmatter(markdown string) string {
	return frontmatterPattern.ReplaceAllStringFunc(markdown, func(match string) string {
		return nonNewlinePattern.ReplaceAllString(match, "")
	})
}

var (
	backtickPattern   = regexp.MustCompile("`([^`]+)`")
	mdLinkPattern     = regexp.MustCompile(`\[([^\]]+)\]\([^)]+\)`)
	nonSlugPattern    = regexp.MustCompile(`[^\w\s-]`)
	whitespaceRun     = regexp.MustCompile(`\s+`)
	anchorIDPattern   = regexp.MustCompile(`<a\s+id=["']([^"']+)["']\s*>`)
	headingPattern    = regexp.MustCompile(`^#{1,6}\s+(.+)$`)
	fenceOpenPattern  = regexp.MustCompile("^```(\\S*)\\s*$")
	fenceClosePattern = regexp.MustCompile("^```\\s*$")
	inlineLinkPattern = regexp.MustCompile("\\[[^\\]]+\\]\\(([^)\\s]+)\\)")
)

func slugify(heading string) string {
	s := strings.ToLower(strings.TrimSpace(heading))
	s = backtickPattern.ReplaceAllString(s, "$1")
	s = mdLinkPattern.ReplaceAllString(s, "$1")
	s = nonSlugPattern.ReplaceAllString(s, "")
	s = whitespaceRun.ReplaceAllString(s, "-")
	return s
}

func extractAnchors(markdown string) map[string]bool {
	anchors := make(map[string]bool)
	lines := strings.Split(stripFrontmatter(markdown), "\n")
	inFence := false
	for _, rawLine := range lines {
		line := strings.TrimSuffix(rawLine, "\r")
		if strings.HasPrefix(strings.TrimSpace(line), "```") {
			inFence = !inFence
			continue
		}
		if inFence {
			continue
		}
		if match := headingPattern.FindStringSubmatch(line); match != nil {
			anchors[slugify(match[1])] = true
		}
		for _, idMatch := range anchorIDPattern.FindAllStringSubmatch(line, -1) {
			anchors[idMatch[1]] = true
		}
	}
	return anchors
}

type surface struct {
	tools      map[string]bool
	toolProps  map[string]map[string]bool
	configKeys map[string]bool
	envVars    map[string]bool
	resources  map[string]bool
	events     map[string]bool
	errorCodes map[string]bool
	all        map[string]bool
}

func getPublicSurface(root string) (surface, error) {
	paths := config.DefaultPaths()
	registry := tools.CreateTools(tools.ToolContext{
		Guardrails: config.NewGuardrails(config.DefaultConfig),
		Paths:      paths,
		Version:    constants.Version,
		Now:        time.Now,
	})
	s := surface{
		tools:      map[string]bool{},
		toolProps:  map[string]map[string]bool{},
		configKeys: map[string]bool{},
		envVars:    map[string]bool{},
		resources:  map[string]bool{},
		events:     map[string]bool{},
		errorCodes: map[string]bool{},
		all:        map[string]bool{},
	}
	for _, t := range registry.List() {
		s.tools[t.Name] = true
		props := map[string]bool{}
		if schemaProps, ok := t.InputSchema["properties"].(map[string]any); ok {
			for name := range schemaProps {
				props[name] = true
			}
		}
		s.toolProps[t.Name] = props
	}
	for _, key := range []string{"version", "allow_send"} {
		s.configKeys[key] = true
	}
	for _, e := range envVars {
		s.envVars[e] = true
	}
	for _, resource := range mcpResources {
		s.resources[resource] = true
	}
	for _, event := range events.EventTypes {
		s.events[event.Name] = true
	}
	for _, code := range diagnostics.DiagnosticCodes {
		s.errorCodes[string(code)] = true
	}
	for _, set := range []map[string]bool{s.tools, s.configKeys, s.envVars, s.resources, s.events, s.errorCodes} {
		for item := range set {
			s.all[item] = true
		}
	}
	return s, nil
}

type codeBlock struct {
	lang string
	code string
	line int
}

func extractFencedBlocks(markdown string) []codeBlock {
	blocks := make([]codeBlock, 0)
	lines := strings.Split(stripFrontmatter(markdown), "\n")
	inFence := false
	lang := ""
	startLine := 0
	buf := make([]string, 0)
	for i, rawLine := range lines {
		line := strings.TrimSuffix(rawLine, "\r")
		if !inFence {
			if match := fenceOpenPattern.FindStringSubmatch(line); match != nil {
				inFence = true
				lang = match[1]
				startLine = i + 1
				buf = buf[:0]
			}
		} else if fenceClosePattern.MatchString(line) {
			blocks = append(blocks, codeBlock{lang: lang, code: strings.Join(buf, "\n"), line: startLine})
			inFence = false
		} else {
			buf = append(buf, line)
		}
	}
	return blocks
}

func checkExamples(root, docsDir string, files []string) []finding {
	findings := make([]finding, 0)
	tmpRoot := filepath.Join(root, "docs-check-tmp")
	_ = os.RemoveAll(tmpRoot)
	defer os.RemoveAll(tmpRoot)
	goPackages := make([]string, 0)
	blockIndex := 0

	for _, file := range files {
		data, err := os.ReadFile(file)
		if err != nil {
			continue
		}
		blocks := extractFencedBlocks(string(data))
		for _, block := range blocks {
			lang := strings.ToLower(block.lang)
			if lang == "" {
				findings = append(findings, finding{"examples", relTo(root, file), fmt.Sprintf("Line %d: code block is missing a language tag", block.line)})
				continue
			}
			if nonCodeLangs[lang] {
				continue
			}
			if lang == "json" {
				var parsed any
				if err := json.Unmarshal([]byte(block.code), &parsed); err != nil {
					findings = append(findings, finding{"examples", relTo(root, file), fmt.Sprintf("Line %d: invalid JSON (%v)", block.line, err)})
				}
				continue
			}
			if lang == "go" || lang == "golang" {
				dirName := fmt.Sprintf("block-%d", blockIndex)
				blockIndex++
				dirPath := filepath.Join(tmpRoot, dirName)
				if err := os.MkdirAll(dirPath, 0o755); err != nil {
					findings = append(findings, finding{"examples", relTo(root, file), fmt.Sprintf("failed to create temp dir: %v", err)})
					continue
				}
				content := "package docsnippet\n\n" + block.code + "\n"
				if err := os.WriteFile(filepath.Join(dirPath, "doc.go"), []byte(content), 0o644); err != nil {
					findings = append(findings, finding{"examples", relTo(root, file), fmt.Sprintf("failed to write example: %v", err)})
					continue
				}
				goPackages = append(goPackages, "./docs-check-tmp/"+dirName)
				continue
			}
			findings = append(findings, finding{"examples", relTo(root, file), fmt.Sprintf("Line %d: unsupported code block language %q", block.line, block.lang)})
		}
	}

	if len(goPackages) > 0 {
		args := append([]string{"build"}, goPackages...)
		cmd := exec.Command("go", args...)
		cmd.Dir = root
		output, err := cmd.CombinedOutput()
		if err != nil {
			findings = append(findings, finding{"examples", "docs/", fmt.Sprintf("Go check failed:\n%s", strings.TrimSpace(string(output)))})
		}
	}
	return findings
}

type h3Entry struct {
	name string
	body string
}

func extractH3Entries(markdown string) []h3Entry {
	entries := make([]h3Entry, 0)
	lines := strings.Split(stripFrontmatter(markdown), "\n")
	var currentName *string
	currentLines := make([]string, 0)
	inFence := false
	flush := func() {
		if currentName != nil {
			entries = append(entries, h3Entry{name: *currentName, body: strings.Join(currentLines, "\n")})
		}
	}
	for _, rawLine := range lines {
		line := strings.TrimSuffix(rawLine, "\r")
		if strings.HasPrefix(strings.TrimSpace(line), "```") {
			inFence = !inFence
		}
		if !inFence {
			if strings.HasPrefix(line, "## ") {
				flush()
				currentName = nil
				currentLines = currentLines[:0]
				continue
			}
			if strings.HasPrefix(line, "### ") {
				flush()
				name := strings.TrimSpace(strings.TrimPrefix(line, "### "))
				currentName = &name
				currentLines = currentLines[:0]
				continue
			}
		}
		if currentName != nil {
			currentLines = append(currentLines, line)
		}
	}
	flush()
	return entries
}

func readEntryNames(filePath string) []string {
	data, err := os.ReadFile(filePath)
	if err != nil {
		return nil
	}
	entries := extractH3Entries(string(data))
	names := make([]string, 0, len(entries))
	for _, entry := range entries {
		names = append(names, entry.name)
	}
	return names
}

func checkCoverage(root, docsDir string, surface surface) []finding {
	findings := make([]finding, 0)
	toolsMd := filepath.Join(docsDir, "reference", "tools.md")
	configMd := filepath.Join(docsDir, "reference", "configuration.md")
	toolEntries := readEntryNames(toolsMd)
	configEntries := readEntryNames(configMd)

	documentedTools := map[string]bool{}
	for _, name := range toolEntries {
		documentedTools[name] = true
	}
	toolNames := sortedKeys(surface.tools)
	for _, t := range toolNames {
		if !documentedTools[t] {
			findings = append(findings, finding{"coverage", relTo(root, toolsMd), "Missing tool entry: " + t})
		}
	}
	for _, t := range toolEntries {
		if !surface.tools[t] {
			findings = append(findings, finding{"coverage", relTo(root, toolsMd), "Stale tool entry (not in source): " + t})
		}
	}

	expectedConfig := map[string]bool{}
	for _, set := range []map[string]bool{surface.configKeys, surface.envVars, surface.resources, surface.events} {
		for item := range set {
			expectedConfig[item] = true
		}
	}
	documentedConfig := map[string]bool{}
	for _, name := range configEntries {
		documentedConfig[name] = true
	}
	for _, item := range sortedKeys(expectedConfig) {
		if !documentedConfig[item] {
			findings = append(findings, finding{"coverage", relTo(root, configMd), "Missing configuration/env/event entry: " + item})
		}
	}
	for _, item := range configEntries {
		if !expectedConfig[item] {
			findings = append(findings, finding{"coverage", relTo(root, configMd), "Stale configuration entry (not in source): " + item})
		}
	}

	errorsMd := filepath.Join(docsDir, "reference", "errors.md")
	if _, err := os.Stat(errorsMd); err != nil {
		findings = append(findings, finding{"coverage", relTo(root, errorsMd), "Missing docs/reference/errors.md"})
	} else {
		errorEntries := readEntryNames(errorsMd)
		documentedErrors := map[string]bool{}
		for _, name := range errorEntries {
			documentedErrors[name] = true
		}
		for _, code := range sortedKeys(surface.errorCodes) {
			if !documentedErrors[code] {
				findings = append(findings, finding{"coverage", relTo(root, errorsMd), "Missing error code entry: " + code})
			}
		}
		for _, code := range errorEntries {
			if !surface.errorCodes[code] {
				findings = append(findings, finding{"coverage", relTo(root, errorsMd), "Stale error code entry (not in catalog): " + code})
			}
		}
	}
	return findings
}

func sortedKeys(m map[string]bool) []string {
	keys := make([]string, 0, len(m))
	for k := range m {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	return keys
}

var (
	inlineCodePattern    = regexp.MustCompile("`([^`]+)`")
	linkedReferenceAfter = regexp.MustCompile(`^\]\([^)]*reference/(tools|configuration|errors)\.md#[^)]+\)`)
	learnLinkPattern     = regexp.MustCompile(`\]\(\.\./learn\.md#[^)]+\)`)
	guideLearnPattern    = regexp.MustCompile(`\]\(\.\./learn\.md#[^)]+\)`)
)

func checkCrossLinks(root, docsDir string, files []string, surface surface) []finding {
	findings := make([]finding, 0)
	for _, file := range files {
		r := relTo(root, file)
		data, _ := os.ReadFile(file)
		content := stripFrontmatter(string(data))
		if r == "docs/learn.md" || strings.HasPrefix(r, "docs/quick-start-") || strings.HasPrefix(r, "docs/guides/") {
			lines := strings.Split(content, "\n")
			inFence := false
			for i, rawLine := range lines {
				line := strings.TrimSuffix(rawLine, "\r")
				if strings.HasPrefix(strings.TrimSpace(line), "```") {
					inFence = !inFence
					continue
				}
				if inFence {
					continue
				}
				for _, match := range inlineCodePattern.FindAllStringSubmatchIndex(line, -1) {
					token := line[match[2]:match[3]]
					if !surface.all[token] {
						continue
					}
					before := line[:match[0]]
					after := line[match[1]:]
					isLinked := strings.HasSuffix(before, "[") && linkedReferenceAfter.MatchString(after)
					if !isLinked {
						findings = append(findings, finding{
							"cross-links", r,
							fmt.Sprintf("Line %d: unlinked export mention `%s` (must link to Reference)", i+1, token),
						})
					}
				}
			}
			if strings.HasPrefix(r, "docs/guides/") && !guideLearnPattern.MatchString(content) {
				findings = append(findings, finding{"cross-links", r, "Guide does not link to any Learn section"})
			}
		}
		if strings.HasPrefix(r, "docs/reference/") {
			entries := extractH3Entries(content)
			for _, entry := range entries {
				if !learnLinkPattern.MatchString(entry.body) {
					findings = append(findings, finding{
						"cross-links", r,
						fmt.Sprintf("Reference entry %q has no link to Learn", entry.name),
					})
				}
			}
		}
	}
	return findings
}

func checkLinks(root, docsDir string, files []string) []finding {
	findings := make([]finding, 0)
	anchorCache := map[string]map[string]bool{}
	getAnchors := func(filePath string) map[string]bool {
		if cached, ok := anchorCache[filePath]; ok {
			return cached
		}
		data, _ := os.ReadFile(filePath)
		anchors := extractAnchors(string(data))
		anchorCache[filePath] = anchors
		return anchors
	}
	externalPattern := regexp.MustCompile(`^(https?:|mailto:)`)

	for _, file := range files {
		data, _ := os.ReadFile(file)
		content := stripFrontmatter(string(data))
		lines := strings.Split(content, "\n")
		inFence := false
		for i, rawLine := range lines {
			line := strings.TrimSuffix(rawLine, "\r")
			if strings.HasPrefix(strings.TrimSpace(line), "```") {
				inFence = !inFence
				continue
			}
			if inFence {
				continue
			}
			for _, match := range inlineLinkPattern.FindAllStringSubmatch(line, -1) {
				href := match[1]
				if externalPattern.MatchString(href) {
					continue
				}
				targetPart := href
				anchorPart := ""
				if idx := strings.Index(href, "#"); idx >= 0 {
					targetPart = href[:idx]
					anchorPart = href[idx+1:]
				}
				targetFile := file
				if targetPart != "" {
					if filepath.IsAbs(targetPart) {
						targetFile = targetPart
					} else {
						targetFile = filepath.Join(filepath.Dir(file), targetPart)
					}
				}
				if _, err := os.Stat(targetFile); err != nil {
					findings = append(findings, finding{
						"links", relTo(root, file),
						fmt.Sprintf("Line %d: broken link target %q", i+1, href),
					})
					continue
				}
				if anchorPart != "" {
					anchors := getAnchors(targetFile)
					if !anchors[anchorPart] {
						findings = append(findings, finding{
							"links", relTo(root, file),
							fmt.Sprintf("Line %d: broken anchor \"#%s\" in %s", i+1, anchorPart, relTo(root, targetFile)),
						})
					}
				}
			}
		}
	}
	return findings
}

func collectRuntimeErrorCodes(root string) map[string]bool {
	codes := map[string]bool{}
	constNames := map[string]string{}
	patterns := []*regexp.Regexp{
		regexp.MustCompile(`ErrorCode\s*=\s*"([A-Z][A-Z0-9_]*)"`),
		regexp.MustCompile(`Fail\(\s*"([A-Z][A-Z0-9_]*)"`),
		regexp.MustCompile(`FailNoMessage\(\s*"([A-Z][A-Z0-9_]*)"`),
		regexp.MustCompile(`failInternal\(\s*"([A-Z][A-Z0-9_]*)"`),
		regexp.MustCompile(`Code:\s*"([A-Z][A-Z0-9_]*)"`),
		regexp.MustCompile(`\.Code\s*[:=]\s*"([A-Z][A-Z0-9_]*)"`),
	}
	constPattern := regexp.MustCompile(`([A-Za-z_][A-Za-z0-9_]*)\s+ErrorCode\s*=\s*"([A-Z][A-Z0-9_]*)"`)
	createErrPattern := regexp.MustCompile(`CreateError\(\s*types\.([A-Za-z_][A-Za-z0-9_]*)`)
	internalDir := filepath.Join(root, "internal")
	_ = filepath.Walk(internalDir, func(path string, info os.FileInfo, err error) error {
		if err != nil || info == nil || info.IsDir() {
			return nil
		}
		if !strings.HasSuffix(path, ".go") || strings.HasSuffix(path, "_test.go") {
			return nil
		}
		data, readErr := os.ReadFile(path)
		if readErr != nil {
			return nil
		}
		text := string(data)
		for _, match := range constPattern.FindAllStringSubmatch(text, -1) {
			constNames[match[1]] = match[2]
			codes[match[2]] = true
		}
		for _, match := range createErrPattern.FindAllStringSubmatch(text, -1) {
			if code, ok := constNames[match[1]]; ok {
				codes[code] = true
			}
		}
		for _, pattern := range patterns {
			for _, match := range pattern.FindAllStringSubmatch(text, -1) {
				codes[match[1]] = true
			}
		}
		return nil
	})
	return codes
}

var (
	paramDeclPattern       = regexp.MustCompile(`^([a-z][a-z0-9_]*)\??:`)
	errorCodeTokenPattern  = regexp.MustCompile(`^[A-Z][A-Z0-9_]*$`)
	unbacktickedErrorToken = regexp.MustCompile(`\b[A-Z][A-Z0-9_]{2,}\b`)
	backtickSpanPattern    = regexp.MustCompile("`([^`]+)`")
	paramsMarker           = "**Parameters**:"
	errorsMarker           = "**Errors**:"
)

// Common uppercase prose acronyms allowed outside backticks on **Errors** lines.
var proseAcronyms = map[string]bool{
	"API": true, "HTTP": true, "HTTPS": true, "URL": true, "ID": true,
	"JSON": true, "ISO": true, "MCP": true, "SMTP": true, "RFC": true,
	"UTC": true, "JWT": true,
}

func parseDocumentedParams(line string) ([]string, bool) {
	idx := strings.Index(line, paramsMarker)
	if idx < 0 {
		return nil, false
	}
	rest := strings.TrimSpace(line[idx+len(paramsMarker):])
	if strings.HasPrefix(strings.ToLower(rest), "none") {
		return []string{}, true
	}
	names := make([]string, 0)
	seen := map[string]bool{}
	for _, match := range backtickSpanPattern.FindAllStringSubmatch(rest, -1) {
		token := strings.TrimSpace(match[1])
		decl := paramDeclPattern.FindStringSubmatch(token)
		if decl == nil {
			continue
		}
		name := decl[1]
		if !seen[name] {
			seen[name] = true
			names = append(names, name)
		}
	}
	return names, true
}

func extractErrorTokens(line string) []string {
	idx := strings.Index(line, errorsMarker)
	if idx < 0 {
		return nil
	}
	rest := line[idx+len(errorsMarker):]
	tokens := make([]string, 0)
	seen := map[string]bool{}
	add := func(token string) {
		token = strings.TrimSpace(token)
		if token == "" || seen[token] || !errorCodeTokenPattern.MatchString(token) {
			return
		}
		seen[token] = true
		tokens = append(tokens, token)
	}
	for _, match := range backtickSpanPattern.FindAllStringSubmatch(rest, -1) {
		add(match[1])
	}
	// Also catch un-backticked uppercase code-like tokens while ignoring prose acronyms.
	stripped := backtickSpanPattern.ReplaceAllString(rest, " ")
	for _, token := range unbacktickedErrorToken.FindAllString(stripped, -1) {
		if !proseAcronyms[token] {
			add(token)
		}
	}
	return tokens
}

func checkToolDocsDrift(root, docsDir string, surface surface) []finding {
	findings := make([]finding, 0)
	toolsMd := filepath.Join(docsDir, "reference", "tools.md")
	data, err := os.ReadFile(toolsMd)
	if err != nil {
		return findings
	}
	runtimeCodes := collectRuntimeErrorCodes(root)
	entries := extractH3Entries(string(data))
	for _, entry := range entries {
		toolName := entry.name
		if !surface.tools[toolName] {
			continue
		}
		lines := strings.Split(entry.body, "\n")
		sawParamsLine := false
		documentedParams := map[string]bool{}
		for _, rawLine := range lines {
			line := strings.TrimSuffix(rawLine, "\r")
			if strings.Contains(line, paramsMarker) {
				sawParamsLine = true
				names, _ := parseDocumentedParams(line)
				for _, name := range names {
					documentedParams[name] = true
				}
			}
			if strings.Contains(line, errorsMarker) {
				for _, code := range extractErrorTokens(line) {
					if !runtimeCodes[code] {
						findings = append(findings, finding{
							"errors", relTo(root, toolsMd),
							fmt.Sprintf("Tool %s documents unknown error code `%s` (not emitted by runtime)", toolName, code),
						})
					}
				}
			}
		}
		props := surface.toolProps[toolName]
		if !sawParamsLine {
			findings = append(findings, finding{
				"parameters", relTo(root, toolsMd),
				fmt.Sprintf("Tool %s is missing a %s line", toolName, paramsMarker),
			})
			continue
		}
		for name := range documentedParams {
			if !props[name] {
				findings = append(findings, finding{
					"parameters", relTo(root, toolsMd),
					fmt.Sprintf("Tool %s documents unknown parameter `%s` (not in inputSchema.properties)", toolName, name),
				})
			}
		}
		for name := range props {
			if !documentedParams[name] {
				findings = append(findings, finding{
					"parameters", relTo(root, toolsMd),
					fmt.Sprintf("Tool %s is missing documented parameter `%s`", toolName, name),
				})
			}
		}
	}
	return findings
}

func buildURLList(root string, files []string) []string {
	urls := make([]string, 0)
	for _, file := range files {
		page := relTo(root, file)
		urls = append(urls, page)
		data, _ := os.ReadFile(file)
		anchors := extractAnchors(string(data))
		keys := make([]string, 0, len(anchors))
		for anchor := range anchors {
			keys = append(keys, anchor)
		}
		sort.Strings(keys)
		for _, anchor := range keys {
			urls = append(urls, page+"#"+anchor)
		}
	}
	sort.Strings(urls)
	return urls
}

func checkRedirects(root, docsDir string, files []string, updateURLs bool) []finding {
	findings := make([]finding, 0)
	urlsFile := filepath.Join(docsDir, "urls.json")
	redirectsFile := filepath.Join(docsDir, "redirects.json")
	currentURLs := buildURLList(root, files)
	currentSet := map[string]bool{}
	for _, u := range currentURLs {
		currentSet[u] = true
	}
	if updateURLs {
		data, _ := json.MarshalIndent(currentURLs, "", "  ")
		_ = os.WriteFile(urlsFile, append(data, '\n'), 0o644)
		return findings
	}
	committedData, err := os.ReadFile(urlsFile)
	if err != nil {
		findings = append(findings, finding{"redirects", relTo(root, urlsFile), "Missing committed URL list (run with --update-urls to generate)"})
		return findings
	}
	var committedURLs []string
	_ = json.Unmarshal(committedData, &committedURLs)
	redirects := map[string]string{}
	if data, err := os.ReadFile(redirectsFile); err == nil {
		_ = json.Unmarshal(data, &redirects)
	}
	for _, oldURL := range committedURLs {
		if !currentSet[oldURL] {
			target, ok := redirects[oldURL]
			if !ok || target == "" {
				findings = append(findings, finding{"redirects", relTo(root, redirectsFile), fmt.Sprintf("Removed URL %q has no redirect or alias in docs/redirects.json", oldURL)})
			} else if !currentSet[target] {
				findings = append(findings, finding{"redirects", relTo(root, redirectsFile), fmt.Sprintf("Redirect target %q for %q does not exist", target, oldURL)})
			}
		}
	}
	for from, to := range redirects {
		if !currentSet[to] {
			findings = append(findings, finding{"redirects", relTo(root, redirectsFile), fmt.Sprintf("Redirect %q -> %q points to a missing URL", from, to)})
		}
	}
	committedSet := map[string]bool{}
	for _, u := range committedURLs {
		committedSet[u] = true
	}
	for _, u := range currentURLs {
		if !committedSet[u] {
			findings = append(findings, finding{"redirects", relTo(root, urlsFile), fmt.Sprintf("New URL %q is not in docs/urls.json (run go run ./cmd/docs-check --update-urls)", u)})
		}
	}
	return findings
}
