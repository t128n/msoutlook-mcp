package main

import (
	"flag"
	"fmt"
	"html"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strings"
)

const basePath = "/msoutlook-mcp"

var (
	codeFencePattern = regexp.MustCompile("^```(\\S*)\\s*$")
	headingPattern   = regexp.MustCompile(`^(#{1,6})\s+(.+)$`)
	linkPattern      = regexp.MustCompile(`\[([^\]]+)\]\(([^)\s]+)\)`)
	inlineCodePat    = regexp.MustCompile("`([^`]+)`")
	boldPattern      = regexp.MustCompile(`\*\*([^*]+)\*\*`)
	orderedPattern   = regexp.MustCompile(`^\d+\.\s+`)
)

func escape(s string) string { return html.EscapeString(s) }

func main() {
	outDir := flag.String("out", "site/dist", "output directory")
	docsDir := flag.String("docs", "docs", "docs source directory")
	flag.Parse()

	pages := make([]string, 0)
	err := filepath.WalkDir(*docsDir, func(path string, entry os.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if entry.IsDir() {
			name := entry.Name()
			if (name == "release-notes" || name == "agents") && path != *docsDir {
				return filepath.SkipDir
			}
			return nil
		}
		if !strings.HasSuffix(entry.Name(), ".md") || entry.Name() == "release.md" {
			return nil
		}
		rel, err := filepath.Rel(*docsDir, path)
		if err != nil {
			return err
		}
		rel = filepath.ToSlash(rel)
		if strings.HasPrefix(rel, "agents/") || strings.HasPrefix(rel, "release-notes/") {
			return nil
		}
		pages = append(pages, rel)
		return nil
	})
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	sort.Strings(pages)

	if err := os.RemoveAll(*outDir); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	if err := os.MkdirAll(*outDir, 0o755); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}

	for _, rel := range pages {
		data, err := os.ReadFile(filepath.Join(*docsDir, filepath.FromSlash(rel)))
		if err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		slug := strings.TrimSuffix(rel, ".md")
		htmlText := renderMarkdown(string(data), slug)
		page := renderPage(slug, htmlText, pages)
		dest := filepath.Join(*outDir, filepath.FromSlash(slug), "index.html")
		if err := os.MkdirAll(filepath.Dir(dest), 0o755); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		if err := os.WriteFile(dest, []byte(page), 0o644); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
	}
	index := fmt.Sprintf(`<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="refresh" content="0;url=%s/learn/"><link rel="canonical" href="%s/learn/"><title>msoutlook-mcp Documentation</title></head><body><p>Redirecting to <a href="%s/learn/">Learn</a>...</p></body></html>`, basePath, basePath, basePath)
	if err := os.WriteFile(filepath.Join(*outDir, "index.html"), []byte(index), 0o644); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}

func rewriteURL(url, currentSlug string) string {
	if strings.HasPrefix(url, "http://") || strings.HasPrefix(url, "https://") || strings.HasPrefix(url, "#") || strings.HasPrefix(url, "/") {
		return url
	}
	hash := ""
	if idx := strings.Index(url, "#"); idx >= 0 {
		hash = url[idx:]
		url = url[:idx]
	}
	if strings.HasSuffix(url, ".md") {
		base := filepath.Dir(currentSlug)
		target := filepath.ToSlash(filepath.Clean(filepath.Join(base, url)))
		target = strings.TrimSuffix(target, ".md")
		if strings.HasPrefix(target, "..") {
			return url + hash
		}
		return basePath + "/" + strings.ToLower(target) + "/" + hash
	}
	return url + hash
}

func inlineMarkdown(text, slug string) string {
	placeholders := make([]string, 0)
	store := func(htmlText string) string {
		placeholders = append(placeholders, htmlText)
		return fmt.Sprintf("\x00%d\x00", len(placeholders)-1)
	}
	text = inlineCodePat.ReplaceAllStringFunc(text, func(match string) string {
		inner := strings.TrimSuffix(strings.TrimPrefix(match, "`"), "`")
		return store("<code>" + escape(inner) + "</code>")
	})
	text = linkPattern.ReplaceAllStringFunc(text, func(match string) string {
		parts := linkPattern.FindStringSubmatch(match)
		if parts == nil {
			return match
		}
		return store(`<a href="` + escape(rewriteURL(parts[2], slug)) + `">` + escape(parts[1]) + `</a>`)
	})
	text = boldPattern.ReplaceAllString(text, "<strong>$1</strong>")
	text = escape(text)
	for i, replacement := range placeholders {
		text = strings.ReplaceAll(text, fmt.Sprintf("\x00%d\x00", i), replacement)
	}
	return text
}

var (
	mdInlineLink = regexp.MustCompile(`\[([^\]]+)\]\([^)]+\)`)
	nonSlug      = regexp.MustCompile(`[^\w\s-]`)
	whiteRun     = regexp.MustCompile(`\s+`)
)

func slugifyHeading(heading string) string {
	s := strings.ToLower(strings.TrimSpace(heading))
	s = strings.ReplaceAll(s, "`", "")
	s = mdInlineLink.ReplaceAllString(s, "$1")
	s = nonSlug.ReplaceAllString(s, "")
	s = whiteRun.ReplaceAllString(s, "-")
	return s
}

func renderMarkdown(markdown, slug string) string {
	lines := strings.Split(strings.ReplaceAll(markdown, "\r\n", "\n"), "\n")
	var out strings.Builder
	inCode := false
	codeLang := ""
	codeLines := make([]string, 0)
	inList := false
	for _, line := range lines {
		if match := codeFencePattern.FindStringSubmatch(line); match != nil {
			if !inCode {
				inCode = true
				codeLang = match[1]
				codeLines = codeLines[:0]
			} else {
				out.WriteString(`<pre><code class="language-` + escape(codeLang) + `">`)
				out.WriteString(escape(strings.Join(codeLines, "\n")))
				out.WriteString("</code></pre>\n")
				inCode = false
			}
			continue
		}
		if inCode {
			codeLines = append(codeLines, line)
			continue
		}
		trimmed := strings.TrimSpace(line)
		if strings.HasPrefix(trimmed, "<") && strings.HasSuffix(trimmed, ">") {
			out.WriteString(line + "\n")
			continue
		}
		if match := headingPattern.FindStringSubmatch(line); match != nil {
			if inList {
				out.WriteString("</ul>\n")
				inList = false
			}
			level := len(match[1])
			text := match[2]
			if level == 1 {
				text = strings.TrimSpace(strings.TrimPrefix(text, "#"))
				out.WriteString("<h1>" + inlineMarkdown(text, slug) + "</h1>\n")
			} else {
				out.WriteString(fmt.Sprintf("<h%d id=\"%s\">%s</h%d>\n", level, slugifyHeading(text), inlineMarkdown(text, slug), level))
			}
			continue
		}
		if strings.HasPrefix(trimmed, "- ") || strings.HasPrefix(trimmed, "* ") {
			if !inList {
				out.WriteString("<ul>\n")
				inList = true
			}
			item := strings.TrimSpace(trimmed[2:])
			out.WriteString("<li>" + inlineMarkdown(item, slug) + "</li>\n")
			continue
		}
		if inList {
			out.WriteString("</ul>\n")
			inList = false
		}
		if trimmed == "" {
			continue
		}
		if strings.HasPrefix(trimmed, "> ") {
			out.WriteString("<blockquote>" + inlineMarkdown(strings.TrimSpace(trimmed[2:]), slug) + "</blockquote>\n")
			continue
		}
		if orderedPattern.MatchString(trimmed) {
			item := orderedPattern.ReplaceAllString(trimmed, "")
			out.WriteString("<p class=\"step\">" + inlineMarkdown(item, slug) + "</p>\n")
			continue
		}
		out.WriteString("<p>" + inlineMarkdown(trimmed, slug) + "</p>\n")
	}
	if inList {
		out.WriteString("</ul>\n")
	}
	return out.String()
}

func renderPage(slug, body string, pages []string) string {
	var nav strings.Builder
	for _, rel := range pages {
		target := strings.TrimSuffix(rel, ".md")
		label := strings.ReplaceAll(strings.TrimPrefix(target, "reference/"), "-", " ")
		nav.WriteString(fmt.Sprintf("<li><a href=\"%s/%s/\">%s</a></li>\n", basePath, strings.ToLower(target), escape(label)))
	}
	title := strings.TrimSuffix(filepath.Base(slug), ".md")
	return fmt.Sprintf(`<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>%s · msoutlook-mcp</title>
<style>
body{margin:0;font-family:system-ui,-apple-system,'Segoe UI',sans-serif;color:#1f2328;background:#fff;line-height:1.6}
.layout{display:grid;grid-template-columns:260px minmax(0,1fr);min-height:100vh}
nav{padding:24px;border-right:1px solid #d0d7de;background:#f6f8fa}
nav h1{font-size:18px;margin:0 0 16px}
nav ul{list-style:none;padding:0;margin:0;font-size:14px}
nav li{margin:6px 0}
nav a{color:#0969da;text-decoration:none}
main{padding:32px 48px;max-width:960px}
pre{background:#f6f8fa;padding:16px;overflow:auto;border-radius:6px}
code{font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:13px}
a{color:#0969da}
blockquote{border-left:4px solid #d0d7de;margin-left:0;padding-left:16px;color:#57606a}
</style>
</head>
<body>
<div class="layout">
<nav>
<h1>msoutlook-mcp</h1>
<ul>
%s</ul>
</nav>
<main>
%s</main>
</div>
</body>
</html>
`, escape(title), nav.String(), body)
}
