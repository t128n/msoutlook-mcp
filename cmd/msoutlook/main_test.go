package main

import (
	"math"
	"testing"
)

func TestParseArgs(t *testing.T) {
	_, has, params := parseArgs(nil)
	if has || len(params) != 0 {
		t.Fatalf("unexpected args has=%v params=%v", has, params)
	}
	cmd, has, params := parseArgs([]string{"setup", "--force"})
	if !has || cmd != "setup" || params["force"] != true {
		t.Fatalf("cmd=%s has=%v params=%v", cmd, has, params)
	}
	cmd, _, params = parseArgs([]string{"list_mail", "--limit", "5", "--unread_only", "false", "--cursor", "abc"})
	if cmd != "list_mail" || params["limit"] != float64(5) || params["unread_only"] != false || params["cursor"] != "abc" {
		t.Fatalf("cmd=%s params=%#v", cmd, params)
	}
	_, _, params = parseArgs([]string{"read_mail", "entry123"})
	if params["query"] != "entry123" || params["entry_id"] != "entry123" {
		t.Fatalf("params=%#v", params)
	}
	_, _, params = parseArgs([]string{"cmd", "--a", "--b", "true"})
	if params["a"] != true || params["b"] != true {
		t.Fatalf("params=%#v", params)
	}
	_, _, params = parseArgs([]string{"cmd", "--num", "1.5"})
	if params["num"] != 1.5 {
		t.Fatalf("params=%#v", params)
	}
}

func TestTruthyAndNumberHelpers(t *testing.T) {
	if truthy(nil) || truthy(false) || truthy("") || truthy(float64(0)) || truthy(math.NaN()) {
		t.Fatal("falsy values should be false")
	}
	if !truthy(true) || !truthy("x") || !truthy(float64(2)) {
		t.Fatal("truthy values should be true")
	}
	if value, ok := jsNumber("0x10"); !ok || value != 16 {
		t.Fatalf("hex parse=%v %v", value, ok)
	}
	if _, ok := jsNumber("not-a-number"); ok {
		t.Fatal("invalid number should fail")
	}
	if _, ok := jsNumber("NaN"); ok {
		t.Fatal("NaN should fail")
	}
}
