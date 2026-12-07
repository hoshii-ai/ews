package ews

import (
	"strings"
	"time"
)

const aqsDayLayout = "2006-01-02"

// aqsAttachmentNameReplacer drops the characters AQS reads as syntax.
var aqsAttachmentNameReplacer = strings.NewReplacer(`"`, "", "(", "", ")", "", ":", "")

// AQSQuery describes a message search in Advanced Query Syntax. Zero fields are left out.
type AQSQuery struct {
	// Text is free text, written as typed.
	Text string
	// From, To and Subject are each written as one quoted term.
	From, To, Subject string
	// AttachmentNames matches attachment file names. Exchange indexes a file name as words split at spaces and
	// underscores, not at hyphens, and ignores quoted values, so each word is its own unquoted term.
	AttachmentNames string
	HasAttachment   bool
	// ReceivedOnOrAfter and ReceivedBefore bound the received time by calendar day; only the date part is used.
	ReceivedOnOrAfter, ReceivedBefore time.Time
}

// String writes q as a QueryString for FindItemsOptions.
func (q AQSQuery) String() string {
	terms := make([]string, 0, 8)
	if text := strings.TrimSpace(q.Text); text != "" {
		terms = append(terms, text)
	}
	for _, field := range []struct{ keyword, value string }{
		{"from", q.From},
		{"to", q.To},
		{"subject", q.Subject},
	} {
		if value := strings.TrimSpace(field.value); value != "" {
			terms = append(terms, field.keyword+`:"`+strings.ReplaceAll(value, `"`, "")+`"`)
		}
	}
	for _, word := range strings.Fields(q.AttachmentNames) {
		if word = aqsAttachmentNameReplacer.Replace(word); word != "" {
			terms = append(terms, "attachmentnames:"+word)
		}
	}
	if q.HasAttachment {
		terms = append(terms, "hasattachment:true")
	}
	if !q.ReceivedOnOrAfter.IsZero() {
		terms = append(terms, "received:>="+q.ReceivedOnOrAfter.Format(aqsDayLayout))
	}
	if !q.ReceivedBefore.IsZero() {
		terms = append(terms, "received:<"+q.ReceivedBefore.Format(aqsDayLayout))
	}
	return strings.Join(terms, " ")
}
