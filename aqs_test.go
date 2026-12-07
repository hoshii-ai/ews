package ews

import (
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

func TestAQSQueryString(t *testing.T) {
	day := func(d int) time.Time { return time.Date(2026, 1, d, 0, 0, 0, 0, time.UTC) }
	for name, tc := range map[string]struct {
		q    AQSQuery
		want string
	}{
		"empty": {AQSQuery{}, ""},
		"all fields": {
			AQSQuery{
				Text: " contract ", From: "ann", To: "bob", Subject: `quo"te`, AttachmentNames: "Verify-Rechnung scan_1.pdf",
				HasAttachment: true, ReceivedOnOrAfter: day(5), ReceivedBefore: day(9),
			},
			`contract from:"ann" to:"bob" subject:"quote" attachmentnames:Verify-Rechnung attachmentnames:scan_1.pdf hasattachment:true received:>=2026-01-05 received:<2026-01-09`,
		},
		"attachment syntax stripped": {
			AQSQuery{AttachmentNames: `"a(b):c" () :`},
			`attachmentnames:abc`,
		},
		"blank values skipped": {AQSQuery{From: "  ", AttachmentNames: "  "}, ""},
		"day only":             {AQSQuery{ReceivedBefore: time.Date(2026, 3, 4, 23, 59, 0, 0, time.UTC)}, "received:<2026-03-04"},
	} {
		t.Run(name, func(t *testing.T) {
			assert.Equal(t, tc.want, tc.q.String())
		})
	}
}
