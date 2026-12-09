package ews

import (
	"encoding/xml"
	"github.com/stretchr/testify/assert"
	"log"
	"testing"
	"time"
)

func Test_marshal_CalendarItem(t *testing.T) {

	attendee := make([]Attendee, 0)
	attendee = append(attendee,
		Attendee{Mailbox: Mailbox{EmailAddress: "User1@example.com"}},
		Attendee{Mailbox: Mailbox{EmailAddress: "User2@example.com"}},
	)
	start, _ := time.Parse(time.RFC3339, "2006-11-02T14:00:00Z")
	end, _ := time.Parse(time.RFC3339, "2006-11-02T15:00:00Z")

	citem := &CalendarItem{
		Subject: "Planning Meeting",
		Body: &Body{
			BodyType: "Text",
			Body:     []byte("Plan the agenda for next week's meeting."),
		},
		ReminderIsSet:              true,
		ReminderMinutesBeforeStart: 60,
		Start:                      &start,
		End:                        &end,
		LegacyFreeBusyStatus:       "Busy",
		Location:                   "Conference Room 721",
		RequiredAttendees:          attendee,
	}

	xmlBytes, err := xml.MarshalIndent(citem, "", "  ")
	if err != nil {
		log.Fatal(err)
	}

	assert.Equal(t, `<CalendarItem>
  <Subject xmlns="http://schemas.microsoft.com/exchange/services/2006/types">Planning Meeting</Subject>
  <Body xmlns="http://schemas.microsoft.com/exchange/services/2006/types" BodyType="Text">Plan the agenda for next week&#39;s meeting.</Body>
  <ReminderIsSet xmlns="http://schemas.microsoft.com/exchange/services/2006/types">true</ReminderIsSet>
  <ReminderMinutesBeforeStart xmlns="http://schemas.microsoft.com/exchange/services/2006/types">60</ReminderMinutesBeforeStart>
  <Start xmlns="http://schemas.microsoft.com/exchange/services/2006/types">2006-11-02T14:00:00Z</Start>
  <End xmlns="http://schemas.microsoft.com/exchange/services/2006/types">2006-11-02T15:00:00Z</End>
  <LegacyFreeBusyStatus xmlns="http://schemas.microsoft.com/exchange/services/2006/types">Busy</LegacyFreeBusyStatus>
  <Location xmlns="http://schemas.microsoft.com/exchange/services/2006/types">Conference Room 721</Location>
  <RequiredAttendees xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
    <Attendee xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
      <Mailbox xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
        <EmailAddress xmlns="http://schemas.microsoft.com/exchange/services/2006/types">User1@example.com</EmailAddress>
      </Mailbox>
    </Attendee>
    <Attendee xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
      <Mailbox xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
        <EmailAddress xmlns="http://schemas.microsoft.com/exchange/services/2006/types">User2@example.com</EmailAddress>
      </Mailbox>
    </Attendee>
  </RequiredAttendees>
</CalendarItem>`, string(xmlBytes))
}
