package ews

import (
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"sort"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

var eventKey = NamedProperty{PropertySetId: "c11ff724-aa03-4555-9952-8fa248a11c3e", Name: "EventKey"}

// sameXML compares two XML documents by resolved names, attributes and text. It ignores
// prefixes, namespace declarations, attribute order, comments and indentation.
func sameXML(t *testing.T, want, got string) {
	t.Helper()
	assert.Equal(t, canonicalXML(t, want), canonicalXML(t, got))
}

func canonicalXML(t *testing.T, doc string) string {
	t.Helper()
	d := xml.NewDecoder(strings.NewReader(doc))
	var b strings.Builder
	depth := 0
	for {
		tok, err := d.Token()
		if err == io.EOF {
			return b.String()
		}
		require.NoError(t, err)
		indent := strings.Repeat("  ", depth)
		switch tok := tok.(type) {
		case xml.StartElement:
			var attrs []string
			for _, a := range tok.Attr {
				if a.Name.Space == "xmlns" || (a.Name.Space == "" && a.Name.Local == "xmlns") {
					continue
				}
				attrs = append(attrs, fmt.Sprintf("%s=%q", a.Name.Local, a.Value))
			}
			sort.Strings(attrs)
			fmt.Fprintf(&b, "%s{%s}%s %s\n", indent, tok.Name.Space, tok.Name.Local, strings.Join(attrs, " "))
			depth++
		case xml.EndElement:
			depth--
		case xml.CharData:
			if s := strings.TrimSpace(string(tok)); s != "" {
				fmt.Fprintf(&b, "%s%q\n", indent, s)
			}
		}
	}
}

func TestFindCalendarView(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "calendar_view_response.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	ids, err := FindCalendarView(context.Background(), c,
		time.Date(2013, 8, 21, 17, 30, 24, 127e6, time.UTC),
		time.Date(2013, 9, 20, 10, 30, 24, 0, time.FixedZone("PDT", -7*3600)),
		WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	sameXML(t, fixture(t, "calendar_view_request.xml"), bodyOf(t, (*bodies)[0], "FindItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	assert.Equal(t, []ItemId{
		{Id: "AAMkSingle=", ChangeKey: "DwAAA1"},
		{Id: "AAMkOccurrence=", ChangeKey: "DwAAA2"},
		{Id: "AAMkAllDay=", ChangeKey: "DwAAA3"},
	}, ids)
}

func TestFindCalendarViewServerBusy(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "find_error_server_busy.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	start := time.Date(2024, 5, 1, 0, 0, 0, 0, time.UTC)
	_, err := FindCalendarView(context.Background(), c, start, start.Add(time.Hour))
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.True(t, re.IsServerBusy())
	assert.Equal(t, 45000, re.BackOffMilliseconds)
}

func TestFindCalendarEventsByProperty(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "calendar_find_by_property_response.xml")}, reply{200, fixture(t, "find_empty.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)

	ids, err := FindCalendarEventsByProperty(context.Background(), c, eventKey, "appointment-42")
	require.NoError(t, err)
	sameXML(t, fixture(t, "calendar_find_by_property_request.xml"), bodyOf(t, (*bodies)[0], "FindItem"))
	assert.Equal(t, []ItemId{{Id: "AAMkA", ChangeKey: "DwAAA"}}, ids)

	// no match is not an error
	ids, err = FindCalendarEventsByProperty(context.Background(), c, eventKey, "appointment-43")
	require.NoError(t, err)
	assert.Empty(t, ids)
}

func TestGetCalendarEvents(t *testing.T) {
	srv, reqs, bodies := newServer(t,
		reply{200, fixture(t, "calendar_get_events_response.xml")},
		reply{200, fixture(t, "calendar_series_response.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := GetCalendarEvents(context.Background(), c, []ItemId{
		{Id: "AAMkMaster=", ChangeKey: "DwAAA3"},
		{Id: "AAMkOccurrence=", ChangeKey: "DwAAA5"},
		{Id: "AAMkException=", ChangeKey: "DwAAA6"},
		{Id: "AAMkGone="},
	}, eventKey, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	require.Len(t, *bodies, 2)
	sameXML(t, fixture(t, "calendar_get_events_request.xml"), bodyOf(t, (*bodies)[0], "GetItem"))
	// The occurrence and the exception share a series, so its master is asked for once.
	sameXML(t, fixture(t, "calendar_series_request.xml"), bodyOf(t, (*bodies)[1], "GetItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[1].Header.Get("X-AnchorMailbox"))
	require.Len(t, res, 4)

	require.NoError(t, res[0].Err)
	pacific := EventTimeZone{Id: "Pacific Standard Time", Name: "(UTC-08:00) Pacific Time (US & Canada)"}
	assert.Equal(t, CalendarEvent{
		ItemId:           ItemId{Id: "AAMkMaster=", ChangeKey: "DwAAA3"},
		CalendarItemType: CalendarItemTypeRecurringMaster,
		UID:              "040000008200E00074C5B7101A82E00800000000D4E5F6A7",
		Subject:          "Daily status meeting",
		Body:             EventBody{Type: BodyTypeHTML, Content: "<html><body>Status round</body></html>"},
		Start:            time.Date(2013, 8, 19, 20, 0, 0, 0, time.UTC),
		End:              time.Date(2013, 8, 19, 21, 0, 0, 0, time.UTC),
		StartTimeZone:    pacific,
		EndTimeZone:      pacific,
		Location:         "Conference Room 12",
		Sensitivity:      SensitivityNormal,
		Organizer:        EventMailbox{Name: "Sadie Daniels", Email: "sadie@contoso.com", RoutingType: "SMTP"},
		RequiredAttendees: []EventAttendee{
			{Mailbox: EventMailbox{Name: "Mack Chaves", Email: "mack@contoso.com", RoutingType: "SMTP"}, ResponseType: ResponseTypeAccept},
			{Mailbox: EventMailbox{Name: "Alisa", Email: "alisa@contoso.com", RoutingType: "SMTP"}, ResponseType: ResponseTypeNoResponseReceived},
		},
		OptionalAttendees: []EventAttendee{
			{Mailbox: EventMailbox{Name: "Magdalena Kemp", Email: "magdalena@contoso.com", RoutingType: "SMTP"}, ResponseType: ResponseTypeTentative},
		},
		IsOrganizer:                  true,
		MyResponseType:               ResponseTypeOrganizer,
		IsResponseRequested:          true,
		WebClientReadFormQueryString: "https://mail.contoso.com/owa/?ItemID=AAMkMaster%3D&exvsurl=1&viewmodel=ICalendarItemDetailsViewModelFactory",
		PropertyValue:                "appointment-42",
	}, res[0].Event)

	require.NoError(t, res[1].Err)
	berlin := EventTimeZone{Id: "W. Europe Standard Time", Name: "(UTC+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna"}
	series := &ItemId{Id: "AAMkSeries=", ChangeKey: "DwAAA9"}
	assert.Equal(t, CalendarEvent{
		ItemId:                       ItemId{Id: "AAMkOccurrence=", ChangeKey: "DwAAA5"},
		SeriesMasterId:               series,
		CalendarItemType:             CalendarItemTypeOccurrence,
		UID:                          "040000008200E00074C5B7101A82E0080000000010A1B2C3",
		Subject:                      "Project sync",
		Body:                         EventBody{Type: BodyTypeText, Content: "Agenda in the shared notes."},
		Start:                        time.Date(2013, 8, 21, 16, 0, 0, 0, time.UTC),
		End:                          time.Date(2013, 8, 21, 16, 30, 0, 0, time.UTC),
		StartTimeZone:                berlin,
		EndTimeZone:                  berlin,
		Sensitivity:                  SensitivityPrivate,
		Organizer:                    EventMailbox{Name: "Mack Chaves", Email: "mack@contoso.com", RoutingType: "SMTP"},
		MyResponseType:               ResponseTypeTentative,
		IsResponseRequested:          true,
		JoinOnlineMeetingUrl:         "https://meet.contoso.com/mack/K7XWL6QF",
		WebClientReadFormQueryString: "https://mail.contoso.com/owa/?ItemID=AAMkOccurrence%3D&exvsurl=1&viewmodel=ICalendarItemDetailsViewModelFactory",
	}, res[1].Event)

	require.NoError(t, res[2].Err)
	assert.Equal(t, CalendarItemTypeException, res[2].Event.CalendarItemType)
	assert.Equal(t, series, res[2].Event.SeriesMasterId)

	var re *ResponseError
	require.True(t, errors.As(res[3].Err, &re), res[3].Err)
	assert.Equal(t, "ErrorItemNotFound", re.Code)
	assert.Equal(t, CalendarEvent{}, res[3].Event)
}

// getItemReply wraps GetItemResponseMessages in a GetItem response.
func getItemReply(messages string) reply {
	return reply{200, `<?xml version="1.0" encoding="utf-8"?>
<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>
<m:GetItemResponse xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"><m:ResponseMessages>` +
		messages + `</m:ResponseMessages></m:GetItemResponse></s:Body></s:Envelope>`}
}

func TestGetCalendarEventsWithoutOccurrencesSendsOneRequest(t *testing.T) {
	srv, _, bodies := newServer(t, getItemReply(`<m:GetItemResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode><m:Items>
<t:CalendarItem><t:ItemId Id="AAMkSingle=" /><t:CalendarItemType>Single</t:CalendarItemType></t:CalendarItem>
</m:Items></m:GetItemResponseMessage>`))
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkSingle="}}, NamedProperty{})
	require.NoError(t, err)
	require.Len(t, *bodies, 1)
	assert.NotContains(t, (*bodies)[0], "ExtendedFieldURI", "a zero property is not asked for")
	assert.Equal(t, CalendarEvent{ItemId: ItemId{Id: "AAMkSingle="}, CalendarItemType: CalendarItemTypeSingle}, res[0].Event)
}

func TestGetCalendarEventsKeepsAnOccurrenceWhoseMasterIsGone(t *testing.T) {
	srv, _, _ := newServer(t,
		reply{200, fixture(t, "calendar_get_events_response.xml")},
		getItemReply(`<m:GetItemResponseMessage ResponseClass="Error"><m:MessageText>The specified object was not found in the store.</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode></m:GetItemResponseMessage>`),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkMaster="}, {Id: "AAMkOccurrence="}, {Id: "AAMkException="}, {Id: "AAMkGone="}}, eventKey)
	require.NoError(t, err)
	require.NoError(t, res[1].Err)
	assert.Nil(t, res[1].Event.SeriesMasterId)
	assert.Equal(t, "Project sync", res[1].Event.Subject)
}

func TestGetCalendarEventsRefusesAnItemThatIsNoCalendarItem(t *testing.T) {
	srv, _, _ := newServer(t, getItemReply(`<m:GetItemResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode><m:Items><t:Message><t:ItemId Id="AAMkMail=" /></t:Message></m:Items></m:GetItemResponseMessage>`))
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkMail="}}, NamedProperty{})
	require.NoError(t, err)
	require.Len(t, res, 1)
	assert.Error(t, res[0].Err)
	assert.Equal(t, CalendarEvent{}, res[0].Event)
}

func TestGetCalendarEventsRequestLevelError(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "get_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "a"}, {Id: "b"}}, NamedProperty{})
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorAccessDenied", re.Code)
}

func TestGetMeetingRequest(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "calendar_meeting_request_response.xml")}, reply{200, fixture(t, "get_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	mr, err := GetMeetingRequest(context.Background(), c, ItemId{Id: "AAMkRequest=", ChangeKey: "CwAAA1"})
	require.NoError(t, err)
	sameXML(t, fixture(t, "calendar_meeting_request_request.xml"), bodyOf(t, (*bodies)[0], "GetItem"))
	assert.Equal(t, &MeetingRequest{
		ItemId:                   ItemId{Id: "AAMkRequest=", ChangeKey: "CwAAA1"},
		Kind:                     "MeetingRequest",
		AssociatedCalendarItemId: &ItemId{Id: "AAMkTentative=", ChangeKey: "DwAAA4"},
		IsOutOfDate:              true,
	}, mr)

	_, err = GetMeetingRequest(context.Background(), c, ItemId{Id: "AAMkRequest="})
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorAccessDenied", re.Code)
}

func TestCreateCalendarEvent(t *testing.T) {
	srv, reqs, bodies := newServer(t,
		reply{200, fixture(t, "calendar_create_response.xml")},
		reply{200, fixture(t, "calendar_create_response.xml")},
		reply{200, fixture(t, "calendar_create_error.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()
	pdt := time.FixedZone("PDT", -7*3600)
	meeting := NewCalendarEvent{
		Subject:           "Team building exercise",
		Body:              &EventBody{Type: BodyTypeHTML, Content: "Let's learn to really work as a team and then have lunch!"},
		Start:             time.Date(2013, 9, 21, 9, 0, 0, 0, pdt),
		End:               time.Date(2013, 9, 21, 13, 0, 0, 0, pdt),
		TimeZone:          "Pacific Standard Time",
		Location:          "Conference Room 12",
		RequiredAttendees: []EventMailbox{{Email: "Mack.Chaves@contoso.com"}, {Email: "Sadie.Daniels@contoso.com"}},
		OptionalAttendees: []EventMailbox{{Email: "Magdalena.Kemp@contoso.com"}},
		Property:          eventKey,
		PropertyValue:     "appointment-42",
	}
	id, err := CreateCalendarEvent(ctx, c, meeting, MeetingSendToAllAndSaveCopy, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	assert.Equal(t, &ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}, id)
	sameXML(t, fixture(t, "calendar_create_request.xml"), bodyOf(t, (*bodies)[0], "CreateItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))

	vacation := NewCalendarEvent{
		Subject:       "Vacation",
		Start:         time.Date(2014, 6, 9, 0, 0, 0, 0, time.UTC),
		End:           time.Date(2014, 6, 10, 0, 0, 0, 0, time.UTC),
		TimeZone:      "UTC",
		IsAllDayEvent: true,
		Recurrence: &Recurrence{
			Weekly:  &WeeklyRecurrence{Interval: 2, DaysOfWeek: DaysOfWeek{"Monday", "Thursday"}},
			EndDate: &EndDateRecurrence{StartDate: Date{2014, time.June, 9}, EndDate: Date{2014, time.September, 1}},
		},
	}
	_, err = CreateCalendarEvent(ctx, c, vacation, MeetingSendToNone)
	require.NoError(t, err)
	got := bodyOf(t, (*bodies)[1], "CreateItem")
	assert.Contains(t, got, `SendMeetingInvitations="SendToNone"`)
	assert.Contains(t, got, `<IsAllDayEvent xmlns="http://schemas.microsoft.com/exchange/services/2006/types">true</IsAllDayEvent>`)
	assert.NotContains(t, got, "Attendees")
	assert.NotContains(t, got, "ExtendedProperty")

	_, err = CreateCalendarEvent(ctx, c, vacation, MeetingSendToNone)
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorAccessDenied", re.Code)
}

// The recurrences follow "Recurrence patterns and EWS" and the schema pages of
// each pattern and range (Microsoft Learn).
func TestCreateCalendarEventRecurrence(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "calendar_create_response.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	start := Date{2024, time.May, 1}
	for name, tc := range map[string]struct {
		recurrence Recurrence
		want       string
	}{
		"daily, no end": {
			Recurrence{Daily: &DailyRecurrence{Interval: 1}, NoEnd: &NoEndRecurrence{StartDate: start}},
			`<t:DailyRecurrence><t:Interval>1</t:Interval></t:DailyRecurrence>
			<t:NoEndRecurrence><t:StartDate>2024-05-01</t:StartDate></t:NoEndRecurrence>`,
		},
		"weekly, end date": {
			Recurrence{Weekly: &WeeklyRecurrence{Interval: 2, DaysOfWeek: DaysOfWeek{"Monday", "Thursday"}}, EndDate: &EndDateRecurrence{StartDate: start, EndDate: Date{2024, time.September, 1}}},
			`<t:WeeklyRecurrence><t:Interval>2</t:Interval><t:DaysOfWeek>Monday Thursday</t:DaysOfWeek></t:WeeklyRecurrence>
			<t:EndDateRecurrence><t:StartDate>2024-05-01</t:StartDate><t:EndDate>2024-09-01</t:EndDate></t:EndDateRecurrence>`,
		},
		"absolute monthly, numbered": {
			Recurrence{AbsoluteMonthly: &AbsoluteMonthlyRecurrence{Interval: 1, DayOfMonth: 15}, Numbered: &NumberedRecurrence{StartDate: start, NumberOfOccurrences: 10}},
			`<t:AbsoluteMonthlyRecurrence><t:Interval>1</t:Interval><t:DayOfMonth>15</t:DayOfMonth></t:AbsoluteMonthlyRecurrence>
			<t:NumberedRecurrence><t:StartDate>2024-05-01</t:StartDate><t:NumberOfOccurrences>10</t:NumberOfOccurrences></t:NumberedRecurrence>`,
		},
		"relative monthly": {
			Recurrence{RelativeMonthly: &RelativeMonthlyRecurrence{Interval: 1, DaysOfWeek: DaysOfWeek{"Tuesday"}, DayOfWeekIndex: "Second"}, NoEnd: &NoEndRecurrence{StartDate: start}},
			`<t:RelativeMonthlyRecurrence><t:Interval>1</t:Interval><t:DaysOfWeek>Tuesday</t:DaysOfWeek><t:DayOfWeekIndex>Second</t:DayOfWeekIndex></t:RelativeMonthlyRecurrence>
			<t:NoEndRecurrence><t:StartDate>2024-05-01</t:StartDate></t:NoEndRecurrence>`,
		},
		"absolute yearly": {
			Recurrence{AbsoluteYearly: &AbsoluteYearlyRecurrence{DayOfMonth: 1, Month: "May"}, NoEnd: &NoEndRecurrence{StartDate: start}},
			`<t:AbsoluteYearlyRecurrence><t:DayOfMonth>1</t:DayOfMonth><t:Month>May</t:Month></t:AbsoluteYearlyRecurrence>
			<t:NoEndRecurrence><t:StartDate>2024-05-01</t:StartDate></t:NoEndRecurrence>`,
		},
	} {
		recurrence := tc.recurrence
		ev := NewCalendarEvent{
			Start:      time.Date(2024, 5, 1, 9, 0, 0, 0, time.UTC),
			End:        time.Date(2024, 5, 1, 10, 0, 0, 0, time.UTC),
			TimeZone:   "W. Europe Standard Time",
			Recurrence: &recurrence,
		}
		_, err := CreateCalendarEvent(context.Background(), c, ev, MeetingSendToNone)
		require.NoError(t, err, name)
		got := (*bodies)[len(*bodies)-1]
		sameXML(t, `<t:Recurrence xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">`+tc.want+`</t:Recurrence>`, bodyOf(t, got, "Recurrence"))
		assert.Contains(t, got, `<StartTimeZone xmlns="http://schemas.microsoft.com/exchange/services/2006/types" Id="W. Europe Standard Time"></StartTimeZone>`, name)
	}
}

func TestUpdateCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t,
		reply{200, fixture(t, "calendar_update_response.xml")},
		reply{200, fixture(t, "calendar_update_response.xml")},
		reply{200, fixture(t, "calendar_update_response.xml")},
		reply{200, fixture(t, "update_item_error.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()
	subject := "Team building exercise has moved!"
	start := time.Date(2013, 9, 22, 16, 0, 0, 0, time.UTC)
	end := start.Add(4 * time.Hour)
	allDay := false
	location := "4567 Contoso Way, Redmond, OH 33333, USA"
	required := []EventMailbox{
		{Name: "Mack.Chaves@contoso.com", Email: "Mack.Chaves@contoso.com", RoutingType: "SMTP"},
		{Name: "Sadie.Daniels@contoso.com", Email: "Sadie.Daniels@contoso.com", RoutingType: "SMTP"},
		{Email: "alisa@contoso.com"},
	}
	var optional []EventMailbox
	id, err := UpdateCalendarEvent(ctx, c, ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}, CalendarEventUpdate{
		Subject:           &subject,
		Body:              &EventBody{Type: BodyTypeText, Content: "Bring walking shoes."},
		Start:             &start,
		End:               &end,
		IsAllDayEvent:     &allDay,
		Location:          &location,
		RequiredAttendees: &required,
		OptionalAttendees: &optional,
	}, MeetingSendToAllAndSaveCopy)
	require.NoError(t, err)
	assert.Equal(t, &ItemId{Id: "AAMkA", ChangeKey: "DwAAB"}, id)
	sameXML(t, fixture(t, "calendar_update_request.xml"), bodyOf(t, (*bodies)[0], "UpdateItem"))

	// Without a change key the item id goes alone; an empty location is deleted.
	empty := ""
	_, err = UpdateCalendarEvent(ctx, c, ItemId{Id: "AAMkA"}, CalendarEventUpdate{Location: &empty}, MeetingSendToNone)
	require.NoError(t, err)
	got := bodyOf(t, (*bodies)[1], "UpdateItem")
	assert.Contains(t, got, `ConflictResolution="AlwaysOverwrite"`)
	assert.Contains(t, got, `SendMeetingInvitationsOrCancellations="SendToNone"`)
	assert.Contains(t, got, `<ItemId xmlns="http://schemas.microsoft.com/exchange/services/2006/types" Id="AAMkA"></ItemId>`)
	assert.NotContains(t, got, "ChangeKey")
	sameXML(t, `<t:Updates xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <t:DeleteItemField><t:FieldURI FieldURI="calendar:Location" /></t:DeleteItemField>
</t:Updates>`, bodyOf(t, got, "Updates"))

	// A time zone is set on the start and the end, the property by its extended field.
	_, err = UpdateCalendarEvent(ctx, c, ItemId{Id: "AAMkA", ChangeKey: "DwAAB"}, CalendarEventUpdate{
		TimeZone:      "W. Europe Standard Time",
		Property:      eventKey,
		PropertyValue: "appointment-43",
	}, MeetingSendToNone)
	require.NoError(t, err)
	sameXML(t, `<t:Updates xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <t:SetItemField>
    <t:FieldURI FieldURI="calendar:StartTimeZone" />
    <t:CalendarItem><t:StartTimeZone Id="W. Europe Standard Time" /></t:CalendarItem>
  </t:SetItemField>
  <t:SetItemField>
    <t:FieldURI FieldURI="calendar:EndTimeZone" />
    <t:CalendarItem><t:EndTimeZone Id="W. Europe Standard Time" /></t:CalendarItem>
  </t:SetItemField>
  <t:SetItemField>
    <t:ExtendedFieldURI PropertySetId="c11ff724-aa03-4555-9952-8fa248a11c3e" PropertyName="EventKey" PropertyType="String" />
    <t:CalendarItem>
      <t:ExtendedProperty>
        <t:ExtendedFieldURI PropertySetId="c11ff724-aa03-4555-9952-8fa248a11c3e" PropertyName="EventKey" PropertyType="String" />
        <t:Value>appointment-43</t:Value>
      </t:ExtendedProperty>
    </t:CalendarItem>
  </t:SetItemField>
</t:Updates>`, bodyOf(t, (*bodies)[2], "Updates"))

	_, err = UpdateCalendarEvent(ctx, c, ItemId{Id: "AAMkA", ChangeKey: "DwAAB"}, CalendarEventUpdate{Subject: &subject}, MeetingSendToNone)
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorAccessDenied", re.Code)
}

func TestDeleteCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "calendar_delete_response.xml")}, reply{200, fixture(t, "calendar_delete_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()
	require.NoError(t, DeleteCalendarEvent(ctx, c, ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}, DeleteTypeMoveToDeletedItems, MeetingSendToAllAndSaveCopy))
	sameXML(t, fixture(t, "calendar_delete_request.xml"), bodyOf(t, (*bodies)[0], "DeleteItem"))

	err := DeleteCalendarEvent(ctx, c, ItemId{Id: "AAMkA"}, DeleteTypeHardDelete, MeetingSendToNone)
	assert.Contains(t, (*bodies)[1], `SendMeetingCancellations="SendToNone"`)
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorItemNotFound", re.Code)
}

func TestRespondToCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t,
		reply{200, fixture(t, "calendar_respond_response.xml")},
		reply{200, fixture(t, "calendar_respond_response.xml")},
		reply{200, fixture(t, "calendar_respond_error.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()
	require.NoError(t, RespondToCalendarEvent(ctx, c, ItemId{Id: "AAAlAFVzZ", ChangeKey: "CwAAABYAA"}, EventResponseAccept, "", MessageDispositionSendAndSaveCopy))
	sameXML(t, fixture(t, "calendar_respond_request.xml"), bodyOf(t, (*bodies)[0], "CreateItem"))

	require.NoError(t, RespondToCalendarEvent(ctx, c, ItemId{Id: "AAAlAFVzZ"}, EventResponseDecline, "Out that week.", MessageDispositionSaveOnly))
	got := bodyOf(t, (*bodies)[1], "CreateItem")
	assert.Contains(t, got, `MessageDisposition="SaveOnly"`)
	sameXML(t, `<t:DeclineItem xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <t:Body BodyType="Text">Out that week.</t:Body>
  <t:ReferenceItemId Id="AAAlAFVzZ" />
</t:DeclineItem>`, bodyOf(t, got, "DeclineItem"))

	err := RespondToCalendarEvent(ctx, c, ItemId{Id: "AAAlAFVzZ"}, EventResponseTentative, "", MessageDispositionSendAndSaveCopy)
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, "ErrorItemNotFound", re.Code)
	assert.Equal(t, "The specified object was not found in the store.", re.MessageText)
}

func TestCalendarOpsRejectBadInputBeforeSending(t *testing.T) {
	srv, reqs, _ := newServer(t, reply{200, fixture(t, "find_empty.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()
	start := time.Date(2024, 5, 1, 9, 0, 0, 0, time.UTC)
	end := start.Add(time.Hour)
	ok := NewCalendarEvent{Subject: "x", Start: start, End: end}
	id := ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}
	subject := "x"
	allDay := true
	var zero time.Time
	series := func(r Recurrence) NewCalendarEvent {
		return NewCalendarEvent{Start: start, End: end, TimeZone: "UTC", Recurrence: &r}
	}
	from := NoEndRecurrence{StartDate: Date{2024, time.May, 1}}
	everyWeek := WeeklyRecurrence{Interval: 1, DaysOfWeek: DaysOfWeek{"Wednesday"}}
	require.NoError(t, series(Recurrence{Weekly: &everyWeek, NoEnd: &from}).Recurrence.validate(), "the base recurrence is valid")
	withProperty := func(p NamedProperty, value string) NewCalendarEvent {
		ev := ok
		ev.Property, ev.PropertyValue = p, value
		return ev
	}

	errs := map[string]error{}
	_, errs["view end before start"] = FindCalendarView(ctx, c, start, start)
	_, errs["find property without name"] = FindCalendarEventsByProperty(ctx, c, NamedProperty{PropertySetId: "g"}, "v")
	_, errs["find without value"] = FindCalendarEventsByProperty(ctx, c, eventKey, "")
	_, errs["get no ids"] = GetCalendarEvents(ctx, c, nil, NamedProperty{})
	_, errs["get empty id"] = GetCalendarEvents(ctx, c, []ItemId{id, {}}, NamedProperty{})
	_, errs["get property without name"] = GetCalendarEvents(ctx, c, []ItemId{id}, NamedProperty{PropertySetId: "g"})
	_, errs["meeting request empty id"] = GetMeetingRequest(ctx, c, ItemId{})
	_, errs["create without end"] = CreateCalendarEvent(ctx, c, NewCalendarEvent{Start: start}, MeetingSendToNone)
	_, errs["create end before start"] = CreateCalendarEvent(ctx, c, NewCalendarEvent{Start: end, End: start}, MeetingSendToNone)
	_, errs["create untyped body"] = CreateCalendarEvent(ctx, c, NewCalendarEvent{Start: start, End: end, Body: &EventBody{Content: "x"}}, MeetingSendToNone)
	_, errs["create property without value"] = CreateCalendarEvent(ctx, c, withProperty(eventKey, ""), MeetingSendToNone)
	_, errs["create value without property"] = CreateCalendarEvent(ctx, c, withProperty(NamedProperty{}, "v"), MeetingSendToNone)
	_, errs["create all-day without zone"] = CreateCalendarEvent(ctx, c, NewCalendarEvent{Start: start, End: end, IsAllDayEvent: true}, MeetingSendToNone)
	noZone := series(Recurrence{Weekly: &everyWeek, NoEnd: &from})
	noZone.TimeZone = ""
	_, errs["create series without zone"] = CreateCalendarEvent(ctx, c, noZone, MeetingSendToNone)
	_, errs["create series without pattern"] = CreateCalendarEvent(ctx, c, series(Recurrence{NoEnd: &from}), MeetingSendToNone)
	_, errs["create series with two patterns"] = CreateCalendarEvent(ctx, c, series(Recurrence{Weekly: &everyWeek, Daily: &DailyRecurrence{Interval: 1}, NoEnd: &from}), MeetingSendToNone)
	_, errs["create series with interval zero"] = CreateCalendarEvent(ctx, c, series(Recurrence{Daily: &DailyRecurrence{}, NoEnd: &from}), MeetingSendToNone)
	_, errs["create weekly series without days"] = CreateCalendarEvent(ctx, c, series(Recurrence{Weekly: &WeeklyRecurrence{Interval: 1}, NoEnd: &from}), MeetingSendToNone)
	_, errs["create series without range"] = CreateCalendarEvent(ctx, c, series(Recurrence{Weekly: &everyWeek}), MeetingSendToNone)
	_, errs["create series with two ranges"] = CreateCalendarEvent(ctx, c, series(Recurrence{Weekly: &everyWeek, NoEnd: &from, Numbered: &NumberedRecurrence{StartDate: from.StartDate, NumberOfOccurrences: 3}}), MeetingSendToNone)
	_, errs["create series without start date"] = CreateCalendarEvent(ctx, c, series(Recurrence{Weekly: &everyWeek, NoEnd: &NoEndRecurrence{}}), MeetingSendToNone)
	_, errs["update empty id"] = UpdateCalendarEvent(ctx, c, ItemId{}, CalendarEventUpdate{Subject: &subject}, MeetingSendToNone)
	_, errs["update all-day without zone"] = UpdateCalendarEvent(ctx, c, id, CalendarEventUpdate{IsAllDayEvent: &allDay}, MeetingSendToNone)
	_, errs["update no change"] = UpdateCalendarEvent(ctx, c, id, CalendarEventUpdate{}, MeetingSendToNone)
	_, errs["update zero start"] = UpdateCalendarEvent(ctx, c, id, CalendarEventUpdate{Start: &zero}, MeetingSendToNone)
	_, errs["update unknown send mode"] = UpdateCalendarEvent(ctx, c, id, CalendarEventUpdate{Subject: &subject}, "SendToSome")
	_, errs["update property without value"] = UpdateCalendarEvent(ctx, c, id, CalendarEventUpdate{Property: eventKey}, MeetingSendToNone)
	errs["delete empty id"] = DeleteCalendarEvent(ctx, c, ItemId{}, DeleteTypeSoftDelete, MeetingSendToNone)
	errs["delete without type"] = DeleteCalendarEvent(ctx, c, id, "", MeetingSendToNone)
	errs["respond unknown response"] = RespondToCalendarEvent(ctx, c, id, "Maybe", "", MessageDispositionSaveOnly)
	errs["respond empty id"] = RespondToCalendarEvent(ctx, c, ItemId{}, EventResponseAccept, "", MessageDispositionSaveOnly)
	errs["respond without disposition"] = RespondToCalendarEvent(ctx, c, id, EventResponseAccept, "", "")
	for name, err := range errs {
		assert.Error(t, err, name)
	}
	assert.Empty(t, *reqs, "no invalid request reaches the server")
}

func TestDateUnmarshalText(t *testing.T) {
	for in, want := range map[string]Date{
		"2024-05-01":       {2024, time.May, 1},
		"2024-05-01Z":      {2024, time.May, 1},
		"2024-05-01-07:00": {2024, time.May, 1},
		"2024-12-31+14:00": {2024, time.December, 31},
	} {
		var d Date
		require.NoError(t, d.UnmarshalText([]byte(in)), in)
		assert.Equal(t, want, d, in)
	}
	for _, in := range []string{"", "2024-5-1", "2024-05-01X", "2024-05-01-7"} {
		var d Date
		assert.Error(t, d.UnmarshalText([]byte(in)), in)
	}
}
