package ews

import (
	"context"
	"errors"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

var eventKey = ExtendedFieldURI{PropertySetId: "c11ff724-aa03-4555-9952-8fa248a11c3e", PropertyName: "EventKey", PropertyType: PropertyTypeString}

// soapReply answers the operation op, e.g. GetItem, with one response message.
func soapReply(op, class, code, children string) reply {
	return reply{200, `<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>` +
		`<m:` + op + `Response xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">` +
		`<m:ResponseMessages><m:` + op + `ResponseMessage ResponseClass="` + class + `"><m:ResponseCode>` + code + `</m:ResponseCode>` + children +
		`</m:` + op + `ResponseMessage></m:ResponseMessages></m:` + op + `Response></s:Body></s:Envelope>`}
}

func requireResponseError(t *testing.T, err error, code string) {
	t.Helper()
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.Equal(t, code, re.Code)
}

func TestFindCalendarView(t *testing.T) {
	srv, reqs, bodies := newServer(t,
		soapReply("FindItem", "Success", "NoError", `<m:RootFolder><t:Items><t:CalendarItem><t:ItemId Id="AAMkSingle=" ChangeKey="DwAAA1"/></t:CalendarItem>`+
			`<t:CalendarItem><t:ItemId Id="AAMkOccurrence=" ChangeKey="DwAAA2"/></t:CalendarItem></t:Items></m:RootFolder>`),
		soapReply("FindItem", "Error", "ErrorServerBusy", ""),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	start := time.Date(2013, 8, 21, 17, 30, 24, 0, time.UTC)
	end := time.Date(2013, 9, 20, 10, 30, 24, 0, time.FixedZone("PDT", -7*3600))

	ids, err := FindCalendarView(context.Background(), c, start, end, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	golden(t, "calendar_view_request.golden.xml", bodyOf(t, (*bodies)[0], "FindItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	assert.Equal(t, []ItemId{{Id: "AAMkSingle=", ChangeKey: "DwAAA1"}, {Id: "AAMkOccurrence=", ChangeKey: "DwAAA2"}}, ids)

	_, err = FindCalendarView(context.Background(), c, start, end)
	requireResponseError(t, err, "ErrorServerBusy")
}

func TestFindCalendarEventsByProperty(t *testing.T) {
	srv, _, bodies := newServer(t,
		soapReply("FindItem", "Success", "NoError", `<m:RootFolder><t:Items><t:CalendarItem><t:ItemId Id="AAMkA"/></t:CalendarItem></t:Items></m:RootFolder>`),
		reply{200, fixture(t, "find_empty.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)

	ids, err := FindCalendarEventsByProperty(context.Background(), c, eventKey, "appointment-42")
	require.NoError(t, err)
	golden(t, "calendar_find_by_property_request.golden.xml", bodyOf(t, (*bodies)[0], "FindItem"))
	assert.Equal(t, []ItemId{{Id: "AAMkA"}}, ids)

	ids, err = FindCalendarEventsByProperty(context.Background(), c, eventKey, "appointment-43")
	require.NoError(t, err, "no match is not an error")
	assert.Empty(t, ids)
}

func TestGetCalendarEvents(t *testing.T) {
	srv, reqs, bodies := newServer(t,
		reply{200, fixture(t, "calendar_get_events_response.xml")},
		soapReply("GetItem", "Success", "NoError", `<m:Items><t:CalendarItem><t:ItemId Id="AAMkSeries=" ChangeKey="DwAAA9"/></t:CalendarItem></m:Items>`),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := GetCalendarEvents(context.Background(), c, []ItemId{
		{Id: "AAMkMaster=", ChangeKey: "DwAAA3"},
		{Id: "AAMkOccurrence=", ChangeKey: "DwAAA5"},
		{Id: "AAMkException=", ChangeKey: "DwAAA6"},
		{Id: "AAMkGone="},
	}, &eventKey, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	golden(t, "calendar_get_events_request.golden.xml", bodyOf(t, (*bodies)[0], "GetItem"))
	// The occurrence and the exception share a series, so its master is asked for once.
	golden(t, "calendar_series_request.golden.xml", bodyOf(t, (*bodies)[1], "GetItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[1].Header.Get("X-AnchorMailbox"))
	require.Len(t, res, 4)

	notAllDay := false
	masterStart, masterEnd := time.Date(2013, 8, 19, 20, 0, 0, 0, time.UTC), time.Date(2013, 8, 19, 21, 0, 0, 0, time.UTC)
	pacific, key, value := &TimeZoneDefinition{Id: "Pacific Standard Time"}, eventKey, "appointment-42"
	key.PropertySetId = "C11FF724-AA03-4555-9952-8FA248A11C3E"
	require.NoError(t, res[0].Err)
	assert.Equal(t, CalendarItem{
		ItemId:                       &ItemId{Id: "AAMkMaster=", ChangeKey: "DwAAA3"},
		Subject:                      "Daily status meeting",
		Body:                         &Body{BodyType: BodyTypeHTML, Body: []byte("<html><body>Status round</body></html>")},
		ExtendedProperty:             []ExtendedProperty{{ExtendedFieldURI: &key, Value: &value}},
		WebClientReadFormQueryString: "https://mail.contoso.com/owa/?ItemID=AAMkMaster%3D&exvsurl=1&viewmodel=ICalendarItemDetailsViewModelFactory",
		UID:                          "040000008200E00074C5B7101A82E00800000000D4E5F6A7",
		Start:                        &masterStart,
		End:                          &masterEnd,
		IsAllDayEvent:                &notAllDay,
		Location:                     "Conference Room 12",
		IsResponseRequested:          true,
		CalendarItemType:             CalendarItemTypeRecurringMaster,
		MyResponseType:               ResponseTypeOrganizer,
		Organizer:                    &Mailbox{Name: "Sadie Daniels", EmailAddress: "sadie@contoso.com"},
		RequiredAttendees: Attendees{
			{Mailbox: Mailbox{Name: "Mack Chaves", EmailAddress: "mack@contoso.com"}, ResponseType: ResponseTypeAccept},
			{Mailbox: Mailbox{Name: "Alisa", EmailAddress: "alisa@contoso.com"}, ResponseType: ResponseTypeNoResponseReceived},
		},
		OptionalAttendees: Attendees{{Mailbox: Mailbox{Name: "Magdalena Kemp", EmailAddress: "magdalena@contoso.com"}, ResponseType: ResponseTypeTentative}},
		StartTimeZone:     pacific,
		EndTimeZone:       pacific,
		IsOrganizer:       true,
	}, res[0].Item)
	assert.Nil(t, res[0].SeriesMasterId)

	series := &ItemId{Id: "AAMkSeries=", ChangeKey: "DwAAA9"}
	require.NoError(t, res[1].Err)
	assert.Equal(t, CalendarItemTypeOccurrence, res[1].Item.CalendarItemType)
	assert.Equal(t, "https://meet.contoso.com/mack/K7XWL6QF", res[1].Item.JoinOnlineMeetingUrl)
	assert.Equal(t, series, res[1].SeriesMasterId)
	assert.Equal(t, series, res[2].SeriesMasterId)
	requireResponseError(t, res[3].Err, "ErrorItemNotFound")
}

func TestGetCalendarEventsWithoutOccurrencesSendsOneRequest(t *testing.T) {
	srv, _, bodies := newServer(t, soapReply("GetItem", "Success", "NoError",
		`<m:Items><t:CalendarItem><t:ItemId Id="AAMkSingle="/><t:CalendarItemType>Single</t:CalendarItemType></t:CalendarItem></m:Items>`))
	c := NewContextClient(srv.URL, "u", "p", nil)

	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkSingle="}}, nil)
	require.NoError(t, err)
	require.Len(t, *bodies, 1)
	assert.NotContains(t, (*bodies)[0], "ExtendedFieldURI", "a nil property is not asked for")
	assert.Equal(t, CalendarItemTypeSingle, res[0].Item.CalendarItemType)
}

func TestGetCalendarEventsKeepsAnOccurrenceWhoseMasterIsGone(t *testing.T) {
	srv, _, _ := newServer(t,
		reply{200, fixture(t, "calendar_get_events_response.xml")},
		soapReply("GetItem", "Error", "ErrorItemNotFound", ""),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)

	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkMaster="}, {Id: "AAMkOccurrence="}, {Id: "AAMkException="}, {Id: "AAMkGone="}}, &eventKey)
	require.NoError(t, err)
	require.NoError(t, res[1].Err)
	assert.Nil(t, res[1].SeriesMasterId)
}

func TestGetCalendarEventsRefusesAnItemThatIsNoCalendarItem(t *testing.T) {
	srv, _, _ := newServer(t, soapReply("GetItem", "Success", "NoError", `<m:Items><t:Message><t:ItemId Id="AAMkMail="/></t:Message></m:Items>`))
	c := NewContextClient(srv.URL, "u", "p", nil)

	res, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "AAMkMail="}}, nil)
	require.NoError(t, err)
	assert.Error(t, res[0].Err)
}

func TestGetCalendarEventsRequestLevelError(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "get_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)

	_, err := GetCalendarEvents(context.Background(), c, []ItemId{{Id: "a"}, {Id: "b"}}, nil)
	requireResponseError(t, err, "ErrorAccessDenied")
}

// getItemReply answers a GetItem with one response message per id.
func getItemReply(messages ...string) reply {
	return reply{200, `<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>` +
		`<m:GetItemResponse xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">` +
		`<m:ResponseMessages>` + strings.Join(messages, "") + `</m:ResponseMessages></m:GetItemResponse></s:Body></s:Envelope>`}
}

func calendarItemMessage(id, itemType string) string {
	return `<m:GetItemResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode><m:Items><t:CalendarItem>` +
		`<t:ItemId Id="` + id + `"/><t:CalendarItemType>` + itemType + `</t:CalendarItemType></t:CalendarItem></m:Items></m:GetItemResponseMessage>`
}

func errorMessage(code string) string {
	return `<m:GetItemResponseMessage ResponseClass="Error"><m:ResponseCode>` + code + `</m:ResponseCode><m:Items/></m:GetItemResponseMessage>`
}

func TestGetCalendarEventReadsAnOccurrenceAndItsSeriesInOneRequest(t *testing.T) {
	srv, reqs, bodies := newServer(t, getItemReply(calendarItemMessage("AAMkOccurrence=", "Occurrence"), calendarItemMessage("AAMkSeries=", "RecurringMaster")))
	c := NewContextClient(srv.URL, "u", "p", nil)

	res, err := GetCalendarEvent(context.Background(), c, ItemId{Id: "AAMkOccurrence="}, &eventKey, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	require.Len(t, *bodies, 1)
	golden(t, "calendar_get_event_request.golden.xml", bodyOf(t, (*bodies)[0], "GetItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	assert.Equal(t, CalendarItemTypeOccurrence, res.Item.CalendarItemType)
	assert.Equal(t, &ItemId{Id: "AAMkSeries="}, res.SeriesMasterId)
}

func TestGetCalendarEventOutsideASeriesHasNoMaster(t *testing.T) {
	tests := map[string]reply{
		"Exchange refuses the master of a single event":    getItemReply(calendarItemMessage("AAMkSingle=", "Single"), errorMessage("ErrorCalendarIsNotOrganizer")),
		"Exchange answers a master with the master itself": getItemReply(calendarItemMessage("AAMkSeries=", "RecurringMaster"), calendarItemMessage("AAMkSeries=", "RecurringMaster")),
		"the master of an occurrence is gone":              getItemReply(calendarItemMessage("AAMkOccurrence=", "Occurrence"), errorMessage("ErrorItemNotFound")),
	}
	for name, answer := range tests {
		t.Run(name, func(t *testing.T) {
			srv, _, bodies := newServer(t, answer)
			c := NewContextClient(srv.URL, "u", "p", nil)

			res, err := GetCalendarEvent(context.Background(), c, ItemId{Id: "AAMkEvent="}, nil)
			require.NoError(t, err)
			require.Len(t, *bodies, 1)
			assert.NotEmpty(t, res.Item.CalendarItemType)
			assert.Nil(t, res.SeriesMasterId)
		})
	}
}

func TestGetCalendarEventFailsWhenTheItemCannotBeRead(t *testing.T) {
	tests := map[string]struct {
		answer reply
		code   string
	}{
		"the item is gone":             {getItemReply(errorMessage("ErrorItemNotFound"), errorMessage("ErrorItemNotFound")), "ErrorItemNotFound"},
		"the whole request is refused": {reply{200, fixture(t, "get_item_error.xml")}, "ErrorAccessDenied"},
	}
	for name, tt := range tests {
		t.Run(name, func(t *testing.T) {
			// The second answer is for the two requests a refused GetItem falls back to.
			srv, _, _ := newServer(t, tt.answer, tt.answer)
			c := NewContextClient(srv.URL, "u", "p", nil)

			_, err := GetCalendarEvent(context.Background(), c, ItemId{Id: "AAMkEvent="}, nil)
			requireResponseError(t, err, tt.code)
		})
	}
}

func TestGetCalendarEventReadsTheIdsApartWhenTheServerRefusesThemTogether(t *testing.T) {
	refused := soapReply("GetItem", "Error", "ErrorInvalidIdMalformed", "")
	tests := map[string]struct {
		answers  []reply
		seriesID *ItemId
	}{
		"a single event": {[]reply{refused, getItemReply(calendarItemMessage("AAMkSingle=", "Single"))}, nil},
		"an occurrence": {
			[]reply{refused, getItemReply(calendarItemMessage("AAMkOccurrence=", "Occurrence")), getItemReply(calendarItemMessage("AAMkSeries=", "RecurringMaster"))},
			&ItemId{Id: "AAMkSeries="},
		},
	}
	for name, tt := range tests {
		t.Run(name, func(t *testing.T) {
			srv, _, bodies := newServer(t, tt.answers...)
			c := NewContextClient(srv.URL, "u", "p", nil)

			res, err := GetCalendarEvent(context.Background(), c, ItemId{Id: "AAMkEvent="}, nil)
			require.NoError(t, err)
			require.Len(t, *bodies, len(tt.answers))
			assert.Equal(t, tt.seriesID, res.SeriesMasterId)
		})
	}
}

func TestGetMeetingRequest(t *testing.T) {
	srv, _, bodies := newServer(t,
		soapReply("GetItem", "Success", "NoError", `<m:Items><t:MeetingRequest><t:ItemId Id="AAMkRequest="/>`+
			`<t:AssociatedCalendarItemId Id="AAMkTentative=" ChangeKey="DwAAA4"/><t:IsOutOfDate>true</t:IsOutOfDate></t:MeetingRequest></m:Items>`),
		soapReply("GetItem", "Success", "NoError", `<m:Items><t:MeetingCancellation><t:ItemId Id="AAMkCancel="/></t:MeetingCancellation></m:Items>`),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)

	requests, err := GetMeetingRequest(context.Background(), c, ItemId{Id: "AAMkRequest=", ChangeKey: "CwAAA1"})
	require.NoError(t, err)
	golden(t, "calendar_meeting_request_request.golden.xml", bodyOf(t, (*bodies)[0], "GetItem"))
	require.Len(t, requests, 1)
	assert.Equal(t, &ItemId{Id: "AAMkTentative=", ChangeKey: "DwAAA4"}, requests[0].AssociatedCalendarItemId)
	assert.True(t, requests[0].IsOutOfDate)

	requests, err = GetMeetingRequest(context.Background(), c, ItemId{Id: "AAMkCancel="})
	require.NoError(t, err)
	assert.Empty(t, requests, "a cancellation is no meeting request")
}

func TestCreateCalendarEvent(t *testing.T) {
	srv, reqs, bodies := newServer(t,
		soapReply("CreateItem", "Success", "NoError", `<m:Items><t:CalendarItem><t:ItemId Id="AAMkA" ChangeKey="DwAAA"/></t:CalendarItem></m:Items>`),
		soapReply("CreateItem", "Error", "ErrorAccessDenied", "<m:Items/>"),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	start := time.Date(2013, 9, 21, 16, 0, 0, 0, time.UTC)
	end := start.Add(4 * time.Hour)
	value := "appointment-42"
	pacific := &TimeZoneDefinition{Id: "Pacific Standard Time"}
	meeting := CalendarItem{
		Subject:           "Team building exercise",
		Body:              &Body{BodyType: BodyTypeHTML, Body: []byte("Let's learn to really work as a team and then have lunch!")},
		ExtendedProperty:  []ExtendedProperty{{ExtendedFieldURI: &eventKey, Value: &value}},
		Start:             &start,
		End:               &end,
		Location:          "Conference Room 12",
		RequiredAttendees: Attendees{{Mailbox: Mailbox{EmailAddress: "Mack.Chaves@contoso.com"}}},
		Recurrence: &Recurrence{
			Pattern: WeeklyRecurrence{Interval: 2, DaysOfWeek: DaysOfWeek{"Monday", "Thursday"}},
			Range:   EndDateRecurrence{StartDate: Date{2013, time.September, 21}, EndDate: Date{2013, time.December, 1}},
		},
		StartTimeZone: pacific,
		EndTimeZone:   pacific,
	}

	id, err := CreateCalendarEvent(context.Background(), c, meeting, MeetingSendToAllAndSaveCopy, WithAnchorMailbox("sadie@contoso.com"))
	require.NoError(t, err)
	assert.Equal(t, &ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}, id)
	golden(t, "calendar_create_request.golden.xml", bodyOf(t, (*bodies)[0], "CreateItem"))
	assert.Equal(t, "sadie@contoso.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))

	_, err = CreateCalendarEvent(context.Background(), c, meeting, MeetingSendToNone)
	requireResponseError(t, err, "ErrorAccessDenied")
}

func TestUpdateCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t,
		soapReply("UpdateItem", "Success", "NoError", ""),
		reply{200, fixture(t, "update_item_error.xml")},
	)
	c := NewContextClient(srv.URL, "u", "p", nil)
	value := "appointment-43"
	updates := Updates{
		SetItemField: []SetItemField{
			{FieldURI: &FieldURI{FieldURI: "calendar:Location"}, CalendarItem: &CalendarItem{Location: "4567 Contoso Way"}},
			{ExtendedFieldURI: &eventKey, CalendarItem: &CalendarItem{ExtendedProperty: []ExtendedProperty{{ExtendedFieldURI: &eventKey, Value: &value}}}},
		},
		DeleteItemField: []DeleteItemField{{FieldURI: &FieldURI{FieldURI: "item:Body"}}},
	}

	require.NoError(t, UpdateCalendarEvent(context.Background(), c, ItemId{Id: "AAMkA"}, updates, MeetingSendToAllAndSaveCopy))
	golden(t, "calendar_update_request.golden.xml", bodyOf(t, (*bodies)[0], "UpdateItem"))

	err := UpdateCalendarEvent(context.Background(), c, ItemId{Id: "AAMkA"}, updates, MeetingSendToNone)
	requireResponseError(t, err, "ErrorAccessDenied")
}

func TestDeleteCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t,
		soapReply("DeleteItem", "Success", "NoError", ""),
		soapReply("DeleteItem", "Error", "ErrorItemNotFound", ""),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)

	require.NoError(t, DeleteCalendarEvent(context.Background(), c, ItemId{Id: "AAMkA", ChangeKey: "DwAAA"}, DeleteTypeMoveToDeletedItems, MeetingSendToAllAndSaveCopy))
	golden(t, "calendar_delete_request.golden.xml", bodyOf(t, (*bodies)[0], "DeleteItem"))

	err := DeleteCalendarEvent(context.Background(), c, ItemId{Id: "AAMkA"}, DeleteTypeHardDelete, MeetingSendToNone)
	requireResponseError(t, err, "ErrorItemNotFound")
}

func TestRespondToCalendarEvent(t *testing.T) {
	srv, _, bodies := newServer(t,
		soapReply("CreateItem", "Success", "NoError", "<m:Items/>"),
		soapReply("CreateItem", "Error", "ErrorItemNotFound", "<m:Items/>"),
	)
	c := NewContextClient(srv.URL, "u", "p", nil)

	require.NoError(t, RespondToCalendarEvent(context.Background(), c, ItemId{Id: "AAAlAFVzZ"}, EventResponseDecline, "Out that week.", MessageDispositionSaveOnly))
	golden(t, "calendar_respond_request.golden.xml", bodyOf(t, (*bodies)[0], "CreateItem"))

	err := RespondToCalendarEvent(context.Background(), c, ItemId{Id: "AAAlAFVzZ"}, EventResponseAccept, "", MessageDispositionSendAndSaveCopy)
	requireResponseError(t, err, "ErrorItemNotFound")
}
