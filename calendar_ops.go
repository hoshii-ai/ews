package ews

import (
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"time"
)

// MeetingSendMode says whether a calendar change sends meeting messages
// (invitations, updates or cancellations) to the attendees.
type MeetingSendMode string

const (
	MeetingSendToNone           MeetingSendMode = "SendToNone"
	MeetingSendToAllAndSaveCopy MeetingSendMode = "SendToAllAndSaveCopy"
)

func (m MeetingSendMode) valid() bool {
	return m == MeetingSendToNone || m == MeetingSendToAllAndSaveCopy
}

// EventResponse is an attendee's reply to a meeting.
type EventResponse string

const (
	EventResponseAccept    EventResponse = "AcceptItem"
	EventResponseTentative EventResponse = "TentativelyAcceptItem"
	EventResponseDecline   EventResponse = "DeclineItem"
)

var (
	defaultCalendar = FolderRef{DistinguishedId: "calendar"}

	calendarEventFields = []string{
		"item:Subject", "item:Sensitivity", "item:Body", "item:WebClientReadFormQueryString",
		"calendar:UID", "calendar:Start", "calendar:End", "calendar:IsAllDayEvent", "calendar:Location",
		"calendar:IsCancelled", "calendar:IsResponseRequested", "calendar:CalendarItemType",
		"calendar:MyResponseType", "calendar:Organizer", "calendar:RequiredAttendees",
		"calendar:OptionalAttendees", "calendar:StartTimeZone",
		"calendar:EndTimeZone", "calendar:JoinOnlineMeetingUrl", "calendar:IsOrganizer",
	}
)

func fieldURIs(uris []string) *AdditionalProperties {
	p := &AdditionalProperties{}
	for _, u := range uris {
		p.FieldURI = append(p.FieldURI, FieldURI{FieldURI: u})
	}
	return p
}

// --- FindCalendarView, FindCalendarEventsByProperty ---

type calendarViewXML struct {
	StartDate string `xml:"StartDate,attr"`
	EndDate   string `xml:"EndDate,attr"`
}

// findCalendarItemsRequest keeps the element order the EWS schema requires.
type findCalendarItemsRequest struct {
	XMLName             xml.Name             `xml:"http://schemas.microsoft.com/exchange/services/2006/messages FindItem"`
	Traversal           string               `xml:"Traversal,attr"`
	ItemShape           ItemShape            `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemShape"`
	IndexedPageItemView *indexedPageItemView `xml:"http://schemas.microsoft.com/exchange/services/2006/messages IndexedPageItemView,omitempty"`
	CalendarView        *calendarViewXML     `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CalendarView,omitempty"`
	Restriction         *Restriction         `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Restriction,omitempty"`
	ParentFolderIds     folderRefs           `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ParentFolderIds"`
}

// FindCalendarView lists the ids of the default calendar's events that
// overlap start to end, with recurring series expanded into their occurrences.
func FindCalendarView(ctx context.Context, c ContextClient, start, end time.Time, opts ...RequestOption) ([]ItemId, error) {
	if !end.After(start) {
		return nil, errors.New("ews: FindCalendarView needs an end after the start")
	}
	req := findCalendarItemsRequest{
		CalendarView: &calendarViewXML{StartDate: formatItemTime(start), EndDate: formatItemTime(end)},
	}
	return findCalendarItems(ctx, c, &req, opts)
}

// FindCalendarEventsByProperty lists the ids of the default calendar's single events and
// series masters whose property equals value. No match is not an error.
func FindCalendarEventsByProperty(ctx context.Context, c ContextClient, property NamedProperty, value string, opts ...RequestOption) ([]ItemId, error) {
	if !property.named() || value == "" {
		return nil, errors.New("ews: FindCalendarEventsByProperty needs a property set id, a name and a value")
	}
	req := findCalendarItemsRequest{
		IndexedPageItemView: &indexedPageItemView{MaxEntriesReturned: defaultFindItemsPage, BasePoint: "Beginning"},
		Restriction: &Restriction{IsEqualTo: &IsEqualTo{
			ExtendedFieldURI:   property.fieldURI(),
			FieldURIOrConstant: &FieldURIOrConstant{Constant: &Constant{Value: value}},
		}},
	}
	return findCalendarItems(ctx, c, &req, opts)
}

func findCalendarItems(ctx context.Context, c ContextClient, req *findCalendarItemsRequest, opts []RequestOption) ([]ItemId, error) {
	req.Traversal = string(FindItemTraversalShallow)
	req.ItemShape = ItemShape{BaseShape: BaseShapeIdOnly}
	req.ParentFolderIds = newFolderRefs([]FolderRef{defaultCalendar})
	var env findItemsPageEnvelope
	if err := call(ctx, c, req, &env, opts); err != nil {
		return nil, err
	}
	msgs := env.Body.Response.Messages.Message
	if err := checkFolderResponses(msgs, 1); err != nil {
		return nil, err
	}
	if err := msgs[0].err(); err != nil {
		return nil, err
	}
	ids := make([]ItemId, 0, len(msgs[0].RootFolder.Items.Item))
	for _, it := range msgs[0].RootFolder.Items.Item {
		ids = append(ids, it.ItemId)
	}
	return ids, nil
}

// --- GetCalendarEvents, GetMeetingRequest ---

// CalendarEventResult is one item's result of GetCalendarEvents. Err is that
// item's own response error, e.g. ErrorItemNotFound.
type CalendarEventResult struct {
	Event CalendarEvent
	Err   error
}

// MeetingRequest links a meeting message to its calendar item. Kind is its element, e.g. MeetingRequest
// or MeetingCancellation. AssociatedCalendarItemId is nil until the meeting is on the calendar.
type MeetingRequest struct {
	ItemId                   ItemId
	Kind                     string
	AssociatedCalendarItemId *ItemId
	IsOutOfDate              bool
}

type recurringMasterItemId struct {
	OccurrenceId string `xml:"OccurrenceId,attr"`
	ChangeKey    string `xml:"ChangeKey,attr,omitempty"`
}

type getCalendarItemsRequest struct {
	XMLName   xml.Name  `xml:"http://schemas.microsoft.com/exchange/services/2006/messages GetItem"`
	ItemShape ItemShape `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemShape"`
	ItemIds   struct {
		ItemId                []ItemId                `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId,omitempty"`
		RecurringMasterItemId []recurringMasterItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types RecurringMasterItemId,omitempty"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemIds"`
}

type getCalendarItemsEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message []struct {
					responseMessage
					Items struct {
						Item []calendarItemXML `xml:",any"`
					} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages GetItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages GetItemResponse"`
	} `xml:"Body"`
}

// GetCalendarEvents reads the items and, unless it is zero, property: one result per id, in order.
// A second GetItem finds the masters of occurrences. It needs Exchange 2013 or later.
func GetCalendarEvents(ctx context.Context, c ContextClient, ids []ItemId, property NamedProperty, opts ...RequestOption) ([]CalendarEventResult, error) {
	if len(ids) == 0 {
		return nil, errors.New("ews: GetCalendarEvents needs an item id")
	}
	for _, id := range ids {
		if id.Id == "" {
			return nil, errors.New("ews: GetCalendarEvents needs non-empty item ids")
		}
	}
	if !property.isZero() && !property.named() {
		return nil, errors.New("ews: GetCalendarEvents needs a property set id and a name")
	}
	req := getCalendarItemsRequest{ItemShape: ItemShape{BaseShape: BaseShapeIdOnly, AdditionalProperties: fieldURIs(calendarEventFields)}}
	if !property.isZero() {
		req.ItemShape.AdditionalProperties.ExtendedFieldURI = []ExtendedFieldURI{*property.fieldURI()}
	}
	req.ItemIds.ItemId = ids
	res, err := getCalendarItems(ctx, c, &req, len(ids), property, opts)
	if err != nil {
		return nil, err
	}
	if err := setSeriesMasterIds(ctx, c, res, opts); err != nil {
		return nil, err
	}
	return res, nil
}

// setSeriesMasterIds asks for the master of each series in res once. An
// occurrence whose master cannot be read keeps a nil SeriesMasterId.
func setSeriesMasterIds(ctx context.Context, c ContextClient, res []CalendarEventResult, opts []RequestOption) error {
	var req getCalendarItemsRequest
	req.ItemShape.BaseShape = BaseShapeIdOnly
	masterOf := map[string]int{} // series UID to its index in the request
	for _, r := range res {
		if r.Err != nil || !r.Event.isOccurrence() {
			continue
		}
		if _, ok := masterOf[r.Event.UID]; !ok {
			masterOf[r.Event.UID] = len(req.ItemIds.RecurringMasterItemId)
			req.ItemIds.RecurringMasterItemId = append(req.ItemIds.RecurringMasterItemId, recurringMasterItemId{OccurrenceId: r.Event.ItemId.Id, ChangeKey: r.Event.ItemId.ChangeKey})
		}
	}
	if len(masterOf) == 0 {
		return nil
	}
	masters, err := getCalendarItems(ctx, c, &req, len(masterOf), NamedProperty{}, opts)
	if err != nil {
		return err
	}
	for i := range res {
		ev := &res[i].Event
		if res[i].Err != nil || !ev.isOccurrence() {
			continue
		}
		if master := masters[masterOf[ev.UID]]; master.Err == nil {
			id := master.Event.ItemId
			ev.SeriesMasterId = &id
		}
	}
	return nil
}

func getCalendarItems(ctx context.Context, c ContextClient, req *getCalendarItemsRequest, n int, property NamedProperty, opts []RequestOption) ([]CalendarEventResult, error) {
	var env getCalendarItemsEnvelope
	if err := call(ctx, c, req, &env, opts); err != nil {
		return nil, err
	}
	msgs := env.Body.Response.Messages.Message
	if len(msgs) != n {
		if len(msgs) == 1 {
			if err := msgs[0].err(); err != nil {
				return nil, err
			}
		}
		return nil, fmt.Errorf("ews: GetItem asked %d items, got %d response messages", n, len(msgs))
	}
	res := make([]CalendarEventResult, len(msgs))
	for i, m := range msgs {
		if err := m.err(); err != nil {
			res[i].Err = err
			continue
		}
		if len(m.Items.Item) == 0 {
			res[i].Err = errors.New("ews: GetItem response has no item")
			continue
		}
		if kind := m.Items.Item[0].XMLName.Local; kind != "CalendarItem" {
			res[i].Err = fmt.Errorf("ews: GetItem item %d is a %s, not a calendar item", i, kind)
			continue
		}
		res[i].Event, res[i].Err = m.Items.Item[0].event(property)
	}
	return res, nil
}

// GetMeetingRequest reads the calendar link of a meeting message, e.g. an
// invitation. GetCalendarEvents reads the AssociatedCalendarItemId it returns.
func GetMeetingRequest(ctx context.Context, c ContextClient, id ItemId, opts ...RequestOption) (*MeetingRequest, error) {
	if id.Id == "" {
		return nil, errors.New("ews: GetMeetingRequest needs an item id")
	}
	req := &GetItemRequest{
		ItemShape: ItemShape{BaseShape: BaseShapeIdOnly, AdditionalProperties: fieldURIs([]string{
			"meeting:AssociatedCalendarItemId", "meeting:IsOutOfDate",
		})},
		ItemIds: ItemIds{ItemId: []ItemId{id}},
	}
	var env getCalendarItemsEnvelope
	if err := call(ctx, c, req, &env, opts); err != nil {
		return nil, err
	}
	msgs := env.Body.Response.Messages.Message
	if len(msgs) == 0 {
		return nil, errors.New("ews: GetMeetingRequest response has no response message")
	}
	if err := msgs[0].err(); err != nil {
		return nil, err
	}
	if len(msgs[0].Items.Item) == 0 {
		return nil, errors.New("ews: GetMeetingRequest response has no item")
	}
	it := msgs[0].Items.Item[0]
	mr := &MeetingRequest{
		ItemId:                   id,
		Kind:                     it.XMLName.Local,
		AssociatedCalendarItemId: it.AssociatedCalendarItemId,
		IsOutOfDate:              it.IsOutOfDate,
	}
	if it.ItemId != nil {
		mr.ItemId = *it.ItemId
	}
	return mr, nil
}

// --- CreateCalendarEvent ---

// NewCalendarEvent is the event CreateCalendarEvent creates. TimeZone, a Windows time zone id,
// is set on start and end. All-day and recurring events need one. Recurrence starts at Start.
type NewCalendarEvent struct {
	Subject           string
	Body              *EventBody
	Start             time.Time
	End               time.Time
	TimeZone          string
	IsAllDayEvent     bool
	Location          string
	RequiredAttendees []EventMailbox
	OptionalAttendees []EventMailbox
	Recurrence        *Recurrence
	Property          NamedProperty
	PropertyValue     string
}

type createCalendarItemRequest struct {
	XMLName                xml.Name        `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItem"`
	SendMeetingInvitations MeetingSendMode `xml:"SendMeetingInvitations,attr"`
	SavedItemFolderId      folderRefs      `xml:"http://schemas.microsoft.com/exchange/services/2006/messages SavedItemFolderId"`
	Items                  struct {
		CalendarItem calendarItemXML `xml:"http://schemas.microsoft.com/exchange/services/2006/types CalendarItem"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
}

// CreateCalendarEvent creates ev in the default calendar and returns its item
// id. send is MeetingSendToNone or MeetingSendToAllAndSaveCopy.
func CreateCalendarEvent(ctx context.Context, c ContextClient, ev NewCalendarEvent, send MeetingSendMode, opts ...RequestOption) (*ItemId, error) {
	if !send.valid() {
		return nil, fmt.Errorf("ews: CreateCalendarEvent unknown send mode %q", send)
	}
	if ev.Start.IsZero() || !ev.Start.Before(ev.End) {
		return nil, errors.New("ews: CreateCalendarEvent needs a start before the end")
	}
	if ev.TimeZone == "" && (ev.IsAllDayEvent || ev.Recurrence != nil) {
		return nil, errors.New("ews: CreateCalendarEvent needs a time zone for an all-day or recurring event")
	}
	if ev.Recurrence != nil {
		if err := ev.Recurrence.validate(); err != nil {
			return nil, fmt.Errorf("ews: CreateCalendarEvent %w", err)
		}
	}
	if !ev.Body.valid() {
		return nil, fmt.Errorf("ews: CreateCalendarEvent unknown body type %q", ev.Body.Type)
	}
	property, err := ev.Property.extendedProperty(ev.PropertyValue)
	if err != nil {
		return nil, fmt.Errorf("ews: CreateCalendarEvent %w", err)
	}
	item := calendarItemXML{
		Subject:           ev.Subject,
		Body:              ev.Body,
		ExtendedProperty:  property,
		Start:             formatItemTime(ev.Start),
		End:               formatItemTime(ev.End),
		Location:          ev.Location,
		RequiredAttendees: newAttendees(ev.RequiredAttendees),
		OptionalAttendees: newAttendees(ev.OptionalAttendees),
		Recurrence:        ev.Recurrence,
	}
	if ev.IsAllDayEvent {
		item.IsAllDayEvent = &ev.IsAllDayEvent
	}
	if ev.TimeZone != "" {
		item.StartTimeZone = &EventTimeZone{Id: ev.TimeZone}
		item.EndTimeZone = &EventTimeZone{Id: ev.TimeZone}
	}

	req := createCalendarItemRequest{SendMeetingInvitations: send, SavedItemFolderId: newFolderRefs([]FolderRef{defaultCalendar})}
	req.Items.CalendarItem = item
	var env createItemIdEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return nil, err
	}
	msg := env.Body.Response.Messages.Message
	if err := msg.err(); err != nil {
		return nil, err
	}
	if len(msg.Items.Item) == 0 || msg.Items.Item[0].ItemId == nil {
		return nil, errors.New("ews: CreateCalendarEvent response has no item id")
	}
	return msg.Items.Item[0].ItemId, nil
}

// --- UpdateCalendarEvent ---

// CalendarEventUpdate lists the changes UpdateCalendarEvent makes. A nil field stays as it is, and
// an empty text or attendee list deletes the property. TimeZone, when set, becomes the start and end zone.
type CalendarEventUpdate struct {
	Subject           *string
	Body              *EventBody
	Start             *time.Time
	End               *time.Time
	TimeZone          string
	IsAllDayEvent     *bool
	Location          *string
	RequiredAttendees *[]EventMailbox
	OptionalAttendees *[]EventMailbox
	Property          NamedProperty
	PropertyValue     string
}

type setCalendarItemField struct {
	FieldURI         *FieldURI         `xml:"http://schemas.microsoft.com/exchange/services/2006/types FieldURI,omitempty"`
	ExtendedFieldURI *ExtendedFieldURI `xml:"http://schemas.microsoft.com/exchange/services/2006/types ExtendedFieldURI,omitempty"`
	CalendarItem     calendarItemXML   `xml:"http://schemas.microsoft.com/exchange/services/2006/types CalendarItem"`
}

type updateCalendarItemRequest struct {
	XMLName                               xml.Name           `xml:"http://schemas.microsoft.com/exchange/services/2006/messages UpdateItem"`
	MessageDisposition                    MessageDisposition `xml:"MessageDisposition,attr"`
	ConflictResolution                    ConflictResolution `xml:"ConflictResolution,attr"`
	SendMeetingInvitationsOrCancellations MeetingSendMode    `xml:"SendMeetingInvitationsOrCancellations,attr"`
	ItemChanges                           struct {
		ItemChange struct {
			ItemId  ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId"`
			Updates struct {
				SetItemField    []setCalendarItemField `xml:"http://schemas.microsoft.com/exchange/services/2006/types SetItemField"`
				DeleteItemField []DeleteItemField      `xml:"http://schemas.microsoft.com/exchange/services/2006/types DeleteItemField"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/types Updates"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemChange"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemChanges"`
}

type updateItemIdEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message struct {
					responseMessage
					Items struct {
						Item []struct {
							ItemId *ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId"`
						} `xml:",any"`
					} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages UpdateItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages UpdateItemResponse"`
	} `xml:"Body"`
}

// UpdateCalendarEvent applies u and returns the new id and change key, or nil when none is reported.
// It overwrites the event even when the change key is stale, and leaves an empty change key out.
func UpdateCalendarEvent(ctx context.Context, c ContextClient, item ItemId, u CalendarEventUpdate, send MeetingSendMode, opts ...RequestOption) (*ItemId, error) {
	if item.Id == "" {
		return nil, errors.New("ews: UpdateCalendarEvent needs an item id")
	}
	if !send.valid() {
		return nil, fmt.Errorf("ews: UpdateCalendarEvent unknown send mode %q", send)
	}
	if !u.Body.valid() {
		return nil, fmt.Errorf("ews: UpdateCalendarEvent unknown body type %q", u.Body.Type)
	}
	if (u.Start != nil && u.Start.IsZero()) || (u.End != nil && u.End.IsZero()) {
		return nil, errors.New("ews: UpdateCalendarEvent cannot delete the start or the end")
	}
	if u.TimeZone == "" && u.IsAllDayEvent != nil && *u.IsAllDayEvent {
		return nil, errors.New("ews: UpdateCalendarEvent needs a time zone for an all-day event")
	}
	property, err := u.Property.extendedProperty(u.PropertyValue)
	if err != nil {
		return nil, fmt.Errorf("ews: UpdateCalendarEvent %w", err)
	}

	req := updateCalendarItemRequest{
		MessageDisposition:                    MessageDispositionSaveOnly,
		ConflictResolution:                    ConflictResolutionAlwaysOverwrite,
		SendMeetingInvitationsOrCancellations: send,
	}
	req.ItemChanges.ItemChange.ItemId = item
	updates := &req.ItemChanges.ItemChange.Updates
	change := func(uri string, clear bool, value calendarItemXML) {
		if clear {
			updates.DeleteItemField = append(updates.DeleteItemField, DeleteItemField{FieldURI: &FieldURI{FieldURI: uri}})
			return
		}
		updates.SetItemField = append(updates.SetItemField, setCalendarItemField{FieldURI: &FieldURI{FieldURI: uri}, CalendarItem: value})
	}
	if u.TimeZone != "" {
		change("calendar:StartTimeZone", false, calendarItemXML{StartTimeZone: &EventTimeZone{Id: u.TimeZone}})
		change("calendar:EndTimeZone", false, calendarItemXML{EndTimeZone: &EventTimeZone{Id: u.TimeZone}})
	}
	if u.Subject != nil {
		change("item:Subject", *u.Subject == "", calendarItemXML{Subject: *u.Subject})
	}
	if u.Body != nil {
		change("item:Body", u.Body.Content == "", calendarItemXML{Body: u.Body})
	}
	if u.Start != nil {
		change("calendar:Start", false, calendarItemXML{Start: formatItemTime(*u.Start)})
	}
	if u.End != nil {
		change("calendar:End", false, calendarItemXML{End: formatItemTime(*u.End)})
	}
	if u.IsAllDayEvent != nil {
		change("calendar:IsAllDayEvent", false, calendarItemXML{IsAllDayEvent: u.IsAllDayEvent})
	}
	if u.Location != nil {
		change("calendar:Location", *u.Location == "", calendarItemXML{Location: *u.Location})
	}
	if u.RequiredAttendees != nil {
		change("calendar:RequiredAttendees", len(*u.RequiredAttendees) == 0, calendarItemXML{RequiredAttendees: newAttendees(*u.RequiredAttendees)})
	}
	if u.OptionalAttendees != nil {
		change("calendar:OptionalAttendees", len(*u.OptionalAttendees) == 0, calendarItemXML{OptionalAttendees: newAttendees(*u.OptionalAttendees)})
	}
	if property != nil {
		updates.SetItemField = append(updates.SetItemField, setCalendarItemField{
			ExtendedFieldURI: u.Property.fieldURI(),
			CalendarItem:     calendarItemXML{ExtendedProperty: property},
		})
	}
	if len(updates.SetItemField) == 0 && len(updates.DeleteItemField) == 0 {
		return nil, errors.New("ews: UpdateCalendarEvent needs at least one change")
	}

	var env updateItemIdEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return nil, err
	}
	msg := env.Body.Response.Messages.Message
	if err := msg.err(); err != nil {
		return nil, err
	}
	if len(msg.Items.Item) == 0 || msg.Items.Item[0].ItemId == nil {
		return nil, nil
	}
	return msg.Items.Item[0].ItemId, nil
}

// --- DeleteCalendarEvent ---

// DeleteCalendarEvent deletes the event. For a meeting the mailbox organizes, send says whether attendees
// get a cancellation: MeetingSendToNone or MeetingSendToAllAndSaveCopy.
func DeleteCalendarEvent(ctx context.Context, c ContextClient, item ItemId, deleteType DeleteType, send MeetingSendMode, opts ...RequestOption) error {
	if item.Id == "" {
		return errors.New("ews: DeleteCalendarEvent needs an item id")
	}
	if deleteType == "" {
		return errors.New("ews: DeleteCalendarEvent needs a delete type")
	}
	if !send.valid() {
		return fmt.Errorf("ews: DeleteCalendarEvent unknown send mode %q", send)
	}
	req := deleteItemRequest{DeleteType: deleteType, SendMeetingCancellations: send, ItemIds: ItemIds{ItemId: []ItemId{item}}}
	var env deleteItemEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	return env.err()
}

// --- RespondToCalendarEvent ---

type respondToItemRequest struct {
	XMLName            xml.Name           `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItem"`
	MessageDisposition MessageDisposition `xml:"MessageDisposition,attr"`
	Items              struct {
		Response responseItemXML
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
}

// responseItemXML marshals as AcceptItem, TentativelyAcceptItem or DeclineItem
// after its XMLName.
type responseItemXML struct {
	XMLName         xml.Name
	Body            *EventBody `xml:"http://schemas.microsoft.com/exchange/services/2006/types Body,omitempty"`
	ReferenceItemId ItemId     `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReferenceItemId"`
}

// RespondToCalendarEvent answers a meeting request or its calendar item, with note as a text body.
// MessageDispositionSendAndSaveCopy tells the organizer, MessageDispositionSaveOnly does not.
func RespondToCalendarEvent(ctx context.Context, c ContextClient, item ItemId, response EventResponse, note string, disposition MessageDisposition, opts ...RequestOption) error {
	if item.Id == "" {
		return errors.New("ews: RespondToCalendarEvent needs an item id")
	}
	if response != EventResponseAccept && response != EventResponseTentative && response != EventResponseDecline {
		return fmt.Errorf("ews: RespondToCalendarEvent unknown response %q", response)
	}
	if disposition == "" {
		return errors.New("ews: RespondToCalendarEvent needs a message disposition")
	}
	req := respondToItemRequest{MessageDisposition: disposition}
	req.Items.Response = responseItemXML{
		XMLName:         xml.Name{Space: nsTypes, Local: string(response)},
		ReferenceItemId: item,
	}
	if note != "" {
		req.Items.Response.Body = &EventBody{Type: BodyTypeText, Content: note}
	}
	var env createItemIdEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	return env.Body.Response.Messages.Message.err()
}
