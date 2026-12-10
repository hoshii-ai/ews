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

// EventResponse is the answer RespondToCalendarEvent gives to a meeting.
type EventResponse string

const (
	EventResponseAccept    EventResponse = "AcceptItem"
	EventResponseTentative EventResponse = "TentativelyAcceptItem"
	EventResponseDecline   EventResponse = "DeclineItem"
)

var calendarEventFields = []string{
	"item:Subject", "item:Body", "item:WebClientReadFormQueryString",
	"calendar:UID", "calendar:Start", "calendar:End", "calendar:IsAllDayEvent", "calendar:Location",
	"calendar:IsCancelled", "calendar:IsResponseRequested", "calendar:CalendarItemType",
	"calendar:MyResponseType", "calendar:Organizer", "calendar:RequiredAttendees",
	"calendar:OptionalAttendees", "calendar:StartTimeZone",
	"calendar:EndTimeZone", "calendar:JoinOnlineMeetingUrl", "calendar:IsOrganizer",
}

func fieldURIs(uris ...string) *AdditionalProperties {
	p := &AdditionalProperties{}
	for _, u := range uris {
		p.FieldURI = append(p.FieldURI, FieldURI{FieldURI: u})
	}
	return p
}

// --- FindCalendarView, FindCalendarEventsByProperty ---

type calendarView struct {
	StartDate time.Time `xml:"StartDate,attr"`
	EndDate   time.Time `xml:"EndDate,attr"`
}

// FindCalendarView lists the ids of the default calendar's events that
// overlap start to end, with recurring series expanded into their occurrences.
func FindCalendarView(ctx context.Context, c ContextClient, start, end time.Time, opts ...RequestOption) ([]ItemId, error) {
	return findCalendarItems(ctx, c, findItemsPageRequest{CalendarView: &calendarView{StartDate: start.UTC(), EndDate: end.UTC()}}, opts)
}

// FindCalendarEventsByProperty lists the ids of the default calendar's single events and
// series masters whose property equals value. No match is not an error.
func FindCalendarEventsByProperty(ctx context.Context, c ContextClient, property ExtendedFieldURI, value string, opts ...RequestOption) ([]ItemId, error) {
	return findCalendarItems(ctx, c, findItemsPageRequest{
		View: &indexedPageItemView{MaxEntriesReturned: defaultFindItemsPage, BasePoint: "Beginning"},
		Restriction: &Restriction{IsEqualTo: &IsEqualTo{
			ExtendedFieldURI:   &property,
			FieldURIOrConstant: &FieldURIOrConstant{Constant: &Constant{Value: value}},
		}},
	}, opts)
}

func findCalendarItems(ctx context.Context, c ContextClient, req findItemsPageRequest, opts []RequestOption) ([]ItemId, error) {
	req.Traversal = string(FindItemTraversalShallow)
	req.ItemShape = ItemShape{BaseShape: BaseShapeIdOnly}
	req.ParentFolderIds = newFolderRefs([]FolderRef{{DistinguishedId: "calendar"}})
	var env findItemsPageEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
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

// CalendarEventResult is one id's result of GetCalendarEvents. SeriesMasterId is set on an
// occurrence or an exception. Err is that item's own error, e.g. ErrorItemNotFound.
type CalendarEventResult struct {
	Item           CalendarItem
	SeriesMasterId *ItemId
	Err            error
}

// getItemsEnvelope holds one response message per item id, in request order.
type getItemsEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message []struct {
					responseMessage
					Items Items `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages GetItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages GetItemResponse"`
	} `xml:"Body"`
}

// GetCalendarEvents needs Exchange 2013 or later. It reads the items, and property unless it is nil,
// with one result per id, in order. A second GetItem finds the masters of occurrences.
func GetCalendarEvents(ctx context.Context, c ContextClient, ids []ItemId, property *ExtendedFieldURI, opts ...RequestOption) ([]CalendarEventResult, error) {
	req := calendarEventsRequest(property)
	req.ItemIds.ItemId = ids
	res, err := getCalendarItems(ctx, c, &req, len(ids), opts)
	if err != nil {
		return nil, err
	}
	if err := setSeriesMasterIds(ctx, c, res, opts); err != nil {
		return nil, err
	}
	return res, nil
}

// GetCalendarEvent reads one item like GetCalendarEvents, in a single GetItem that also asks for
// the master of the item's series. Only an occurrence has one: Exchange answers that id with an
// error for any other item, and SeriesMasterId stays nil. A server that refuses the two ids
// together gets the two requests of GetCalendarEvents.
func GetCalendarEvent(ctx context.Context, c ContextClient, id ItemId, property *ExtendedFieldURI, opts ...RequestOption) (CalendarEventResult, error) {
	req := calendarEventsRequest(property)
	req.ItemIds.ItemId = []ItemId{id}
	req.ItemIds.RecurringMasterItemId = []RecurringMasterItemId{{OccurrenceId: id.Id}}
	res, err := getCalendarItems(ctx, c, &req, 2, opts)
	if err != nil {
		res, err = GetCalendarEvents(ctx, c, []ItemId{id}, property, opts...)
		if err != nil {
			return CalendarEventResult{}, err
		}
	} else if res[1].Err == nil && isOccurrence(res[0].Item) {
		res[0].SeriesMasterId = res[1].Item.ItemId
	}
	if res[0].Err != nil {
		return CalendarEventResult{}, res[0].Err
	}
	return res[0], nil
}

func calendarEventsRequest(property *ExtendedFieldURI) GetItemRequest {
	req := GetItemRequest{ItemShape: ItemShape{BaseShape: BaseShapeIdOnly, AdditionalProperties: fieldURIs(calendarEventFields...)}}
	if property != nil {
		req.ItemShape.AdditionalProperties.ExtendedFieldURI = []ExtendedFieldURI{*property}
	}
	return req
}

// setSeriesMasterIds asks for the master of each series in res once. An
// occurrence whose master cannot be read keeps a nil SeriesMasterId.
func setSeriesMasterIds(ctx context.Context, c ContextClient, res []CalendarEventResult, opts []RequestOption) error {
	var (
		req         = GetItemRequest{ItemShape: ItemShape{BaseShape: BaseShapeIdOnly}}
		masterOf    = map[string]int{} // series UID to its index in the request
		occurrences []int
	)
	for i, r := range res {
		if r.Err != nil || !isOccurrence(r.Item) {
			continue
		}
		occurrences = append(occurrences, i)
		if _, ok := masterOf[r.Item.UID]; !ok {
			masterOf[r.Item.UID] = len(req.ItemIds.RecurringMasterItemId)
			req.ItemIds.RecurringMasterItemId = append(req.ItemIds.RecurringMasterItemId, RecurringMasterItemId{OccurrenceId: r.Item.ItemId.Id, ChangeKey: r.Item.ItemId.ChangeKey})
		}
	}
	if len(occurrences) == 0 {
		return nil
	}
	masters, err := getCalendarItems(ctx, c, &req, len(masterOf), opts)
	if err != nil {
		return err
	}
	for _, i := range occurrences {
		if master := masters[masterOf[res[i].Item.UID]]; master.Err == nil {
			res[i].SeriesMasterId = master.Item.ItemId
		}
	}
	return nil
}

func isOccurrence(item CalendarItem) bool {
	return item.CalendarItemType == CalendarItemTypeOccurrence || item.CalendarItemType == CalendarItemTypeException
}

func getCalendarItems(ctx context.Context, c ContextClient, req *GetItemRequest, n int, opts []RequestOption) ([]CalendarEventResult, error) {
	var env getItemsEnvelope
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
		if res[i].Err = m.err(); res[i].Err != nil {
			continue
		}
		if len(m.Items.CalendarItem) == 0 {
			res[i].Err = fmt.Errorf("ews: GetItem item %d is not a calendar item", i)
			continue
		}
		res[i].Item = m.Items.CalendarItem[0]
	}
	return res, nil
}

// GetMeetingRequest reads a meeting request email with its AssociatedCalendarItemId and IsOutOfDate.
// It returns no message for another kind of email, e.g. a meeting cancellation.
func GetMeetingRequest(ctx context.Context, c ContextClient, id ItemId, opts ...RequestOption) ([]Message, error) {
	shape := ItemShape{BaseShape: BaseShapeIdOnly, AdditionalProperties: fieldURIs("meeting:AssociatedCalendarItemId", "meeting:IsOutOfDate")}
	resp, err := GetItemContext(ctx, c, id, GetItemRequestConfig{ItemShape: &shape}, opts...)
	if err != nil {
		return nil, err
	}
	return resp.ResponseMessages.GetItemResponseMessage.Items.MeetingRequest, nil
}

// --- CreateCalendarEvent, UpdateCalendarEvent, DeleteCalendarEvent, RespondToCalendarEvent ---

// CreateCalendarEvent creates the event in the default calendar and returns its item id.
// The send mode says whether the attendees get an invitation.
func CreateCalendarEvent(ctx context.Context, c ContextClient, item CalendarItem, send MeetingSendMode, opts ...RequestOption) (*ItemId, error) {
	req := CreateItemRequest{
		SendMeetingInvitations: send,
		SavedItemFolderId:      &SavedItemFolderId{DistinguishedFolderId: DistinguishedFolderId{Id: "calendar"}},
		Items:                  Items{CalendarItem: []CalendarItem{item}},
	}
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

// UpdateCalendarEvent applies updates. It overwrites the event even when the change key is stale.
func UpdateCalendarEvent(ctx context.Context, c ContextClient, item ItemId, updates Updates, send MeetingSendMode, opts ...RequestOption) error {
	overwrite := ConflictResolutionAlwaysOverwrite
	_, err := UpdateItemContext(ctx, c, &UpdateItemRequest{
		MessageDisposition:                    MessageDispositionSaveOnly,
		ConflictResolution:                    &overwrite,
		SendMeetingInvitationsOrCancellations: send,
		ItemChanges:                           ItemChanges{ItemChange: []ItemChange{{ItemId: item, Updates: updates}}},
	}, opts...)
	return err
}

// DeleteCalendarEvent deletes the event. For a meeting the mailbox organizes, send says whether attendees
// get a cancellation: MeetingSendToNone or MeetingSendToAllAndSaveCopy.
func DeleteCalendarEvent(ctx context.Context, c ContextClient, item ItemId, deleteType DeleteType, send MeetingSendMode, opts ...RequestOption) error {
	req := deleteItemRequest{DeleteType: deleteType, SendMeetingCancellations: send, ItemIds: ItemIds{ItemId: []ItemId{item}}}
	var env deleteItemEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	return env.err()
}

// RespondToCalendarEvent answers a meeting request or its calendar item, with note as a text body.
// MessageDispositionSendAndSaveCopy tells the organizer, MessageDispositionSaveOnly does not.
func RespondToCalendarEvent(ctx context.Context, c ContextClient, item ItemId, response EventResponse, note string, disposition MessageDisposition, opts ...RequestOption) error {
	answer := &ResponseItem{XMLName: xml.Name{Space: nsTypes, Local: string(response)}, ReferenceItemId: item}
	if note != "" {
		answer.Body = &Body{BodyType: BodyTypeText, Body: []byte(note)}
	}
	req := CreateItemRequest{MessageDisposition: disposition, Items: Items{Response: answer}}
	var env createItemIdEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	return env.Body.Response.Messages.Message.err()
}
