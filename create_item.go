package ews

import (
	"context"
	"encoding/xml"
	"slices"
	"strconv"
	"time"

	"github.com/pkg/errors"
)

type CreateItemRequest struct {
	XMLName                struct{}           `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItem"`
	MessageDisposition     MessageDisposition `xml:"MessageDisposition,attr,omitempty"`
	SendMeetingInvitations MeetingSendMode    `xml:"SendMeetingInvitations,attr,omitempty"`
	SavedItemFolderId      *SavedItemFolderId `xml:"http://schemas.microsoft.com/exchange/services/2006/messages SavedItemFolderId,omitempty"`
	Items                  Items              `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
}

func NewCreateItemRequest(item any, config CreateItemRequestConfig) (*CreateItemRequest, error) {
	switch item := item.(type) {
	case Message:
		return &CreateItemRequest{
			MessageDisposition: config.MessageDisposition,
			SavedItemFolderId:  config.SavedItemFolderId,
			Items: Items{
				Message: []Message{item},
			},
		}, nil
	case CalendarItem:
		return &CreateItemRequest{
			MessageDisposition: config.MessageDisposition,
			SavedItemFolderId:  config.SavedItemFolderId,
			Items: Items{
				CalendarItem: []CalendarItem{item},
			},
		}, nil
	}

	return nil, errors.New("invalid item type")
}

type Items struct {
	Message      []Message      `xml:"http://schemas.microsoft.com/exchange/services/2006/types Message"`
	CalendarItem []CalendarItem `xml:"http://schemas.microsoft.com/exchange/services/2006/types CalendarItem"`
	// Meeting messages extend Message in the EWS schema, so they decode into it.
	MeetingRequest      []Message `xml:"http://schemas.microsoft.com/exchange/services/2006/types MeetingRequest"`
	MeetingResponse     []Message `xml:"http://schemas.microsoft.com/exchange/services/2006/types MeetingResponse"`
	MeetingCancellation []Message `xml:"http://schemas.microsoft.com/exchange/services/2006/types MeetingCancellation"`
	// Response answers a meeting. Its XMLName is AcceptItem, TentativelyAcceptItem or DeclineItem.
	Response *ResponseItem
}

type ResponseItem struct {
	XMLName         xml.Name
	Body            *Body  `xml:"http://schemas.microsoft.com/exchange/services/2006/types Body,omitempty"`
	ReferenceItemId ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReferenceItemId"`
}

// Messages lists the message items, meeting messages included.
func (i Items) Messages() []Message {
	return slices.Concat(i.Message, i.MeetingRequest, i.MeetingResponse, i.MeetingCancellation)
}

type SavedItemFolderId struct {
	DistinguishedFolderId DistinguishedFolderId `xml:"http://schemas.microsoft.com/exchange/services/2006/types DistinguishedFolderId"`
}

type Message struct {
	MimeContent                  *MimeContent            `xml:"http://schemas.microsoft.com/exchange/services/2006/types MimeContent,omitempty"`
	ItemId                       *ItemId                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId,omitempty"`
	ParentFolderId               *ItemId                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ParentFolderId,omitempty"`
	Categories                   *Categories             `xml:"http://schemas.microsoft.com/exchange/services/2006/types Categories,omitempty"`
	ItemClass                    *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemClass,omitempty"`
	Subject                      *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types Subject,omitempty"`
	Sensitivity                  *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types Sensitivity,omitempty"` // TODO: enum
	Body                         *Body                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types Body,omitempty"`
	DateTimeReceived             *time.Time              `xml:"http://schemas.microsoft.com/exchange/services/2006/types DateTimeReceived,omitempty"`
	Size                         *int                    `xml:"http://schemas.microsoft.com/exchange/services/2006/types Size,omitempty"`
	Importance                   *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types Importance,omitempty"`
	IsSubmitted                  *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsSubmitted,omitempty"`
	IsDraft                      *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsDraft,omitempty"`
	IsFromMe                     *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsFromMe,omitempty"`
	IsResend                     *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsResend,omitempty"`
	IsUnmodified                 *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsUnmodified,omitempty"`
	InternetMessageHeaders       *InternetMessageHeaders `xml:"http://schemas.microsoft.com/exchange/services/2006/types InternetMessageHeaders,omitempty"`
	DateTimeSent                 *time.Time              `xml:"http://schemas.microsoft.com/exchange/services/2006/types DateTimeSent,omitempty"`
	DateTimeCreated              *time.Time              `xml:"http://schemas.microsoft.com/exchange/services/2006/types DateTimeCreated,omitempty"`
	ResponseObjects              *ResponseObjects        `xml:"http://schemas.microsoft.com/exchange/services/2006/types ResponseObjects,omitempty"`
	DisplayCc                    *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types DisplayCc,omitempty"`
	DisplayTo                    *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types DisplayTo,omitempty"`
	HasAttachments               *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types HasAttachments,omitempty"`
	Attachments                  *Attachments            `xml:"http://schemas.microsoft.com/exchange/services/2006/types Attachments,omitempty"`
	Culture                      *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types Culture,omitempty"`
	EffectiveRights              *EffectiveRights        `xml:"http://schemas.microsoft.com/exchange/services/2006/types EffectiveRights,omitempty"`
	LastModifiedName             *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types LastModifiedName,omitempty"`
	LastModifiedTime             *time.Time              `xml:"http://schemas.microsoft.com/exchange/services/2006/types LastModifiedTime,omitempty"`
	IsAssociated                 *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsAssociated,omitempty"`
	WebClientReadFormQueryString *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types WebClientReadFormQueryString,omitempty"`
	ConversationId               *ConversationId         `xml:"http://schemas.microsoft.com/exchange/services/2006/types ConversationId,omitempty"`
	Flag                         *Flag                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types Flag,omitempty"`
	InstanceKey                  *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types InstanceKey,omitempty"`
	EntityExtractionResult       *struct{}               `xml:"http://schemas.microsoft.com/exchange/services/2006/types EntityExtractionResult,omitempty"`
	Sender                       *OneMailbox             `xml:"http://schemas.microsoft.com/exchange/services/2006/types Sender,omitempty"`
	ToRecipients                 *XMailbox               `xml:"http://schemas.microsoft.com/exchange/services/2006/types ToRecipients,omitempty"`
	CcRecipients                 *XMailbox               `xml:"http://schemas.microsoft.com/exchange/services/2006/types CcRecipients,omitempty"`
	BccRecipients                *XMailbox               `xml:"http://schemas.microsoft.com/exchange/services/2006/types BccRecipients,omitempty"`
	IsReadReceiptRequested       *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsReadReceiptRequested,omitempty"`
	ConversationIndex            *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ConversationIndex,omitempty"`
	ConversationTopic            *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ConversationTopic,omitempty"`
	From                         *OneMailbox             `xml:"http://schemas.microsoft.com/exchange/services/2006/types From,omitempty"`
	InternetMessageId            *string                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types InternetMessageId,omitempty"`
	IsRead                       *bool                   `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsRead,omitempty"`
	ReceivedBy                   *OneMailbox             `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReceivedBy,omitempty"`
	ReceivedRepresenting         *OneMailbox             `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReceivedRepresenting,omitempty"`

	ExtendedProperties []ExtendedProperty `xml:"http://schemas.microsoft.com/exchange/services/2006/types ExtendedProperty,omitempty"`

	// Meeting messages also tell their calendar item, and whether a later message replaced them.
	AssociatedCalendarItemId *ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types AssociatedCalendarItemId,omitempty"`
	IsOutOfDate              bool    `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsOutOfDate,omitempty"`
}

func (m *Message) GetHeaders() (map[string]string, error) {
	headers := make(map[string]string)
	if m.InternetMessageHeaders == nil {
		return headers, errors.New("no internet message headers")
	}
	for _, header := range m.InternetMessageHeaders.InternetMessageHeader {
		headers[header.HeaderName] = header.Value
	}
	return headers, nil
}

type ExtendedProperty struct {
	ExtendedFieldURI *ExtendedFieldURI `xml:"http://schemas.microsoft.com/exchange/services/2006/types ExtendedFieldURI,omitempty"`
	FieldURI         *FieldURI         `xml:"http://schemas.microsoft.com/exchange/services/2006/types FieldURI,omitempty"`
	Value            *string           `xml:"http://schemas.microsoft.com/exchange/services/2006/types Value,omitempty"`
}

type Categories struct {
	String []string `xml:"http://schemas.microsoft.com/exchange/services/2006/types String"`
}

// CalendarItem is an Exchange calendar item. Requests send only the fields that are set.
type CalendarItem struct {
	ItemId                       *ItemId             `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId,omitempty"`
	Subject                      string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types Subject,omitempty"`
	Body                         *Body               `xml:"http://schemas.microsoft.com/exchange/services/2006/types Body,omitempty"`
	ReminderIsSet                bool                `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReminderIsSet,omitempty"`
	ReminderMinutesBeforeStart   int                 `xml:"http://schemas.microsoft.com/exchange/services/2006/types ReminderMinutesBeforeStart,omitempty"`
	ExtendedProperty             []ExtendedProperty  `xml:"http://schemas.microsoft.com/exchange/services/2006/types ExtendedProperty,omitempty"`
	WebClientReadFormQueryString string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types WebClientReadFormQueryString,omitempty"`
	UID                          string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types UID,omitempty"`
	Start                        *time.Time          `xml:"http://schemas.microsoft.com/exchange/services/2006/types Start,omitempty"`
	End                          *time.Time          `xml:"http://schemas.microsoft.com/exchange/services/2006/types End,omitempty"`
	IsAllDayEvent                *bool               `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsAllDayEvent,omitempty"`
	LegacyFreeBusyStatus         string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types LegacyFreeBusyStatus,omitempty"`
	Location                     string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types Location,omitempty"`
	IsCancelled                  bool                `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsCancelled,omitempty"`
	IsResponseRequested          bool                `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsResponseRequested,omitempty"`
	CalendarItemType             CalendarItemType    `xml:"http://schemas.microsoft.com/exchange/services/2006/types CalendarItemType,omitempty"`
	MyResponseType               ResponseType        `xml:"http://schemas.microsoft.com/exchange/services/2006/types MyResponseType,omitempty"`
	Organizer                    *Mailbox            `xml:"http://schemas.microsoft.com/exchange/services/2006/types Organizer>Mailbox,omitempty"`
	RequiredAttendees            Attendees           `xml:"http://schemas.microsoft.com/exchange/services/2006/types RequiredAttendees,omitempty"`
	OptionalAttendees            Attendees           `xml:"http://schemas.microsoft.com/exchange/services/2006/types OptionalAttendees,omitempty"`
	Resources                    Attendees           `xml:"http://schemas.microsoft.com/exchange/services/2006/types Resources,omitempty"`
	Recurrence                   *Recurrence         `xml:"http://schemas.microsoft.com/exchange/services/2006/types Recurrence,omitempty"`
	StartTimeZone                *TimeZoneDefinition `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartTimeZone,omitempty"`
	EndTimeZone                  *TimeZoneDefinition `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndTimeZone,omitempty"`
	JoinOnlineMeetingUrl         string              `xml:"http://schemas.microsoft.com/exchange/services/2006/types JoinOnlineMeetingUrl,omitempty"`
	IsOrganizer                  bool                `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsOrganizer,omitempty"`
}

const (
	BodyTypeHTML = "HTML"
	BodyTypeText = "Text"
)

type Body struct {
	BodyType string `xml:"BodyType,attr"`
	Body     []byte `xml:",chardata"`
}

type OneMailbox struct {
	Mailbox Mailbox `xml:"http://schemas.microsoft.com/exchange/services/2006/types Mailbox"`
}

type XMailbox struct {
	Mailbox []Mailbox `xml:"http://schemas.microsoft.com/exchange/services/2006/types Mailbox"`
}

type Mailbox struct {
	Name         string `xml:"http://schemas.microsoft.com/exchange/services/2006/types Name,omitempty"`
	EmailAddress string `xml:"http://schemas.microsoft.com/exchange/services/2006/types EmailAddress"`
}

type Attendee struct {
	Mailbox      Mailbox      `xml:"http://schemas.microsoft.com/exchange/services/2006/types Mailbox"`
	ResponseType ResponseType `xml:"http://schemas.microsoft.com/exchange/services/2006/types ResponseType,omitempty"`
}

// Attendees is a list of attendees that a request leaves out when it is empty.
type Attendees []Attendee

type attendeeList struct {
	Attendee []Attendee `xml:"http://schemas.microsoft.com/exchange/services/2006/types Attendee"`
}

func (a Attendees) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	return e.EncodeElement(attendeeList{a}, start)
}

func (a *Attendees) UnmarshalXML(d *xml.Decoder, start xml.StartElement) error {
	var list attendeeList
	err := d.DecodeElement(&list, &start)
	*a = list.Attendee
	return err
}

type createItemResponseBodyEnvelope struct {
	XMLName struct{}               `xml:"Envelope"`
	Body    createItemResponseBody `xml:"Body"`
}
type createItemResponseBody struct {
	CreateItemResponse CreateItemResponse `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponse"`
}

type CreateItemResponse struct {
	ResponseMessages ResponseMessages `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
}

type ResponseMessages struct {
	CreateItemResponseMessage Response `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponseMessage"`
}

type CreateItemRequestConfig struct {
	MessageDisposition MessageDisposition
	SavedItemFolderId  *SavedItemFolderId
}

// CreateMessageItem
// https://docs.microsoft.com/en-us/exchange/client-developer/web-service-reference/createitem-operation-email-message
func CreateMessageItem(c Client, message Message, config CreateItemRequestConfig) (*ItemId, error) {
	createItemRequest, err := NewCreateItemRequest(message, config)
	if err != nil {
		return nil, errors.Wrap(err, "failed to create create item request")
	}

	xmlBytes, err := xml.MarshalIndent(createItemRequest, "", "  ")
	if err != nil {
		return nil, err
	}

	bb, err := c.SendAndReceive(xmlBytes)
	if err != nil {
		return nil, err
	}

	var soapResp createItemResponseBodyEnvelope
	if err := xml.Unmarshal(bb, &soapResp); err != nil {
		return nil, err
	}

	resp := soapResp.Body.CreateItemResponse.ResponseMessages.CreateItemResponseMessage
	if resp.ResponseClass == ResponseClassError {
		return nil, errors.New(resp.MessageText)
	}

	messages := resp.Items.Message
	if len(messages) != 1 {
		return nil, errors.New("expected 1 message, got " + strconv.Itoa(len(messages)))
	}

	return messages[0].ItemId, nil
}

// CreateMessageItemContext is CreateMessageItem with a context and per-request
// options (e.g. WithAnchorMailbox). ResponseClass=Error is returned as
// *ResponseError.
func CreateMessageItemContext(ctx context.Context, c ContextClient, message Message, config CreateItemRequestConfig, opts ...RequestOption) (*ItemId, error) {
	req, err := NewCreateItemRequest(message, config)
	if err != nil {
		return nil, errors.Wrap(err, "failed to create create item request")
	}
	var env createItemContextEnvelope
	if err := call(ctx, c, req, &env, opts); err != nil {
		return nil, err
	}
	msg := env.Body.Response.Messages.Message
	if err := msg.err(); err != nil {
		return nil, err
	}
	if len(msg.Items.Message) != 1 {
		return nil, errors.New("expected 1 message, got " + strconv.Itoa(len(msg.Items.Message)))
	}
	return msg.Items.Message[0].ItemId, nil
}

type createItemContextEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message struct {
					responseMessage
					Items struct {
						Message []struct {
							ItemId *ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId"`
						} `xml:"http://schemas.microsoft.com/exchange/services/2006/types Message"`
					} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponse"`
	} `xml:"Body"`
}

// CreateCalendarItem
// https://docs.microsoft.com/en-us/exchange/client-developer/web-service-reference/createitem-operation-calendar-item
func CreateCalendarItem(c Client, calendarItem CalendarItem) error {
	createItemRequest, err := NewCreateItemRequest(calendarItem, CreateItemRequestConfig{
		MessageDisposition: MessageDispositionSendAndSaveCopy,
		SavedItemFolderId:  &SavedItemFolderId{DistinguishedFolderId{Id: "calendar"}},
	})
	if err != nil {
		return errors.Wrap(err, "failed to create create item request")
	}

	xmlBytes, err := xml.MarshalIndent(createItemRequest, "", "  ")
	if err != nil {
		return err
	}

	bb, err := c.SendAndReceive(xmlBytes)
	if err != nil {
		return err
	}

	var soapResp createItemResponseBodyEnvelope
	if err := xml.Unmarshal(bb, &soapResp); err != nil {
		return err
	}

	resp := soapResp.Body.CreateItemResponse.ResponseMessages.CreateItemResponseMessage
	if resp.ResponseClass == ResponseClassError {
		return errors.New(resp.MessageText)
	}

	return nil
}
