package ews

import (
	"encoding/xml"
	"errors"
	"fmt"
	"strings"
	"time"
)

// ResponseType is an attendee's answer to a meeting.
type ResponseType string

const (
	ResponseTypeUnknown            ResponseType = "Unknown"
	ResponseTypeOrganizer          ResponseType = "Organizer"
	ResponseTypeTentative          ResponseType = "Tentative"
	ResponseTypeAccept             ResponseType = "Accept"
	ResponseTypeDecline            ResponseType = "Decline"
	ResponseTypeNoResponseReceived ResponseType = "NoResponseReceived"
)

// CalendarItemType tells a single event from the parts of a recurring series.
type CalendarItemType string

const (
	CalendarItemTypeSingle          CalendarItemType = "Single"
	CalendarItemTypeOccurrence      CalendarItemType = "Occurrence"
	CalendarItemTypeException       CalendarItemType = "Exception"
	CalendarItemTypeRecurringMaster CalendarItemType = "RecurringMaster"
)

type Sensitivity string

const (
	SensitivityNormal       Sensitivity = "Normal"
	SensitivityPersonal     Sensitivity = "Personal"
	SensitivityPrivate      Sensitivity = "Private"
	SensitivityConfidential Sensitivity = "Confidential"
)

type BodyType string

const (
	BodyTypeHTML BodyType = "HTML"
	BodyTypeText BodyType = "Text"
)

// EventBody is the body of a calendar event or of a meeting response.
type EventBody struct {
	Type    BodyType `xml:"BodyType,attr"`
	Content string   `xml:",chardata"`
}

func (b *EventBody) valid() bool {
	return b == nil || b.Type == BodyTypeHTML || b.Type == BodyTypeText
}

// EventMailbox is a person on a calendar event. RoutingType is SMTP, or EX
// when Email is an Exchange legacy DN. It may be left empty on input.
type EventMailbox struct {
	Name        string `xml:"http://schemas.microsoft.com/exchange/services/2006/types Name,omitempty"`
	Email       string `xml:"http://schemas.microsoft.com/exchange/services/2006/types EmailAddress"`
	RoutingType string `xml:"http://schemas.microsoft.com/exchange/services/2006/types RoutingType,omitempty"`
}

// EventAttendee is an attendee of a calendar event with their answer.
type EventAttendee struct {
	Mailbox      EventMailbox `xml:"http://schemas.microsoft.com/exchange/services/2006/types Mailbox"`
	ResponseType ResponseType `xml:"http://schemas.microsoft.com/exchange/services/2006/types ResponseType,omitempty"`
}

// EventTimeZone is a Windows time zone, e.g. Id "W. Europe Standard Time".
type EventTimeZone struct {
	Id   string `xml:"Id,attr"`
	Name string `xml:"Name,attr,omitempty"`
}

// CalendarEvent is a calendar item as GetCalendarEvents reads it.
// SeriesMasterId is set on an occurrence or exception.
type CalendarEvent struct {
	ItemId              ItemId
	SeriesMasterId      *ItemId
	CalendarItemType    CalendarItemType
	UID                 string
	Subject             string
	Body                EventBody
	Start               time.Time
	End                 time.Time
	StartTimeZone       EventTimeZone
	EndTimeZone         EventTimeZone
	IsAllDayEvent       bool
	Location            string
	Sensitivity         Sensitivity
	Organizer           EventMailbox
	RequiredAttendees   []EventAttendee
	OptionalAttendees   []EventAttendee
	IsOrganizer         bool
	MyResponseType      ResponseType
	IsResponseRequested bool
	IsCancelled         bool
	// JoinOnlineMeetingUrl and WebClientReadFormQueryString are empty when Exchange has none.
	JoinOnlineMeetingUrl         string
	WebClientReadFormQueryString string
	// PropertyValue is the value of the property GetCalendarEvents was asked for.
	PropertyValue string
}

// isOccurrence reports whether e is one occurrence of a series, changed or not.
func (e CalendarEvent) isOccurrence() bool {
	return e.CalendarItemType == CalendarItemTypeOccurrence || e.CalendarItemType == CalendarItemTypeException
}

// NamedProperty is a custom string property of the caller: Name in the
// property set PropertySetId, a GUID the caller owns.
type NamedProperty struct {
	PropertySetId string
	Name          string
}

func (p NamedProperty) isZero() bool { return p == NamedProperty{} }

func (p NamedProperty) named() bool { return p.PropertySetId != "" && p.Name != "" }

func (p NamedProperty) fieldURI() *ExtendedFieldURI {
	return &ExtendedFieldURI{PropertySetId: p.PropertySetId, PropertyName: p.Name, PropertyType: PropertyTypeString}
}

func (p NamedProperty) is(uri *ExtendedFieldURI) bool {
	return uri != nil && strings.EqualFold(uri.PropertySetId, p.PropertySetId) && uri.PropertyName == p.Name
}

// extendedProperty is the property with value, nil when neither is given.
func (p NamedProperty) extendedProperty(value string) ([]ExtendedProperty, error) {
	if p.isZero() && value == "" {
		return nil, nil
	}
	if !p.named() || value == "" {
		return nil, errors.New("a property needs a property set id, a name and a value")
	}
	return []ExtendedProperty{{ExtendedFieldURI: p.fieldURI(), Value: &value}}, nil
}

// Recurrence is the pattern of a recurring series. Exactly one of Daily to
// AbsoluteYearly is set, and one of NoEnd, EndDate and Numbered.
type Recurrence struct {
	Daily           *DailyRecurrence           `xml:"http://schemas.microsoft.com/exchange/services/2006/types DailyRecurrence"`
	Weekly          *WeeklyRecurrence          `xml:"http://schemas.microsoft.com/exchange/services/2006/types WeeklyRecurrence"`
	AbsoluteMonthly *AbsoluteMonthlyRecurrence `xml:"http://schemas.microsoft.com/exchange/services/2006/types AbsoluteMonthlyRecurrence"`
	RelativeMonthly *RelativeMonthlyRecurrence `xml:"http://schemas.microsoft.com/exchange/services/2006/types RelativeMonthlyRecurrence"`
	AbsoluteYearly  *AbsoluteYearlyRecurrence  `xml:"http://schemas.microsoft.com/exchange/services/2006/types AbsoluteYearlyRecurrence"`
	NoEnd           *NoEndRecurrence           `xml:"http://schemas.microsoft.com/exchange/services/2006/types NoEndRecurrence"`
	EndDate         *EndDateRecurrence         `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndDateRecurrence"`
	Numbered        *NumberedRecurrence        `xml:"http://schemas.microsoft.com/exchange/services/2006/types NumberedRecurrence"`
}

type DailyRecurrence struct {
	Interval int `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
}

type WeeklyRecurrence struct {
	Interval       int        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DaysOfWeek     DaysOfWeek `xml:"http://schemas.microsoft.com/exchange/services/2006/types DaysOfWeek"`
	FirstDayOfWeek string     `xml:"http://schemas.microsoft.com/exchange/services/2006/types FirstDayOfWeek,omitempty"`
}

type AbsoluteMonthlyRecurrence struct {
	Interval   int `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DayOfMonth int `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfMonth"`
}

// RelativeMonthlyRecurrence is e.g. "the second Tuesday every month":
// DaysOfWeek [Tuesday], DayOfWeekIndex Second.
type RelativeMonthlyRecurrence struct {
	Interval       int        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DaysOfWeek     DaysOfWeek `xml:"http://schemas.microsoft.com/exchange/services/2006/types DaysOfWeek"`
	DayOfWeekIndex string     `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfWeekIndex"`
}

type AbsoluteYearlyRecurrence struct {
	DayOfMonth int    `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfMonth"`
	Month      string `xml:"http://schemas.microsoft.com/exchange/services/2006/types Month"`
}

type NoEndRecurrence struct {
	StartDate Date `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
}

type EndDateRecurrence struct {
	StartDate Date `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
	EndDate   Date `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndDate"`
}

type NumberedRecurrence struct {
	StartDate           Date `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
	NumberOfOccurrences int  `xml:"http://schemas.microsoft.com/exchange/services/2006/types NumberOfOccurrences"`
}

// validate refuses what Exchange would: one pattern with an interval of at
// least one, the days of a weekly pattern, and one range with a start date.
func (r *Recurrence) validate() error {
	patterns, interval := 0, 1
	if r.Daily != nil {
		patterns, interval = patterns+1, r.Daily.Interval
	}
	if r.Weekly != nil {
		patterns, interval = patterns+1, r.Weekly.Interval
		if len(r.Weekly.DaysOfWeek) == 0 {
			return errors.New("a weekly recurrence needs days of the week")
		}
	}
	if r.AbsoluteMonthly != nil {
		patterns, interval = patterns+1, r.AbsoluteMonthly.Interval
	}
	if r.RelativeMonthly != nil {
		patterns, interval = patterns+1, r.RelativeMonthly.Interval
	}
	if r.AbsoluteYearly != nil {
		patterns++
	}
	if patterns != 1 {
		return errors.New("a recurrence needs exactly one pattern")
	}
	if interval < 1 {
		return errors.New("a recurrence needs an interval of at least one")
	}

	var starts []Date
	if r.NoEnd != nil {
		starts = append(starts, r.NoEnd.StartDate)
	}
	if r.EndDate != nil {
		starts = append(starts, r.EndDate.StartDate)
	}
	if r.Numbered != nil {
		starts = append(starts, r.Numbered.StartDate)
	}
	if len(starts) != 1 {
		return errors.New("a recurrence needs exactly one range")
	}
	if starts[0] == (Date{}) {
		return errors.New("a recurrence needs a start date")
	}
	return nil
}

// DaysOfWeek is the space-separated EWS list, e.g. [Monday Wednesday].
type DaysOfWeek []string

func (d *DaysOfWeek) UnmarshalText(b []byte) error {
	*d = strings.Fields(string(b))
	return nil
}

func (d DaysOfWeek) MarshalText() ([]byte, error) {
	return []byte(strings.Join(d, " ")), nil
}

// Date is the calendar day of an xs:date. Exchange may append the zone's UTC
// offset (2024-05-01-07:00). The day is the same in that zone, so it is dropped.
type Date struct {
	Year  int
	Month time.Month
	Day   int
}

func (d *Date) UnmarshalText(b []byte) error {
	s := strings.TrimSpace(string(b))
	if len(s) < len("2006-01-02") {
		return fmt.Errorf("ews: bad date %q", s)
	}
	day, err := time.Parse("2006-01-02", s[:10])
	if err != nil {
		return fmt.Errorf("ews: bad date %q: %w", s, err)
	}
	if zone := s[10:]; zone != "" && zone != "Z" {
		if _, err := time.Parse("-07:00", zone); err != nil {
			return fmt.Errorf("ews: bad date %q: %w", s, err)
		}
	}
	*d = Date{Year: day.Year(), Month: day.Month(), Day: day.Day()}
	return nil
}

func (d Date) MarshalText() ([]byte, error) {
	return []byte(fmt.Sprintf("%04d-%02d-%02d", d.Year, d.Month, d.Day)), nil
}

// calendarItemXML is a CalendarItem with its children in schema order, so requests marshal valid.
// It also reads meeting messages, and XMLName is then their element, e.g. MeetingRequest.
type calendarItemXML struct {
	XMLName                      xml.Name
	ItemId                       *ItemId            `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId,omitempty"`
	Subject                      string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types Subject,omitempty"`
	Sensitivity                  Sensitivity        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Sensitivity,omitempty"`
	Body                         *EventBody         `xml:"http://schemas.microsoft.com/exchange/services/2006/types Body,omitempty"`
	ExtendedProperty             []ExtendedProperty `xml:"http://schemas.microsoft.com/exchange/services/2006/types ExtendedProperty,omitempty"`
	WebClientReadFormQueryString string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types WebClientReadFormQueryString,omitempty"`
	AssociatedCalendarItemId     *ItemId            `xml:"http://schemas.microsoft.com/exchange/services/2006/types AssociatedCalendarItemId,omitempty"`
	IsOutOfDate                  bool               `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsOutOfDate,omitempty"`
	UID                          string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types UID,omitempty"`
	Start                        string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types Start,omitempty"`
	End                          string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types End,omitempty"`
	IsAllDayEvent                *bool              `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsAllDayEvent,omitempty"`
	Location                     string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types Location,omitempty"`
	IsCancelled                  bool               `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsCancelled,omitempty"`
	IsResponseRequested          bool               `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsResponseRequested,omitempty"`
	CalendarItemType             CalendarItemType   `xml:"http://schemas.microsoft.com/exchange/services/2006/types CalendarItemType,omitempty"`
	MyResponseType               ResponseType       `xml:"http://schemas.microsoft.com/exchange/services/2006/types MyResponseType,omitempty"`
	Organizer                    *organizerXML      `xml:"http://schemas.microsoft.com/exchange/services/2006/types Organizer,omitempty"`
	RequiredAttendees            *attendeesXML      `xml:"http://schemas.microsoft.com/exchange/services/2006/types RequiredAttendees,omitempty"`
	OptionalAttendees            *attendeesXML      `xml:"http://schemas.microsoft.com/exchange/services/2006/types OptionalAttendees,omitempty"`
	Recurrence                   *Recurrence        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Recurrence,omitempty"`
	StartTimeZone                *EventTimeZone     `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartTimeZone,omitempty"`
	EndTimeZone                  *EventTimeZone     `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndTimeZone,omitempty"`
	JoinOnlineMeetingUrl         string             `xml:"http://schemas.microsoft.com/exchange/services/2006/types JoinOnlineMeetingUrl,omitempty"`
	IsOrganizer                  bool               `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsOrganizer,omitempty"`
}

type organizerXML struct {
	Mailbox EventMailbox `xml:"http://schemas.microsoft.com/exchange/services/2006/types Mailbox"`
}

type attendeesXML struct {
	Attendee []EventAttendee `xml:"http://schemas.microsoft.com/exchange/services/2006/types Attendee"`
}

func newAttendees(people []EventMailbox) *attendeesXML {
	if len(people) == 0 {
		return nil
	}
	a := &attendeesXML{}
	for _, p := range people {
		a.Attendee = append(a.Attendee, EventAttendee{Mailbox: p})
	}
	return a
}

func (a *attendeesXML) list() []EventAttendee {
	if a == nil {
		return nil
	}
	return a.Attendee
}

func (x calendarItemXML) event(property NamedProperty) (CalendarEvent, error) {
	ev := CalendarEvent{
		CalendarItemType:             x.CalendarItemType,
		UID:                          x.UID,
		Subject:                      x.Subject,
		IsAllDayEvent:                x.IsAllDayEvent != nil && *x.IsAllDayEvent,
		Location:                     x.Location,
		Sensitivity:                  x.Sensitivity,
		RequiredAttendees:            x.RequiredAttendees.list(),
		OptionalAttendees:            x.OptionalAttendees.list(),
		IsOrganizer:                  x.IsOrganizer,
		MyResponseType:               x.MyResponseType,
		IsResponseRequested:          x.IsResponseRequested,
		IsCancelled:                  x.IsCancelled,
		JoinOnlineMeetingUrl:         x.JoinOnlineMeetingUrl,
		WebClientReadFormQueryString: x.WebClientReadFormQueryString,
	}
	if x.ItemId != nil {
		ev.ItemId = *x.ItemId
	}
	if x.Body != nil {
		ev.Body = *x.Body
	}
	if x.StartTimeZone != nil {
		ev.StartTimeZone = *x.StartTimeZone
	}
	if x.EndTimeZone != nil {
		ev.EndTimeZone = *x.EndTimeZone
	}
	if x.Organizer != nil {
		ev.Organizer = x.Organizer.Mailbox
	}
	for _, p := range x.ExtendedProperty {
		if property.is(p.ExtendedFieldURI) && p.Value != nil {
			ev.PropertyValue = *p.Value
		}
	}
	var err error
	if ev.Start, err = parseItemTime(ev.ItemId, "Start", x.Start); err != nil {
		return CalendarEvent{}, err
	}
	if ev.End, err = parseItemTime(ev.ItemId, "End", x.End); err != nil {
		return CalendarEvent{}, err
	}
	return ev, nil
}

// parseItemTime parses an xs:dateTime of the item. Empty is the zero time.
func parseItemTime(item ItemId, field, s string) (time.Time, error) {
	if s == "" {
		return time.Time{}, nil
	}
	t, err := time.Parse(time.RFC3339, s)
	if err != nil {
		return time.Time{}, fmt.Errorf("ews: calendar item %s: bad %s %q: %w", item.Id, field, s, err)
	}
	return t, nil
}

func formatItemTime(t time.Time) string {
	return t.UTC().Format(time.RFC3339)
}
