package ews

import (
	"fmt"
	"strings"
	"time"
)

// ResponseType is the answer a calendar item shows for an attendee or for its owner.
type ResponseType string

const (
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

// TimeZoneDefinition is a Windows time zone, e.g. Id "W. Europe Standard Time".
type TimeZoneDefinition struct {
	Id string `xml:"Id,attr"`
}

// Recurrence is the pattern of a recurring series and the range of days it repeats in.
type Recurrence struct {
	Pattern RecurrencePattern
	Range   RecurrenceRange
}

// RecurrencePattern is a DailyRecurrence, WeeklyRecurrence, AbsoluteMonthlyRecurrence,
// RelativeMonthlyRecurrence or AbsoluteYearlyRecurrence.
type RecurrencePattern interface{ recurrencePattern() }

// RecurrenceRange is a NoEndRecurrence, EndDateRecurrence or NumberedRecurrence.
type RecurrenceRange interface{ recurrenceRange() }

type DailyRecurrence struct {
	XMLName  struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types DailyRecurrence"`
	Interval int      `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
}

type WeeklyRecurrence struct {
	XMLName        struct{}   `xml:"http://schemas.microsoft.com/exchange/services/2006/types WeeklyRecurrence"`
	Interval       int        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DaysOfWeek     DaysOfWeek `xml:"http://schemas.microsoft.com/exchange/services/2006/types DaysOfWeek"`
	FirstDayOfWeek string     `xml:"http://schemas.microsoft.com/exchange/services/2006/types FirstDayOfWeek,omitempty"`
}

type AbsoluteMonthlyRecurrence struct {
	XMLName    struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types AbsoluteMonthlyRecurrence"`
	Interval   int      `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DayOfMonth int      `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfMonth"`
}

// RelativeMonthlyRecurrence is e.g. "the second Tuesday every month":
// DaysOfWeek [Tuesday], DayOfWeekIndex Second.
type RelativeMonthlyRecurrence struct {
	XMLName        struct{}   `xml:"http://schemas.microsoft.com/exchange/services/2006/types RelativeMonthlyRecurrence"`
	Interval       int        `xml:"http://schemas.microsoft.com/exchange/services/2006/types Interval"`
	DaysOfWeek     DaysOfWeek `xml:"http://schemas.microsoft.com/exchange/services/2006/types DaysOfWeek"`
	DayOfWeekIndex string     `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfWeekIndex"`
}

type AbsoluteYearlyRecurrence struct {
	XMLName    struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types AbsoluteYearlyRecurrence"`
	DayOfMonth int      `xml:"http://schemas.microsoft.com/exchange/services/2006/types DayOfMonth"`
	Month      string   `xml:"http://schemas.microsoft.com/exchange/services/2006/types Month"`
}

type NoEndRecurrence struct {
	XMLName   struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types NoEndRecurrence"`
	StartDate Date     `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
}

type EndDateRecurrence struct {
	XMLName   struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndDateRecurrence"`
	StartDate Date     `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
	EndDate   Date     `xml:"http://schemas.microsoft.com/exchange/services/2006/types EndDate"`
}

type NumberedRecurrence struct {
	XMLName             struct{} `xml:"http://schemas.microsoft.com/exchange/services/2006/types NumberedRecurrence"`
	StartDate           Date     `xml:"http://schemas.microsoft.com/exchange/services/2006/types StartDate"`
	NumberOfOccurrences int      `xml:"http://schemas.microsoft.com/exchange/services/2006/types NumberOfOccurrences"`
}

func (DailyRecurrence) recurrencePattern()           {}
func (WeeklyRecurrence) recurrencePattern()          {}
func (AbsoluteMonthlyRecurrence) recurrencePattern() {}
func (RelativeMonthlyRecurrence) recurrencePattern() {}
func (AbsoluteYearlyRecurrence) recurrencePattern()  {}

func (NoEndRecurrence) recurrenceRange()    {}
func (EndDateRecurrence) recurrenceRange()  {}
func (NumberedRecurrence) recurrenceRange() {}

// DaysOfWeek is the space-separated EWS list, e.g. [Monday Wednesday].
type DaysOfWeek []string

func (d DaysOfWeek) MarshalText() ([]byte, error) {
	return []byte(strings.Join(d, " ")), nil
}

// Date is the calendar day of an xs:date.
type Date struct {
	Year  int
	Month time.Month
	Day   int
}

func (d Date) MarshalText() ([]byte, error) {
	return []byte(fmt.Sprintf("%04d-%02d-%02d", d.Year, d.Month, d.Day)), nil
}
