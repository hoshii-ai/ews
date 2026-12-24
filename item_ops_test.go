package ews

import (
	"context"
	"encoding/base64"
	"errors"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

func TestMoveItem(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "move_item_ok.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	got, err := MoveItem(context.Background(), c, ItemId{Id: "AAMk1", ChangeKey: "CK1"}, FolderRef{Id: "AAFolder==", ChangeKey: "CKF"}, WithAnchorMailbox("a@example.com"))
	require.NoError(t, err)
	assert.Equal(t, &ItemId{Id: "AAMkNew==", ChangeKey: "CKNew"}, got)
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	golden(t, "move_item_request.golden.xml", bodyOf(t, (*bodies)[0], "MoveItem"))
	assert.Contains(t, (*bodies)[0], `ReturnNewItemIds="true"`)

	// distinguished destination
	_, err = MoveItem(context.Background(), c, ItemId{Id: "AAMk1"}, FolderRef{DistinguishedId: "deleteditems"})
	require.NoError(t, err)
	assert.Contains(t, (*bodies)[1], `<DistinguishedFolderId xmlns="http://schemas.microsoft.com/exchange/services/2006/types" Id="deleteditems">`)

	_, err = MoveItem(context.Background(), c, ItemId{}, FolderRef{Id: "x"})
	assert.Error(t, err)
	_, err = MoveItem(context.Background(), c, ItemId{Id: "x"}, FolderRef{})
	assert.Error(t, err)
}

func TestMoveItemSuccessWithoutNewId(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "move_item_no_id.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	got, err := MoveItem(context.Background(), c, ItemId{Id: "AAMk1"}, FolderRef{Id: "AAFolder=="})
	require.NoError(t, err)
	assert.Nil(t, got)
}

func TestMoveItemServerBusy(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "move_item_busy.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := MoveItem(context.Background(), c, ItemId{Id: "a"}, FolderRef{Id: "b"})
	var re *ResponseError
	require.True(t, errors.As(err, &re))
	assert.True(t, re.IsServerBusy())
	assert.Equal(t, 1000, re.BackOffMilliseconds)
}

func TestFindItemByInternetMessageID(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "find_msgid_match.xml")}, reply{200, fixture(t, "find_empty.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	items, err := FindItemByInternetMessageID(context.Background(), c, FolderRef{DistinguishedId: "inbox"}, "<a@x>")
	require.NoError(t, err)
	require.Len(t, items, 2)
	assert.Equal(t, "AAMk1", items[0].ItemId)
	assert.Equal(t, "AAMkInbox==", items[0].ParentFolderId)
	golden(t, "find_by_message_id_request.golden.xml", bodyOf(t, (*bodies)[0], "FindItem"))

	// zero matches is not an error
	items, err = FindItemByInternetMessageID(context.Background(), c, FolderRef{Id: "AAFolder=="}, "<none@x>")
	require.NoError(t, err)
	assert.Empty(t, items)

	_, err = FindItemByInternetMessageID(context.Background(), c, FolderRef{DistinguishedId: "inbox"}, "")
	assert.Error(t, err)
}

func TestFindItemsByInternetMessageID(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "find_msgid_many_folders.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	// The folder ids are requested after the distinguished folders, whatever the input order.
	res, err := FindItemsByInternetMessageID(context.Background(), c, []FolderRef{
		{Id: "AAGone=="}, {DistinguishedId: "inbox"}, {Id: "AAOrders=="},
	}, "<a@x>")
	require.NoError(t, err)
	require.Len(t, res, 3)

	assert.Equal(t, FolderRef{DistinguishedId: "inbox"}, res[0].Folder)
	assert.NoError(t, res[0].Err)
	assert.Empty(t, res[0].Items)

	assert.Equal(t, FolderRef{Id: "AAGone=="}, res[1].Folder)
	var re *ResponseError
	require.True(t, errors.As(res[1].Err, &re))
	assert.Equal(t, "ErrorFolderNotFound", re.Code)

	assert.Equal(t, FolderRef{Id: "AAOrders=="}, res[2].Folder)
	require.NoError(t, res[2].Err)
	require.Len(t, res[2].Items, 1)
	assert.Equal(t, "AAMk9", res[2].Items[0].ItemId)
	assert.Equal(t, "AAOrders==", res[2].Items[0].ParentFolderId)

	golden(t, "find_by_message_id_many_folders_request.golden.xml", bodyOf(t, (*bodies)[0], "FindItem"))
}

func TestFindItemsByInternetMessageIDReadsKindSentSubjectAndFrom(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "find_msgid_message_and_meeting.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	res, err := FindItemsByInternetMessageID(context.Background(), c, []FolderRef{{DistinguishedId: "inbox"}}, "<m@x>")
	require.NoError(t, err)
	require.Len(t, res, 1)
	require.NoError(t, res[0].Err)
	require.Len(t, res[0].Items, 2)

	msg, meeting := res[0].Items[0], res[0].Items[1]
	assert.Equal(t, "Message", msg.Kind)
	assert.Equal(t, time.Date(2024, 5, 1, 8, 59, 30, 0, time.UTC), msg.DateTimeSent)
	assert.Equal(t, time.Date(2024, 5, 1, 9, 0, 0, 0, time.UTC), msg.DateTimeReceived)
	assert.Equal(t, "Quarterly report", msg.Subject)
	assert.Equal(t, EmailAddress{Name: "Ann", EmailAddress: "ann@example.com"}, msg.From)

	assert.Equal(t, "MeetingRequest", meeting.Kind)
	assert.Equal(t, time.Date(2024, 5, 2, 7, 15, 0, 0, time.UTC), meeting.DateTimeSent)
	assert.Equal(t, "Planning", meeting.Subject)
	assert.Equal(t, EmailAddress{Name: "Bob", EmailAddress: "bob@example.com"}, meeting.From)
}

func TestFindItemsPageReadsDateTimeSentWhenRequested(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "find_msgid_message_and_meeting.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	page, err := FindItemsPage(context.Background(), c, FolderRef{DistinguishedId: "inbox"}, FindItemsOptions{AdditionalProperties: []string{"item:DateTimeSent"}})
	require.NoError(t, err)
	require.Len(t, page.Items, 2)
	assert.Equal(t, time.Date(2024, 5, 1, 8, 59, 30, 0, time.UTC), page.Items[0].DateTimeSent)
	assert.Contains(t, bodyOf(t, (*bodies)[0], "FindItem"), `FieldURI="item:DateTimeSent"`)
}

func TestFindItemsPageRejectsABadDateTimeSent(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "find_bad_date_time_sent.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := FindItemsPage(context.Background(), c, FolderRef{DistinguishedId: "inbox"}, FindItemsOptions{AdditionalProperties: []string{"item:DateTimeSent"}})
	require.Error(t, err)
	assert.Contains(t, err.Error(), "bad DateTimeSent")
}

func TestFindItemsByInternetMessageIDRejectsAResponseCountMismatch(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "find_msgid_match.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := FindItemsByInternetMessageID(context.Background(), c, []FolderRef{{DistinguishedId: "inbox"}, {Id: "AAOrders=="}}, "<a@x>")
	assert.Error(t, err)
}

func TestFindItemsByInternetMessageIDReturnsARequestLevelError(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "find_error_server_busy.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := FindItemsByInternetMessageID(context.Background(), c, []FolderRef{{DistinguishedId: "inbox"}, {Id: "AAOrders=="}}, "<a@x>")
	var re *ResponseError
	require.True(t, errors.As(err, &re), err)
	assert.True(t, re.IsServerBusy())
	assert.Greater(t, re.BackOffMilliseconds, 0)
}

func TestFindItemsByInternetMessageIDValidatesItsInput(t *testing.T) {
	c := NewContextClient("http://unused", "u", "p", nil)
	ctx := context.Background()
	_, err := FindItemsByInternetMessageID(ctx, c, []FolderRef{{DistinguishedId: "inbox"}}, "")
	assert.Error(t, err)
	_, err = FindItemsByInternetMessageID(ctx, c, nil, "<a@x>")
	assert.Error(t, err)
	_, err = FindItemsByInternetMessageID(ctx, c, []FolderRef{{}}, "<a@x>")
	assert.Error(t, err)
}

func TestSendMIME(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "create_item_mime_ok.xml")}, reply{200, fixture(t, "create_item_mime_noid.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	mime := []byte("Message-ID: <r1@example.com>\r\nIn-Reply-To: <a@x>\r\nReferences: <a@x>\r\nSubject: Re: hi\r\n\r\nthanks\r\n")
	id, err := SendMIME(context.Background(), c, mime, FolderRef{DistinguishedId: "sentitems"}, WithAnchorMailbox("a@example.com"))
	require.NoError(t, err)
	assert.Equal(t, &ItemId{Id: "AAMkSent==", ChangeKey: "CKS"}, id)
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	golden(t, "send_mime_request.golden.xml", bodyOf(t, (*bodies)[0], "CreateItem"))
	assert.Contains(t, (*bodies)[0], base64.StdEncoding.EncodeToString(mime))
	assert.Contains(t, (*bodies)[0], `MessageDisposition="SendAndSaveCopy"`)

	// no saveTo and no id in the response
	id, err = SendMIME(context.Background(), c, mime, FolderRef{})
	require.NoError(t, err)
	assert.Nil(t, id)
	assert.NotContains(t, (*bodies)[1], "SavedItemFolderId")

	_, err = SendMIME(context.Background(), c, nil, FolderRef{})
	assert.Error(t, err)
}

func TestGetItemContext(t *testing.T) {
	srv, reqs, _ := newServer(t, reply{200, fixture(t, "get_item_mime.xml")}, reply{200, fixture(t, "get_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	resp, err := GetItemContext(context.Background(), c, ItemId{Id: "AAMk1"}, GetItemRequestConfig{ItemShape: NewGetItemMimeShape()}, WithAnchorMailbox("a@example.com"))
	require.NoError(t, err)
	assert.NotNil(t, resp.ResponseMessages.GetItemResponseMessage.Items.Message[0].MimeContent)
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))

	_, err = GetItemContext(context.Background(), c, ItemId{Id: "AAMk1"}, GetItemRequestConfig{})
	var re *ResponseError
	require.True(t, errors.As(err, &re))
	assert.Equal(t, "ErrorAccessDenied", re.Code)
	assert.Equal(t, "Access is denied.", re.MessageText)
}

func TestUpdateItemContext(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "update_item_ok.xml")}, reply{200, fixture(t, "update_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	subject := "new"
	r := &UpdateItemRequest{
		MessageDisposition: MessageDispositionSaveOnly,
		ItemChanges: ItemChanges{ItemChange: []ItemChange{{
			ItemId: ItemId{Id: "AAMk1", ChangeKey: "CK1"},
			Updates: Updates{SetItemField: []SetItemField{{
				FieldURI: &FieldURI{FieldURI: "item:Subject"},
				Message:  &Message{Subject: &subject},
			}}},
		}}},
	}
	_, err := UpdateItemContext(context.Background(), c, r, WithAnchorMailbox("a@example.com"))
	require.NoError(t, err)
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	golden(t, "update_item_request.golden.xml", bodyOf(t, (*bodies)[0], "UpdateItem"))

	_, err = UpdateItemContext(context.Background(), c, r)
	var re *ResponseError
	require.True(t, errors.As(err, &re))
	assert.Equal(t, "ErrorAccessDenied", re.Code)
}

func TestSendItemChecksResponseClass(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "send_item_ok.xml")}, reply{200, fixture(t, "send_item_error.xml")}, reply{200, fixture(t, "send_item_error.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()

	require.NoError(t, SendItemContext(ctx, c, ItemId{Id: "AAMk1", ChangeKey: "CK1"}, true))
	golden(t, "send_item_request.golden.xml", bodyOf(t, (*bodies)[0], "SendItem"))

	var re *ResponseError
	err := SendItemContext(ctx, c, ItemId{Id: "AAMk1"}, true)
	require.True(t, errors.As(err, &re))
	assert.Equal(t, "ErrorItemNotFound", re.Code)

	// legacy SendItem used to swallow Error responses
	_, err = SendItem(c, ItemId{Id: "AAMk1"}, true)
	require.True(t, errors.As(err, &re))
	assert.Equal(t, "ErrorItemNotFound", re.Code)
}

func TestDeleteItem(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "delete_item_ok.xml")}, reply{200, fixture(t, "delete_item_second_missing.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	ctx := context.Background()

	require.NoError(t, DeleteItem(ctx, c, []ItemId{{Id: "AAMk1", ChangeKey: "CK1"}}, DeleteTypeHardDelete, WithAnchorMailbox("a@example.com")))
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	golden(t, "delete_item_request.golden.xml", bodyOf(t, (*bodies)[0], "DeleteItem"))

	// one response message per item: the second item's error is the result
	err := DeleteItem(ctx, c, []ItemId{{Id: "AAMk1"}, {Id: "AAMk2"}}, DeleteTypeMoveToDeletedItems)
	var re *ResponseError
	require.True(t, errors.As(err, &re))
	assert.Equal(t, "ErrorItemNotFound", re.Code)
	assert.Contains(t, (*bodies)[1], `DeleteType="MoveToDeletedItems"`)
	assert.Contains(t, (*bodies)[1], `Id="AAMk2"`)
}

func TestDeleteItemValidatesItsInput(t *testing.T) {
	c := NewContextClient("http://unused.invalid", "u", "p", nil)
	ctx := context.Background()
	assert.Error(t, DeleteItem(ctx, c, nil, DeleteTypeHardDelete))
	assert.Error(t, DeleteItem(ctx, c, []ItemId{{Id: "AAMk1"}, {}}, DeleteTypeHardDelete))
	assert.Error(t, DeleteItem(ctx, c, []ItemId{{Id: "AAMk1"}}, ""))
}

func TestFindItemsPageAssociated(t *testing.T) {
	srv, _, bodies := newServer(t, reply{200, fixture(t, "find_empty.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)
	_, err := FindItemsPage(context.Background(), c, FolderRef{DistinguishedId: "calendar"}, FindItemsOptions{Associated: true})
	require.NoError(t, err)
	assert.Contains(t, (*bodies)[0], `Traversal="Associated"`)
}
