package ews

import (
	"context"
	"encoding/base64"
	"encoding/xml"
	"errors"
)

// --- MoveItem ---

type moveItemRequest struct {
	XMLName xml.Name `xml:"http://schemas.microsoft.com/exchange/services/2006/messages MoveItem"`
	// ReturnNewItemIds asks for the moved item's new id; without it Exchange 2013+
	// answers Success with an empty Items element.
	ReturnNewItemIds bool       `xml:"ReturnNewItemIds,attr"`
	ToFolderId       folderRefs `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ToFolderId"`
	ItemIds          ItemIds    `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemIds"`
}

type moveItemEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message struct {
					responseMessage
					Items struct {
						Item []struct {
							ItemId ItemId `xml:"http://schemas.microsoft.com/exchange/services/2006/types ItemId"`
						} `xml:",any"`
					} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages MoveItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages MoveItemResponse"`
	} `xml:"Body"`
}

// MoveItem moves an item to another folder and returns the item's new id and
// change key. to is a FolderRef with either a DistinguishedId or an Id.
// A successful move is never an error: when the server reports no new id
// (older servers, some cross-mailbox moves) the result is (nil, nil).
func MoveItem(ctx context.Context, c ContextClient, item ItemId, to FolderRef, opts ...RequestOption) (*ItemId, error) {
	if item.Id == "" {
		return nil, errors.New("ews: MoveItem needs an item id")
	}
	if to.isZero() {
		return nil, errors.New("ews: MoveItem needs a destination folder")
	}
	req := moveItemRequest{
		ReturnNewItemIds: true,
		ToFolderId:       newFolderRefs([]FolderRef{to}),
		ItemIds:          ItemIds{ItemId: []ItemId{item}},
	}
	var env moveItemEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return nil, err
	}
	msg := env.Body.Response.Messages.Message
	if err := msg.err(); err != nil {
		return nil, err
	}
	if len(msg.Items.Item) == 0 || msg.Items.Item[0].ItemId.Id == "" {
		return nil, nil
	}
	moved := msg.Items.Item[0].ItemId
	return &moved, nil
}

// --- DeleteItem ---

// DeleteType says what DeleteItem does with the items.
type DeleteType string

const (
	// DeleteTypeHardDelete removes the items permanently.
	DeleteTypeHardDelete DeleteType = "HardDelete"
	// DeleteTypeSoftDelete moves the items to the dumpster, when it is enabled.
	DeleteTypeSoftDelete DeleteType = "SoftDelete"
	// DeleteTypeMoveToDeletedItems moves the items to the Deleted Items folder.
	DeleteTypeMoveToDeletedItems DeleteType = "MoveToDeletedItems"
)

type deleteItemRequest struct {
	XMLName                  xml.Name        `xml:"http://schemas.microsoft.com/exchange/services/2006/messages DeleteItem"`
	DeleteType               DeleteType      `xml:"DeleteType,attr"`
	SendMeetingCancellations MeetingSendMode `xml:"SendMeetingCancellations,attr,omitempty"`
	ItemIds                  ItemIds         `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ItemIds"`
}

type deleteItemEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message []responseMessage `xml:"http://schemas.microsoft.com/exchange/services/2006/messages DeleteItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages DeleteItemResponse"`
	} `xml:"Body"`
}

// err returns the first response message that is an error.
func (env *deleteItemEnvelope) err() error {
	for _, msg := range env.Body.Response.Messages.Message {
		if err := msg.err(); err != nil {
			return err
		}
	}
	return nil
}

// DeleteItem deletes items. It does not set SendMeetingCancellations or
// AffectedTaskOccurrences, which the server requires for calendar items and
// tasks, so it serves messages and other plain items. The server answers one
// response message per item, in request order; the first one that is an error
// is returned as *ResponseError, and the items before it are deleted.
func DeleteItem(ctx context.Context, c ContextClient, items []ItemId, deleteType DeleteType, opts ...RequestOption) error {
	if len(items) == 0 {
		return errors.New("ews: DeleteItem needs an item id")
	}
	for _, item := range items {
		if item.Id == "" {
			return errors.New("ews: DeleteItem needs non-empty item ids")
		}
	}
	if deleteType == "" {
		return errors.New("ews: DeleteItem needs a delete type")
	}
	req := deleteItemRequest{DeleteType: deleteType, ItemIds: ItemIds{ItemId: items}}
	var env deleteItemEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	return env.err()
}

// --- FindItemByInternetMessageID ---

// FindItemByInternetMessageID looks up items in folder whose Internet
// Message-ID equals id (as stored, normally including the angle brackets).
// No match is not an error: the result is empty.
func FindItemByInternetMessageID(ctx context.Context, c ContextClient, folder FolderRef, id string, opts ...RequestOption) ([]FoundItem, error) {
	if id == "" {
		return nil, errors.New("ews: FindItemByInternetMessageID needs a message id")
	}
	res, err := FindItemsPage(ctx, c, folder, FindItemsOptions{Restriction: internetMessageIDRestriction(id)}, opts...)
	if err != nil {
		return nil, err
	}
	return res.Items, nil
}

// --- FindItemsByInternetMessageID ---

// FolderItems is one folder's result of FindItemsByInternetMessageID. Err is
// that folder's own response error (e.g. ErrorFolderNotFound); the other
// folders are still answered.
type FolderItems struct {
	Folder FolderRef
	Items  []FoundItem
	Err    error
}

// FindItemsByInternetMessageID looks up id in every folder with one FindItem
// request. FindItem has no Deep traversal, but it takes several parent folders
// and answers one response message per folder. The result follows the
// serialized request order, which lists distinguished folders before folder ids.
// Each FoundItem also carries DateTimeSent, Subject and From.
func FindItemsByInternetMessageID(ctx context.Context, c ContextClient, folders []FolderRef, id string, opts ...RequestOption) ([]FolderItems, error) {
	if id == "" {
		return nil, errors.New("ews: FindItemsByInternetMessageID needs a message id")
	}
	for _, f := range folders {
		if f.isZero() {
			return nil, errors.New("ews: FindItemsByInternetMessageID needs non-empty folders")
		}
	}
	if len(folders) == 0 {
		return nil, errors.New("ews: FindItemsByInternetMessageID needs a folder")
	}
	refs := newFolderRefs(folders)
	// The responses follow the serialized order, so read it back from refs rather than assume it.
	ordered := make([]FolderRef, 0, len(folders))
	for _, d := range refs.DistinguishedFolderId {
		ordered = append(ordered, FolderRef{DistinguishedId: d.Id})
	}
	for _, f := range refs.FolderId {
		ordered = append(ordered, FolderRef{Id: f.Id, ChangeKey: f.ChangeKey})
	}

	req := findItemsPageRequest{
		Traversal: string(FindItemTraversalShallow),
		ItemShape: ItemShape{BaseShape: BaseShapeIdOnly, AdditionalProperties: &AdditionalProperties{FieldURI: []FieldURI{
			{FieldURI: "item:DateTimeReceived"},
			{FieldURI: "item:ParentFolderId"},
			{FieldURI: "message:InternetMessageId"},
			{FieldURI: "item:DateTimeSent"},
			{FieldURI: "item:Subject"},
			{FieldURI: "message:From"},
		}}},
		View:            &indexedPageItemView{MaxEntriesReturned: defaultFindItemsPage, BasePoint: "Beginning"},
		Restriction:     internetMessageIDRestriction(id),
		ParentFolderIds: refs,
	}
	var env findItemsPageEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return nil, err
	}
	msgs := env.Body.Response.Messages.Message
	if err := checkFolderResponses(msgs, len(ordered)); err != nil {
		return nil, err
	}

	res := make([]FolderItems, len(ordered))
	for i, msg := range msgs {
		res[i].Folder = ordered[i]
		if err := msg.err(); err != nil {
			res[i].Err = err
			continue
		}
		items, err := msg.foundItems()
		if err != nil {
			return nil, err
		}
		res[i].Items = items
	}
	return res, nil
}

func internetMessageIDRestriction(id string) *Restriction {
	return &Restriction{IsEqualTo: &IsEqualTo{
		ExtendedFieldURI:   &ExtendedFieldURI{PropertyTag: PropertyTagInternetMessageId, PropertyType: PropertyTypeString},
		FieldURIOrConstant: &FieldURIOrConstant{Constant: &Constant{Value: id}},
	}}
}

// --- SendMIME ---

type sendMIMERequest struct {
	XMLName            xml.Name           `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItem"`
	MessageDisposition MessageDisposition `xml:"MessageDisposition,attr"`
	SavedItemFolderId  *folderRefs        `xml:"http://schemas.microsoft.com/exchange/services/2006/messages SavedItemFolderId,omitempty"`
	Items              struct {
		Message struct {
			MimeContent MimeContent `xml:"http://schemas.microsoft.com/exchange/services/2006/types MimeContent"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/types Message"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages Items"`
}

type createItemIdEnvelope struct {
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
				} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages CreateItemResponse"`
	} `xml:"Body"`
}

// SendMIME sends a complete RFC 5322 message (headers, body and attachments)
// as is, so headers such as Message-ID, In-Reply-To and References are
// carried in the MIME stream, and saves a copy in saveTo (SendAndSaveCopy).
// A zero saveTo lets the server pick the Sent Items folder. The returned
// ItemId is the saved copy, or nil when the server does not report one.
func SendMIME(ctx context.Context, c ContextClient, mime []byte, saveTo FolderRef, opts ...RequestOption) (*ItemId, error) {
	if len(mime) == 0 {
		return nil, errors.New("ews: SendMIME needs a MIME message")
	}
	req := sendMIMERequest{MessageDisposition: MessageDispositionSendAndSaveCopy}
	req.Items.Message.MimeContent = MimeContent{CharacterSet: "UTF-8", Value: base64.StdEncoding.EncodeToString(mime)}
	if !saveTo.isZero() {
		refs := newFolderRefs([]FolderRef{saveTo})
		req.SavedItemFolderId = &refs
	}
	var env createItemIdEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return nil, err
	}
	msg := env.Body.Response.Messages.Message
	if err := msg.err(); err != nil {
		return nil, err
	}
	if len(msg.Items.Item) > 0 {
		return msg.Items.Item[0].ItemId, nil
	}
	return nil, nil
}
