package ews

import (
	"context"
	"encoding/xml"
	"errors"
)

type applyConversationActionRequest struct {
	XMLName             xml.Name `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ApplyConversationAction"`
	ConversationActions struct {
		ConversationAction []conversationAction `xml:"http://schemas.microsoft.com/exchange/services/2006/types ConversationAction"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ConversationActions"`
}

// conversationAction keeps the schema's element order.
type conversationAction struct {
	Action         string `xml:"http://schemas.microsoft.com/exchange/services/2006/types Action"`
	ConversationId struct {
		Id string `xml:"Id,attr"`
	} `xml:"http://schemas.microsoft.com/exchange/services/2006/types ConversationId"`
	ContextFolderId      folderRefs `xml:"http://schemas.microsoft.com/exchange/services/2006/types ContextFolderId"`
	IsRead               bool       `xml:"http://schemas.microsoft.com/exchange/services/2006/types IsRead"`
	SuppressReadReceipts bool       `xml:"http://schemas.microsoft.com/exchange/services/2006/types SuppressReadReceipts"`
}

type applyConversationActionEnvelope struct {
	Body struct {
		Response struct {
			Messages struct {
				Message []responseMessage `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ApplyConversationActionResponseMessage"`
			} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ResponseMessages"`
		} `xml:"http://schemas.microsoft.com/exchange/services/2006/messages ApplyConversationActionResponse"`
	} `xml:"Body"`
}

// SetConversationReadState marks every item of the conversation in folder read or unread, with one request.
// It never sends read receipts. It needs Exchange 2013 or later.
func SetConversationReadState(
	ctx context.Context,
	c ContextClient,
	conversationID string,
	folder FolderRef,
	read bool,
	opts ...RequestOption,
) error {
	if conversationID == "" || folder.isZero() {
		return errors.New("ews: SetConversationReadState needs a conversation id and a folder")
	}
	action := conversationAction{
		Action:               "SetReadState",
		ContextFolderId:      newFolderRefs([]FolderRef{folder}),
		IsRead:               read,
		SuppressReadReceipts: true,
	}
	action.ConversationId.Id = conversationID

	var req applyConversationActionRequest
	req.ConversationActions.ConversationAction = []conversationAction{action}

	var env applyConversationActionEnvelope
	if err := call(ctx, c, &req, &env, opts); err != nil {
		return err
	}
	msgs := env.Body.Response.Messages.Message
	if len(msgs) == 0 {
		return errors.New("ews: ApplyConversationAction response has no message")
	}
	return msgs[0].err()
}
