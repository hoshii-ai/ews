package ews

import (
	"context"
	"errors"
	"testing"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

func TestSetConversationReadState(t *testing.T) {
	srv, reqs, bodies := newServer(t, reply{200, fixture(t, "apply_conversation_action_ok.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)

	err := SetConversationReadState(context.Background(), c, "AAQkConv=", FolderRef{DistinguishedId: "inbox"}, true, WithAnchorMailbox("a@example.com"))

	require.NoError(t, err)
	assert.Equal(t, "a@example.com", (*reqs)[0].Header.Get("X-AnchorMailbox"))
	golden(t, "apply_conversation_action_request.golden.xml", bodyOf(t, (*bodies)[0], "ApplyConversationAction"))
}

func TestSetConversationReadStateReturnsTheResponseError(t *testing.T) {
	srv, _, _ := newServer(t, reply{200, fixture(t, "apply_conversation_action_busy.xml")})
	c := NewContextClient(srv.URL, "u", "p", nil)

	err := SetConversationReadState(context.Background(), c, "AAQkConv=", FolderRef{DistinguishedId: "inbox"}, false)

	var re *ResponseError
	require.True(t, errors.As(err, &re))
	assert.True(t, re.IsServerBusy())
}

func TestSetConversationReadStateValidatesInput(t *testing.T) {
	c := NewContextClient("http://unused", "u", "p", nil)
	ctx := context.Background()

	assert.Error(t, SetConversationReadState(ctx, c, "", FolderRef{DistinguishedId: "inbox"}, true))
	assert.Error(t, SetConversationReadState(ctx, c, "AAQkConv=", FolderRef{}, true))
}
