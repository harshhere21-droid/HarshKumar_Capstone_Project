import unittest
from unittest.mock import Mock, patch

from rag_mail import group_conversations, order_messages, search_mail


class MailOrderingTests(unittest.TestCase):
    def test_orders_messages_oldest_first_and_keeps_stable_ties(self):
        messages = [
            {"id": "late", "receivedDateTime": "2025-02-02T10:00:00Z"},
            {"id": "first", "receivedDateTime": "2025-02-01T10:00:00Z"},
            {"id": "tie", "receivedDateTime": "2025-02-01T10:00:00Z"},
        ]

        self.assertEqual(
            [message["id"] for message in order_messages(messages)],
            ["first", "tie", "late"],
        )

    def test_groups_by_conversation_and_sorts_each_thread(self):
        messages = [
            {"id": "b-late", "conversationId": "b", "receivedDateTime": "2025-02-02T10:00:00Z"},
            {"id": "a", "conversationId": "a", "receivedDateTime": "2025-02-03T10:00:00Z"},
            {"id": "b-first", "conversationId": "b", "receivedDateTime": "2025-02-01T10:00:00Z"},
        ]

        grouped = group_conversations(messages)

        self.assertEqual(
            [message["id"] for message in grouped["b"]],
            ["b-first", "b-late"],
        )
        self.assertEqual([message["id"] for message in grouped["a"]], ["a"])

    def test_rejects_empty_keyword_before_network_request(self):
        with patch("rag_mail.requests.get") as get:
            with self.assertRaisesRegex(ValueError, "keyword"):
                search_mail("token", "   ")
        get.assert_not_called()

    def test_search_follows_graph_pages_then_orders_results(self):
        first_page = Mock(
            ok=True,
            json=Mock(
                return_value={
                    "value": [
                        {"id": "later", "receivedDateTime": "2025-02-02T10:00:00Z"}
                    ],
                    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skip=1",
                }
            ),
        )
        second_page = Mock(
            ok=True,
            json=Mock(
                return_value={
                    "value": [
                        {"id": "earlier", "receivedDateTime": "2025-02-01T10:00:00Z"}
                    ]
                }
            ),
        )

        with patch("rag_mail.requests.get", side_effect=[first_page, second_page]) as get:
            messages = search_mail("token", "launch", max_results=2)

        self.assertEqual([message["id"] for message in messages], ["earlier", "later"])
        self.assertEqual(get.call_count, 2)


if __name__ == "__main__":
    unittest.main()
