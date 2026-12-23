# -*- coding: utf-8 -*-
"""会话标题 OCR 变体的归并（避免按 chat_ref 绑定的查票状态被切裂）。"""
import unittest

from xiaoli_bot import AgentBot


class ChatNameVariantTest(unittest.TestCase):
    def setUp(self):
        self.b = AgentBot.__new__(AgentBot)
        self.b._chat_is_group = {
            "ニコチン": False,
            "图图、ニコチン": True,
        }

        class _Mem:
            memory_db = {}

        self.b._mem_store = _Mem()

    def test_missing_leading_char_maps_to_known_private_chat(self):
        self.assertEqual(
            self.b._resolve_chat_name_variant("コチン", False), "ニコチン")

    def test_group_flag_disambiguates_same_suffix(self):
        self.assertEqual(
            self.b._resolve_chat_name_variant("图图、コチン", True),
            "图图、ニコチン")

    def test_exact_known_name_unchanged(self):
        self.assertEqual(
            self.b._resolve_chat_name_variant("ニコチン", False), "ニコチン")

    def test_unknown_name_is_not_guessed(self):
        self.b._chat_is_group = {"张三": False, "李四": False}
        self.assertEqual(
            self.b._resolve_chat_name_variant("王五", False), "王五")


if __name__ == "__main__":
    unittest.main()
