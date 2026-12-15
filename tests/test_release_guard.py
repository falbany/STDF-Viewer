"""scripts.release_guard — which tags may be released (NG#3)."""

import pytest

from scripts import release_guard

NOT_AT_HEAD = "tag '{tag}' is not on the checked-out commit ({found}): fetch the full history, or move the tag"


@pytest.mark.parametrize("tag", ["V4.1.0", "v4.1", "v4.1.0-rc.1", "v4.1.0-ng.1", "4.1.0", "release", ""])
def test_anything_but_three_numbers_after_a_lower_case_v_is_refused(tag):
    assert release_guard.tagVersion(tag) is None


def test_a_plain_tag_gives_its_version():
    assert release_guard.tagVersion("v4.1.0") == "4.1.0"


def test_a_wrong_shape_is_reported_even_when_it_is_at_head():
    assert release_guard.guard("v4.1", "v4.1") == ["tag 'v4.1' is not v followed by three numbers, as in v4.1.0"]


def test_a_tag_not_on_the_checked_out_commit_is_refused():
    assert release_guard.guard("v4.1.0", "") == [NOT_AT_HEAD.format(tag="v4.1.0", found="found no tag")]


def test_another_tag_at_head_is_refused():
    assert release_guard.guard("v4.1.0", "v4.0.9") == [NOT_AT_HEAD.format(tag="v4.1.0", found="found 'v4.0.9'")]


def test_a_tag_at_head_passes():
    assert release_guard.guard("v4.1.0", "v4.1.0") == []
