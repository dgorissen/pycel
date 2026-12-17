# -*- coding: UTF-8 -*-
#
# Copyright 2011-2019 by Dirk Gorissen, Stephen Rauch and Contributors
# All rights reserved.
# This file is part of the Pycel Library, Licensed under GPLv3 (the 'License')
# You may not use this work except in compliance with the License.
# You may obtain a copy of the Licence at:
#   https://www.gnu.org/licenses/gpl-3.0.en.html

import os
import sys
from pathlib import Path
from unittest import mock

import pytest
from docutils.core import publish_doctree
from docutils.nodes import system_message
from packaging.version import Version

import pycel

repo_root = Path(__file__).parents[1]


@pytest.fixture(scope='session')
def changes_rst():
    with open(repo_root / 'CHANGES.rst', 'r') as f:
        return f.readlines()


@pytest.fixture(scope='session')
def setup_py():
    with mock.patch('setuptools.setup'), mock.patch('setuptools.find_packages'):
        cwd = os.getcwd()
        os.chdir(repo_root)
        sys.path.insert(0, str(repo_root))
        try:
            import importlib.util
            spec = importlib.util.spec_from_file_location('setup', repo_root / 'setup.py')
            setup = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(setup)
            return setup
        finally:
            sys.path.pop(0)
            os.chdir(cwd)


def test_module_version():
    assert pycel.version.__version__ == pycel.__version__


def test_module_version_components():
    v = Version(pycel.__version__)

    # Release segment: always ints, e.g. (1, 2, 3)
    for n in v.release:
        assert isinstance(n, int)

    # Optional pre-release segment: ('a'|'b'|'rc', int), e.g. ('rc', 1)
    if v.pre is not None:
        tag, num = v.pre
        assert tag in ("a", "b", "rc")
        assert isinstance(num, int)


def test_docs_versions(changes_rst):
    doc_versions = [
        l1.split()[0].strip() for l1, l2 in zip(changes_rst, changes_rst[1:])
        if l2.startswith('===')
    ]

    for version in doc_versions:
        assert version[0] == '['
        assert version[-1] == ']'

    assert doc_versions[0] == '[unreleased]'
    assert pycel.version.__version__ == doc_versions[1][1:-1]

    for v1, v2 in zip(doc_versions[1:], doc_versions[2:]):
        assert Version(v1[1:-1]) > Version(v2[1:-1])


def test_binder_requirements(setup_py):
    binder_reqs_file = '../binder/requirements.txt'
    if os.path.exists(binder_reqs_file):
        with open(binder_reqs_file, 'r') as f:
            binder_reqs = sorted(line.strip() for line in f.readlines())

        setup_reqs = setup_py.setup.mock_calls[0][2]['install_requires']

        # the binder requirements also include the optional graphing libs
        assert binder_reqs == sorted(setup_reqs + ['matplotlib', 'pydot'])


def test_changes_rst(changes_rst, setup_py):
    def check_errors(document):
        return [
            message for message in document.findall(system_message)
            if message['level'] > 1
        ]

    settings = {'halt_level': 5, 'report_level': 5}
    assert not check_errors(publish_doctree(
        '\n'.join(changes_rst), settings_overrides=settings))
    assert not check_errors(publish_doctree(
        setup_py.long_description, settings_overrides=settings))
