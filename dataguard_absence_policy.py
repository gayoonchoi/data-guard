# -*- coding: utf-8 -*-
"""Common evidence policy for previously excluded files, not a deletion engine.
Adapters identify physical files and validate their own project-specific scope.
The user attestation is required; absence alone is never proof of past deletion.
"""
from pathlib import PurePosixPath

CHECK = '기존 보완 상태 · 재검증 대상'
ABSENCE = '기존 파일 부재 · 재검증 대상'
ATTESTATION_LABEL = '기존 삭제·제외 내역을 확인했습니다.'
ATTESTATION_HELP = ('선택한 폴더가 정확하고 기존 제외 여부가 확실한 경우에만 체크하세요. '
                    '미발견만으로 삭제를 확정하지 않으며, 경로 불일치·중복·행 식별 오류는 보류합니다.')


def safe_reference(raw):
    """Only unambiguous relative file references; no traversal or glob patterns."""
    text = str(raw or '').strip().replace('\\', '/')
    if not text or any(ch in text for ch in '\x00\r\n:*?<>|"'):
        return None
    parts = text.split('/')
    if any(p in ('', '.', '..') or p != p.strip() for p in parts):
        return None
    path = PurePosixPath(text)
    return path if path.suffix and path.stem else None


def absence_evidence(*, physical_reference, no_candidate, scope_confirmed):
    """File identity + absence of original/revision candidates + verified search scope."""
    return bool(safe_reference(physical_reference) and no_candidate and scope_confirmed)


def can_verify_absence(*, attested, evidence):
    """Only previously excluded data attested by the operator may enter verification."""
    return bool(attested and evidence)


def combined_reference(name, folder=None):
    """Join the separately reported path, rejecting conflicting references."""
    name=str(name or '').strip().replace('\\','/')
    folder=str(folder or '').strip().replace('\\','/').rstrip('/')
    if not folder or not name:
        return name
    if '/' not in name:
        return folder+'/'+name
    parent=name.rsplit('/',1)[0]
    a,b=parent.casefold(),folder.casefold()
    if a==b or a.endswith('/'+b):
        return name
    if b.endswith('/'+a):
        return folder+'/'+name.rsplit('/',1)[-1]
    # Never silently prefer one of two contradictory reported paths.
    return ''
