"""Naming rules. PENDING: the rules will be taken from the original naming_builder.xlsx,
not from the prototype. Until then the engine refuses to build names."""


class RulesPending(RuntimeError):
    pass


def build_campaign_name(*_args, **_kwargs) -> str:
    raise RulesPending("Campaign name rules are waiting for the original workbook.")


def build_adset_name(*_args, **_kwargs) -> str:
    raise RulesPending("Ad set name rules are waiting for the original workbook.")


def build_ad_name(*_args, **_kwargs) -> str:
    raise RulesPending("Ad name rule is still to be confirmed.")
