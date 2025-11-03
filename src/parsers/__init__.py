"""Parsers for different receipt/invoice types"""
from .generic_parser import GenericParser
from .didi_parser import DidiParser
from .yuedao_parser import YueDaoParser
from .coffee_parser import CoffeeParser
from .mobile_parser import MobileParser

__all__ = [
    'GenericParser',
    'DidiParser',
    'YueDaoParser',
    'CoffeeParser',
    'MobileParser'
]


