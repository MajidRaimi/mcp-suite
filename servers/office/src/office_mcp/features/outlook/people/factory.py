from __future__ import annotations

from office_mcp.features.outlook.driver import OutlookDriver
from office_mcp.features.outlook.people.contact_book import AxContactBook
from office_mcp.features.outlook.people.contacts import ContactService


def build_contacts(outlook: OutlookDriver) -> ContactService:
    gateway = outlook.gateway
    book = AxContactBook(outlook.app, gateway, lambda: gateway.main_probe().handle)
    return ContactService(book, outlook.scope, outlook.waiter)
