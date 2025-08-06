from typing import Any
from dify_plugin import ToolProvider

class ApartmentManagerProvider(ToolProvider):
    def _validate_credentials(self, credentials: dict[str, Any]) -> None:
        """
        No credentials validation needed for this provider as it processes data locally.
        """
        pass
