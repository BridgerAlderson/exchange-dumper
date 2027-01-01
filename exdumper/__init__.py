"""ExDumper - Exchange Server attack-surface framework.

A complete, real-protocol offensive toolkit for Microsoft Exchange Server
engagements: reconnaissance, credential attacks, CVE exploitation, NTLM
coercion/relay and post-exploitation.

The package is intentionally dependency-light: everything speaks the real
protocols (EWS SOAP, ECP DDI, MAPI/HTTP, ActiveSync, SMTP, WSMan/PSRP,
MS-NLMP) instead of shelling out to other tools.
"""

__version__ = "2.0.0"
__author__ = "BridgerAlderson"

BANNER = r"""
   ______            ____
  / ____/  ______   / __ \__  ______ ___  ____  ___  _____
 / __/ | |/_/ __ \ / / / / / / / __ `__ \/ __ \/ _ \/ ___/
/ /____>  </ /_/ // /_/ / /_/ / / / / / / /_/ /  __/ /
\____/_/|_/ .___//_____/\__,_/_/ /_/ /_/ .___/\___/_/
         /_/                          /_/
"""

__all__ = ["__version__", "BANNER"]
