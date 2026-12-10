"""
TLS certificate verification that works behind corporate HTTPS inspection.

Corporate networks (e.g. Zscaler) re-sign HTTPS traffic with a company root
certificate that Windows trusts but Python's bundled list (certifi) does not,
which shows up as "CERTIFICATE_VERIFY_FAILED: unable to get local issuer
certificate". Instead of disabling verification, every HTTPS/SMTP connection
uses one SSL context that trusts:

  1. SUREPREP_CA_BUNDLE (a .pem file), if set - for unusual setups, or
  2. the operating-system certificate store via the `truststore` package
     (Windows certificate store - the same trust as Edge/Chrome), or
  3. Python's default context (also loads the Windows store) if truststore is missing.

Certificates and host names are always verified.
"""

from __future__ import annotations

import logging
import os
import ssl
from functools import lru_cache

logger = logging.getLogger(__name__)


@lru_cache(maxsize=1)
def ssl_context() -> ssl.SSLContext:
    bundle = os.environ.get("SUREPREP_CA_BUNDLE", "").strip()
    if bundle:
        context = ssl.create_default_context(cafile=bundle)
        source = f"CA bundle {bundle}"
    else:
        try:
            import truststore

            context = truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
            source = "the operating-system certificate store (truststore)"
        except ImportError:
            context = ssl.create_default_context()
            source = "Python's default certificates (install 'truststore' to use the Windows store)"
    logger.info("TLS: verifying certificates with %s", source)
    return context
