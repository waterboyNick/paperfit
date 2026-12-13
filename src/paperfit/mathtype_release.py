"""Single stdlib-only release identity for generation and offline delivery.

The digest belongs to the exact wheel uploaded by the protected PyPI workflow,
not a separate CI build of the same source.
"""
PACKAGE = "academic-mathtype-engine"
VERSION = "1.1.0"
WHEEL = "academic_mathtype_engine-1.1.0-py3-none-any.whl"
WHEEL_SHA256 = "223edbeddc8090a2eea7606a9c6fa96943e851b1354bbdc973f48c4c388bbe0e"
RELEASE_COMMIT = "73e1facd1c1da40d22367b72ac7d5220d0d45f30"
PUBLISH_RUN = 47815763543
