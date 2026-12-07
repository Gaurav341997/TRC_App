import logging

import boto3
from botocore.config import Config
from botocore.exceptions import (
    ClientError,
    ConnectTimeoutError,
    EndpointConnectionError,
    ReadTimeoutError,
)
from django.conf import settings


logger = logging.getLogger(__name__)


def upload_to_s3(
    filename,
    file_content,
):
    """
    Upload a generated TRC CSV file to Amazon S3.

    Configuration is read from Django settings.

    Expected destination:

        s3://<bucket>/<prefix>/<filename>

    The on-premises TRC server connects through
    the configured Amazon S3 Interface VPC Endpoint.
    """

    # -----------------------------------------------------
    # Read configuration
    # -----------------------------------------------------

    aws_access_key = getattr(
        settings,
        "AWS_ACCESS_KEY_ID",
        "",
    ).strip()

    aws_secret_key = getattr(
        settings,
        "AWS_SECRET_ACCESS_KEY",
        "",
    ).strip()

    region = getattr(
        settings,
        "AWS_REGION",
        "ap-south-1",
    ).strip()

    bucket = getattr(
        settings,
        "S3_BUCKET_NAME",
        "",
    ).strip()

    prefix = getattr(
        settings,
        "S3_PREFIX",
        "Bulk_FD",
    ).strip().strip("/")

    endpoint_url = getattr(
        settings,
        "S3_ENDPOINT_URL",
        "",
    ).strip()

    # -----------------------------------------------------
    # Validate configuration
    # -----------------------------------------------------

    if not aws_access_key:
        logger.error(
            "[S3] AWS_ACCESS_KEY_ID "
            "is not configured."
        )
        return False

    if not aws_secret_key:
        logger.error(
            "[S3] AWS_SECRET_ACCESS_KEY "
            "is not configured."
        )
        return False

    if not region:
        logger.error(
            "[S3] AWS_REGION "
            "is not configured."
        )
        return False

    if not bucket:
        logger.error(
            "[S3] S3_BUCKET_NAME "
            "is not configured."
        )
        return False

    if not endpoint_url:
        logger.error(
            "[S3] S3_ENDPOINT_URL "
            "is not configured."
        )
        return False

    # -----------------------------------------------------
    # Build destination key
    # -----------------------------------------------------

    if prefix:
        object_key = f"{prefix}/{filename}"
    else:
        object_key = filename

    # -----------------------------------------------------
    # Convert content to bytes
    # -----------------------------------------------------

    if isinstance(file_content, str):
        body = file_content.encode("utf-8")
    elif isinstance(file_content, bytes):
        body = file_content
    else:
        body = str(file_content).encode("utf-8")

    # -----------------------------------------------------
    # Configure AWS SDK
    # -----------------------------------------------------

    config = Config(
        region_name=region,
        connect_timeout=10,
        read_timeout=30,
        retries={
            "max_attempts": 2,
            "mode": "standard",
        },
    )

    try:
        logger.info(
            "[S3] Starting upload. "
            "Bucket=%s Key=%s",
            bucket,
            object_key,
        )

        # -------------------------------------------------
        # Create S3 client
        # -------------------------------------------------

        s3_client = boto3.client(
            "s3",
            aws_access_key_id=aws_access_key,
            aws_secret_access_key=aws_secret_key,
            region_name=region,
            endpoint_url=endpoint_url,
            config=config,
        )

        # -------------------------------------------------
        # Upload object
        # -------------------------------------------------

        response = s3_client.put_object(
            Bucket=bucket,
            Key=object_key,
            Body=body,
            ContentType="text/csv",
        )

        # -------------------------------------------------
        # Validate response
        # -------------------------------------------------

        status_code = (
            response
            .get("ResponseMetadata", {})
            .get("HTTPStatusCode")
        )

        if status_code == 200:
            logger.info(
                "[S3 SUCCESS] "
                "Successfully uploaded %s "
                "to s3://%s/%s",
                filename,
                bucket,
                object_key,
            )
            return True

        logger.error(
            "[S3 ERROR] "
            "Unexpected HTTP status %s "
            "while uploading %s",
            status_code,
            filename,
        )
        return False

    # -----------------------------------------------------
    # AWS / IAM / BUCKET POLICY ERROR
    # -----------------------------------------------------

    except ClientError as exc:
        error = exc.response.get("Error", {})
        logger.error(
            "[S3 ERROR] "
            "AWS rejected upload of %s. "
            "Code=%s Message=%s",
            filename,
            error.get("Code"),
            error.get("Message"),
        )
        return False

    # -----------------------------------------------------
    # CONNECTION TIMEOUT
    # -----------------------------------------------------

    except ConnectTimeoutError as exc:
        logger.error(
            "[S3 ERROR] "
            "Connection timeout while "
            "uploading %s: %s",
            filename,
            exc,
        )
        return False

    # -----------------------------------------------------
    # READ TIMEOUT
    # -----------------------------------------------------

    except ReadTimeoutError as exc:
        logger.error(
            "[S3 ERROR] "
            "Read timeout while "
            "uploading %s: %s",
            filename,
            exc,
        )
        return False

    # -----------------------------------------------------
    # ENDPOINT ERROR
    # -----------------------------------------------------

    except EndpointConnectionError as exc:
        logger.error(
            "[S3 ERROR] "
            "Unable to connect to "
            "S3 endpoint while "
            "uploading %s: %s",
            filename,
            exc,
        )
        return False

    # -----------------------------------------------------
    # UNEXPECTED ERROR
    # -----------------------------------------------------

    except Exception as exc:
        logger.exception(
            "[S3 ERROR] "
            "Unexpected error while "
            "uploading %s: %s",
            filename,
            exc,
        )
        return False

