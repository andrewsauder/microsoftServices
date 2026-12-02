<?php

namespace andrewsauder\microsoftServices\mail;

use andrewsauder\microsoftServices\exceptions\serviceException;
use GuzzleHttp\Psr7\Utils;
use Microsoft\Graph\Generated\Models\AttachmentItem;
use Microsoft\Graph\Generated\Models\AttachmentType;
use Microsoft\Graph\Generated\Models\FileAttachment;
use Microsoft\Graph\Generated\Users\Item\Messages\Item\Attachments\CreateUploadSession\CreateUploadSessionPostRequestBody;


/**
 * One file that a message attaches. mail::addAttachment() creates it; mail::createDraft() and mail::send()
 * read it. The file content is read only when a request needs it, so a queued attachment costs no memory.
 *
 * Graph offers two ways to attach a file to a draft message, and the size of the file picks the way:
 * - a single POST of the base64 content, for a file under 3 MiB (3,145,728 bytes)
 * - an upload session, for a file from 3 MiB to 150 MiB, which takes the raw bytes in ranges of at most 4 MiB
 *
 * The line between the two ways is the Graph minimum for an upload session, not a guess about the request size
 * limit. Graph refuses an upload session for a smaller file with ErrorAttachmentSizeShouldNotBeLessThanMinimumSize.
 *
 * Exchange Online can block createUploadSession for a whole tenant with ErrorApiQuarantined (HTTP 500,
 * ActionBlockedException). The block affects every app and every mailbox in the tenant. It does not depend on
 * the request history of the app. It occurred in a GCC tenant from December 2026, and in education tenants in
 * April 2025. The library then throws a serviceException, and mail::createDraft() deletes the draft.
 *
 * A caller that must deliver its attachments can keep each file under UPLOAD_SESSION_MIN_BYTES. Then the library
 * sends no upload session. attachment::fromFile( $path )->usesUploadSession() tells the caller the route before
 * the send.
 *
 * @see https://learn.microsoft.com/graph/outlook-large-attachments
 */
final class attachment {

	/**
	 * The smallest file Graph accepts through an upload session: 3 MiB. A smaller file goes in one POST.
	 *
	 * Graph documents the minimum as "3 MB", and Microsoft's samples use 3 x 1024 x 1024 bytes as the line. The
	 * library uses 3 MiB because it meets the documented minimum under either meaning of "MB". The live test
	 * POSTed a 3,145,727 byte file with success.
	 */
	public const UPLOAD_SESSION_MIN_BYTES = 3 * 1024 * 1024;

	/**
	 * The largest file this library POSTs in one request: one byte under UPLOAD_SESSION_MIN_BYTES.
	 *
	 * @deprecated Use UPLOAD_SESSION_MIN_BYTES. A file goes through an upload session when its size is at least
	 *             UPLOAD_SESSION_MIN_BYTES. Before v1.6.1 and v2.0.2 this constant was 3,000,000. A file from
	 *             3,000,001 bytes to 3 MiB then went to an upload session, under the documented minimum when
	 *             "MB" means MiB.
	 */
	public const INLINE_MAX_BYTES = self::UPLOAD_SESSION_MIN_BYTES - 1;

	/** The largest file Graph accepts through an upload session */
	public const UPLOAD_SESSION_MAX_BYTES = 150 * 1024 * 1024;

	/** Bytes sent in each upload session PUT. Graph asks for at most 4 MB; 10 x 320 KiB stays under it. */
	public const CHUNK_BYTES = 10 * 320 * 1024;

	public readonly string $path;

	public readonly string $name;

	public readonly string $contentType;

	public readonly int $size;


	public function __construct( string $path, string $name, string $contentType, int $size ) {
		$this->path        = $path;
		$this->name        = $name;
		$this->contentType = $contentType;
		$this->size        = $size;
	}


	/**
	 * @throws \andrewsauder\microsoftServices\exceptions\serviceException 500 when the file does not exist or cannot be read, 400 when it is larger than Graph accepts
	 */
	public static function fromFile( string $filePath ): self {
		if( !is_file( $filePath ) || !is_readable( $filePath ) ) {
			throw new serviceException( 'File does not exist', 500 );
		}

		$size = filesize( $filePath );
		if( $size===false ) {
			throw new serviceException( 'Unable to read the size of ' . basename( $filePath ), 500 );
		}
		if( $size>self::UPLOAD_SESSION_MAX_BYTES ) {
			throw new serviceException( basename( $filePath ) . ' is larger than the 150 MB Graph accepts for one attachment', 400 );
		}

		$contentType = mime_content_type( $filePath );

		return new self( $filePath, basename( $filePath ), $contentType===false ? 'application/octet-stream' : $contentType, $size );
	}


	/** True when the file is large enough for an upload session. A smaller file goes in one POST. */
	public function usesUploadSession(): bool {
		return $this->size>=self::UPLOAD_SESSION_MIN_BYTES;
	}


	/**
	 * The fileAttachment resource with the base64 content, for a POST to a message's attachments or for
	 * the attachments list of a sendMail request.
	 *
	 * The SDK writes contentBytes to the JSON as it is, so the stream holds the base64 text, not the raw bytes.
	 *
	 * @throws \andrewsauder\microsoftServices\exceptions\serviceException 500 when the file cannot be read
	 */
	public function toFileAttachment(): FileAttachment {
		$contents = @file_get_contents( $this->path );
		if( $contents===false ) {
			throw new serviceException( 'Unable to read the attachment ' . $this->name, 500 );
		}

		$fileAttachment = new FileAttachment();
		$fileAttachment->setName( $this->name );
		$fileAttachment->setContentType( $this->contentType );
		$fileAttachment->setContentBytes( Utils::streamFor( base64_encode( $contents ) ) );

		return $fileAttachment;
	}


	/** The request body of createUploadSession for a message attachment */
	public function toUploadSessionRequestBody(): CreateUploadSessionPostRequestBody {
		$attachmentItem = new AttachmentItem();
		$attachmentItem->setAttachmentType( new AttachmentType( AttachmentType::FILE ) );
		$attachmentItem->setName( $this->name );
		$attachmentItem->setSize( $this->size );
		$attachmentItem->setContentType( $this->contentType );

		$requestBody = new CreateUploadSessionPostRequestBody();
		$requestBody->setAttachmentItem( $attachmentItem );

		return $requestBody;
	}


	/**
	 * The byte ranges an upload session PUTs, in order. Each range is inclusive at both ends, the way the
	 * Content-Range header states it.
	 *
	 * @return array<int, array{0: int, 1: int}> [ first byte, last byte ] pairs
	 */
	public static function byteRanges( int $size, int $chunkBytes = self::CHUNK_BYTES ): array {
		if( $size<=0 || $chunkBytes<=0 ) {
			return [];
		}

		$ranges = [];
		for( $start = 0; $start<$size; $start += $chunkBytes ) {
			$ranges[] = [ $start, min( $start + $chunkBytes, $size ) - 1 ];
		}

		return $ranges;
	}


	/** The Content-Range header value for one range of a file of $size bytes */
	public static function contentRange( int $first, int $last, int $size ): string {
		return 'bytes ' . $first . '-' . $last . '/' . $size;
	}

}
