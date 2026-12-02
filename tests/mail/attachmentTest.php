<?php

declare( strict_types=1 );

namespace andrewsauder\microsoftServices\tests\mail;

use andrewsauder\microsoftServices\exceptions\serviceException;
use andrewsauder\microsoftServices\mail\attachment;
use Microsoft\Kiota\Abstractions\Serialization\Parsable;
use Microsoft\Kiota\Serialization\Json\JsonSerializationWriter;
use PHPUnit\Framework\Attributes\CoversClass;
use PHPUnit\Framework\Attributes\Test;
use PHPUnit\Framework\TestCase;

#[CoversClass( attachment::class )]
final class attachmentTest extends TestCase {

	private string $directory;


	protected function setUp(): void {
		$this->directory = sys_get_temp_dir() . '/attachmentTest-' . bin2hex( random_bytes( 6 ) );
		mkdir( $this->directory );
	}


	protected function tearDown(): void {
		foreach( glob( $this->directory . '/*' ) ?: [] as $file ) {
			unlink( $file );
		}
		rmdir( $this->directory );
	}


	#[Test]
	public function fromFileReadsTheNameTypeAndSize(): void {
		$path = $this->directory . '/notes.txt';
		file_put_contents( $path, 'hello world' );

		$attachment = attachment::fromFile( $path );

		$this->assertSame( $path, $attachment->path );
		$this->assertSame( 'notes.txt', $attachment->name );
		$this->assertSame( 'text/plain', $attachment->contentType );
		$this->assertSame( 11, $attachment->size );
	}


	#[Test]
	public function fromFileRejectsAMissingFile(): void {
		$this->expectException( serviceException::class );
		$this->expectExceptionCode( 500 );

		attachment::fromFile( $this->directory . '/missing.pdf' );
	}


	#[Test]
	public function fromFileRejectsAFileLargerThanAnUploadSessionAccepts(): void {
		$path   = $this->directory . '/huge.bin';
		$handle = fopen( $path, 'wb' );
		ftruncate( $handle, attachment::UPLOAD_SESSION_MAX_BYTES + 1 );
		fclose( $handle );

		$this->expectException( serviceException::class );
		$this->expectExceptionCode( 400 );

		attachment::fromFile( $path );
	}


	#[Test]
	public function aFileUnderTheUploadSessionMinimumIsPostedAndALargerOneUsesAnUploadSession(): void {
		$this->assertSame( 3_145_728, attachment::UPLOAD_SESSION_MIN_BYTES );
		$this->assertFalse( ( new attachment( '/x', 'x', 'application/pdf', 1 ) )->usesUploadSession() );
		$this->assertFalse( ( new attachment( '/x', 'x', 'application/pdf', attachment::UPLOAD_SESSION_MIN_BYTES - 1 ) )->usesUploadSession() );
		$this->assertTrue( ( new attachment( '/x', 'x', 'application/pdf', attachment::UPLOAD_SESSION_MIN_BYTES ) )->usesUploadSession() );
	}


	/** INLINE_MAX_BYTES stays for callers that read it. It must agree with usesUploadSession(). */
	#[Test]
	public function theDeprecatedInlineLimitIsTheLargestFileThatIsPosted(): void {
		$this->assertSame( attachment::UPLOAD_SESSION_MIN_BYTES - 1, attachment::INLINE_MAX_BYTES );
		$this->assertFalse( ( new attachment( '/x', 'x', 'application/pdf', attachment::INLINE_MAX_BYTES ) )->usesUploadSession() );
		$this->assertTrue( ( new attachment( '/x', 'x', 'application/pdf', attachment::INLINE_MAX_BYTES + 1 ) )->usesUploadSession() );
	}


	/**
	 * IMG_1696.jpeg, 3,117,056 bytes. Under the old 3,000,000 byte line it went to an upload session, which failed
	 * with ErrorApiQuarantined because of a block on the whole tenant. Under 3 MiB, it now goes in one POST.
	 */
	#[Test]
	public function aFileBetweenThreeMillionBytesAndThreeMebibytesIsPosted(): void {
		$this->assertFalse( ( new attachment( '/x', 'IMG_1696.jpeg', 'image/jpeg', 3_117_056 ) )->usesUploadSession() );
		$this->assertFalse( ( new attachment( '/x', 'x', 'image/jpeg', 3_000_001 ) )->usesUploadSession() );
	}


	/**
	 * The largest POSTed file, 3,145,727 bytes, is exactly 4 MiB once base64 encoded, so no POST is larger than
	 * that. Graph does not document its request limit to the byte. The live test
	 * draftWithTheLargestFileThatIsPostedInOneRequest() proves that Graph accepts this POST.
	 */
	#[Test]
	public function anInlineFileIsAtMostFourMebibytesOnceEncoded(): void {
		$this->assertSame( 4 * 1024 * 1024, strlen( base64_encode( str_repeat( "\0", attachment::UPLOAD_SESSION_MIN_BYTES - 1 ) ) ) );
	}


	#[Test]
	public function eachUploadRangeStaysUnderFourMegabytes(): void {
		$this->assertLessThan( 4 * 1024 * 1024, attachment::CHUNK_BYTES );
	}


	#[Test]
	public function fileAttachmentSerializesTheBase64Content(): void {
		$path = $this->directory . '/report.pdf';
		file_put_contents( $path, 'pdf bytes' );

		$body = self::toJson( attachment::fromFile( $path )->toFileAttachment() );

		$this->assertSame( '#microsoft.graph.fileAttachment', $body[ '@odata.type' ] );
		$this->assertSame( 'report.pdf', $body[ 'name' ] );
		$this->assertSame( base64_encode( 'pdf bytes' ), $body[ 'contentBytes' ] );
	}


	#[Test]
	public function uploadSessionRequestBodyDescribesTheFile(): void {
		$body = self::toJson( ( new attachment( '/tmp/scan.pdf', 'scan.pdf', 'application/pdf', 5_000_000 ) )->toUploadSessionRequestBody() );

		$this->assertSame( [
			'AttachmentItem' => [
				'attachmentType' => 'file',
				'contentType'    => 'application/pdf',
				'name'           => 'scan.pdf',
				'size'           => 5_000_000
			]
		], self::sortKeys( $body ) );
	}


	/** The JSON that the SDK sends for a request body */
	private static function toJson( Parsable $body ): array {
		$writer = new JsonSerializationWriter();
		$writer->writeObjectValue( null, $body );

		return json_decode( $writer->getSerializedContent()->getContents(), true, 512, JSON_THROW_ON_ERROR );
	}


	private static function sortKeys( array $value ): array {
		ksort( $value );
		foreach( $value as $key => $item ) {
			if( is_array( $item ) ) {
				$value[ $key ] = self::sortKeys( $item );
			}
		}

		return $value;
	}


	#[Test]
	public function byteRangesCoverTheFileInOrderWithoutGapsOrOverlap(): void {
		$this->assertSame( [ [ 0, 3 ], [ 4, 7 ], [ 8, 9 ] ], attachment::byteRanges( 10, 4 ) );
		$this->assertSame( [ [ 0, 3 ], [ 4, 7 ] ], attachment::byteRanges( 8, 4 ) );
		$this->assertSame( [ [ 0, 0 ] ], attachment::byteRanges( 1, 4 ) );
		$this->assertSame( [], attachment::byteRanges( 0, 4 ) );
	}


	#[Test]
	public function byteRangesForARealFileEndOnItsLastByte(): void {
		$size   = 7_500_000;
		$ranges = attachment::byteRanges( $size );

		$this->assertSame( 0, $ranges[ 0 ][ 0 ] );
		$this->assertSame( $size - 1, $ranges[ count( $ranges ) - 1 ][ 1 ] );
		$this->assertCount( (int)ceil( $size / attachment::CHUNK_BYTES ), $ranges );
	}


	#[Test]
	public function contentRangeUsesTheInclusiveGraphFormat(): void {
		$this->assertSame( 'bytes 0-3276799/7500000', attachment::contentRange( 0, 3_276_799, 7_500_000 ) );
	}

}
