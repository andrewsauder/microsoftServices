<?php

declare( strict_types=1 );

namespace andrewsauder\microsoftServices\tests\live;

use andrewsauder\microsoftServices\config;
use andrewsauder\microsoftServices\mail;
use andrewsauder\microsoftServices\mail\attachment;
use PHPUnit\Framework\Attributes\CoversNothing;
use PHPUnit\Framework\Attributes\Group;
use PHPUnit\Framework\Attributes\Test;
use PHPUnit\Framework\TestCase;

/**
 * Calls a real Microsoft 365 tenant with an application token. The default test run excludes this group. Run it
 * against a test mailbox only, never a production mailbox:
 *
 *   MS_TENANT=... MS_CLIENT_ID=... MS_CLIENT_SECRET=... MS_MAILBOX=... vendor/bin/phpunit --group live
 *
 * The app needs the application permission Mail.ReadWrite. A test whose environment variables are missing is
 * skipped. Run each test once per change. In a tenant where Exchange Online blocks createUploadSession
 * (ErrorApiQuarantined), the test that uses an upload session fails. The block covers the whole tenant, not this
 * app alone. See the attachment class.
 */
#[Group( 'live' )]
#[CoversNothing]
final class liveSmokeTest extends TestCase {

	private string $directory;


	protected function setUp(): void {
		$this->directory = sys_get_temp_dir() . '/liveSmokeTest-' . bin2hex( random_bytes( 6 ) );
		mkdir( $this->directory );
	}


	protected function tearDown(): void {
		foreach( glob( $this->directory . '/*' ) ?: [] as $file ) {
			unlink( $file );
		}
		rmdir( $this->directory );
	}


	private static function env( string $name ): string {
		$value = getenv( $name );
		if( $value===false || $value==='' ) {
			self::markTestSkipped( $name . ' is not set' );
		}

		return $value;
	}


	private static function config(): config {
		$config               = new config();
		$config->tenant       = self::env( 'MS_TENANT' );
		$config->clientId     = self::env( 'MS_CLIENT_ID' );
		$config->clientSecret = self::env( 'MS_CLIENT_SECRET' );
		$config->fromAddress  = self::env( 'MS_MAILBOX' );

		return $config;
	}


	private function file( string $name, int $size ): string {
		$path = $this->directory . '/' . $name;
		file_put_contents( $path, random_bytes( $size ) );

		return $path;
	}


	/**
	 * The largest file that goes in one POST: 3,145,727 bytes, which is 4,194,304 bytes (4 MiB) once base64
	 * encoded. Graph does not document its request size limit to the byte, so this test proves that a POST of
	 * that size works. The draft is never sent.
	 */
	#[Test]
	public function draftWithTheLargestFileThatIsPostedInOneRequest(): void {
		$this->draftWithOneAttachmentOf( attachment::UPLOAD_SESSION_MIN_BYTES - 1, false );
	}


	/** The smallest file that goes through an upload session: 3,145,728 bytes. The draft is never sent. */
	#[Test]
	public function draftWithTheSmallestFileThatUsesAnUploadSession(): void {
		$this->draftWithOneAttachmentOf( attachment::UPLOAD_SESSION_MIN_BYTES, true );
	}


	/**
	 * Create a draft with one attachment of $size bytes, check that Graph stored it, and delete the draft.
	 * createDraft() deletes the draft itself and throws when Graph refuses the attachment; the exception
	 * message carries the Graph error.
	 */
	private function draftWithOneAttachmentOf( int $size, bool $usesUploadSession ): void {
		$config = self::config();
		$path   = $this->file( 'boundary-' . $size . '.bin', $size );
		$this->assertSame( $usesUploadSession, attachment::fromFile( $path )->usesUploadSession() );

		$mail = new mail( $config );
		$mail->addAttachment( $path );
		$draft = $mail->createDraft( $config->fromAddress, 'microsoftServices live attachment boundary test', '<p>Draft with a ' . $size . ' byte attachment</p>', $config->fromAddress );

		$service = new mail( $config );
		try {
			$attachments = $service->getAttachments( $config->fromAddress, (string)$draft->getId() );
			$this->assertCount( 1, $attachments );
			$this->assertSame( 'boundary-' . $size . '.bin', $attachments[ 0 ]->getName() );
		}
		finally {
			$service->deleteMessage( $config->fromAddress, (string)$draft->getId() );
		}
	}

}
