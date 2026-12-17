<?php

declare( strict_types=1 );

namespace andrewsauder\microsoftServices\tests;

use andrewsauder\microsoftServices\components\envelope;
use andrewsauder\microsoftServices\exceptions\serviceException;
use andrewsauder\microsoftServices\files;
use andrewsauder\microsoftServices\mail\attachment;
use andrewsauder\microsoftServices\tests\support\graphTestCase;
use andrewsauder\microsoftServices\tests\support\testFiles;
use Microsoft\Graph\Generated\Models\DriveItem;
use PHPUnit\Framework\Attributes\CoversClass;
use PHPUnit\Framework\Attributes\Test;

#[CoversClass( files::class )]
final class filesTest extends graphTestCase {

	private const DRIVE = self::GRAPH . '/drives/drive-1';

	private string $directory;


	protected function setUp(): void {
		parent::setUp();
		$this->directory = sys_get_temp_dir() . '/filesTest-' . bin2hex( random_bytes( 6 ) );
		mkdir( $this->directory );
	}


	protected function tearDown(): void {
		$items = new \RecursiveIteratorIterator( new \RecursiveDirectoryIterator( $this->directory, \FilesystemIterator::SKIP_DOTS ), \RecursiveIteratorIterator::CHILD_FIRST );
		foreach( $items as $item ) {
			$item->isDir() ? rmdir( $item->getPathname() ) : unlink( $item->getPathname() );
		}
		rmdir( $this->directory );
		parent::tearDown();
	}


	private function files(): testFiles {
		return new testFiles( self::config(), self::TOKEN, 'Projects' );
	}


	private function file( string $name, int $size ): string {
		$path = $this->directory . '/' . $name;
		file_put_contents( $path, str_repeat( 'a', $size ) );

		return $path;
	}


	#[Test]
	public function listEncodesEachPathSegmentAndRecursesIntoFolders(): void {
		$this->queueJson( [ 'value' => [
			[ 'id' => 'folder-1', 'name' => 'Sub folder', 'folder' => [ 'childCount' => 1 ] ],
			[ 'id' => 'file-1', 'name' => 'a.txt', 'file' => [ 'mimeType' => 'text/plain' ] ],
		] ] );
		$this->queueJson( [ 'value' => [ [ 'id' => 'file-2', 'name' => 'b.txt' ] ] ] );

		$items = $this->files()->list( [ '2021-0001', 'Building 1' ] );

		$this->assertRequestCount( 2 );
		$this->assertSame( self::DRIVE . '/root:/Projects/2021-0001/Building%201:/children', $this->path( 0 ) );
		$this->assertSame( self::DRIVE . '/root:/Projects/2021-0001/Building%201/Sub%20folder:/children', $this->path( 1 ) );
		$this->assertSame( 'Bearer ' . self::TOKEN, $this->request( 0 )->getHeaderLine( 'Authorization' ) );

		$this->assertCount( 2, $items );
		$this->assertSame( 'b.txt', $items[ 0 ]->getChildren()[ 0 ]->getName() );
		$this->assertNull( $items[ 1 ]->getChildren() );
	}


	#[Test]
	public function listFollowsEveryNextLink(): void {
		$this->queueJson( [
			'value'           => [ [ 'id' => 'file-1', 'name' => 'a.txt' ] ],
			'@odata.nextLink' => self::DRIVE . '/items/root/children?$skiptoken=2'
		] );
		$this->queueJson( [ 'value' => [ [ 'id' => 'file-2', 'name' => 'b.txt' ] ] ] );

		$items = $this->files()->listById( 'root' );

		$this->assertSame( self::DRIVE . '/items/root/children', $this->path( 0 ) );
		$this->assertSame( [ 'a.txt', 'b.txt' ], array_map( static fn( DriveItem $item ) => $item->getName(), $items ) );
	}


	#[Test]
	public function listOfAFolderThatDoesNotExistIsEmpty(): void {
		$this->queueError( 404, 'itemNotFound', 'The resource could not be found.' );
		$this->expectErrorLog();

		$this->assertSame( [], $this->files()->list( [ 'missing' ] ) );
	}


	#[Test]
	public function getDriveItemOfAnEmptyPathIsTheDriveRoot(): void {
		$this->queueJson( [ 'id' => 'root-id', 'name' => 'root' ] );

		$item = $this->files()->getDriveItem( [] );

		$this->assertSame( self::DRIVE . '/root', $this->path( 0 ) );
		$this->assertSame( 'root-id', $item->getId() );
	}


	#[Test]
	public function uploadPutsASmallFileInOneRequest(): void {
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'test.txt' ], 201 );

		$upload = $this->files()->upload( $this->file( 'test.txt', 12 ), 'test.txt', [ 'a b' ], 'rename' );

		$this->assertSame( [], $upload->errors );
		$this->assertSame( 'file-1', $upload->files[ 0 ]->getId() );
		$this->assertSame( 'PUT', $this->request( 0 )->getMethod() );
		$this->assertSame( self::DRIVE . '/root:/Projects/a%20b/test.txt:/content', $this->path( 0 ) );
		$this->assertSame( [ '@microsoft.graph.conflictBehavior' => 'rename' ], $this->query( 0 ) );
		$this->assertSame( str_repeat( 'a', 12 ), (string)$this->request( 0 )->getBody() );
	}


	#[Test]
	public function uploadSendsALargeFileThroughAnUploadSession(): void {
		$size = files::SIMPLE_UPLOAD_MAX_BYTES + 1;

		$this->queueJson( [ 'id' => 'folder-a', 'name' => 'a', 'folder' => [ 'childCount' => 0 ] ] );
		$this->queueJson( [ 'uploadUrl' => 'https://contoso.sharepoint.com/upload/1', 'nextExpectedRanges' => [ '0-' ] ] );
		$this->queueJson( [ 'nextExpectedRanges' => [ attachment::CHUNK_BYTES . '-' ] ], 202 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ], 201 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ] );

		$upload = $this->files()->upload( $this->file( 'big.bin', $size ), 'big.bin', [ 'a' ] );

		$this->assertSame( [], $upload->errors );
		$this->assertRequestCount( 5 );

		$this->assertSame( 'GET', $this->request( 0 )->getMethod() );
		$this->assertSame( self::DRIVE . '/root:/Projects/a:', $this->path( 0 ) );

		$this->assertSame( 'POST', $this->request( 1 )->getMethod() );
		$this->assertSame( self::DRIVE . '/items/folder-a:/big.bin:/createUploadSession', $this->path( 1 ), 'The documented form for a new file' );
		$this->assertSame( [ 'item' => [ '@microsoft.graph.conflictBehavior' => 'replace' ] ], $this->jsonBody( 1 ), 'The item holds the conflict behavior only, as in the Graph SDK samples' );

		$this->assertSame( 'https://contoso.sharepoint.com/upload/1', (string)$this->request( 2 )->getUri() );
		$this->assertFalse( $this->request( 2 )->hasHeader( 'Authorization' ), 'The upload URL carries its own token' );
		$this->assertSame( 'bytes ' . attachment::CHUNK_BYTES . '-' . ( $size - 1 ) . '/' . $size, $this->request( 3 )->getHeaderLine( 'Content-Range' ) );

		$this->assertSame( 'GET', $this->request( 4 )->getMethod() );
		$this->assertSame( self::DRIVE . '/root:/Projects/a/big.bin:', $this->path( 4 ) );
		$this->assertSame( 'file-1', $upload->files[ 0 ]->getId() );
	}


	#[Test]
	public function aLargeUploadCreatesEachMissingFolderFirst(): void {
		$size = files::SIMPLE_UPLOAD_MAX_BYTES + 1;

		$this->queueError( 404, 'itemNotFound', 'The resource could not be found.' );
		$this->queueError( 404, 'itemNotFound', 'The resource could not be found.' );
		$this->queueJson( [ 'id' => 'folder-projects', 'name' => 'Projects', 'folder' => [ 'childCount' => 3 ] ] );
		$this->queueJson( [ 'id' => 'folder-2021', 'name' => '2021-0001', 'folder' => [ 'childCount' => 0 ] ], 201 );
		$this->queueJson( [ 'id' => 'folder-building', 'name' => 'Building 1', 'folder' => [ 'childCount' => 0 ] ], 201 );
		$this->queueJson( [ 'uploadUrl' => 'https://contoso.sharepoint.com/upload/1' ] );
		$this->queueJson( [ 'nextExpectedRanges' => [ attachment::CHUNK_BYTES . '-' ] ], 202 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ], 201 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ] );

		$upload = $this->files()->upload( $this->file( 'big.bin', $size ), 'big.bin', [ '2021-0001', 'Building 1' ] );

		$this->assertSame( [], $upload->errors );
		$this->assertRequestCount( 9 );

		$this->assertSame( self::DRIVE . '/root:/Projects/2021-0001/Building%201:', $this->path( 0 ) );
		$this->assertSame( self::DRIVE . '/root:/Projects/2021-0001:', $this->path( 1 ) );
		$this->assertSame( self::DRIVE . '/root:/Projects:', $this->path( 2 ) );

		$this->assertSame( 'POST', $this->request( 3 )->getMethod() );
		$this->assertSame( self::DRIVE . '/items/folder-projects/children', $this->path( 3 ) );
		$this->assertSame( '2021-0001', $this->jsonBody( 3 )[ 'name' ] );
		$this->assertSame( 'fail', $this->jsonBody( 3 )[ '@microsoft.graph.conflictBehavior' ] );
		$this->assertArrayHasKey( 'folder', $this->jsonBody( 3 ) );

		$this->assertSame( self::DRIVE . '/items/folder-2021/children', $this->path( 4 ) );
		$this->assertSame( 'Building 1', $this->jsonBody( 4 )[ 'name' ] );

		$this->assertSame( self::DRIVE . '/items/folder-building:/big.bin:/createUploadSession', $this->path( 5 ) );
	}


	#[Test]
	public function aFolderThatAnotherRequestCreatedFirstIsUsed(): void {
		$size = files::SIMPLE_UPLOAD_MAX_BYTES + 1;

		$this->queueError( 404, 'itemNotFound', 'The resource could not be found.' );
		$this->queueJson( [ 'id' => 'folder-projects', 'name' => 'Projects', 'folder' => [ 'childCount' => 3 ] ] );
		$this->queueError( 409, 'nameAlreadyExists', 'The specified item name already exists.' );
		$this->queueJson( [ 'id' => 'folder-a', 'name' => 'a', 'folder' => [ 'childCount' => 0 ] ] );
		$this->queueJson( [ 'uploadUrl' => 'https://contoso.sharepoint.com/upload/1' ] );
		$this->queueJson( [ 'nextExpectedRanges' => [ attachment::CHUNK_BYTES . '-' ] ], 202 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ], 201 );
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'big.bin' ] );

		$upload = $this->files()->upload( $this->file( 'big.bin', $size ), 'big.bin', [ 'a' ] );

		$this->assertSame( [], $upload->errors );
		$this->assertRequestCount( 8 );
		$this->assertSame( self::DRIVE . '/root:/Projects/a:', $this->path( 3 ) );
		$this->assertSame( self::DRIVE . '/items/folder-a:/big.bin:/createUploadSession', $this->path( 4 ) );
	}


	#[Test]
	public function aRefusedFolderLookupIsAnErrorAndCreatesNothing(): void {
		$this->queueError( 403, 'accessDenied', 'Access denied.' );
		$this->expectErrorLog();

		$upload = $this->files()->upload( $this->file( 'big.bin', files::SIMPLE_UPLOAD_MAX_BYTES + 1 ), 'big.bin', [ 'a' ] );

		$this->assertRequestCount( 1 );
		$this->assertSame( [], $upload->files );
		$this->assertSame( 403, $upload->errors[ 0 ]->status );
		$this->assertSame( 'big.bin did not upload: Access denied.', $upload->errors[ 0 ]->message );
	}


	#[Test]
	public function aFailedUploadIsAnErrorInTheResponse(): void {
		$this->queueError( 409, 'nameAlreadyExists', 'The name is already in use.' );
		$this->expectErrorLog();

		$upload = $this->files()->upload( $this->file( 'test.txt', 1 ), 'test.txt', [], 'fail' );

		$this->assertSame( [], $upload->files );
		$this->assertInstanceOf( envelope::class, $upload->errors[ 0 ] );
		$this->assertSame( 409, $upload->errors[ 0 ]->status );
		$this->assertSame( 'test.txt did not upload: The name is already in use.', $upload->errors[ 0 ]->message );
	}


	#[Test]
	public function uploadBase64EncodedContentUploadsTheDecodedBytes(): void {
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'hello.txt' ], 201 );

		$upload = $this->files()->uploadBase64EncodedContent( base64_encode( 'hello' ), 'text/plain', 'hello.txt' );

		$this->assertSame( 'file-1', $upload->files[ 0 ]->getId() );
		$this->assertSame( 'hello', (string)$this->request( 0 )->getBody() );
	}


	#[Test]
	public function updateSendsTheNameParentAndOtherKeys(): void {
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'new.txt' ] );

		$item = $this->files()->update( 'file-1', [
			'name'                              => 'new.txt',
			'parentReference'                   => [ 'id' => 'folder-2' ],
			'@microsoft.graph.conflictBehavior' => 'rename',
		] );

		$this->assertSame( 'PATCH', $this->request( 0 )->getMethod() );
		$this->assertSame( self::DRIVE . '/items/file-1', $this->path( 0 ) );
		$body = $this->jsonBody( 0 );
		$this->assertSame( 'new.txt', $body[ 'name' ] );
		$this->assertSame( 'folder-2', $body[ 'parentReference' ][ 'id' ] );
		$this->assertSame( 'rename', $body[ '@microsoft.graph.conflictBehavior' ] );
		$this->assertSame( 'new.txt', $item->getName() );
	}


	#[Test]
	public function updateWithNoChangesSendsNoPatch(): void {
		$this->queueJson( [ 'id' => 'file-1' ] );

		$this->files()->update( 'file-1', [] );

		$this->assertSame( 'GET', $this->request( 0 )->getMethod() );
	}


	#[Test]
	public function downloadDriveItemByIdWritesTheContentToTheFile(): void {
		$this->queueJson( [ 'id' => 'file-1', 'name' => 'report.txt' ] );
		$this->mockHandler->append( new \GuzzleHttp\Psr7\Response( 200, [ 'Content-Type' => 'application/octet-stream' ], 'file content' ) );

		$filePathName = $this->files()->downloadDriveItemById( 'file-1', $this->directory . '/downloads' );

		$this->assertSame( $this->directory . '/downloads/file-1/report.txt', $filePathName );
		$this->assertSame( 'file content', file_get_contents( $filePathName ) );
		$this->assertSame( 'id,name', $this->query( 0 )[ '$select' ] );
		$this->assertSame( self::DRIVE . '/items/file-1/content', $this->path( 1 ) );
	}


	#[Test]
	public function createFolderAsksGraphToFailOnANameConflict(): void {
		$this->queueJson( [ 'id' => 'folder-1', 'name' => 'New', 'folder' => [ 'childCount' => 0 ] ], 201 );

		$folder = $this->files()->createFolder( 'New', [ '2021-0001' ] );

		$this->assertSame( self::DRIVE . '/root:/Projects/2021-0001:/children', $this->path( 0 ) );
		$body = $this->jsonBody( 0 );
		$this->assertSame( 'New', $body[ 'name' ] );
		$this->assertSame( [], $body[ 'folder' ] );
		$this->assertSame( 'fail', $body[ '@microsoft.graph.conflictBehavior' ] );
		$this->assertSame( 'folder-1', $folder->getId() );
	}


	#[Test]
	public function getDriveItemThumbnailByIdPicksTheSize(): void {
		$this->queueJson( [ 'id' => '0', 'medium' => [ 'url' => 'https://example.test/medium.jpg', 'width' => 176 ] ] );

		$thumbnail = $this->files()->getDriveItemThumbnailById( 'file-1' );

		$this->assertSame( self::DRIVE . '/items/file-1/thumbnails/0', $this->path( 0 ) );
		$this->assertSame( 'https://example.test/medium.jpg', $thumbnail->getUrl() );
	}


	#[Test]
	public function getDriveItemThumbnailByIdRejectsAnUnknownSize(): void {
		$this->expectException( serviceException::class );
		$this->expectExceptionCode( 400 );

		$this->files()->getDriveItemThumbnailById( 'file-1', 0, 'c300x400' );
	}


	#[Test]
	public function getDriveItemPreviewByIdSendsThePageAndZoom(): void {
		$this->queueJson( [ 'getUrl' => 'https://example.test/preview' ] );

		$preview = $this->files()->getDriveItemPreviewById( 'file-1', 3, 2 );

		$this->assertSame( self::DRIVE . '/items/file-1/preview', $this->path( 0 ) );
		$this->assertEquals( [ 'page' => '3', 'zoom' => 2 ], $this->jsonBody( 0 ) );
		$this->assertSame( 'https://example.test/preview', $preview->getGetUrl() );
	}


	#[Test]
	public function deleteSendsADelete(): void {
		$this->queueEmpty( 204 );

		$this->files()->delete( 'file-1' );

		$this->assertSame( 'DELETE', $this->request( 0 )->getMethod() );
		$this->assertSame( self::DRIVE . '/items/file-1', $this->path( 0 ) );
	}

}
