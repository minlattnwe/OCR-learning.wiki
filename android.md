String path = "path to new mono mp3 file";
File mp3File = new File(path);
FileOutputStream fos = new FileOutputStream(mp3File) ;
fos.write(byteArray);
fos.close();

mediaPlayer = MediaPlayer.create(getApplicationContext(),Uri.fromFile(mp3File));
mediaPlayer.start();


https://stackoverflow.com/questions/5466882/android-play-mp3-file-from-raw-resource-on-click-of-a-textview

https://stackoverflow.com/questions/10013246/android-play-mp3-from-byte-array