String path = "path to new mono mp3 file";
File mp3File = new File(path);
FileOutputStream fos = new FileOutputStream(mp3File) ;
fos.write(byteArray);
fos.close();

mediaPlayer = MediaPlayer.create(getApplicationContext(),Uri.fromFile(mp3File));
mediaPlayer.start();

https://developer.android.com/training/multiscreen/screendensities
https://stackoverflow.com/questions/23935810/mipmap-drawables-for-icons
https://developer.android.com/training/multiscreen/screensizes
https://stackoverflow.com/questions/5466882/android-play-mp3-file-from-raw-resource-on-click-of-a-textview

https://stackoverflow.com/questions/10013246/android-play-mp3-from-byte-array

https://www.coderanch.com/wiki/659924/Read-Doesnt

http://www.androidhive.info/2014/07/android-speech-to-text-tutorial/

https://github.com/hiteshsahu/Android-TTS-STT

https://stackoverflow.com/questions/6316937/how-can-i-use-speech-recognition-without-the-annoying-dialog-in-android-phones

https://stackoverflow.com/questions/42494141/android-speech-recognition-api-does-not-work-in-android-7-nougat

https://stackoverflow.com/questions/4559930/speechrecognizer-causes-anr-i-need-help-with-android-speech-api

https://stackoverflow.com/questions/6316937/how-can-i-use-speech-recognition-without-the-annoying-dialog-in-android-phones

https://stackoverflow.com/questions/48500077/recognizerintent-action-get-language-details-in-oreo
https://stackoverflow.com/questions/4559930/speechrecognizer-causes-anr-i-need-help-with-android-speech-api

https://developer.android.com/reference/android/speech/SpeechRecognizer
https://coderanch.com/t/595110/read-audio-file-byte-array

https://stackoverflow.com/questions/1972027/android-playing-mp3-from-byte

https://stackoverflow.com/questions/10908552/play-byte-array-in-mediaplayer-android

https://stackoverflow.com/questions/10013246/android-play-mp3-from-byte-array?lq=1

https://stackoverflow.com/questions/45521917/how-to-play-sound-on-viewpager-swipe

https://stackoverflow.com/questions/21249743/sound-play-on-viewpager
https://stackoverflow.com/questions/21227194/viewpager-swipe-previous-sound
https://stackoverflow.com/questions/21136954/want-to-play-sound-on-viewpager-swipe

http://patrick-iv.github.io/2015/05/04/drag-n-drop/
https://github.com/patrick-iv/DragNDropApp

https://advancedrecyclerview.h6ah4i.com/
https://github.com/jkozh/DragDropTwoRecyclerViews
http://www.vogella.com/tutorials/AndroidDragAndDrop/article.html
https://blahti.wordpress.com/2011/10/03/drag-drop-for-android-gridview/
https://stackoverflow.com/questions/13914609/viewpager-with-previous-and-next-page-boundaries
https://stackoverflow.com/questions/36324480/adding-next-and-previous-buttons-to-viewpager
https://stackoverflow.com/questions/8258759/getting-the-current-position-of-a-viewpager
https://stackoverflow.com/questions/39377975/how-to-get-the-current-view-from-pageradapter-from-a-certain-position
