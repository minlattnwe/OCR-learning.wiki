Step 1: Download anaconda from 
https://www.anaconda.com/download/

Step 2: Install it

Step 3:C:> conda create -n tensorflow pip python=3.6.4

Step 4: C:> activate tensorflow
 (tensorflow)C:>  # Your prompt should change 

Step 5:(tensorflow)C:> pip install --ignore-installed --upgrade tensorflow 

Step 6: type $ python  

Step 7: test with the following source code
>>> import tensorflow as tf
>>> hello = tf.constant('Hello, TensorFlow!')
>>> sess = tf.Session()
>>> print(sess.run(hello))

