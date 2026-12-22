.. _install:

Installing
==========

|pp| is hosted on PyPI, so installing with `pip` is simple::

    pip install python-pptx

Note that the PyPI distribution is named ``python-pptx``, but the package
you import is named ``pptx``. For example::

    from pptx import Presentation

|pp| depends on the ``lxml`` package and ``Pillow``, the modern version of
the Python Imaging Library (``PIL``). The charting features depend on
``XlsxWriter``. ``pip`` takes care of satisfying these dependencies for
you.

Currently |pp| requires Python 3.8 or later.

Dependencies
------------

* Python 3.8 or later
* lxml
* Pillow
* XlsxWriter (to use charting features)
