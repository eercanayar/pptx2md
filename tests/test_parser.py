from pathlib import PurePosixPath
from types import SimpleNamespace
from unittest import TestCase

from pptx2md.parser import get_picture_data


class FakeBlip:
    def __init__(self, svg_blips):
        self._svg_blips = svg_blips

    def xpath(self, expression):
        assert expression == './/*[local-name()="svgBlip"]'
        return self._svg_blips


class FakePicture:
    @property
    def image(self):
        raise ValueError('no embedded image')


class PictureDataTests(TestCase):
    def test_returns_regular_image_data(self):
        image = SimpleNamespace(ext='png', blob=b'png-data')
        shape = SimpleNamespace(image=image)

        self.assertEqual(get_picture_data(shape), ('png', b'png-data'))

    def test_resolves_svg_image_from_extension_blip(self):
        svg_blip = {
            '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed': 'rId7',
        }
        image_part = SimpleNamespace(partname=PurePosixPath('/ppt/media/image7.svg'), blob=b'<svg/>')
        part = SimpleNamespace(related_part=lambda relationship_id: image_part)
        blip = FakeBlip([svg_blip])
        picture = SimpleNamespace(blipFill=SimpleNamespace(blip=blip))
        shape = FakePicture()
        shape._pic = picture
        shape.part = part

        self.assertEqual(get_picture_data(shape), ('svg', b'<svg/>'))

    def test_raises_when_picture_has_no_embedded_image(self):
        shape = FakePicture()
        shape._pic = SimpleNamespace(blipFill=SimpleNamespace(blip=FakeBlip([])))

        with self.assertRaisesRegex(ValueError, 'no embedded image'):
            get_picture_data(shape)
