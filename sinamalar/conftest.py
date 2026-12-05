"""Program yüklenirken ağ yuvaları kapanır. python-pptx dolaylı olarak ssl yükler ve bunun program yüklenmeden önce olması
gerekir (yalnız sınama; program bu kütüphaneyi kullanmaz)."""
import pptx  # noqa: F401
